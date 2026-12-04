    # -*- coding: utf-8 -*-

"""
    script_extrator_newparts.py  (v3 - DAX, cubos de producao)
    ==========================================================
    Extrai estoque + vendas da marca "Newparts" na loja Menil.Cotia para o
    simulador de promocao (dados_newparts.js).

    Regras principais:
    1. Usa os nomes de coluna validados no modelo SSAS de producao.
    2. A posicao de estoque usa DIM_CALENDARIO[DATA] na data exata D-1,
        com os filtros da marca e da loja. Nao faz fallback silencioso.
    3. Valor e quantidade de estoque usam a mesma consulta e o mesmo snapshot.
    4. A serie historica usa MovimentoVendaMESATUAL nos snapshots mensais;
        os campos JAN-DEZ sao consultados separadamente como valores do ano anterior.
    5. A comparacao mensal e calculada no snapshot D-1 para o mesmo mes
        do ano anterior, sem misturar as duas series.

    Uso (CMD, na pasta do script):
        python script_extrator_newparts.py
        python script_extrator_newparts.py --item 1106590     (imprime o item p/ conferir)

    Fonte de preço primária: Base Barbaresco.xlsx; fallback apenas para SKUs ausentes via SSAS_ESTOQUE.
    Saida: dados_newparts.js (const RAW_NEWPARTS = {...};) na mesma pasta do HTML.
"""

import sys
import os
import re
import glob
import csv
import json
import datetime
import math
import calendar
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from config_local import CONN_ESTOQUE, CONN_VENDA
from cache_local import CacheLocal
import datetime

MARCA = 'Newparts'          # DIM_MARCA_PRODUTO[DS_MARCA]
LOJA = 'Menil.Cotia'        # DIM_Empresa[NM_APELIDO] (estoque) / DIM_EMPRESA[NM_APELIDO] (vendas)
N_MESES = 3                 # 3 meses completos; mês corrente é consultado à parte
DIAS_MES = 30
LIQUIDO = 0.80
OUT_JS = 'dados_newparts.js'
PLANILHA_REFERENCIA = 'Base Barbaresco.xlsx'
OUT_AUDITORIA = 'auditoria_precos_cotia.csv'
CACHE_VALIDADE_DIAS = 7     # meses fechados podem ser revalidados semanalmente
CACHE_VERSAO = 'v2'          # invalida caches da extração anterior e separa a nova fonte/consulta
TABELA_CATEGORIA = 'DIM_GESTOR_COMPRAS'
COLUNA_CATEGORIA = 'DS_CATEGORIA'
CACHE_VERSAO_CATEGORIAS = 'v1'          # separa o mapeamento de categoria das demais chaves
CACHE_VALIDADE_CATEGORIAS_DIAS = 30     # categoria muda pouco; evita reconsultar o SSAS
CACHE_VERSAO_LOJAS = 'v1'               # comparativo de estoque/vendas das outras lojas Menil
CACHE_VALIDADE_LOJAS_DIAS = 1           # o comparativo acompanha o snapshot D-1


    # ── Conexao (carregador robusto do ADOMD.NET, da skill) ──────────────────────
def carregar_pyadomd():
        padroes = [
            r"C:\Program Files\Microsoft.NET\ADOMD.NET\*\Microsoft.AnalysisServices.AdomdClient.dll",
            r"C:\Program Files (x86)\Microsoft.NET\ADOMD.NET\*\Microsoft.AnalysisServices.AdomdClient.dll",
            r"C:\Windows\Microsoft.NET\assembly\GAC_MSIL\Microsoft.AnalysisServices.AdomdClient\**\Microsoft.AnalysisServices.AdomdClient.dll",

            # SSMS 22
            r"C:\Program Files\Microsoft SQL Server Management Studio 22\Release\Common7\IDE\Microsoft.AnalysisServices.AdomdClient.dll",

            # SSMS 19
            r"C:\Program Files (x86)\Microsoft SQL Server Management Studio 19\Common7\IDE\Microsoft.AnalysisServices.AdomdClient.dll",

            # SSIS
            r"C:\Program Files (x86)\Microsoft SQL Server Management Studio 19\Common7\IDE\CommonExtensions\Microsoft\SSIS\160\BIShared\Microsoft.AnalysisServices.AdomdClient.dll",
        ]

        cands = []

        for p in padroes:
            cands += glob.glob(p, recursive=True)

        if not cands:
            raise FileNotFoundError(
                "Não foi encontrada a DLL Microsoft.AnalysisServices.AdomdClient.dll."
            )

        def chave(path):
            if "Management Studio 22" in path:
                return 300
            if "Management Studio 19" in path:
                return 200
            if "ADOMD.NET" in path:
                return 100
            return 0

        dll = sorted(cands, key=chave, reverse=True)[0]

        print(f"[ADOMD] DLL encontrada: {dll}")

        pasta_dll = os.path.dirname(dll)

        sys.path.insert(0, pasta_dll)

        import clr

        try:
            clr.AddReference("Microsoft.AnalysisServices.AdomdClient")
        except Exception:
            from System.Reflection import Assembly
            Assembly.LoadFile(dll)

        from pyadomd import Pyadomd

        return Pyadomd


def _nome_curto(nome):
        """'DIM_PRODUTOS[CD_IDFORTBRAS]' -> 'CD_IDFORTBRAS'; '[vlr]' -> 'vlr'."""
        m = re.search(r"\[([^\]]+)\]\s*$", nome)
        return m.group(1) if m else nome


def query_ssas(Pyadomd, conn_str, dax):
        with Pyadomd(conn_str) as conn:
            with conn.cursor().execute(dax) as cur:
                cols = [_nome_curto(c.name) for c in cur.description]
                return [dict(zip(cols, row)) for row in cur.fetchall()]


# As consultas de estoque usam sempre SSAS_ESTOQUE. Para as consultas de
# vendas, tenta-se primeiro SSAS_VENDAS. Se o modelo não expuser as mesmas
# dimensões/medidas validadas, a execução volta automaticamente ao cubo de
# estoque, sem interromper a atualização do dashboard.
_FONTE_VENDAS_ATIVA = None


def query_ssas_vendas(Pyadomd, dax):
        global _FONTE_VENDAS_ATIVA

        if _FONTE_VENDAS_ATIVA == 'estoque':
            return query_ssas(Pyadomd, CONN_ESTOQUE, dax)

        if _FONTE_VENDAS_ATIVA == 'venda':
            try:
                return query_ssas(Pyadomd, CONN_VENDA, dax)
            except Exception as erro:
                print(
                    '[VENDAS] O SSAS_VENDAS não aceitou a consulta atual '
                    f'({str(erro)[:180]}). As próximas consultas usarão '
                    'SSAS_ESTOQUE como fallback.'
                )
                _FONTE_VENDAS_ATIVA = 'estoque'
                return query_ssas(Pyadomd, CONN_ESTOQUE, dax)

        try:
            rows = query_ssas(Pyadomd, CONN_VENDA, dax)
            _FONTE_VENDAS_ATIVA = 'venda'
            print('[VENDAS] Fonte das consultas: SSAS_VENDAS.')
            return rows
        except Exception as erro:
            print(
                '[VENDAS] Não foi possível executar a consulta no SSAS_VENDAS '
                f'com os campos atuais ({str(erro)[:180]}). '
                'Usando SSAS_ESTOQUE como fallback.'
            )
            _FONTE_VENDAS_ATIVA = 'estoque'
            return query_ssas(Pyadomd, CONN_ESTOQUE, dax)


    # ── Utilitarios ──────────────────────────────────────────────────────────────
def num(v, default=0.0):
        try:
            return default if v is None else float(v)
        except (ValueError, TypeError):
            return default


def txt(v):
        return '' if v is None else str(v).strip()


def numero_ptbr(v, default=None):
        """Converte valores numéricos de Excel/CSV em formato brasileiro."""
        if v is None:
            return default
        if isinstance(v, (int, float)):
            numero = float(v)
            return numero if math.isfinite(numero) else default
        valor = str(v).strip().replace('\xa0', '').replace('R$', '').strip()
        if not valor or valor.startswith('#'):
            return default
        valor = valor.replace('%', '').strip()
        # Quando há vírgula, considera-a como separador decimal brasileiro.
        if ',' in valor:
            valor = valor.replace('.', '').replace(',', '.')
        try:
            numero = float(valor)
            return numero if math.isfinite(numero) else default
        except (ValueError, TypeError):
            return default


def normalizar_codigo(v, formato_excel=None):
        """Converte códigos em texto, preservando zeros à esquerda quando possível."""
        if v is None:
            return ''
        if isinstance(v, bool):
            return str(v)
        if isinstance(v, int):
            codigo = str(v)
        elif isinstance(v, float) and v.is_integer():
            codigo = str(int(v))
        else:
            codigo = str(v).strip()
        # Se o Excel armazenou o código como número com máscara 000..., recompõe os zeros.
        if formato_excel and isinstance(v, (int, float)):
            mascara = str(formato_excel).split(';')[0]
            if mascara and set(mascara) == {'0'}:
                codigo = codigo.zfill(len(mascara))
        return codigo.strip()


def arredondar_centavos(valor):
        return float(Decimal(str(valor)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))


def percentual_planilha(v):
        """Normaliza P: aceita tanto 42/42% quanto 0,42 armazenado pelo Excel."""
        if v is None:
            return None
        texto = str(v).strip()
        numero = numero_ptbr(v, default=None)
        if numero is None:
            return None
        if '%' in texto:
            return numero
        return numero * 100 if abs(numero) <= 1 else numero


def _ler_linhas_referencia(caminho):
        """Lê CSV ou Excel sem modificar a planilha original."""
        extensao = os.path.splitext(caminho)[1].lower()
        if extensao == '.csv':
            ultimo_erro = None
            for encoding in ('utf-8-sig', 'cp1252'):
                try:
                    with open(caminho, 'r', encoding=encoding, newline='') as arquivo:
                        amostra = arquivo.read(4096)
                        arquivo.seek(0)
                        try:
                            delimitador = csv.Sniffer().sniff(amostra, delimiters=';,\t').delimiter
                        except csv.Error:
                            delimitador = ';'
                        return list(csv.reader(arquivo, delimiter=delimitador)), None
                except UnicodeDecodeError as erro:
                    ultimo_erro = erro
            raise ValueError(f'Não foi possível identificar a codificação do CSV: {ultimo_erro}')

        if extensao in ('.xlsx', '.xlsm'):
            try:
                from openpyxl import load_workbook
            except ImportError as erro:
                raise ImportError(
                    'Para ler a referência em Excel (.xlsx/.xlsm), instale a dependência: '
                    'pip install openpyxl'
                ) from erro

            workbook = load_workbook(caminho, read_only=True, data_only=True)
            candidatos = []
            for planilha in workbook.worksheets:
                linhas = []
                for linha in planilha.iter_rows():
                    valores = []
                    for indice, celula in enumerate(linha):
                        valor = celula.value
                        if indice == 2:
                            valores.append((valor, celula.number_format))
                        else:
                            valores.append(valor)
                    linhas.append(valores)
                qtd_cotia = sum(
                    1 for linha in linhas
                    if len(linha) >= 3
                    and 'COTIA' in txt(linha[1]).upper()
                    and normalizar_codigo(
                        linha[2][0] if isinstance(linha[2], tuple) else linha[2],
                        linha[2][1] if isinstance(linha[2], tuple) else None
                    )
                )
                nome = planilha.title.upper()
                prioridade = 1 if ('PV4' in nome or 'NEWPARTS' in nome or 'NP' in nome) else 0
                candidatos.append((qtd_cotia, prioridade, linhas, planilha.title))
            workbook.close()
            if not candidatos:
                return [], None
            melhor = max(candidatos, key=lambda item: (item[0], item[1]))
            return melhor[2], melhor[3]

        raise ValueError(
            'Formato da planilha de referência não suportado. Utilize CSV, XLSX ou XLSM.'
        )


def _normalizar_cabecalho(valor):
        import unicodedata
        texto = unicodedata.normalize('NFKD', txt(valor)).encode('ascii', 'ignore').decode('ascii').upper()
        return re.sub(r'[^A-Z0-9]', '', texto)


def _cabecalho_base_barbaresco(valores):
        aliases = {
            'COD': 'codigo',
            'CÓD': 'codigo',
            'CUSTO': 'custo',
            'PREVE4': 'preco_cheio',
            'DESCONTO VENDA': 'desconto',
            'PV REAL': 'preco_liquido',
            'LB': 'lucro',
            '%MG': 'margem',
            'REFERÊNCIA': 'referencia',
            'LINHA/GRUPO': 'grupo',
        }
        normalizados = {_normalizar_cabecalho(k): v for k, v in aliases.items()}
        mapa = {}
        for indice, valor in enumerate(valores):
            chave = normalizados.get(_normalizar_cabecalho(valor))
            if chave:
                mapa[chave] = indice
        obrigatorios = {'codigo', 'custo', 'preco_cheio', 'desconto', 'preco_liquido', 'lucro', 'margem'}
        return mapa if obrigatorios.issubset(mapa) else None


def _ler_linhas_base_barbaresco(caminho):
        """Lê a Base Barbaresco pelo nome dos cabeçalhos, sem depender de letras fixas."""
        extensao = os.path.splitext(caminho)[1].lower()
        if extensao == '.csv':
            ultimo_erro = None
            for encoding in ('utf-8-sig', 'cp1252'):
                try:
                    with open(caminho, 'r', encoding=encoding, newline='') as arquivo:
                        amostra = arquivo.read(4096)
                        arquivo.seek(0)
                        try:
                            delimitador = csv.Sniffer().sniff(amostra, delimiters=';,\t').delimiter
                        except csv.Error:
                            delimitador = ';'
                        linhas = list(csv.reader(arquivo, delimiter=delimitador))
                    for idx, linha in enumerate(linhas[:20]):
                        mapa = _cabecalho_base_barbaresco(linha)
                        if mapa:
                            return linhas[idx + 1:], mapa, None
                    raise ValueError('Cabeçalhos exigidos não encontrados no CSV da Base Barbaresco.')
                except UnicodeDecodeError as erro:
                    ultimo_erro = erro
            raise ValueError(f'Não foi possível ler a codificação do CSV: {ultimo_erro}')

        if extensao not in ('.xlsx', '.xlsm'):
            raise ValueError('A Base Barbaresco deve estar em XLSX, XLSM ou CSV.')
        try:
            from openpyxl import load_workbook
        except ImportError as erro:
            raise ImportError('Instale openpyxl para ler a Base Barbaresco: pip install openpyxl') from erro

        workbook = load_workbook(caminho, read_only=True, data_only=True)
        candidatos = []
        for planilha in workbook.worksheets:
            header_info = None
            for linha_idx, linha in enumerate(planilha.iter_rows(min_row=1, max_row=min(planilha.max_row or 20, 20)), start=1):
                mapa = _cabecalho_base_barbaresco([cel.value for cel in linha])
                if mapa:
                    header_info = (linha_idx, mapa)
                    break
            if not header_info:
                continue
            header_row, mapa = header_info
            registros = []
            for linha in planilha.iter_rows(min_row=header_row + 1):
                registros.append(linha)
            candidatos.append((len(registros), planilha.title, registros, mapa))
        if not candidatos:
            workbook.close()
            raise ValueError(
                'Não encontrei os cabeçalhos CÓD, CUSTO, PREVE4, DESCONTO VENDA, PV REAL, LB e %MG na Base Barbaresco.'
            )
        _, nome_aba, registros, mapa = max(candidatos, key=lambda item: item[0])
        workbook.close()
        return registros, mapa, nome_aba


def _taxa_decimal(valor, padrao=None):
        numero = numero_ptbr(valor, default=padrao)
        if numero is None:
            return padrao
        return numero / 100 if numero > 1 else numero


def carregar_precos_referencia(caminho=None):
        """Carrega Base Barbaresco por CÓD e mantém custo, preço, desconto, LB e %MG da fonte."""
        pasta = os.path.dirname(os.path.abspath(__file__))
        if caminho is None:
            caminho = os.path.join(pasta, PLANILHA_REFERENCIA)
        elif not os.path.isabs(caminho):
            caminho = os.path.join(pasta, caminho)

        if not os.path.isfile(caminho):
            print(
                f'[PREÇOS] Base primária não encontrada: {caminho}. '
                'O extrator tentará buscar os campos necessários no SSAS para todos os SKUs.'
            )
            return {}, set(), {
                'arquivo': os.path.basename(caminho), 'aba': '', 'linhas_base': 0,
                'linhas_cotia': 0, 'codigos_unicos_validos': 0, 'codigos_duplicados': 0,
                'linhas_sem_codigo': 0, 'linhas_com_valor_invalido': 0,
                'precos_liquidos_ajustados': 0, 'margens_divergentes_da_coluna_P': 0,
                'linhas_com_margem_informada_em_P': 0, 'base_disponivel': False,
            }

        linhas, mapa, nome_aba = _ler_linhas_base_barbaresco(caminho)
        precos = {}
        codigos_duplicados = set()
        linhas_sem_codigo = 0
        linhas_invalidas = 0

        def valor_celula(linha, chave):
            indice = mapa[chave]
            if indice >= len(linha):
                return None, None
            celula = linha[indice]
            if hasattr(celula, 'value'):
                return celula.value, getattr(celula, 'number_format', None)
            return celula, None

        for linha in linhas:
            codigo_bruto, formato_codigo = valor_celula(linha, 'codigo')
            codigo = normalizar_codigo(codigo_bruto, formato_codigo)
            if not codigo:
                linhas_sem_codigo += 1
                continue
            if codigo in codigos_duplicados:
                continue
            if codigo in precos:
                precos.pop(codigo, None)
                codigos_duplicados.add(codigo)
                continue

            custo = numero_ptbr(valor_celula(linha, 'custo')[0])
            preco_cheio = numero_ptbr(valor_celula(linha, 'preco_cheio')[0])
            desconto = _taxa_decimal(valor_celula(linha, 'desconto')[0], padrao=1 - LIQUIDO)
            preco_liquido = numero_ptbr(valor_celula(linha, 'preco_liquido')[0])
            lucro = numero_ptbr(valor_celula(linha, 'lucro')[0])
            margem_pct = percentual_planilha(valor_celula(linha, 'margem')[0])
            referencia = txt(valor_celula(linha, 'referencia')[0]) if 'referencia' in mapa else ''
            grupo = txt(valor_celula(linha, 'grupo')[0]) if 'grupo' in mapa else ''

            if preco_liquido is None and preco_cheio is not None and desconto is not None:
                preco_liquido = arredondar_centavos(preco_cheio * (1 - desconto))
            if lucro is None and preco_liquido is not None and custo is not None:
                lucro = preco_liquido - custo
            if margem_pct is None and preco_liquido and lucro is not None:
                margem_pct = (lucro / preco_liquido) * 100

            deducoes = None
            if preco_liquido and lucro is not None and custo is not None:
                deducoes = (preco_liquido - custo - lucro) / preco_liquido

            linha_valida = bool(
                custo is not None and custo > 0
                and preco_cheio is not None and preco_cheio > 0
                and preco_liquido is not None and preco_liquido > 0
            )
            if not linha_valida:
                linhas_invalidas += 1

            precos[codigo] = {
                'codigo': codigo,
                'referencia': referencia,
                'grupo': grupo,
                'custo': custo,
                'preco_cheio': arredondar_centavos(preco_cheio) if preco_cheio is not None else None,
                'desconto': desconto,
                'preco_liquido': arredondar_centavos(preco_liquido) if preco_liquido is not None else None,
                'lucro': round(lucro, 5) if lucro is not None else None,
                'margem_pct': margem_pct,
                'margem': margem_pct / 100 if margem_pct is not None else None,
                'deducoes_impliticas': deducoes,
                'linha_valida': linha_valida,
            }

        estatisticas = {
            'arquivo': os.path.basename(caminho),
            'aba': nome_aba or '',
            'linhas_base': len(linhas),
            'linhas_cotia': len(linhas),
            'codigos_unicos_validos': sum(1 for r in precos.values() if r['linha_valida']),
            'codigos_duplicados': len(codigos_duplicados),
            'linhas_sem_codigo': linhas_sem_codigo,
            'linhas_com_valor_invalido': linhas_invalidas,
            'precos_liquidos_ajustados': 0,
            'margens_divergentes_da_coluna_P': 0,
            'linhas_com_margem_informada_em_P': sum(1 for r in precos.values() if r['margem_pct'] is not None),
            'base_disponivel': True,
        }
        return precos, codigos_duplicados, estatisticas


def montar_dados_preco(codigo, custo_banco, preco_banco, precos_ref, codigos_duplicados):
        """Prioriza Base Barbaresco; na ausência de correspondência válida, usa campos do SSAS."""
        codigo = normalizar_codigo(codigo)
        referencia = precos_ref.get(codigo)
        status_base = 'CORRESPONDENCIA_UNICA_BASE_BARBARESCO'

        if codigo in codigos_duplicados:
            referencia = None
            status_base = 'CODIGO_DUPLICADO_NA_BASE_BARBARESCO'
        elif referencia is None:
            status_base = 'NAO_ENCONTRADO_NA_BASE_BARBARESCO'
        elif not referencia.get('linha_valida'):
            referencia = None
            status_base = 'VALORES_INVALIDOS_NA_BASE_BARBARESCO'

        custo_db = numero_ptbr(custo_banco)
        preco_db = numero_ptbr(preco_banco)
        desconto_padrao = 1 - LIQUIDO

        if referencia is not None:
            return {
                'preco': referencia['preco_cheio'],
                'precoLiquidoReferencia': referencia['preco_liquido'],
                'margemReferencia': referencia['margem'],
                'precoOriginalReferencia': referencia['preco_cheio'],
                'precoBancoDados': round(preco_db, 2) if preco_db is not None else None,
                'precoEncontradoPlanilha': True,
                'precoEncontradoBanco': False,
                'custoEncontradoBanco': False,
                'precoFonte': PLANILHA_REFERENCIA,
                'custoFonte': PLANILHA_REFERENCIA,
                'fontePricing': 'BASE_BARBARESCO',
                'precoReferenciaStatus': status_base,
                'codigoPlanilha': referencia['codigo'],
                'custo': round(referencia['custo'], 2),
                'descontoVenda': referencia['desconto'] if referencia['desconto'] is not None else desconto_padrao,
                'lucroReferencia': referencia['lucro'],
                'deducoesImplicitasPct': referencia['deducoes_impliticas'],
                'deducoesDisponiveis': referencia['deducoes_impliticas'] is not None,
            }

        tem_custo_db = custo_db is not None and custo_db > 0
        tem_preco_db = preco_db is not None and preco_db > 0
        preco_liquido_db = arredondar_centavos(preco_db * LIQUIDO) if tem_preco_db else None
        lucro_db = round(preco_liquido_db - custo_db, 2) if tem_preco_db and tem_custo_db else None
        margem_db = (lucro_db / preco_liquido_db) if lucro_db is not None and preco_liquido_db else None
        status_fallback = f'{status_base}_FALLBACK_SSAS'
        if not tem_preco_db and not tem_custo_db:
            status_fallback = f'{status_base}_SEM_DADOS_NO_SSAS'

        return {
            'preco': round(preco_db, 2) if tem_preco_db else None,
            'precoLiquidoReferencia': preco_liquido_db,
            'margemReferencia': margem_db,
            'precoOriginalReferencia': round(preco_db, 2) if tem_preco_db else None,
            'precoBancoDados': round(preco_db, 2) if tem_preco_db else None,
            'precoEncontradoPlanilha': False,
            'precoEncontradoBanco': tem_preco_db,
            'custoEncontradoBanco': tem_custo_db,
            'precoFonte': 'SSAS_ESTOQUE.DIM_PRODUTOS[VL_PRECO_BRUTO]' if tem_preco_db else 'Preço não localizado no SSAS',
            'custoFonte': 'SSAS_ESTOQUE[Vlr_Estoque] / [EstoqueQuantItem]' if tem_custo_db else 'Custo não localizado no SSAS',
            'fontePricing': 'BANCO_DADOS' if (tem_preco_db or tem_custo_db) else 'SEM_FONTE',
            'precoReferenciaStatus': status_fallback,
            'codigoPlanilha': '',
            'custo': round(custo_db, 2) if tem_custo_db else None,
            'descontoVenda': desconto_padrao,
            'lucroReferencia': lucro_db,
            # O SSAS atual não fornece uma dedução equivalente ao campo LB/%MG da Base Barbaresco.
            # O fallback calcula margem bruta com dedução adicional zero e informa essa limitação no HTML.
            'deducoesImplicitasPct': 0.0,
            'deducoesDisponiveis': False,
        }

def salvar_auditoria_precos(linhas):
        """Gera um CSV de auditoria comparando o preço legado do banco com a referência Excel."""
        caminho = os.path.join(
            os.path.dirname(os.path.abspath(__file__)),
            OUT_AUDITORIA
        )
        colunas = [
            'codigo_produto_banco', 'codigo_produto_planilha', 'id_fortbras',
            'status_correspondencia', 'fonte_preco_final', 'preco_banco_dados',
            'custo_banco_unitario', 'custo_aplicado', 'preco_cheio_base_barbaresco',
            'desconto_base_barbaresco', 'preco_liquido_base_barbaresco',
            'lucro_LB_base_barbaresco', 'margem_MG_base_barbaresco',
            'deducoes_implicitas_base', 'preco_cheio_aplicado',
            'preco_liquido_aplicado', 'lucro_aplicado', 'margem_aplicada'
        ]
        with open(caminho, 'w', encoding='utf-8-sig', newline='') as arquivo:
            escritor = csv.DictWriter(arquivo, fieldnames=colunas, delimiter=';')
            escritor.writeheader()
            escritor.writerows(linhas)
        return caminho

def para_data(v):
        if isinstance(v, datetime.datetime):
            return v.date()
        if isinstance(v, datetime.date):
            return v
        return datetime.date.fromisoformat(str(v)[:10])


def somar_meses(ano, mes, delta):
        i = ano * 12 + (mes - 1) + delta
        return i // 12, i % 12 + 1


def meses_completos(hoje, n):
        """Ultimos n meses COMPLETOS (ano, mes), do mais antigo ao mais recente.
        O mes corrente fica de fora (e parcial)."""
        return [somar_meses(hoje.year, hoje.month, -k) for k in range(n, 0, -1)]


def periodos_vendas_moveis(referencia):
        """Janela movel de 12 meses completos representada por MovimentoVendaJAN..DEZ.

        Os campos JAN..DEZ guardam o mes mais recente ja fechado de cada mes do
        calendario. Ex.: com referencia em dez/2026, JAN..NOV apontam para
        2026 e DEZ aponta para 2025. O mes corrente (parcial) fica no campo
        MovimentoVendaMESATUAL e nao entra nesta lista.
        """
        periodos = []
        for k in range(12, 0, -1):
            ano, mes = somar_meses(referencia.year, referencia.month, -k)
            campo, alias = CAMPOS_VENDA_ANO_ANTERIOR[mes]
            periodos.append({
                'mes': f'{ano}-{mes:02d}',
                'campo': campo,
                'alias': alias,
            })
        return periodos


def meses_ultimos_n_incluindo_atual(referencia, n):
        """Ultimos n meses-calendario, incluindo o mes da referencia."""
        return [
            somar_meses(referencia.year, referencia.month, -k)
            for k in range(n - 1, -1, -1)
        ]


def formatar_brl(valor):
        if valor is None:
            return 'Não disponível'
        formatado = f'{num(valor):,.2f}'.replace(',', 'X').replace('.', ',').replace('X', '.')
        return f'R$ {formatado}'


def dax_str(s):
        return '"' + s.replace('"', '""') + '"'


    # ── 1) Snapshot de estoque: sempre D-1 ───────────────────────────────────────

def buscar_snapshot(P):
    """
    Seleciona exclusivamente o snapshot da data D-1. Não recua
    silenciosamente para datas anteriores.
    """
    data_ref = datetime.date.today() - datetime.timedelta(days=1)
    d = f'DATE({data_ref.year},{data_ref.month},{data_ref.day})'

    dax = f"""
EVALUATE
SUMMARIZECOLUMNS(
    DIM_CALENDARIO[DATA],

    TREATAS({{{d}}}, DIM_CALENDARIO[DATA]),
    TREATAS({{{dax_str(MARCA)}}}, DIM_MARCA_PRODUTO[DS_MARCA]),
    TREATAS({{{dax_str(LOJA)}}}, DIM_Empresa[NM_APELIDO]),

    "registros", COUNTROWS(FAT_ESTOQUE_RUPTURA),
    "qtd", SUM(FAT_ESTOQUE_RUPTURA[EstoqueQuantItem])
)
"""

    rows = query_ssas(P, CONN_ESTOQUE, dax)
    row = next(
        (
            r for r in rows
            if r.get('DATA') is not None
            and para_data(r['DATA']) == data_ref
            and num(r.get('registros')) > 0
        ),
        None
    )

    if row is None:
        raise RuntimeError(
            f'Não foram encontrados registros para {MARCA} / {LOJA} '
            f'em {data_ref} (D-1). '
            f'O programa não utilizará uma data anterior como fallback. '
            f'Verifique a disponibilidade dos dados no SSAS_ESTOQUE.'
        )

    snap = para_data(row['DATA'])
    print(
        f'[ESTOQUE] Data de referência exata: {snap} '
        f'| marca {MARCA} | loja {LOJA}'
    )
    return snap


# ── Resumo geral da filial ───────────────────────────────────────────────────
def buscar_resumo_filial(P, snap, estoque):
        d = f'DATE({snap.year},{snap.month},{snap.day})'

        dax = f"""
    EVALUATE
    ROW(
        "QuantidadeTotal",
        CALCULATE(
            SUM(FAT_ESTOQUE_RUPTURA[EstoqueQuantItem]),
            TREATAS({{{d}}}, DIM_CALENDARIO[DATA]),
            TREATAS({{{dax_str(LOJA)}}}, DIM_Empresa[NM_APELIDO]),
            TREATAS({{{dax_str(MARCA)}}}, DIM_MARCA_PRODUTO[DS_MARCA])
        ),

        "DiasEstoque",
        CALCULATE(
            [_DIAS DE ESTOQUE],
            TREATAS({{{d}}}, DIM_CALENDARIO[DATA]),
            TREATAS({{{dax_str(LOJA)}}}, DIM_Empresa[NM_APELIDO]),
            TREATAS({{{dax_str(MARCA)}}}, DIM_MARCA_PRODUTO[DS_MARCA])
        ),

        "ValorEstoqueTotal",
        CALCULATE(
            [_R$ Estoque Disp],
            TREATAS({{{d}}}, DIM_CALENDARIO[DATA]),
            TREATAS({{{dax_str(LOJA)}}}, DIM_Empresa[NM_APELIDO]),
            TREATAS({{{dax_str(MARCA)}}}, DIM_MARCA_PRODUTO[DS_MARCA])
        )
    )
    """

        rows = query_ssas(P, CONN_ESTOQUE, dax)

        if not rows:
            raise RuntimeError(
                f'Não foi possível obter o resumo de estoque '
                f'da filial {LOJA} para {snap}.'
            )

        r = rows[0]

        quantidade = int(round(
            sum(num(item.get('qtd')) for item in estoque.values())
        ))
        quantidade_portfolio = int(round(
            sum(num(item.get('portfolio')) for item in estoque.values())))
        dias_estoque = num(r.get('DiasEstoque'))
        valor_estoque = num(r.get('ValorEstoqueTotal'))

        resumo = {
            'data': snap.isoformat(),
            'marca': MARCA,
            'filial': LOJA,
            'quantidadeEstoque': quantidade,
            'quantidadePortfolio': quantidade_portfolio,
            'diasEstoque': round(dias_estoque, 2),
            'valorEstoqueTotal': round(valor_estoque, 2),
        }

        valor_formatado = (
            f"{valor_estoque:,.2f}"
            .replace(",", "X")
            .replace(".", ",")
            .replace("X", ".")
        )

        print('\n========== RESUMO DA FILIAL ==========')
        print(f'Filial: {LOJA} | Marca: {MARCA}')
        print(f'Data da posição: {snap:%d/%m/%Y}')
        print(
        f'Quantidade total em estoque '
        f'(somente produtos com estoque > 0): '
        f'{quantidade:,}'.replace(',', '.') + ' unidades'
    )
        print(
        f'Quantidade em portfólio: '
        f'{quantidade_portfolio:,}'.replace(',', '.') + ' unidades')
        print(f'Dias de estoque da filial: {dias_estoque:.0f}')
        print(f'Valor total do estoque: R$ {valor_formatado}')
        print('======================================\n')

        return resumo

    # ── 2) Estoque: valor, quantidade, CMV, demanda do motor (mesma consulta) ────
def buscar_estoque(P, snap):
        print(f'[ESTOQUE] Posicao {MARCA} / {LOJA} em {snap}...')
        d = f'DATE({snap.year},{snap.month},{snap.day})'

        def mdx_marca_filtrada():
            return f"""
    EVALUATE
    FILTER(
    SUMMARIZECOLUMNS(
        DIM_PRODUTOS[CD_IDFORTBRAS],
        DIM_PRODUTOS[CD_PRODUTO],
        DIM_PRODUTOS[DS_FAMILIA],
        DIM_CURVA_PRODUTO[CD_CURVA_CONTABIL],

        TREATAS({{{d}}}, DIM_CALENDARIO[DATA]),
        TREATAS({{{dax_str(LOJA)}}}, DIM_Empresa[NM_APELIDO]),
        TREATAS({{{dax_str(MARCA)}}}, DIM_MARCA_PRODUTO[DS_MARCA]),

        "vlr",          SUM(FAT_ESTOQUE_RUPTURA[Vlr_Estoque]),
        "qtd",          SUM(FAT_ESTOQUE_RUPTURA[EstoqueQuantItem]),
        "portfolio",    SUM(FAT_ESTOQUE_RUPTURA[Portfolio]),
        "cmv3m",        SUM(FAT_ESTOQUE_RUPTURA[CMV_FINAL]),
        "cmv12m",       SUM(FAT_ESTOQUE_RUPTURA[CMV_12M]),
        "mdmotor",      SUM(FAT_ESTOQUE_RUPTURA[MdMotor_Ponderada]),
        "bloq",         MAX(FAT_ESTOQUE_RUPTURA[ProdutoBloqueioCompra]),
        "diasEstoque", [_DIAS DE ESTOQUE]
    ),
    [qtd] > 0
    )"""

        def mdx_marca_em_python():
            # Fallback: se filtrar marca no cubo de estoque travar/falhar, traz a
            # loja inteira agrupada por marca e filtra em Python.
            return f"""
    EVALUATE
    FILTER(
    SUMMARIZECOLUMNS(
        DIM_PRODUTOS[CD_IDFORTBRAS],
        DIM_PRODUTOS[CD_PRODUTO],
        DIM_PRODUTOS[DS_FAMILIA],
        DIM_MARCA_PRODUTO[DS_MARCA],
        DIM_CURVA_PRODUTO[CD_CURVA_CONTABIL],

        TREATAS({{{d}}}, DIM_CALENDARIO[DATA]),
        TREATAS({{{dax_str(LOJA)}}}, DIM_Empresa[NM_APELIDO]),

        "vlr",          SUM(FAT_ESTOQUE_RUPTURA[Vlr_Estoque]),
        "qtd",          SUM(FAT_ESTOQUE_RUPTURA[EstoqueQuantItem]),
        "portfolio",    SUM(FAT_ESTOQUE_RUPTURA[Portfolio]),
        "cmv3m",        SUM(FAT_ESTOQUE_RUPTURA[CMV_FINAL]),
        "cmv12m",       SUM(FAT_ESTOQUE_RUPTURA[CMV_12M]),
        "mdmotor",      SUM(FAT_ESTOQUE_RUPTURA[MdMotor_Ponderada]),
        "bloq",         MAX(FAT_ESTOQUE_RUPTURA[ProdutoBloqueioCompra]),
        "diasEstoque", [_DIAS DE ESTOQUE],
    ),
    [qtd] > 0
    )"""

        try:
            rows = query_ssas(P, CONN_ESTOQUE, mdx_marca_filtrada())
        except Exception as e:
            print(f'  Aviso: filtro de marca no cubo falhou ({e}). Filtrando marca em Python...')
            rows = [r for r in query_ssas(P, CONN_ESTOQUE, mdx_marca_em_python())
                    if txt(r.get('DS_MARCA')).lower() == MARCA.lower()]

        out = {}
        multi_cd = 0
        for r in rows:
            if r.get('estoqueRS') is not None:
                estoque_rs_medida = num(r.get('estoqueRS'))
            cid = txt(r.get('CD_IDFORTBRAS'))
            if not cid:
                continue
            item = out.get(cid)
            if item is None:
                out[cid] = {
        'cd_produto': txt(r.get('CD_PRODUTO')),
        'familia': txt(r.get('DS_FAMILIA')),
        'curva_contabil': txt(r.get('CD_CURVA_CONTABIL')),
        'vlr': 0.0,
        'qtd': 0.0,
        'portfolio': 0.0,
        'cmv3m': 0.0,
        'cmv12m': 0.0,
        'mdmotor': 0.0,
        'bloq': 0,
        'dias_estoque': num(r.get('diasEstoque')),
    }
                item = out[cid]
            else:
                multi_cd += 1   # mesmo ID Fortbras com 2+ CD_PRODUTO: soma
            item['vlr'] += num(r.get('vlr'))
            item['qtd'] += num(r.get('qtd'))
            item['portfolio'] += num(r.get('portfolio'))
            item['cmv3m'] += num(r.get('cmv3m'))
            item['cmv12m'] += num(r.get('cmv12m'))
            item['mdmotor'] += num(r.get('mdmotor'))
            item['bloq'] = max(item['bloq'], int(num(r.get('bloq'))))
        print(f'  {len(out)} itens com estoque > 0'
            + (f' ({multi_cd} linhas extras de ID Fortbras com mais de um CD_PRODUTO foram somadas)' if multi_cd else ''))
        return out


    # ── 2.1) Categoria do item: DIM_GESTOR_COMPRAS[DS_CATEGORIA] (cache) ────────
def _categoria_valida(valor):
        categoria = txt(valor)
        if not categoria:
            return ''
        if categoria.upper() in ('N/A', 'NA', 'N/I', '-1', 'SEM CATEGORIA'):
            return ''
        return categoria


def _chave_cache_categorias():
        return (
            f'categorias_produtos:{CACHE_VERSAO_CATEGORIAS}:'
            f'{MARCA.lower()}:{LOJA.lower()}:'
            f'{TABELA_CATEGORIA.lower()}.{COLUNA_CATEGORIA.lower()}'
        )


def _lotes(valores, tamanho=500):
        for inicio in range(0, len(valores), tamanho):
            yield valores[inicio:inicio + tamanho]


def _consultar_categorias_produtos(P, ids):
        """Le CD_IDFORTBRAS, ID_GESTOR_COMPRAS e DS_CATEGORIA do DIM_PRODUTOS.

        Consulta apenas a dimensao e somente os IDs que ja vieram do estoque
        (portanto, ja filtrados por MARCA e LOJA), sem varrer a fato. Roda
        somente quando o cache de categorias estiver vazio ou vencido.
        """
        acumulado = {}
        for lote in _lotes(ids):
            lista = ','.join(dax_str(i) for i in lote)
            dax = f"""
    EVALUATE
    SUMMARIZECOLUMNS(
        DIM_PRODUTOS[CD_IDFORTBRAS],
        DIM_PRODUTOS[ID_GESTOR_COMPRAS],
        DIM_PRODUTOS[DS_CATEGORIA],
        TREATAS({{{lista}}}, DIM_PRODUTOS[CD_IDFORTBRAS]),
        "linhas", COUNTROWS(DIM_PRODUTOS)
    )"""
            for r in query_ssas(P, CONN_ESTOQUE, dax):
                cid = txt(r.get('CD_IDFORTBRAS'))
                if not cid:
                    continue
                peso = num(r.get('linhas'), 1.0)
                if peso <= 0:
                    peso = 1.0
                atual = acumulado.get(cid)
                if atual is None or peso > atual[0]:
                    acumulado[cid] = (
                        peso,
                        txt(r.get('ID_GESTOR_COMPRAS')),
                        txt(r.get('DS_CATEGORIA')),
                    )
        return acumulado


def _consultar_categorias_gestor(P):
        """Le o de-para ID_GESTOR_COMPRAS -> DS_CATEGORIA da dimensao de compras."""
        dax = f"""
    EVALUATE
    SUMMARIZECOLUMNS(
        {TABELA_CATEGORIA}[ID_GESTOR_COMPRAS],
        {TABELA_CATEGORIA}[{COLUNA_CATEGORIA}],
        "linhas", COUNTROWS({TABELA_CATEGORIA})
    )"""
        mapa = {}
        for r in query_ssas(P, CONN_ESTOQUE, dax):
            gestor = txt(r.get('ID_GESTOR_COMPRAS'))
            categoria = txt(r.get(COLUNA_CATEGORIA))
            if not gestor or not categoria:
                continue
            peso = num(r.get('linhas'), 1.0)
            if peso <= 0:
                peso = 1.0
            atual = mapa.get(gestor)
            if atual is None or peso > atual[0]:
                mapa[gestor] = (peso, categoria)
        return {
            gestor: categoria
            for gestor, (_, categoria) in mapa.items()
        }


def _montar_categorias(P, ids):
        produtos = _consultar_categorias_produtos(P, ids)
        gestores = _consultar_categorias_gestor(P)
        categorias = {}
        for cid in ids:
            info = produtos.get(cid)
            categoria = ''
            if info:
                _, gestor, categoria_produto = info
                categoria = gestores.get(gestor, '')
                if not _categoria_valida(categoria):
                    categoria = categoria_produto
            categorias[cid] = (
                categoria if _categoria_valida(categoria) else 'Sem categoria'
            )
        return categorias


def buscar_categorias(P, ids, cache=None, usar_cache=True, forcar_atualizacao=False):
        """Retorna {CD_IDFORTBRAS: DS_CATEGORIA} para os itens do estoque.

        Prioriza ``DIM_GESTOR_COMPRAS[DS_CATEGORIA]`` (via ID_GESTOR_COMPRAS) e
        usa ``DIM_PRODUTOS[DS_CATEGORIA]`` como contingencia quando o gestor nao
        possui categoria valida. O resultado fica no SQLite por 30 dias, evitando
        reconsultar o SSAS a cada execucao e sem adicionar peso a busca de estoque.

        Quando o cache existe mas nao cobre todos os IDs atuais (produtos que
        entraram no estoque depois), apenas os IDs ausentes sao consultados e o
        resultado e mesclado ao cache, em vez de refazer o mapeamento inteiro.
        """
        ids_ordenados = sorted({txt(i) for i in (ids or []) if txt(i)})
        if not ids_ordenados:
            return {}

        chave = _chave_cache_categorias()
        usando_cache = bool(usar_cache and cache is not None)
        dados_cache = {}

        if usando_cache and not forcar_atualizacao:
            dados = cache.obter(
                chave,
                validade_dias=CACHE_VALIDADE_CATEGORIAS_DIAS,
            )
            if isinstance(dados, dict) and dados:
                dados_cache = {
                    txt(cid): txt(categoria)
                    for cid, categoria in dados.items()
                    if txt(cid)
                }
                faltantes = [
                    cid for cid in ids_ordenados
                    if cid not in dados_cache
                ]
                if not faltantes:
                    print(
                        f'[CATEGORIAS] Cache SQLite: {len(ids_ordenados)} item(ns) '
                        f'reutilizados (validade {CACHE_VALIDADE_CATEGORIAS_DIAS} dias).'
                    )
                    return {
                        cid: dados_cache[cid]
                        for cid in ids_ordenados
                    }
                print(
                    f'[CATEGORIAS] Cache incompleto: {len(faltantes)} item(ns) novo(s). '
                    'Consultando somente os ausentes...'
                )
                alvo = faltantes
            else:
                alvo = ids_ordenados
        else:
            alvo = ids_ordenados

        print(
            f'[CATEGORIAS] Consultando {TABELA_CATEGORIA}[{COLUNA_CATEGORIA}] '
            f'para {len(alvo)} item(ns)...'
        )
        try:
            novas = _montar_categorias(P, alvo)
        except Exception as e:
            print(
                '[CATEGORIAS] Aviso: nao foi possivel mapear a categoria. '
                f'O dashboard seguira com "Sem categoria". Detalhe: {str(e)[:240]}'
            )
            if not dados_cache:
                return {}
            return {
                cid: dados_cache.get(cid, 'Sem categoria')
                for cid in ids_ordenados
            }

        categorias = dict(dados_cache)
        categorias.update(novas)

        if usando_cache:
            cache.salvar(chave, categorias)
            print(
                f'[CATEGORIAS] Cache SQLite atualizado: {len(categorias)} item(ns).'
            )
        mapeados = sum(
            1 for cid in ids_ordenados
            if categorias.get(cid, 'Sem categoria') != 'Sem categoria'
        )
        print(
            f'[CATEGORIAS] Mapeamento concluido: {mapeados} item(ns) com categoria; '
            f'{len(ids_ordenados) - mapeados} sem categoria.'
        )
        return {
            cid: categorias.get(cid, 'Sem categoria')
            for cid in ids_ordenados
        }


def buscar_estoque_outras_lojas_menil(
        P,
        snap,
        ids_interesse=None,
        cache=None,
        usar_cache=True,
        forcar_atualizacao=False,
):
        """Consulta estoque, CMV, curva e vendas do Newparts nas demais lojas Menil.

        A consulta é independente do escopo Menil.Cotia e usa o mesmo snapshot
        D-1. O resultado é indexado pelo CD_IDFORTBRAS para ser incorporado
        aos itens de Cotia. A ausência de registro não é tratada como venda zero.

        O histórico de vendas usa os campos MovimentoVendaJAN..DEZ (janela
        móvel de 12 meses completos) e MovimentoVendaMESATUAL (mês parcial).
        """
        usando_cache = bool(usar_cache and cache is not None)
        chave_cache = (
            f'lojas_menil:{CACHE_VERSAO_LOJAS}:{MARCA.casefold()}:'
            f'{LOJA.casefold()}:{snap.isoformat()}'
        )
        if usando_cache and not forcar_atualizacao:
            dados_cache = cache.obter(
                chave_cache,
                validade_dias=CACHE_VALIDADE_LOJAS_DIAS,
            )
            if dados_cache is not None:
                print(
                    f'[LOJAS MENIL] Cache SQLite: {len(dados_cache)} item(ns) '
                    f'reutilizados no snapshot {snap:%d/%m/%Y} '
                    f'(validade {CACHE_VALIDADE_LOJAS_DIAS} dia(s)).'
                )
                return dados_cache

        periodos = periodos_vendas_moveis(snap)
        expressoes_venda = ',\n    '.join(
            f'"{p["alias"]}", SUM(FAT_ESTOQUE_RUPTURA[{p["campo"]}])'
            for p in periodos
        )

        # Limita a consulta aos IDs que realmente existem no escopo de Cotia.
        # Sem isso, o comparativo devolve lojas/produtos sem uso no dashboard.
        filtro_ids = ''
        ids = sorted({txt(i) for i in (ids_interesse or []) if txt(i)})
        if ids:
            valores_ids = ','.join(dax_str(i) for i in ids)
            filtro_ids = (
                f'TREATAS({{{valores_ids}}}, DIM_PRODUTOS[CD_IDFORTBRAS]),'
            )

        d = f'DATE({snap.year},{snap.month},{snap.day})'
        dax = f"""
EVALUATE
SUMMARIZECOLUMNS(
    DIM_Empresa[NM_APELIDO],
    DIM_PRODUTOS[CD_IDFORTBRAS],
    DIM_PRODUTOS[CD_PRODUTO],
    DIM_CURVA_PRODUTO[CD_CURVA_CONTABIL],

    {filtro_ids}
    TREATAS({{{d}}}, DIM_CALENDARIO[DATA]),
    TREATAS({{{dax_str(MARCA)}}}, DIM_MARCA_PRODUTO[DS_MARCA]),
    FILTER(
        VALUES(DIM_Empresa[NM_APELIDO]),
        CONTAINSSTRING(DIM_Empresa[NM_APELIDO], "Menil")
    ),

    "vlr",   SUM(FAT_ESTOQUE_RUPTURA[Vlr_Estoque]),
    "qtd",   SUM(FAT_ESTOQUE_RUPTURA[EstoqueQuantItem]),
    "cmv3m", SUM(FAT_ESTOQUE_RUPTURA[CMV_FINAL]),
    {expressoes_venda},
    "v_mes_atual", SUM(FAT_ESTOQUE_RUPTURA[MovimentoVendaMESATUAL])
)
"""
        rows = query_ssas(P, CONN_ESTOQUE, dax)
        por_item = {}
        acumulado = {}

        for r in rows:
            loja = txt(r.get('NM_APELIDO'))
            if not loja or loja.casefold() == LOJA.casefold():
                continue
            if 'menil' not in loja.casefold():
                continue

            cid = txt(r.get('CD_IDFORTBRAS'))
            if not cid:
                continue

            chave = (cid, loja)
            item = acumulado.setdefault(chave, {
                'loja': loja,
                'estoque': 0.0,
                'estoqueRS': 0.0,
                'cmvMensal': 0.0,
                'curva': txt(r.get('CD_CURVA_CONTABIL')) or '—',
                'vendasCampos': {p['alias']: 0.0 for p in periodos},
                'vendaMesAtual': 0.0,
            })
            item['estoque'] += num(r.get('qtd'))
            item['estoqueRS'] += num(r.get('vlr'))
            item['cmvMensal'] += num(r.get('cmv3m'))
            for p in periodos:
                item['vendasCampos'][p['alias']] += num(r.get(p['alias']))
            item['vendaMesAtual'] += num(r.get('v_mes_atual'))
            curva = txt(r.get('CD_CURVA_CONTABIL'))
            if curva and item['curva'] in ('', '—'):
                item['curva'] = curva

        for (cid, _loja), item in acumulado.items():
            estoque_rs = item['estoqueRS']
            cmv = item['cmvMensal']
            vendas_mensais = [
                int(round(item['vendasCampos'][p['alias']]))
                for p in periodos
            ]
            ultima_venda = next(
                (
                    p['mes']
                    for p, qtd in zip(reversed(periodos), reversed(vendas_mensais))
                    if qtd > 0
                ),
                None,
            )
            item['estoque'] = int(round(item['estoque']))
            item['estoqueRS'] = round(estoque_rs, 2)
            item['cmvMensal'] = round(cmv, 2)
            item['giro'] = round(cmv / estoque_rs, 2) if estoque_rs > 0 else 0.0
            item['vendasMensais'] = vendas_mensais
            item['vendas12m'] = sum(vendas_mensais)
            item['vendas3m'] = sum(vendas_mensais[-3:])
            item['vendasMediaMensal12m'] = round(item['vendas12m'] / 12, 2)
            item['mesesComVenda'] = sum(1 for qtd in vendas_mensais if qtd > 0)
            item['ultimaVenda'] = ultima_venda
            item['vendasMesAtual'] = int(round(item['vendaMesAtual']))
            item.pop('vendasCampos', None)
            item.pop('vendaMesAtual', None)
            por_item.setdefault(cid, []).append(item)

        for cid in por_item:
            por_item[cid].sort(key=lambda x: x['loja'].casefold())

        qtd_lojas = len({x['loja'] for lista in por_item.values() for x in lista})
        print(
            f'[LOJAS MENIL] Comparativo consultado no snapshot {snap}: '
            f'{qtd_lojas} lojas além de {LOJA}; {len(por_item)} itens com dados.'
        )

        if usando_cache:
            cache.salvar(chave_cache, por_item)
            print(
                f'[LOJAS MENIL] Cache SQLite atualizado: {len(por_item)} item(ns).'
            )
        return por_item


    # ── Resumo de itens: positivos, total e zerados ──────────────────────────────
def contar_resumo_itens(P, snap):
        d = f'DATE({snap.year},{snap.month},{snap.day})'

        dax = f"""
    EVALUATE
    SUMMARIZECOLUMNS(
        DIM_PRODUTOS[CD_PRODUTO],

        TREATAS(
            {{{d}}},
            DIM_CALENDARIO[DATA]
        ),

        TREATAS(
            {{{dax_str(LOJA)}}},
            DIM_Empresa[NM_APELIDO]
        ),

        TREATAS(
            {{{dax_str(MARCA)}}},
            DIM_MARCA_PRODUTO[DS_MARCA]
        ),

        "qtd",
        SUM(FAT_ESTOQUE_RUPTURA[EstoqueQuantItem])
    )
    """

        rows = query_ssas(P, CONN_ESTOQUE, dax)

        # Conta cada código de produto uma única vez.
        qtd_por_item = {}

        for r in rows:
            cd_produto = txt(r.get('CD_PRODUTO'))

            if not cd_produto:
                continue

            qtd_por_item[cd_produto] = num(r.get('qtd'))

        total_itens = len(qtd_por_item)

        itens_positivos = sum(
            1 for qtd in qtd_por_item.values()
            if qtd > 0
        )

        itens_zerados = sum(
            1 for qtd in qtd_por_item.values()
            if qtd == 0
        )

        itens_negativos = sum(
            1 for qtd in qtd_por_item.values()
            if qtd < 0
        )

        return (
            total_itens,
            itens_positivos,
            itens_zerados,
            itens_negativos
        )
    # ── 3) Atributos opcionais (descricao, preco de tabela) ──────────────────────
    # Nao constam como validados no catalogo da skill para o cubo de PRODUCAO;
    # cada um e tentado isoladamente e, se o nome nao existir, o script segue.

def buscar_atributo_opcional(P, coluna, snap, codigos=None):
    d = f'DATE({snap.year},{snap.month},{snap.day})'

    # DS_PRODUTO deve ser associado ao CD_PRODUTO.
    # VL_PRECO_BRUTO e outros atributos comerciais são associados ao CD_IDFORTBRAS.
    chave = 'CD_PRODUTO' if coluna == 'DS_PRODUTO' else 'CD_IDFORTBRAS'
    if codigos is not None and not codigos:
        return {}

    lista = sorted({txt(c) for c in codigos}) if codigos is not None else [None]
    lotes = [lista[i:i + 300] for i in range(0, len(lista), 300)] if codigos is not None else [None]
    out = {}
    for lote in lotes:
        filtro_codigo = ''
        if lote is not None:
            valores_dax = ','.join(dax_str(c) for c in lote)
            filtro_codigo = f'TREATAS({{{valores_dax}}}, DIM_PRODUTOS[{chave}]),'

        dax = f"""
EVALUATE
SUMMARIZECOLUMNS(
    DIM_PRODUTOS[{chave}],
    DIM_PRODUTOS[{coluna}],

    {filtro_codigo}
    TREATAS({{{d}}}, DIM_CALENDARIO[DATA]),
    TREATAS({{{dax_str(LOJA)}}}, DIM_Empresa[NM_APELIDO]),
    TREATAS({{{dax_str(MARCA)}}}, DIM_MARCA_PRODUTO[DS_MARCA]),

    "vlr",
    SUM(FAT_ESTOQUE_RUPTURA[Vlr_Estoque])
)
"""
        try:
            rows = query_ssas(P, CONN_ESTOQUE, dax)
        except Exception as e:
            print(
                f' Aviso: coluna DIM_PRODUTOS[{coluna}] indisponível no cubo de produção '
                f'({str(e)[:120]}).'
            )
            continue

        valores_por_codigo = {}
        for r in rows:
            codigo = txt(r.get(chave))
            valor = r.get(coluna)
            if not codigo or valor is None:
                continue
            if coluna == 'VL_PRECO_BRUTO':
                valor_normalizado = numero_ptbr(valor)
                if valor_normalizado is None or valor_normalizado <= 0:
                    continue
                valor_normalizado = round(float(valor_normalizado), 2)
            else:
                valor_normalizado = txt(valor)
                if not valor_normalizado:
                    continue
            valores_por_codigo.setdefault(codigo, set()).add(valor_normalizado)

        for codigo, valores in valores_por_codigo.items():
            if len(valores) == 1:
                out[codigo] = next(iter(valores))
            else:
                print(
                    f' Aviso: {coluna} retornou valores divergentes para {chave}={codigo}; '
                    'fallback não aplicado para evitar escolha arbitrária.'
                )
    return out



    # ── 4) Vendas diarias -> serie mensal fixa (cubo de vendas) ──────────────────
    # ── 4) Vendas mensais pelo próprio cubo de estoque ───────────────────────────
    # Fonte validada no Power BI:
    # FAT_ESTOQUE_RUPTURA[MovimentoVendaMESATUAL]
    #
    # A movimentação é consultada por:
    #   - CD_IDFORTBRAS
    #   - CD_PRODUTO
    #   - DIM_CALENDARIO[DATA]
    #   - Marca
    #   - Loja
    #
    # O resultado é agrupado em Python por ano/mês.

def _consolidar_vendas_mes(rows, ano, mes):
    """Mantém uma linha por ID/produto, escolhendo o snapshot mais recente."""
    ultimo_snapshot_mes = {}

    for r in rows:
        cid = txt(r.get('CD_IDFORTBRAS'))
        cd_produto = txt(r.get('CD_PRODUTO'))
        if not cid or not cd_produto or r.get('DATA') is None:
            continue

        dt = para_data(r['DATA'])
        if (dt.year, dt.month) != (ano, mes):
            continue

        raw_quantidade = r.get('v_mes_atual')
        quantidade = None if raw_quantidade is None else num(raw_quantidade)
        chave = (cid, cd_produto)
        anterior = ultimo_snapshot_mes.get(chave)

        if anterior is None or dt > anterior[0]:
            ultimo_snapshot_mes[chave] = (dt, quantidade)

    # Formato JSON simples, seguro para armazenar no SQLite.
    return [
        {
            'id_fortbras': cid,
            'cd_produto': cd_produto,
            'data': dt.isoformat(),
            'quantidade': quantidade,
        }
        for (cid, cd_produto), (dt, quantidade) in ultimo_snapshot_mes.items()
    ]


def _chave_cache_vendas(ano, mes):
    """Chave isolada por versão da regra, marca, loja e mês de referência."""
    return (
        f'vendas_mensais:{CACHE_VERSAO}:'
        f'{MARCA.strip().casefold()}:{LOJA.strip().casefold()}:'
        f'{ano:04d}-{mes:02d}'
    )


def buscar_vendas(
    P,
    snap,
    meses,
    cache=None,
    usar_cache=False,
    forcar_atualizacao=False,
):
    """Recupera vendas por mês e usa SQLite para os meses já encerrados.

    Os meses completos são consultados individualmente e armazenados após a
    consolidação pelo último snapshot do mês. O mês do snapshot é sempre
    consultado no SSAS, pois ainda pode receber movimentações.
    """
    mes_atual = (snap.year, snap.month)
    periodos_consulta = list(meses)
    if mes_atual not in periodos_consulta:
        periodos_consulta.append(mes_atual)

    if usar_cache and cache is None:
        try:
            cache = CacheLocal(validade_dias=CACHE_VALIDADE_DIAS)
        except Exception as erro_cache:
            print(
                f'[CACHE] Não foi possível inicializar o SQLite ({erro_cache}). '
                'A extração continuará sem cache.'
            )
            usar_cache = False
            cache = None

    print(
        f'[VENDAS] Consultas mensais - {MARCA} / {LOJA}; '
        f'{len(meses)} mês(es) completo(s) + mês parcial {snap:%Y-%m}.'
    )
    if usar_cache:
        print(
            f'[CACHE] SQLite: {cache.caminho} | '
            f'validade dos meses fechados: {cache.validade_dias} dia(s).'
        )
    else:
        print('[CACHE] Desativado nesta execução.')

    registros_consolidados = []
    linhas_consultadas = 0
    meses_cache = 0
    meses_ssas = 0

    for ano, mes in periodos_consulta:
        eh_mes_atual = (ano, mes) == mes_atual
        registros_mes = None
        chave = _chave_cache_vendas(ano, mes)

        # O período corrente não é lido nem gravado no cache.
        if usar_cache and not eh_mes_atual and not forcar_atualizacao:
            try:
                registros_mes = cache.obter(chave)
            except Exception as erro_cache:
                print(
                    f'[CACHE] Falha ao ler {ano}-{mes:02d} ({erro_cache}); '
                    'o período será consultado no SSAS.'
                )

        if registros_mes is not None:
            meses_cache += 1
            print(
                f'[CACHE] {ano}-{mes:02d}: '
                f'{len(registros_mes)} registro(s) mensal(is) carregado(s).'
            )
        else:
            meses_ssas += 1
            inicio = datetime.date(ano, mes, 1)
            ultimo_dia = calendar.monthrange(ano, mes)[1]
            fim_mes = datetime.date(ano, mes, ultimo_dia)
            fim = min(fim_mes, snap) if eh_mes_atual else fim_mes

            # O SSAS calcula a última data com dados para cada produto dentro
            # do mês e retorna somente uma linha por produto. Não transfere o
            # detalhamento diário para o Python.
            dax = f"""
EVALUATE
VAR __ProdutosMes =
    CALCULATETABLE(
        SUMMARIZECOLUMNS(
            DIM_PRODUTOS[CD_IDFORTBRAS],
            DIM_PRODUTOS[CD_PRODUTO],
            "__Linhas", COUNTROWS(FAT_ESTOQUE_RUPTURA)
        ),
        TREATAS(
            {{{dax_str(MARCA)}}},
            DIM_MARCA_PRODUTO[DS_MARCA]
        ),
        TREATAS(
            {{{dax_str(LOJA)}}},
            DIM_Empresa[NM_APELIDO]
        ),
        FILTER(
            ALL(DIM_CALENDARIO[DATA]),
            DIM_CALENDARIO[DATA] >= DATE(
                {inicio.year}, {inicio.month}, {inicio.day}
            )
            &&
            DIM_CALENDARIO[DATA] <= DATE(
                {fim.year}, {fim.month}, {fim.day}
            )
        )
    )
VAR __DadosProduto =
    GENERATE(
        __ProdutosMes,
        VAR __DataProduto =
            CALCULATE(
                MAX(DIM_CALENDARIO[DATA]),
                TREATAS(
                    {{{dax_str(MARCA)}}},
                    DIM_MARCA_PRODUTO[DS_MARCA]
                ),
                TREATAS(
                    {{{dax_str(LOJA)}}},
                    DIM_Empresa[NM_APELIDO]
                ),
                FILTER(
                    ALL(DIM_CALENDARIO[DATA]),
                    DIM_CALENDARIO[DATA] >= DATE(
                        {inicio.year}, {inicio.month}, {inicio.day}
                    )
                    &&
                    DIM_CALENDARIO[DATA] <= DATE(
                        {fim.year}, {fim.month}, {fim.day}
                    )
                    && NOT ISBLANK(
                        CALCULATE(
                            SUM(FAT_ESTOQUE_RUPTURA[MovimentoVendaMESATUAL])
                        )
                    )
                )
            )
        VAR __VendaProduto =
            CALCULATE(
                SUM(FAT_ESTOQUE_RUPTURA[MovimentoVendaMESATUAL]),
                TREATAS(
                    {{{dax_str(MARCA)}}},
                    DIM_MARCA_PRODUTO[DS_MARCA]
                ),
                TREATAS(
                    {{{dax_str(LOJA)}}},
                    DIM_Empresa[NM_APELIDO]
                ),
                TREATAS({{__DataProduto}}, DIM_CALENDARIO[DATA])
            )
        RETURN
            ROW(
                "DATA", __DataProduto,
                "v_mes_atual", __VendaProduto
            )
    )
RETURN
    FILTER(
        __DadosProduto,
        NOT ISBLANK([DATA])
    )
"""
            print(
                f'[SSAS] Consultando {ano}-{mes:02d} '
                f'({inicio:%d/%m/%Y} a {fim:%d/%m/%Y})...'
            )
            rows = query_ssas_vendas(P, dax)
            linhas_consultadas += len(rows)
            registros_mes = _consolidar_vendas_mes(rows, ano, mes)

            # Só meses completos são persistidos. Uma consulta que falha não
            # chega aqui; uma resposta vazia válida também pode ser armazenada.
            if usar_cache and not eh_mes_atual:
                try:
                    cache.salvar(chave, registros_mes)
                    print(
                        f'[CACHE] {ano}-{mes:02d}: '
                        f'{len(registros_mes)} registro(s) salvo(s).'
                    )
                except Exception as erro_cache:
                    print(
                        f'[CACHE] Falha ao salvar {ano}-{mes:02d} '
                        f'({erro_cache}); os dados desta execução serão utilizados '
                        'normalmente, mas precisarão ser consultados novamente.'
                    )

        registros_consolidados.extend(registros_mes)

    # Reconstrói exatamente as duas visões consumidas pelo dashboard.
    serie = {}
    serie_por_produto = {}

    def acumular(destino, codigo, periodo, quantidade):
        serie_codigo = destino.setdefault(codigo, {})
        if periodo not in serie_codigo:
            serie_codigo[periodo] = quantidade
        elif quantidade is not None:
            valor_anterior = serie_codigo[periodo]
            serie_codigo[periodo] = (
                quantidade if valor_anterior is None
                else valor_anterior + quantidade
            )

    for registro in registros_consolidados:
        cid = txt(registro.get('id_fortbras'))
        cd_produto = txt(registro.get('cd_produto'))
        dt = para_data(registro.get('data'))
        quantidade = registro.get('quantidade')
        periodo = (dt.year, dt.month)

        if not cid or not cd_produto:
            continue
        acumular(serie, cid, periodo, quantidade)
        acumular(serie_por_produto, cd_produto, periodo, quantidade)

    print(
        f'  {linhas_consultadas} linhas recebidas do SSAS; '
        f'{len(registros_consolidados)} registros mensais consolidados; '
        f'{meses_cache} mês(es) via cache e {meses_ssas} mês(es) consultado(s) '
        f'no SSAS; {len(serie)} IDs Fortbras e '
        f'{len(serie_por_produto)} CD_PRODUTO com dados de venda.'
    )
    return serie, serie_por_produto


CAMPOS_VENDA_ANO_ANTERIOR = {
    1: ('MovimentoVendaJAN', 'v_jan'),
    2: ('MovimentoVendaFEV', 'v_fev'),
    3: ('MovimentoVendaMAR', 'v_mar'),
    4: ('MovimentoVendaABR', 'v_abr'),
    5: ('MovimentoVendaMAI', 'v_mai'),
    6: ('MovimentoVendaJUN', 'v_jun'),
    7: ('MovimentoVendaJUL', 'v_jul'),
    8: ('MovimentoVendaAGO', 'v_ago'),
    9: ('MovimentoVendaSET', 'v_set'),
    10: ('MovimentoVendaOUT', 'v_out'),
    11: ('MovimentoVendaNOV', 'v_nov'),
    12: ('MovimentoVendaDEZ', 'v_dez'),
}


def buscar_totais_vendas_snapshot(P, snap, meses_historico=None):
    """Consulta no snapshot D-1 apenas os campos dos meses relevantes.

    Por padrão, considera os três últimos meses completos e o mês parcial do
    snapshot. Isso evita somar os 12 campos JAN-DEZ quando o dashboard trabalha
    somente com a janela móvel atual.
    """
    if meses_historico is None:
        meses_historico = meses_completos(snap, N_MESES)

    periodos_completos = {(ano, mes) for ano, mes in meses_historico}
    periodos = list(meses_historico)
    mes_atual = (snap.year, snap.month)
    if mes_atual not in periodos:
        periodos.append(mes_atual)

    # Uma medida JAN-DEZ por mês da janela solicitada, sem consultar os demais.
    campos_periodo = []
    vistos = set()
    for ano, mes in periodos:
        if mes in vistos:
            continue
        vistos.add(mes)
        campo, alias = CAMPOS_VENDA_ANO_ANTERIOR[mes]
        campos_periodo.append((ano, mes, campo, alias))

    expressoes_mensais = ',\n    '.join(
        f'"{alias}", SUM(FAT_ESTOQUE_RUPTURA[{campo}])'
        for _ano, _mes, campo, alias in campos_periodo
    )
    d = f'DATE({snap.year},{snap.month},{snap.day})'
    dax = f"""
EVALUATE
SUMMARIZECOLUMNS(
    TREATAS({{{d}}}, DIM_CALENDARIO[DATA]),
    TREATAS({{{dax_str(LOJA)}}}, DIM_Empresa[NM_APELIDO]),
    TREATAS({{{dax_str(MARCA)}}}, DIM_MARCA_PRODUTO[DS_MARCA]),

    "registros", COUNTROWS(FAT_ESTOQUE_RUPTURA),
    {expressoes_mensais},
    "v_mes_atual", SUM(FAT_ESTOQUE_RUPTURA[MovimentoVendaMESATUAL])
)
"""

    rows = query_ssas_vendas(P, dax)
    if not rows or num(rows[0].get('registros')) <= 0:
        raise RuntimeError(
            f'Não há registros na FAT_ESTOQUE_RUPTURA para {MARCA} / {LOJA} '
            f'em {snap:%d/%m/%Y}. A consulta não utilizará outra data.'
        )

    row = rows[0]

    def valor(alias):
        bruto = row.get(alias)
        return None if bruto is None else round(num(bruto))

    vendas_ano_anterior = [
        {
            # Apenas os meses completos entram nesta série. O mês corrente do
            # snapshot usa MovimentoVendaMESATUAL e o campo JAN..DEZ equivalente
            # representa o mesmo mês do ano anterior (usado na comparação).
            'mes': f'{ano}-{mes:02d}',
            'campo': campo,
            'vendas': valor(alias),
        }
        for ano, mes, campo, alias in campos_periodo
        if (ano, mes) in periodos_completos
    ]

    vendas_mes_atual = valor('v_mes_atual')
    campo_mes_anterior, alias_mes_anterior = CAMPOS_VENDA_ANO_ANTERIOR[snap.month]
    vendas_mes_anterior = valor(alias_mes_anterior)

    diferenca = (
        vendas_mes_atual - vendas_mes_anterior
        if vendas_mes_atual is not None and vendas_mes_anterior is not None
        else None
    )
    variacao = (
        round((diferenca / vendas_mes_anterior) * 100, 2)
        if diferenca is not None and vendas_mes_anterior not in (None, 0)
        else None
    )

    comparacao = {
        'mes_referencia': snap.strftime('%Y-%m'),
        'campo_vendas_atuais': 'MovimentoVendaMESATUAL',
        'vendas_mes_atual': vendas_mes_atual,
        'campo_vendas_ano_anterior': campo_mes_anterior,
        'mes_ano_anterior': f'{snap.year - 1}-{snap.month:02d}',
        'vendas_mes_ano_anterior': vendas_mes_anterior,
        'diferenca_absoluta': diferenca,
        'variacao_percentual': variacao,
    }

    return {
        'data_referencia': snap.isoformat(),
        'marca': MARCA,
        'loja': LOJA,
        'vendas_mensais_ano_anterior': vendas_ano_anterior,
        'vendas_mes_atual': {
            'mes': snap.strftime('%Y-%m'),
            'campo': 'MovimentoVendaMESATUAL',
            'vendas': vendas_mes_atual,
        },
        'comparacao': comparacao,
    }


def imprimir_resumo_vendas_snapshot(resumo):
    print('\n========== VENDAS MENSAIS DA JANELA MÓVEL (SNAPSHOT D-1) ==========')
    print(
        f"Data de referência: {resumo['data_referencia']} | "
        f"Marca: {resumo['marca']} | Loja: {resumo['loja']}"
    )
    print(
        '"vendas": null indica ausência de dados; não equivale a zero confirmado.'
    )
    print(json.dumps(resumo['vendas_mensais_ano_anterior'], ensure_ascii=False, indent=2))
    print('\n========== COMPARAÇÃO MÊS ATUAL X MESMO MÊS DO ANO ANTERIOR ==========')
    comparacao_exibicao = resumo['comparacao'].copy()

    variacao = comparacao_exibicao.get('variacao_percentual')

    if variacao is not None:
        comparacao_exibicao['variacao_percentual'] = (
        f"{variacao:.2f}".replace(".", ",") + "%"
    )

    print(json.dumps(comparacao_exibicao, ensure_ascii=False, indent=2))
    print('=======================================================================\n')


def resumir_vendas_totais_por_mes(vendas_por_produto, periodos):
    """Soma a venda real do mês por produto, preservando ausência de dados."""
    resumo = []
    for ano, mes in periodos:
        periodo = (ano, mes)
        valores = [
            serie_produto[periodo]
            for serie_produto in vendas_por_produto.values()
            if periodo in serie_produto
            and serie_produto[periodo] is not None
        ]
        total = round(sum(num(v) for v in valores)) if valores else None
        resumo.append({
            'mes': f'{ano}-{mes:02d}',
            'vendas': total,
        })
    return resumo



def buscar_detalhes_produto(P, snap, cd_produto):
        """Busca descrição/curva e indicadores de estoque de um CD_PRODUTO.

        Estoque e valor usam o snapshot atual e os filtros de marca/loja
        já adotados pelo extrator. Se o produto não tiver linha de estoque
        nesse contexto, ainda tenta recuperar sua descrição e curva na dimensão.
        """
        codigo = txt(cd_produto)
        if not codigo:
            return None

        codigo_dax = dax_str(codigo)
        d = f'DATE({snap.year},{snap.month},{snap.day})'
        dax_estoque = f"""
EVALUATE
SUMMARIZECOLUMNS(
    DIM_PRODUTOS[CD_PRODUTO],
    DIM_PRODUTOS[DS_PRODUTO],
    DIM_CURVA_PRODUTO[CD_CURVA_CONTABIL],

    TREATAS({{{codigo_dax}}}, DIM_PRODUTOS[CD_PRODUTO]),
    TREATAS({{{d}}}, DIM_CALENDARIO[DATA]),
    TREATAS({{{dax_str(LOJA)}}}, DIM_Empresa[NM_APELIDO]),
    TREATAS({{{dax_str(MARCA)}}}, DIM_MARCA_PRODUTO[DS_MARCA]),

    "qtd", SUM(FAT_ESTOQUE_RUPTURA[EstoqueQuantItem]),
    "estoqueRS", 'Medidas'[_R$ Estoque Disp]
)
"""
        try:
            rows = query_ssas(P, CONN_ESTOQUE, dax_estoque)
        except Exception as e:
            print(
                f'[ITEM] Aviso: não foi possível recuperar os indicadores '
                f'de estoque do produto {codigo}: {str(e)[:180]}'
            )
            rows = []

        row = next(
            (r for r in rows if txt(r.get('CD_PRODUTO')) == codigo),
            None
        )
        if row is not None:
            return {
                'cd_produto': codigo,
                'descricao': txt(row.get('DS_PRODUTO')),
                'curva_contabil': txt(row.get('CD_CURVA_CONTABIL')),
                'quantidade_estoque': (
                    num(row.get('qtd')) if row.get('qtd') is not None else None
                ),
                'valor_estoque': (
                    num(row.get('estoqueRS'))
                    if row.get('estoqueRS') is not None else None
                ),
                'dados_estoque_disponiveis': True,
            }

        # Fallback: o item pode existir na dimensao sem ter estoque positivo
        # ou sem linha associada ao snapshot/loja/marca consultado.
        dax_dimensao = f"""
EVALUATE
SUMMARIZECOLUMNS(
    DIM_PRODUTOS[CD_PRODUTO],
    DIM_PRODUTOS[DS_PRODUTO],
    DIM_CURVA_PRODUTO[CD_CURVA_CONTABIL],
    TREATAS({{{codigo_dax}}}, DIM_PRODUTOS[CD_PRODUTO])
)
"""
        try:
            dim_rows = query_ssas(P, CONN_ESTOQUE, dax_dimensao)
        except Exception as e:
            print(
                f'[ITEM] Aviso: falha ao consultar a dimensão do produto '
                f'{codigo}: {str(e)[:180]}'
            )
            return None

        dim_row = next(
            (r for r in dim_rows if txt(r.get('CD_PRODUTO')) == codigo),
            None
        )
        if dim_row is None:
            return None

        return {
            'cd_produto': codigo,
            'descricao': txt(dim_row.get('DS_PRODUTO')),
            'curva_contabil': txt(dim_row.get('CD_CURVA_CONTABIL')),
            'quantidade_estoque': None,
            'valor_estoque': None,
            'dados_estoque_disponiveis': False,
        }


def imprimir_consulta_produto(P, snap, cd_produto, periodos, vendas_por_produto):
        detalhes = buscar_detalhes_produto(P, snap, cd_produto)
        if detalhes is None:
            print(
                f'\nProduto {txt(cd_produto)} não encontrado em '
                f'DIM_PRODUTOS[CD_PRODUTO] no SSAS_ESTOQUE.'
            )
            return None

        serie = vendas_por_produto.get(txt(cd_produto), {})
        vendas_mensais = []
        for ano, mes in periodos:
            periodo = (ano, mes)
            vendas_mensais.append({
                'mes': f'{ano}-{mes:02d}',
                'vendas': (
                    round(num(serie[periodo]))
                    if periodo in serie else None
                ),
            })

        print('\n' + '=' * 50)
        print('CONSULTA DE PRODUTO')
        print('=' * 50)
        print(f"Código: {detalhes['cd_produto']}")
        print(f"Descrição: {detalhes['descricao'] or 'Não disponível'}")
        print(f'\nVENDAS: {N_MESES} MESES COMPLETOS + MÊS PARCIAL:')
        print('"vendas": null indica ausência de dados retornados para o produto/mês.')
        print(json.dumps(vendas_mensais, ensure_ascii=False, indent=2))
        print(f"\nCurva contábil: {detalhes['curva_contabil'] or 'Não disponível'}")
        print(f"Valor em estoque: {formatar_brl(detalhes['valor_estoque'])}")

        quantidade = detalhes['quantidade_estoque']
        if quantidade is None:
            print('Quantidade em estoque: Não disponível para a data/loja/marca consultada')
        else:
            print(f'Quantidade em estoque: {round(quantidade):,}'.replace(',', '.') + ' unidades')

        if not detalhes['dados_estoque_disponiveis']:
            print(
                'Aviso: o produto existe na dimensão, mas não foi encontrada '
                'uma linha de estoque para o snapshot e os filtros atuais.'
            )
        print('=' * 50 + '\n')
        return detalhes


def contar_itens_por_curva(P, snap):
    """Conta produtos por curva na data D-1, inclusive com estoque zero/negativo.

    A planilha de referência conta os códigos de produto presentes no recorte
    de data, loja e marca; não filtra pela quantidade em estoque. Por isso a
    contagem é de CD_PRODUTO distinto por CD_CURVA_CONTABIL, sem exigir qtd > 0.
    """
    d = f'DATE({snap.year},{snap.month},{snap.day})'

    dax = f"""
EVALUATE
SUMMARIZECOLUMNS(
    DIM_PRODUTOS[CD_PRODUTO],
    DIM_CURVA_PRODUTO[CD_CURVA_CONTABIL],

    TREATAS({{{d}}}, DIM_CALENDARIO[DATA]),
    TREATAS({{{dax_str(LOJA)}}}, DIM_Empresa[NM_APELIDO]),
    TREATAS({{{dax_str(MARCA)}}}, DIM_MARCA_PRODUTO[DS_MARCA]),

    "qtd",
    SUM(FAT_ESTOQUE_RUPTURA[EstoqueQuantItem])
)
"""

    rows = query_ssas(P, CONN_ESTOQUE, dax)

    # Um produto conta uma vez por curva, independentemente da quantidade.
    # Isso coincide com a planilha, que inclui produtos com estoque zero.
    produtos_por_curva = {}
    for r in rows:
        codigo = txt(r.get('CD_PRODUTO'))
        curva = txt(r.get('CD_CURVA_CONTABIL')) or 'Sem curva'
        if not codigo:
            continue
        produtos_por_curva.setdefault(curva, set()).add(codigo)

    resultado = {
        curva: len(codigos)
        for curva, codigos in produtos_por_curva.items()
    }

    print('\n===== ITENS POR CURVA CONTÁBIL (TODOS OS PRODUTOS) =====')
    print('Critério: CD_PRODUTO distinto por curva; inclui estoque zero/negativo.')
    for curva in sorted(resultado):
        print(f'{resultado[curva]} ITENS CURVA {curva}')
    print('========================================================\n')

    return resultado


def buscar_cmv_por_mes_item(P, snap, id_fortbras):
        """
        Busca o CMV mensal do item desde os 3 últimos meses
        completos até o mês do snapshot.
        """

        meses = meses_completos(snap, N_MESES)
        primeiro_ano, primeiro_mes = meses[0]
        inicio = datetime.date(primeiro_ano, primeiro_mes, 1)

        # Preserva IDs numéricos como números no DAX.
        codigo = str(id_fortbras).strip()
        codigo_dax = codigo if codigo.isdigit() else dax_str(codigo)

        dax = f"""
    EVALUATE
    SUMMARIZECOLUMNS(
        DIM_CALENDARIO[ANO_MES],

        TREATAS(
            {{{codigo_dax}}},
            DIM_PRODUTOS[CD_IDFORTBRAS]
        ),

        TREATAS(
            {{{dax_str(LOJA)}}},
            DIM_Empresa[NM_APELIDO]
        ),

        TREATAS(
            {{{dax_str(MARCA)}}},
            DIM_MARCA_PRODUTO[DS_MARCA]
        ),

        FILTER(
            ALL(DIM_CALENDARIO[DATA]),
            DIM_CALENDARIO[DATA] >= DATE(
                {inicio.year}, {inicio.month}, {inicio.day}
            )
            &&
            DIM_CALENDARIO[DATA] <= DATE(
                {snap.year}, {snap.month}, {snap.day}
            )
        ),

        "cmv",
        'Medidas'[_R$ CMV],

        "estoqueRS",
        'Medidas'[_R$ Estoque Disp]
        )
    """

        rows = query_ssas(P, CONN_ESTOQUE, dax)
        cmv_por_mes = {}
        estoque_rs_medida = 0.0

        for r in rows:
            valor_mes = r.get('ANO_MES')

            if valor_mes is None:
                continue

            # Aceita ANO_MES numérico (ex.: 202609)
            # ou textual (ex.: "2026-09").
            if isinstance(valor_mes, (int, float)):
                numero = int(valor_mes)
                ano, mes = numero // 100, numero % 100
            else:
                texto = str(valor_mes).strip()
                encontrado = re.search(
                    r'(\d{4})\D?(\d{2})$',
                    texto
                )

                if not encontrado:
                    continue

                ano = int(encontrado.group(1))
                mes = int(encontrado.group(2))

            if 1 <= mes <= 12:
                cmv_por_mes[(ano, mes)] = num(r.get('cmv'))

                # Guarda o valor de estoque da medida no mês do snapshot.
                if (ano, mes) == (snap.year, snap.month):
                    estoque_rs_medida = num(r.get('estoqueRS'))

        return cmv_por_mes, estoque_rs_medida


def main():
        item_debug = None
        usar_cache = '--sem-cache' not in sys.argv
        forcar_atualizacao_cache = '--atualizar-cache' in sys.argv

        if '--item' in sys.argv:
            pos_item = sys.argv.index('--item')
            if pos_item + 1 >= len(sys.argv) or sys.argv[pos_item + 1].startswith('--'):
                raise SystemExit(
                    'Uso: python script_extrator_newparts_v3.py [--item CD_PRODUTO]'
                )
            item_debug = txt(sys.argv[pos_item + 1])

        precos_ref, codigos_duplicados_ref, estatisticas_ref = carregar_precos_referencia()
        print(
            f"[PREÇOS] Referência {estatisticas_ref['arquivo']}: "
            f"{estatisticas_ref['linhas_cotia']} linhas de Cotia, "
            f"{estatisticas_ref['codigos_unicos_validos']} códigos válidos, "
            f"{estatisticas_ref['codigos_duplicados']} códigos duplicados."
        )
        print(
            f"[PREÇOS] Regras recalculadas: O = N x 80%; P = (O - M) / O. "
            f"O ajustado em {estatisticas_ref['precos_liquidos_ajustados']} linha(s); "
            f"P divergente em {estatisticas_ref['margens_divergentes_da_coluna_P']} linha(s)."
        )

        P = carregar_pyadomd()

        # Data de hoje: usada apenas para referência do momento da execução
        hoje = datetime.date.today()

        # Descobre o último snapshot disponível no estoque
        snap = buscar_snapshot(P)

        # Como o estoque e a movimentação de vendas vêm do snapshot,
        # usamos o snapshot como referência temporal.
        # Três meses completos anteriores ao mês do último snapshot.
        meses = meses_completos(snap, N_MESES)

        # O mês do snapshot é tratado como mês parcial
        mes_atual = (snap.year, snap.month)

        estoque = buscar_estoque(P, snap)

        # Cache SQLite compartilhado: vendas mensais fechadas e categorias.
        cache = CacheLocal(validade_dias=CACHE_VALIDADE_DIAS) if usar_cache else None
        if forcar_atualizacao_cache:
            print(
                '[CACHE] --atualizar-cache informado: meses fechados e categorias '
                'serão consultados novamente.'
            )

        # A categoria usa somente os IDs já filtrados por MARCA e LOJA no estoque.
        categorias = buscar_categorias(
            P,
            estoque.keys(),
            cache=cache,
            usar_cache=usar_cache,
            forcar_atualizacao=forcar_atualizacao_cache,
        )

        try:
            lojas_menil_por_id = buscar_estoque_outras_lojas_menil(
                P,
                snap,
                ids_interesse=estoque.keys(),
                cache=cache,
                usar_cache=usar_cache,
                forcar_atualizacao=forcar_atualizacao_cache,
            )
            comparativo_lojas_consultado = True
        except Exception as exc:
            # Consulta complementar não deve impedir a geração da base de Cotia.
            lojas_menil_por_id = {}
            comparativo_lojas_consultado = False
            print(
                '[LOJAS MENIL] Aviso: não foi possível consultar as outras lojas. '
                f'O dashboard seguirá com a comparação indisponível. Detalhe: {str(exc)[:240]}'
            )
        itens_por_curva = contar_itens_por_curva(P, snap)
        resumo_filial = buscar_resumo_filial(P, snap, estoque)

        # Conta todos os itens, inclusive os que possuem estoque zero.
        (
            total_itens,
            itens_positivos,
            itens_zerados,
            itens_negativos
        ) = contar_resumo_itens(P, snap)

        print(f'[RESUMO] Total de itens: {total_itens}')
        print(f'[RESUMO] Itens com estoque > 0: {itens_positivos}')
        print(f'[RESUMO] Itens com estoque = 0: {itens_zerados}')

        if itens_negativos > 0:
            print(f'[RESUMO] Itens com estoque negativo: {itens_negativos}')

    # Conta todos os itens, inclusive os que possuem estoque zero.

        if itens_negativos > 0:
            print(f'[RESUMO] Itens com estoque negativo: {itens_negativos}')

        ds_produto = buscar_atributo_opcional(
            P,
            'DS_PRODUTO',
            snap
        )

        ids_fallback_preco = []
        codigos_para_fallback = []
        for id_fortbras, item_estoque in estoque.items():
            codigo_produto_ref = normalizar_codigo(item_estoque.get('cd_produto')) or normalizar_codigo(id_fortbras)
            referencia_ref = precos_ref.get(codigo_produto_ref)
            referencia_valida = (
                referencia_ref is not None
                and codigo_produto_ref not in codigos_duplicados_ref
                and referencia_ref.get('linha_valida')
            )
            if not referencia_valida:
                ids_fallback_preco.append(txt(id_fortbras))
                codigos_para_fallback.append(codigo_produto_ref)

        print(
            f'[PREÇOS] Base primária: {estatisticas_ref["arquivo"]} | '
            f'{len(precos_ref) - len(codigos_duplicados_ref)} códigos únicos válidos. '
            f'Fallback SSAS solicitado para {len(ids_fallback_preco)} SKU(s) fora da base.'
        )
        preco_tab = buscar_atributo_opcional(
            P,
            'VL_PRECO_BRUTO',
            snap,
            codigos=ids_fallback_preco
        )

        # Série histórica móvel: usa MovimentoVendaMESATUAL em cada snapshot mensal.
        # Assim, cada período rotulado YYYY-MM usa a movimentação real daquele mês,
        # e não o campo JAN-DEZ que se refere ao ano anterior.
        vendas, vendas_por_produto = buscar_vendas(
            P, snap, meses, cache=cache, usar_cache=usar_cache,
            forcar_atualizacao=forcar_atualizacao_cache
        )

        # São exibidos os N_MESES meses completos e o mês parcial do snapshot.
        periodos_resumo = meses + [mes_atual]
        vendas_totais_periodo = resumir_vendas_totais_por_mes(
            vendas_por_produto,
            periodos_resumo
        )

        print(f'\n========== VENDAS TOTAIS: {N_MESES} MESES COMPLETOS + PARCIAL ==========')
        print(f'Escopo: marca {MARCA} | loja {LOJA}')
        print(f'Data final da série: {snap:%d/%m/%Y} (D-1)')
        print(
            '"vendas": null indica ausência de dados confirmados para o período, '
            'não zero confirmado.'
        )
        print(json.dumps(vendas_totais_periodo, ensure_ascii=False, indent=2))
        print('=======================================================================\n')

        # Conferência equivalente à planilha: soma dos campos JAN-DEZ e
        # MESATUAL dentro de um único snapshot exato de D-1.
        resumo_vendas_d1 = buscar_totais_vendas_snapshot(P, snap, meses)
        imprimir_resumo_vendas_snapshot(resumo_vendas_d1)


        # Consulta por CD_PRODUTO solicitada via --item.
        # Esta consulta é independente de o item ter estoque positivo.
        if item_debug:
            imprimir_consulta_produto(
                P,
                snap,
                item_debug,
                periodos_resumo,
                vendas_por_produto
            )

        # ── Montagem dos itens ───────────────────────────────────────────────────
        itens = []
        sem_venda = 0
        itens_sem_fonte_preco = []
        itens_fallback_banco = []
        auditoria_precos = []

        for cid, e in estoque.items():

            if e['vlr'] <= 0:
                continue

            qtd = e['qtd']

            custo_banco = e['vlr'] / qtd if qtd > 0 else 0.0
            codigo_produto = normalizar_codigo(e.get('cd_produto')) or normalizar_codigo(cid)
            preco_banco = num(preco_tab.get(cid), default=None)
            dados_preco = montar_dados_preco(
                codigo_produto,
                custo_banco,
                preco_banco,
                precos_ref,
                codigos_duplicados_ref
            )
            if dados_preco['fontePricing'] == 'BANCO_DADOS':
                itens_fallback_banco.append(codigo_produto)
            elif dados_preco['fontePricing'] == 'SEM_FONTE':
                itens_sem_fonte_preco.append(codigo_produto)

            referencia_preco = precos_ref.get(codigo_produto)
            diferenca_preco = None
            if (referencia_preco and referencia_preco.get('linha_valida') and preco_banco is not None):
                diferenca_preco = round(preco_banco - referencia_preco['preco_cheio'], 2)
            margem_audit = dados_preco.get('margemReferencia')
            lucro_audit = dados_preco.get('lucroReferencia')
            auditoria_precos.append({
                'codigo_produto_banco': codigo_produto,
                'codigo_produto_planilha': dados_preco['codigoPlanilha'],
                'id_fortbras': txt(cid),
                'status_correspondencia': dados_preco['precoReferenciaStatus'],
                'fonte_preco_final': dados_preco['fontePricing'],
                'preco_banco_dados': formatar_brl(preco_banco) if preco_banco is not None else '',
                'custo_banco_unitario': formatar_brl(custo_banco) if custo_banco is not None else '',
                'custo_aplicado': formatar_brl(dados_preco['custo']) if dados_preco['custo'] is not None else '',
                'preco_cheio_base_barbaresco': formatar_brl(referencia_preco['preco_cheio']) if referencia_preco and referencia_preco.get('linha_valida') else '',
                'desconto_base_barbaresco': f"{referencia_preco['desconto']:.4f}" if referencia_preco and referencia_preco.get('desconto') is not None else '',
                'preco_liquido_base_barbaresco': formatar_brl(referencia_preco['preco_liquido']) if referencia_preco and referencia_preco.get('linha_valida') else '',
                'lucro_LB_base_barbaresco': formatar_brl(referencia_preco['lucro']) if referencia_preco and referencia_preco.get('lucro') is not None else '',
                'margem_MG_base_barbaresco': f"{referencia_preco['margem_pct']:.2f}%" if referencia_preco and referencia_preco.get('margem_pct') is not None else '',
                'deducoes_implicitas_base': f"{referencia_preco['deducoes_impliticas']:.6f}" if referencia_preco and referencia_preco.get('deducoes_impliticas') is not None else '',
                'preco_cheio_aplicado': formatar_brl(dados_preco['preco']) if dados_preco['preco'] is not None else '',
                'preco_liquido_aplicado': formatar_brl(dados_preco['precoLiquidoReferencia']) if dados_preco['precoLiquidoReferencia'] is not None else '',
                'lucro_aplicado': formatar_brl(lucro_audit) if lucro_audit is not None else '',
                'margem_aplicada': f"{margem_audit * 100:.2f}%" if margem_audit is not None else '',
            })

            s = vendas.get(cid, {})
            # Série acumulada por mês do ano do snapshot.
# Exemplo: janeiro até outubro de 2026.
            serie_ano_atual = [
        {
            'mes': f'{snap.year}-{mes:02d}',
            'qtd': round(s.get((snap.year, mes), 0.0)),
            'parcial': mes == snap.month,
        }
        for mes in range(1, snap.month + 1)
]

            # Meses completos do histórico configurado.
            # Zero quando não houve movimentação no mês
            serie = [
                round(s.get(m, 0.0))
                for m in meses
            ]

            # 3 últimos meses completos
            vendas_3m = serie[-3:]

            # Mês do snapshot/parcial
            parcial = round(
                s.get(mes_atual, 0.0)
            )

            meses_com_venda = sum(
                1 for v in serie
                if v > 0
            )

            if sum(serie) == 0 and parcial == 0:
                sem_venda += 1

            # Histórico = meses desde a primeira venda encontrada
            prim = next(
                (
                    i
                    for i, v in enumerate(serie)
                    if v > 0
                ),
                None
            )

            hist_meses = (
                len(serie) - prim
                if prim is not None
                else 0
            )

            # Rótulos dos 3 últimos meses completos
            rot_3m = [
                f'{a}-{m:02d}'
                for a, m in meses[-3:]
            ]

            vendas_3m_rot = [
                {
                    'mes': mes,
                    'qtd': q
                }
                for mes, q in zip(
                    rot_3m,
                    vendas_3m
                )
            ]

            # Mês parcial baseado no snapshot
            mes_parcial = {
                'mes': f'{mes_atual[0]}-{mes_atual[1]:02d}',
                'qtd': parcial,
                'parcial': True,
                'diasDecorridos': snap.day
            }

            # VMD = vendas dos 3 últimos meses / 90 dias
            vmd = sum(vendas_3m) / (3 * DIAS_MES)

            tendencia = (
                round(
                    (
                        vendas_3m[-1] - vendas_3m[0]
                    ) / vendas_3m[0],
                    4
                )
                if vendas_3m[0] > 0
                else 0.0
            )

            itens.append({
                'codigo': e['cd_produto'] or cid,
                'idFortbras': cid,
                'nome': txt(ds_produto.get(e['cd_produto']))
                    or f'Produto {e["cd_produto"] or cid}',
                'cat': e['familia'] or 'Sem família',
                'categoria': categorias.get(cid) or 'Sem categoria',
                'marca': MARCA,
                'bandeira': 'Menil',
                'abc': 'B',
                'curvaReg': e['curva_contabil'],
                'diasEstoque': round(e['dias_estoque']),
                'diasEstoque': round(e['dias_estoque']),
                'regional': 'Varejo.Menil',
                'loja': LOJA,
                'lojasMenil': lojas_menil_por_id.get(cid, []),
                'preco': dados_preco['preco'],
                'precoLiquidoReferencia': dados_preco['precoLiquidoReferencia'],
                'margemReferencia': dados_preco['margemReferencia'],
                'precoOriginalReferencia': dados_preco['precoOriginalReferencia'],
                'precoBancoDados': dados_preco['precoBancoDados'],
                'precoEncontradoPlanilha': dados_preco['precoEncontradoPlanilha'],
                'precoEncontradoBanco': dados_preco['precoEncontradoBanco'],
                'custoEncontradoBanco': dados_preco['custoEncontradoBanco'],
                'precoFonte': dados_preco['precoFonte'],
                'custoFonte': dados_preco['custoFonte'],
                'fontePricing': dados_preco['fontePricing'],
                'precoReferenciaStatus': dados_preco['precoReferenciaStatus'],
                'codigoPlanilha': dados_preco['codigoPlanilha'],
                'descontoVenda': dados_preco['descontoVenda'],
                'lucroReferencia': dados_preco['lucroReferencia'],
                'deducoesImplicitasPct': dados_preco['deducoesImplicitasPct'],
                'deducoesDisponiveis': dados_preco['deducoesDisponiveis'],
                'custo': round(dados_preco['custo'], 2) if dados_preco['custo'] is not None else None,
                'stk': round(qtd),
                'estoqueRS': round(e['vlr'], 2),
                'cmvMensal': round(e['cmv3m'], 2),
                'cmv12m': round(e['cmv12m'], 2),
                'mdMotor': round(e['mdmotor'], 4),
                'bloqueioCompra': e['bloq'],
                'histMeses': hist_meses,
                'mesesComVenda': meses_com_venda,
                'vmd': round(vmd, 4),
                'tendencia': tendencia,
                'vendas': vendas_3m,
                'vendas3m': vendas_3m_rot,
                'vendasMesParcial': mes_parcial,
                'vendasMesAtualParcial': parcial,
                'serieMensal': serie,
                'totalVendas': round(sum(serie)),
                'serieAnoAtual': serie_ano_atual
            })

        # ── Diagnóstico ──────────────────────────────────────────────────────────
        orfaos = [
            c
            for c in vendas
            if c not in estoque
        ]

        print(
            f'\n{len(itens)} itens com estoque > 0 '
            f'({sem_venda} sem nenhuma venda em '
            f'{N_MESES} meses completos).'
        )

        if orfaos:
            print(
                f'Obs.: {len(orfaos)} itens tiveram movimentação '
                f'de venda mas estão sem estoque no snapshot.'
            )

        if itens_sem_fonte_preco:
            print(
                f'AVISO: {len(itens_sem_fonte_preco)} item(ns) sem preço/custo suficiente '
                f'na Base Barbaresco e no SSAS. Primeiros códigos: {", ".join(itens_sem_fonte_preco[:10])}'
            )

        caminho_auditoria = salvar_auditoria_precos(auditoria_precos)
        correspondencias = sum(1 for it in itens if it['precoEncontradoPlanilha'])
        fallbacks_banco = sum(1 for it in itens if it['fontePricing'] == 'BANCO_DADOS')
        sem_fonte = sum(1 for it in itens if it['fontePricing'] == 'SEM_FONTE')
        divergencias = sum(
            1 for linha in auditoria_precos
            if linha.get('preco_banco_dados') and linha.get('preco_cheio_base_barbaresco')
        )
        print(
            f'[PREÇOS] Base Barbaresco: {correspondencias} SKU(s); '
            f'fallback SSAS: {fallbacks_banco}; sem dados suficientes: {sem_fonte}; '
            f'divergências de comparação disponíveis: {divergencias}.'
        )
        print(f'[PREÇOS] Relatório de auditoria: {caminho_auditoria}')

        # ── Diagnóstico operacional adicional do item (compatibilidade) ─────────
        if item_debug:
            item_encontrado = next(
                (
                    it for it in itens
                    if item_debug == it['codigo']
                ),
                None
            )

            if item_encontrado is not None:
                it = item_encontrado
                print('\n── INDICADORES OPERACIONAIS ADICIONAIS ──')
                print('Descrição:', it['nome'])
                print(
                    'Estoque:', it['stk'],
                    'un | R$:', formatar_brl(it['estoqueRS']),
                    '| custo:', formatar_brl(it['custo']),
                    '| Curva:', it['curvaReg'],
                    '| Dias de estoque:', it['diasEstoque']
                )
                print(
                    'Últimos 3 meses completos:',
                    ' | '.join(
                        f"{v['mes']}={v['qtd']}"
                        for v in it['vendas3m']
                    )
                )

                cmv_por_mes, estoque_rs = buscar_cmv_por_mes_item(
                    P,
                    snap,
                    it['idFortbras']
                )
                vendas_item_id = vendas.get(it['idFortbras'], {})
                mes_atual_item = (snap.year, snap.month)

                if num(vendas_item_id.get(mes_atual_item)) > 0:
                    mes_referencia = mes_atual_item
                else:
                    mes_referencia = next(
                        (
                            mes
                            for mes in reversed(meses)
                            if num(vendas_item_id.get(mes)) > 0
                        ),
                        None
                    )

                if mes_referencia is not None:
                    cmv_usado = num(cmv_por_mes.get(mes_referencia))
                    periodo_cmv = f'{mes_referencia[0]}-{mes_referencia[1]:02d}'
                else:
                    cmv_usado = 0.0
                    periodo_cmv = 'sem venda no histórico consultado'

                dde = round((estoque_rs / cmv_usado) * 30) if cmv_usado else 0
                print(
                    f'VMD: {it["vmd"]:.4f}'
                    f' | Estoque R$: {formatar_brl(estoque_rs)}'
                    f' | CMV utilizado: {formatar_brl(cmv_usado)}'
                    f' | Mês de referência: {periodo_cmv}'
                    f' | DDE: {dde}'
                )
            else:
                print(
                    f'\nAviso: o produto {item_debug} foi consultado acima, '
                    'mas não está entre os itens com estoque positivo usados '
                    'na montagem do dashboard. Os indicadores adicionais de '
                    'CMV/VMD/DDE não foram calculados para esse item.'
                )

        # ── Payload final ────────────────────────────────────────────────────────
        payload = {
            'meta': {
                'marca': MARCA,
                'equipe': LOJA,
                'canal': 'Varejo.Menil',
                'resumo_filial': resumo_filial,
                'pricing_base_atualizada_em': datetime.datetime.now().strftime('%d/%m/%Y %H:%M'),
                'pricing_status': 'Base Barbaresco aplicada; fallback SSAS executado para os SKUs sem correspondência válida',
                'auditoria_precos': {
                    **estatisticas_ref,
                    'fonte_primaria': 'Base Barbaresco.xlsx',
                    'colunas_base': ['CÓD', 'CUSTO', 'PREVE4', 'DESCONTO VENDA', 'PV REAL', 'LB', '%MG'],
                    'regra_preco_liquido': 'PV REAL da Base Barbaresco; no fallback SSAS, VL_PRECO_BRUTO x 0,80',
                    'regra_margem_base': '%MG original da Base Barbaresco',
                    'regra_margem_fallback': '(preço líquido SSAS - custo unitário SSAS) / preço líquido SSAS; sem deduções adicionais informadas pelo SSAS',
                    'fonte_fallback': 'SSAS_ESTOQUE: DIM_PRODUTOS[VL_PRECO_BRUTO] e Vlr_Estoque / EstoqueQuantItem',
                    'itens_extraidos_banco': len(itens),
                    'correspondencias_base_barbaresco': correspondencias,
                    'fallbacks_ssas': fallbacks_banco,
                    'itens_sem_fonte_preco': sem_fonte,
                    'itens_aguardando_fallback_ssas': 0,
                    'ids_consultados_no_fallback': len(ids_fallback_preco),
                    'relatorio': OUT_AUDITORIA,
                },
                'categorias': {
                    'fonte': f'{TABELA_CATEGORIA}[{COLUNA_CATEGORIA}]',
                    'contingencia': (
                        'DIM_PRODUTOS[DS_CATEGORIA] quando o gestor de compras '
                        'não possui categoria válida'
                    ),
                    'cache_sqlite': bool(usar_cache),
                    'validade_dias': CACHE_VALIDADE_CATEGORIAS_DIAS,
                    'itens_mapeados': sum(
                        1 for c in categorias.values()
                        if c != 'Sem categoria'
                    ),
                    'itens_sem_categoria': sum(
                        1 for c in categorias.values()
                        if c == 'Sem categoria'
                    ),
                },
                'fonte': (
                    'Estoque: SSAS_ESTOQUE / FAT_ESTOQUE_RUPTURA. '
                    'Categoria: DIM_GESTOR_COMPRAS[DS_CATEGORIA], com contingência '
                    'DIM_PRODUTOS[DS_CATEGORIA]. '
                    'Vendas: SSAS_VENDAS preferencialmente, com fallback para '
                    'SSAS_ESTOQUE quando o modelo de vendas não aceitar os campos '
                    'validados do extrator.'
                ),
                'fonte_vendas_consultas': (
                    'SSAS_VENDAS' if _FONTE_VENDAS_ATIVA == 'venda'
                    else 'SSAS_ESTOQUE (fallback)'
                    if _FONTE_VENDAS_ATIVA == 'estoque'
                    else 'não consultado'
                ),
                'comparativo_lojas_menil': {
                    'consultado': comparativo_lojas_consultado,
                    'loja_base': LOJA,
                    'criterio': 'outras lojas com NM_APELIDO contendo Menil',
                    'indicadores': [
                        'EstoqueQuantItem',
                        'CMV_FINAL',
                        'CD_CURVA_CONTABIL',
                        'MovimentoVendaJAN..DEZ',
                        'MovimentoVendaMESATUAL',
                    ],
                    'meses_vendas': [
                        p['mes'] for p in periodos_vendas_moveis(snap)
                    ],
                    'mes_vendas_atual': snap.strftime('%Y-%m'),
                    'regra_vendas': (
                        'janela movel de 12 meses completos representada pelos '
                        'campos MovimentoVendaJAN..DEZ; o mes do snapshot usa '
                        'MovimentoVendaMESATUAL e e tratado como parcial'
                    ),
                    'cache_sqlite': bool(usar_cache),
                    'validade_dias': CACHE_VALIDADE_LOJAS_DIAS,
                },
                'data_geracao': datetime.datetime.now().strftime(
                    '%d/%m/%Y %H:%M'
                ),
                'data_posicao_estoque': snap.strftime(
                    '%d/%m/%Y'
                ),
                'meses_historico': [
                    f'{a}-{m:02d}'
                    for a, m in meses
                ],
                'vendas_totais_periodo': vendas_totais_periodo,
                'vendas_mensais_ano_anterior_snapshot_d1': (
                    resumo_vendas_d1['vendas_mensais_ano_anterior']
                ),
                'vendas_mes_atual_snapshot_d1': resumo_vendas_d1['vendas_mes_atual'],
                'comparacao_mes_atual_ano_anterior': resumo_vendas_d1['comparacao'],
                'mes_parcial': (
                    f'{mes_atual[0]}-{mes_atual[1]:02d}'
                ),
                'regra_vmd': (
                    'soma dos 3 ultimos meses completos / 90 dias'
                ),
                'aviso_dimensoes_nao_mapeadas': (
                    'abc e curvaReg nao tem fonte confirmada '
                    '(valor generico "B"). '
                    'bandeira/regional/loja = canal/equipe do estudo.'
                ),
            },
            'itens': itens,
        }

        with open(
            OUT_JS,
            'w',
            encoding='utf-8'
        ) as f:

            f.write('const RAW_NEWPARTS = ')

            f.write(
                json.dumps(
                    payload,
                    ensure_ascii=True,
                    indent=None
                )
            )

            f.write(';\n')

        print(
            f'\nArquivo gerado: {OUT_JS}'
        )


if __name__ == '__main__':
        main()