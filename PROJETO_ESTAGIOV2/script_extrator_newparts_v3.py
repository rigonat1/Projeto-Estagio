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

    Saida: dados_newparts.js (const RAW_NEWPARTS = {...};) na mesma pasta do HTML.
"""

import sys
import os
import re
import glob
import json
import datetime
from config_local import CONN_ESTOQUE, CONN_VENDA
import datetime

MARCA = 'Newparts'          # DIM_MARCA_PRODUTO[DS_MARCA]
LOJA = 'Menil.Cotia'        # DIM_Empresa[NM_APELIDO] (estoque) / DIM_EMPRESA[NM_APELIDO] (vendas)
N_MESES = 12                # meses COMPLETOS de historico de vendas
DIAS_MES = 30
LIQUIDO = 0.80
MARGEM_ALVO_FALLBACK = 0.30  # so se o preco de tabela nao puder ser lido
OUT_JS = 'dados_newparts.js'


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


    # ── Utilitarios ──────────────────────────────────────────────────────────────
def num(v, default=0.0):
        try:
            return default if v is None else float(v)
        except (ValueError, TypeError):
            return default


def txt(v):
        return '' if v is None else str(v).strip()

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

def buscar_atributo_opcional(P, coluna, snap):
    d = f'DATE({snap.year},{snap.month},{snap.day})'

    # DS_PRODUTO deve ser associado ao CD_PRODUTO.
    # Os demais atributos, como VL_PRECO_BRUTO,
    # continuam associados ao CD_IDFORTBRAS.
    chave = (
        'CD_PRODUTO'
        if coluna == 'DS_PRODUTO'
        else 'CD_IDFORTBRAS'
    )

    dax = f"""
EVALUATE
SUMMARIZECOLUMNS(
    DIM_PRODUTOS[{chave}],
    DIM_PRODUTOS[{coluna}],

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
            f' Aviso: coluna DIM_PRODUTOS[{coluna}] '
            f'indisponível no cubo de produção '
            f'({str(e)[:120]}).'
        )
        return {}

    out = {}

    for r in rows:
        codigo = txt(r.get(chave))

        if codigo and r.get(coluna) is not None:
            out[codigo] = r.get(coluna)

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

def buscar_vendas(P, snap, meses):
    """
    Recupera a série mensal real usando MovimentoVendaMESATUAL em cada snapshot.
    Para cada produto e mês, mantém o registro mais recente dentro daquele mês,
    evitando somar o acumulado de vários snapshots diários.
    """
    ini_ano, ini_mes = meses[0]
    ini = datetime.date(ini_ano, ini_mes, 1)

    print(
        f'[VENDAS] MovimentoVendaMESATUAL por snapshot mensal - '
        f'{MARCA} / {LOJA} de {ini} a {snap}...'
    )

    dax = f"""
EVALUATE
SUMMARIZECOLUMNS(
    DIM_PRODUTOS[CD_IDFORTBRAS],
    DIM_PRODUTOS[CD_PRODUTO],
    DIM_CALENDARIO[DATA],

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
            {ini.year}, {ini.month}, {ini.day}
        )
        &&
        DIM_CALENDARIO[DATA] <= DATE(
            {snap.year}, {snap.month}, {snap.day}
        )
    ),

    "v_mes_atual", SUM(FAT_ESTOQUE_RUPTURA[MovimentoVendaMESATUAL])
)
"""

    rows = query_ssas(P, CONN_ESTOQUE, dax)

    # Uma observação por produto/mês, usando o snapshot mais recente desse mês.
    ultimo_snapshot_mes = {}
    for r in rows:
        cid = txt(r.get('CD_IDFORTBRAS'))
        cd_produto = txt(r.get('CD_PRODUTO'))
        if not cid or not cd_produto or r.get('DATA') is None:
            continue

        dt = para_data(r['DATA'])
        periodo = (dt.year, dt.month)
        raw_quantidade = r.get('v_mes_atual')
        quantidade = None if raw_quantidade is None else num(raw_quantidade)

        chave = (cid, cd_produto, periodo)
        anterior = ultimo_snapshot_mes.get(chave)
        if anterior is None or dt > anterior[0]:
            ultimo_snapshot_mes[chave] = (dt, quantidade)

    # Consolida por CD_IDFORTBRAS para manter a lógica do dashboard e,
    # paralelamente, por CD_PRODUTO para consultas individuais.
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

    for (cid, cd_produto, periodo), (_, quantidade) in ultimo_snapshot_mes.items():
        acumular(serie, cid, periodo, quantidade)
        acumular(serie_por_produto, cd_produto, periodo, quantidade)

    print(
        f'  {len(rows)} linhas data x produto consultadas; '
        f'{len(ultimo_snapshot_mes)} registros mensais consolidados; '
        f'{len(serie)} IDs Fortbras e '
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


def buscar_totais_vendas_snapshot(P, snap):
    """
    Soma todos os campos mensais no mesmo snapshot D-1, com os mesmos filtros
    da planilha: data, marca e loja. Não combina snapshots de datas diferentes.
    """
    d = f'DATE({snap.year},{snap.month},{snap.day})'
    dax = f"""
EVALUATE
SUMMARIZECOLUMNS(
    TREATAS({{{d}}}, DIM_CALENDARIO[DATA]),
    TREATAS({{{dax_str(LOJA)}}}, DIM_Empresa[NM_APELIDO]),
    TREATAS({{{dax_str(MARCA)}}}, DIM_MARCA_PRODUTO[DS_MARCA]),

    "registros", COUNTROWS(FAT_ESTOQUE_RUPTURA),
    "v_jan", SUM(FAT_ESTOQUE_RUPTURA[MovimentoVendaJAN]),
    "v_fev", SUM(FAT_ESTOQUE_RUPTURA[MovimentoVendaFEV]),
    "v_mar", SUM(FAT_ESTOQUE_RUPTURA[MovimentoVendaMAR]),
    "v_abr", SUM(FAT_ESTOQUE_RUPTURA[MovimentoVendaABR]),
    "v_mai", SUM(FAT_ESTOQUE_RUPTURA[MovimentoVendaMAI]),
    "v_jun", SUM(FAT_ESTOQUE_RUPTURA[MovimentoVendaJUN]),
    "v_jul", SUM(FAT_ESTOQUE_RUPTURA[MovimentoVendaJUL]),
    "v_ago", SUM(FAT_ESTOQUE_RUPTURA[MovimentoVendaAGO]),
    "v_set", SUM(FAT_ESTOQUE_RUPTURA[MovimentoVendaSET]),
    "v_out", SUM(FAT_ESTOQUE_RUPTURA[MovimentoVendaOUT]),
    "v_nov", SUM(FAT_ESTOQUE_RUPTURA[MovimentoVendaNOV]),
    "v_dez", SUM(FAT_ESTOQUE_RUPTURA[MovimentoVendaDEZ]),
    "v_mes_atual", SUM(FAT_ESTOQUE_RUPTURA[MovimentoVendaMESATUAL])
)
"""

    rows = query_ssas(P, CONN_ESTOQUE, dax)
    if not rows or num(rows[0].get('registros')) <= 0:
        raise RuntimeError(
            f'Não há registros na FAT_ESTOQUE_RUPTURA para {MARCA} / {LOJA} '
            f'em {snap:%d/%m/%Y}. A consulta não utilizará outra data.'
        )

    row = rows[0]

    def valor(alias):
        bruto = row.get(alias)
        return None if bruto is None else round(num(bruto))

    ano_anterior = snap.year - 1
    vendas_ano_anterior = [
        {
            'mes': f'{ano_anterior}-{mes:02d}',
            'campo': campo,
            'vendas': valor(alias),
        }
        for mes, (campo, alias) in CAMPOS_VENDA_ANO_ANTERIOR.items()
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
        'mes_ano_anterior': f'{ano_anterior}-{snap.month:02d}',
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
    print('\n========== VENDAS MENSAIS DO ANO ANTERIOR (SNAPSHOT D-1) ==========')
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
        print('\nVENDAS DOS ÚLTIMOS 12 MESES:')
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

        if '--item' in sys.argv:
            pos_item = sys.argv.index('--item')
            if pos_item + 1 >= len(sys.argv) or sys.argv[pos_item + 1].startswith('--'):
                raise SystemExit(
                    'Uso: python script_extrator_newparts_v3.py [--item CD_PRODUTO]'
                )
            item_debug = txt(sys.argv[pos_item + 1])

        P = carregar_pyadomd()

        # Data de hoje: usada apenas para referência do momento da execução
        hoje = datetime.date.today()

        # Descobre o último snapshot disponível no estoque
        snap = buscar_snapshot(P)

        # Como o estoque e a movimentação de vendas vêm do snapshot,
        # usamos o snapshot como referência temporal.
        # Últimos 12 meses, incluindo o mês do último snapshot
        # Como o estoque e a movimentação de vendas vêm do snapshot,
        # usamos o snapshot como referência temporal.
        # Últimos 12 meses, incluindo o mês do último snapshot
        meses = meses_completos(snap, N_MESES)

        # O mês do snapshot é tratado como mês parcial
        mes_atual = (snap.year, snap.month)

        estoque = buscar_estoque(P, snap)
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

        preco_tab = buscar_atributo_opcional(
            P,
            'VL_PRECO_BRUTO',
            snap
        )

        # Série histórica móvel: usa MovimentoVendaMESATUAL em cada snapshot mensal.
        # Assim, cada período rotulado YYYY-MM usa a movimentação real daquele mês,
        # e não o campo JAN-DEZ que se refere ao ano anterior.
        vendas, vendas_por_produto = buscar_vendas(P, snap, meses)

        periodos_resumo = meses_ultimos_n_incluindo_atual(snap, N_MESES)
        vendas_totais_12m = resumir_vendas_totais_por_mes(
            vendas_por_produto,
            periodos_resumo
        )

        print('\n========== VENDAS TOTAIS DOS ÚLTIMOS 12 MESES ==========')
        print(f'Escopo: marca {MARCA} | loja {LOJA}')
        print(f'Data final da série: {snap:%d/%m/%Y} (D-1)')
        print(
            '"vendas": null indica ausência de dados confirmados para o período, '
            'não zero confirmado.'
        )
        print(json.dumps(vendas_totais_12m, ensure_ascii=False, indent=2))
        print('========================================================\n')

        # Conferência equivalente à planilha: soma dos campos JAN-DEZ e
        # MESATUAL dentro de um único snapshot exato de D-1.
        resumo_vendas_d1 = buscar_totais_vendas_snapshot(P, snap)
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
        preco_fallback = []

        for cid, e in estoque.items():

            if e['vlr'] <= 0:
                continue

            qtd = e['qtd']

            custo = e['vlr'] / qtd if qtd > 0 else 0.0

            preco = num(preco_tab.get(cid))

            if preco <= 0 and custo > 0:
                preco = round(
                    custo / (1 - MARGEM_ALVO_FALLBACK) / LIQUIDO,
                    2
                )
                preco_fallback.append(cid)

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

            # 12 meses completos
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
                'marca': MARCA,
                'bandeira': 'Menil',
                'abc': 'B',
                'curvaReg': e['curva_contabil'],
                'diasEstoque': round(e['dias_estoque']),
                'diasEstoque': round(e['dias_estoque']),
                'regional': 'Varejo.Menil',
                'loja': LOJA,
                'preco': round(preco, 2),
                'custo': round(custo, 2),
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
            f'{N_MESES} meses).'
        )

        if orfaos:
            print(
                f'Obs.: {len(orfaos)} itens tiveram movimentação '
                f'de venda mas estão sem estoque no snapshot.'
            )

        if preco_fallback:
            print(
                f'AVISO: {len(preco_fallback)} itens sem preço '
                f'de tabela lido; preço estimado pela margem-alvo. '
                f'Primeiros: {", ".join(preco_fallback[:10])}'
            )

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
                'fonte': (
                    'SSAS_ESTOQUE - FAT_ESTOQUE_RUPTURA '
                    '(EstoqueQuantItem, _R$ Estoque Disp, MovimentoVendaMESATUAL '
                    'e MovimentoVendaJAN até MovimentoVendaDEZ)'
                ),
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
                'vendas_totais_ultimos_12_meses': vendas_totais_12m,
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