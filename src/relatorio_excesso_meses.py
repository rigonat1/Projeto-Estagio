"""Relatório de excesso de estoque por mês — NewParts / Menil.Cotia.

Usa as mesmas contas do dashboard, com campos de [Medidas] do cubo SSAS:

    Dias de estoque = _R$ Estoque Disp / R$ CMV × 30
    Excesso R$      = _R$ Estoque Disp − (Meta de estoque × R$ CMV / 30)

Para cada SKU, identifica o primeiro mês da sequência contínua de excesso
que termina no mês do snapshot. A base histórica é consultada diretamente no
SSAS (até 12 meses por padrão), sem estimativas.

Uso:
    python src/relatorio_excesso_meses.py [--meta 120] [--meses 12]
                                          [--saida relatorios/arquivo.xlsx]
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
from collections import Counter
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import extrator_newparts as ex

RAIZ = Path(__file__).resolve().parents[1]
DADOS = RAIZ / "dados" / "dados_newparts.js"
PADRAO_SAIDA = RAIZ / "relatorios"


def carregar_itens_dashboard() -> tuple[list[dict], dict]:
    """Lê o payload usado pelo dashboard para manter os mesmos valores atuais."""
    texto = DADOS.read_text(encoding="utf-8-sig")
    encontrado = re.search(r"const RAW_NEWPARTS = (.+);\s*$", texto, re.S)
    if not encontrado:
        raise SystemExit(f"Payload não encontrado em {DADOS}")
    payload = json.loads(encontrado.group(1))
    return payload["itens"], payload


def ano_mes(valor) -> tuple[int, int] | None:
    """Normaliza ANO_MES do SSAS (202612 ou '2026-12') para (ano, mes)."""
    if valor is None:
        return None
    if isinstance(valor, (int, float)):
        numero = int(valor)
        return numero // 100, numero % 100
    encontrado = re.search(r"(\d{4})\D?(\d{2})", str(valor).strip())
    if not encontrado:
        return None
    ano, mes = int(encontrado.group(1)), int(encontrado.group(2))
    return (ano, mes) if 1 <= mes <= 12 else None


def buscar_historico(P, snap: dt.date, meses: int) -> dict[tuple[int, int], dict]:
    """Traz _R$ Estoque Disp e R$ CMV por SKU e mês, do escopo configurado."""
    periodo = ex.meses_ultimos_n_incluindo_atual(snap, meses)
    primeiro_ano, primeiro_mes = periodo[0]
    dax = f"""
EVALUATE
SUMMARIZECOLUMNS(
    DIM_PRODUTOS[CD_IDFORTBRAS],
    DIM_PRODUTOS[CD_PRODUTO],
    DIM_CALENDARIO[ANO_MES],
    TREATAS({{{ex.dax_str(ex.LOJA)}}}, DIM_Empresa[NM_APELIDO]),
    TREATAS({{{ex.dax_str(ex.MARCA)}}}, DIM_MARCA_PRODUTO[DS_MARCA]),
    FILTER(
        ALL(DIM_CALENDARIO[DATA]),
        DIM_CALENDARIO[DATA] >= DATE({primeiro_ano}, {primeiro_mes}, 1)
        && DIM_CALENDARIO[DATA] <= DATE({snap.year}, {snap.month}, {snap.day})
    ),
    "estoque", 'Medidas'[_R$ Estoque Disp],
    "cmv", 'Medidas'[_R$ CMV],
    "qtd", SUM(FAT_ESTOQUE_RUPTURA[EstoqueQuantItem])
)
"""
    print(
        f'[SSAS] Consultando {meses} meses de [Medidas] '
        f'({periodo[0][0]}-{periodo[0][1]:02d} a '
        f'{periodo[-1][0]}-{periodo[-1][1]:02d})...'
    )
    linhas = ex.query_ssas(P, ex.CONN_ESTOQUE, dax)

    historico: dict[tuple[int, int], dict] = {}
    for linha in linhas:
        chave = ano_mes(linha.get("ANO_MES"))
        cid = ex.txt(linha.get("CD_IDFORTBRAS"))
        if chave is None or not cid:
            continue
        historico.setdefault(chave, {})[cid] = {
            "codigo": ex.txt(linha.get("CD_PRODUTO")),
            "estoque": ex.num(linha.get("estoque")),
            "cmv": ex.num(linha.get("cmv")),
            "qtd": ex.num(linha.get("qtd")),
        }
    print(f'[SSAS] {len(linhas)} linhas recebidas; {len(historico)} meses com dados.')
    return historico


def excesso_mes(estoque: float, cmv: float, meta: float) -> float:
    """Excesso em R$ no mês: estoque − meta × (cmv / 30), mínimo zero."""
    if not ex.num(estoque) > 0:
        return 0.0
    diario = ex.num(cmv) / ex.DIAS_MES if ex.num(cmv) > 0 else 0.0
    valor = ex.num(estoque) - meta * diario
    return valor if valor > 0 else 0.0


def meses_em_excesso(
    cid: str, historico: dict, meses_ordenados: list[tuple[int, int]], meta: float
) -> list[tuple[int, int]]:
    """Sequência contínua de excesso que termina no último mês consultado."""
    sequencia: list[tuple[int, int]] = []
    for chave in reversed(meses_ordenados):
        dado = historico.get(chave, {}).get(cid)
        if dado is None:
            break
        if excesso_mes(dado["estoque"], dado["cmv"], meta) <= 0:
            break
        sequencia.append(chave)
    sequencia.reverse()
    return sequencia


def rotulo(chave: tuple[int, int]) -> str:
    return f"{chave[0]}-{chave[1]:02d}"


def estilo_cabecalho(ws, linhas: int) -> None:
    preenchimento = PatternFill("solid", fgColor="008237")
    for celula in ws[1]:
        celula.font = Font(color="FFFFFF", bold=True)
        celula.fill = preenchimento
        celula.alignment = Alignment(vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(linhas)}{ws.max_row}"


def ajustar_larguras(ws, larguras: dict[int, int]) -> None:
    for indice, largura in larguras.items():
        ws.column_dimensions[get_column_letter(indice)].width = largura


def gerar_planilha(
    itens: list[dict],
    historico: dict,
    meses_ordenados: list[tuple[int, int]],
    meta: float,
    snap: dt.date,
    destino: Path,
) -> None:
    destino.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    # ---- Aba 1: itens em excesso -------------------------------------------
    ws = wb.active
    ws.title = "Itens em excesso"
    meses_rotulo = [rotulo(chave) for chave in meses_ordenados]
    cabecalho = [
        "SKU", "ID Fortbras", "Produto", "Meta (dias)", "Estoque Disp (R$) atual",
        "R$ CMV atual", "Dias de estoque atual", "Excesso atual (R$)", "Meses em excesso",
        "Desde", "Data aproximada", "Sequência de meses",
    ]
    for nome in meses_rotulo:
        cabecalho.extend([f"Estoque {nome} (R$)", f"Excesso {nome} (R$)"])
    cabecalho.extend(["Excesso médio (período)", "Última venda", "Situação"])
    ws.append(cabecalho)

    registros = []
    for item in itens:
        cid = ex.txt(item.get("idFortbras"))
        estoque = ex.num(item.get("estoqueRS"))
        cmv = ex.num(item.get("cmvMensal"))
        excesso_atual = excesso_mes(estoque, cmv, meta)
        if excesso_atual <= 0:
            continue
        sequencia = meses_em_excesso(cid, historico, meses_ordenados, meta)
        primeiro = sequencia[0] if sequencia else None
        estoques_por_mes = []
        excessos_por_mes = []
        for chave in meses_ordenados:
            dado = historico.get(chave, {}).get(cid)
            if dado is None:
                estoques_por_mes.append(None)
                excessos_por_mes.append(None)
            else:
                estoques_por_mes.append(ex.num(dado["estoque"]))
                excessos_por_mes.append(excesso_mes(dado["estoque"], dado["cmv"], meta))
        valores_presentes = [v for v in excessos_por_mes if v is not None]
        excesso_medio = sum(valores_presentes) / len(valores_presentes) if valores_presentes else 0.0
        dde = estoque * ex.DIAS_MES / cmv if cmv > 0 else None
        if len(sequencia) >= 2:
            situacao = "Excesso contínuo"
        elif len(sequencia) == 1:
            situacao = "Iniciou no mês atual"
        else:
            situacao = "Sem confirmação histórica"
        registros.append({
            "sku": item.get("codigo") or ex.txt(item.get("codigo")),
            "cid": cid,
            "nome": item.get("nome") or "",
            "estoque": estoque,
            "cmv": cmv,
            "dde": dde,
            "excesso": excesso_atual,
            "meses": len(sequencia),
            "desde": rotulo(primeiro) if primeiro else "—",
            "data": dt.date(primeiro[0], primeiro[1], 1) if primeiro else None,
            "sequencia": ", ".join(rotulo(chave) for chave in sequencia) or "—",
            "estoques_por_mes": estoques_por_mes,
            "excessos_por_mes": excessos_por_mes,
            "excesso_medio": excesso_medio,
            "ultima_venda": item.get("ultimaVenda") or "—",
            "situacao": situacao,
        })

    registros.sort(key=lambda r: (-r["excesso"], -r["meses"], r["sku"]))
    for r in registros:
        linha_dados = [
            r["sku"], r["cid"], r["nome"], meta, round(r["estoque"], 2),
            round(r["cmv"], 4), round(r["dde"], 1) if r["dde"] is not None else "—",
            round(r["excesso"], 2), r["meses"], r["desde"], r["data"],
            r["sequencia"],
        ]
        for est, exc in zip(r["estoques_por_mes"], r["excessos_por_mes"]):
            linha_dados.append(round(est, 2) if est is not None else "—")
            linha_dados.append(round(exc, 2) if exc is not None else "—")
        linha_dados.extend([round(r["excesso_medio"], 2), r["ultima_venda"], r["situacao"]])
        ws.append(linha_dados)

    estilo_cabecalho(ws, len(cabecalho))
    larguras_base = {
        1: 13, 2: 17, 3: 42, 4: 12, 5: 22, 6: 12, 7: 20, 8: 18,
        9: 16, 10: 11, 11: 15, 12: 60,
    }
    col = 13
    for _nome in meses_rotulo:
        larguras_base[col] = 18
        larguras_base[col + 1] = 18
        col += 2
    larguras_base[col] = 20
    larguras_base[col + 1] = 13
    larguras_base[col + 2] = 24
    ajustar_larguras(ws, larguras_base)
    moeda = '#,##0.00;[Red]-#,##0.00'
    for linha in range(2, ws.max_row + 1):
        ws.cell(linha, 5).number_format = moeda
        ws.cell(linha, 8).number_format = moeda
        ws.cell(linha, 6).number_format = '#,##0.0000'
        ws.cell(linha, 11).number_format = 'dd/mm/yyyy'
        c = 13
        for _ in meses_rotulo:
            ws.cell(linha, c).number_format = moeda
            ws.cell(linha, c + 1).number_format = moeda
            c += 2
        ws.cell(linha, c).number_format = moeda

    # ---- Aba 2: resumo ------------------------------------------------------
    resumo = wb.create_sheet("Resumo")
    distribuicao = Counter(r["meses"] for r in registros)
    resumo.append(["Indicador", "Valor"])
    linhas_resumo = [
        ("Data do snapshot", snap.strftime("%d/%m/%Y")),
        ("Meta de estoque (dias)", meta),
        ("Meses consultados", len(meses_ordenados)),
        ("Período", f"{rotulo(meses_ordenados[0])} a {rotulo(meses_ordenados[-1])}"),
        ("SKUs no dashboard", len(itens)),
        ("SKUs com excesso atual", len(registros)),
        ("Excesso total atual (R$)", round(sum(r["excesso"] for r in registros), 2)),
        ("Com excesso contínuo há 2+ meses", sum(v for k, v in distribuicao.items() if k >= 2)),
        ("Iniciaram no mês atual", distribuicao.get(1, 0)),
        ("Sem confirmação histórica", distribuicao.get(0, 0)),
    ]
    for rotulo_resumo, valor in linhas_resumo:
        resumo.append([rotulo_resumo, valor])
    resumo.append([])
    resumo.append(["Meses em excesso contínuo", "SKUs"])
    for meses in sorted(distribuicao):
        resumo.append([meses, distribuicao[meses]])
    estilo_cabecalho(resumo, 2)
    ajustar_larguras(resumo, {1: 40, 2: 26})
    for celula in resumo["B"]:
        if isinstance(celula.value, float):
            celula.number_format = moeda

    # ---- Aba 3: histórico mensal (auditoria) --------------------------------
    historico_ws = wb.create_sheet("Histórico mensal")
    historico_ws.append([
        "SKU", "ID Fortbras", "Produto", "Mês", "Estoque Disp (R$)", "R$ CMV",
        "DDE (dias)", "Excesso (R$)", "Em excesso",
    ])
    nomes_por_id = {
        ex.txt(it.get("idFortbras")): it.get("codigo") or ex.txt(it.get("idFortbras"))
        for it in itens
    }
    descricao_por_id = {
        ex.txt(it.get("idFortbras")): it.get("nome") or ""
        for it in itens
    }
    for chave in meses_ordenados:
        for cid, dado in sorted(historico.get(chave, {}).items()):
            if cid not in nomes_por_id:
                continue
            excesso = excesso_mes(dado["estoque"], dado["cmv"], meta)
            dde = dado["estoque"] * ex.DIAS_MES / dado["cmv"] if dado["cmv"] > 0 else None
            historico_ws.append([
                nomes_por_id[cid], cid, descricao_por_id[cid], rotulo(chave),
                round(dado["estoque"], 2), round(dado["cmv"], 4),
                round(dde, 1) if dde is not None else "—",
                round(excesso, 2), "Sim" if excesso > 0 else "Não",
            ])
    estilo_cabecalho(historico_ws, 9)
    ajustar_larguras(historico_ws, {
        1: 13, 2: 17, 3: 42, 4: 10, 5: 17, 6: 12, 7: 12, 8: 16, 9: 13,
    })

    wb.save(destino)
    print(f'[PLANILHA] {destino}')
    print(
        f'[PLANILHA] {len(registros)} SKUs com excesso | '
        f'{sum(v for k, v in distribuicao.items() if k >= 2)} com 2+ meses contínuos | '
        f'{distribuicao.get(1, 0)} iniciaram no mês atual'
    )


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--meta", type=float, default=120.0,
                        help="Meta de estoque em dias (padrão: 120)")
    parser.add_argument("--meses", type=int, default=12,
                        help="Meses históricos incluindo o atual (padrão: 12)")
    parser.add_argument("--saida", type=Path, default=None,
                        help="Caminho do .xlsx (padrão: relatorios/excesso_por_mes_meta<meta>_<hoje>.xlsx)")
    args = parser.parse_args()

    if args.meta <= 0:
        raise SystemExit("A meta deve ser maior que zero.")
    if not 2 <= args.meses <= 36:
        raise SystemExit("Informe entre 2 e 36 meses.")

    itens, _payload = carregar_itens_dashboard()
    P = ex.carregar_pyadomd()
    snap = ex.buscar_snapshot(P)
    historico = buscar_historico(P, snap, args.meses)
    meses_ordenados = sorted(historico)
    if not meses_ordenados or meses_ordenados[-1] != (snap.year, snap.month):
        raise SystemExit(
            "O cubo não devolveu dados para o mês do snapshot; "
            "a sequência de excesso não pode ser calculada."
        )

    destino = args.saida or (
        PADRAO_SAIDA / f"excesso_por_mes_meta{int(args.meta)}_{dt.date.today():%Y-%m-%d}.xlsx"
    )
    gerar_planilha(itens, historico, meses_ordenados, args.meta, snap, destino)


if __name__ == "__main__":
    main()
