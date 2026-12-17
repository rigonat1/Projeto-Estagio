"""Validações da meta dinâmica de estoque do Dashboard_Giro_NewParts.

Este arquivo roda sem dependências externas (unittest). Como não há runtime
JavaScript instalado no ambiente, ele verifica o código-fonte embutido no HTML
e espelha numericamente a fórmula oficial nos cenários A/B/C. O arquivo
``tests/test_meta_estoque.js`` contém os mesmos testes em JavaScript real,
para execução com Node quando disponível.
"""

from __future__ import annotations

import re
import unittest
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[1]
HTML = RAIZ / "dashboard" / "Dashboard_Giro_NewParts.html"

ROTULOS = [
    "Meta de estoque inválida",
    "Sem dados de estoque",
    "Sem estoque",
    "DDE inválido - verificar",
    "Excesso acima da meta",
    "Dentro da meta",
    "Sem histórico de vendas",
    "Data de última venda inválida",
    "Estoque sem giro",
    "Investigar DDE - venda recente",
]


def codigo_html() -> str:
    return HTML.read_text(encoding="utf-8")


def bloco_classificacao(codigo: str) -> str:
    inicio = codigo.index("/* CLASSIFICAR_ESTOQUE:INICIO */")
    fim = codigo.index("/* CLASSIFICAR_ESTOQUE:FIM */")
    return codigo[inicio:fim]


DIAS_MES = Decimal("30")


def excesso_oficial(estoque: Decimal, cmv_mensal: Decimal, meta: Decimal) -> Decimal:
    """Espelho da fórmula: _R$ Estoque Disp − (meta × (R$ CMV / 30)), mínimo zero."""
    if meta <= 0 or estoque <= 0:
        return Decimal("0")
    diario = cmv_mensal / DIAS_MES if cmv_mensal > 0 else Decimal("0")
    valor = estoque - meta * diario
    return valor if valor > 0 else Decimal("0")


def brl(valor: Decimal) -> str:
    return str(valor.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)).replace(".", ",")


class TestRegraOficialClassificacao(unittest.TestCase):
    def test_dez_rotulos_na_ordem_exata(self):
        bloco = bloco_classificacao(codigo_html())
        retornos = re.findall(r'return\s+"([^"]+)"', bloco)
        self.assertEqual(retornos, ROTULOS)

    def test_condicoes_da_regra_estao_presentes(self):
        bloco = bloco_classificacao(codigo_html())
        condicoes = [
            "const meta = Number(metaEstoque)",
            "!Number.isFinite(meta) || meta <= 0",
            "estoqueFinanceiro == null",
            "estoqueFinanceiro <= 0",
            "dde != null && dde < 0",
            "dde != null && dde > meta",
            "dde != null && dde >= 0 && dde <= meta",
            "!ultimaVenda",
            "diasSemVenda < 0",
            "diasSemVenda > meta",
        ]
        for condicao in condicoes:
            self.assertIn(condicao, bloco, f"Condição ausente: {condicao}")

    def test_assinatura_da_funcao(self):
        bloco = bloco_classificacao(codigo_html())
        self.assertIn("function classificarEstoque({", bloco)
        for campo in ("dde,", "estoqueFinanceiro,", "ultimaVenda,", "metaEstoque"):
            self.assertIn(campo, bloco)


class TestMetaDinamica(unittest.TestCase):
    def test_formula_de_medidas_esta_no_html(self):
        codigo = codigo_html()
        self.assertIn(
            "function excessoFinanceiro({estoqueFinanceiro,cmvMensal,metaEstoque}){",
            codigo,
        )
        self.assertIn("const meta=Number(metaEstoque)", codigo)
        self.assertIn("!Number.isFinite(meta)||meta<=0", codigo)
        self.assertIn("const diario=Number.isFinite(cmv)&&cmv>0?cmv/DIAS_MES:0;", codigo)
        self.assertIn("const valor=estoque-meta*diario;", codigo)
        self.assertIn("return valor>0?valor:0;", codigo)
        self.assertIn("return estoque*DIAS_MES/cmv;", codigo)
        self.assertNotIn("return estoque*((d-meta)/d)", codigo)
        self.assertNotIn("excessoPorMovimento", codigo)
        self.assertNotIn("diasEstoqueBruto", codigo)


class TestDDEUnificado(unittest.TestCase):
    """DDE = _R$ Estoque Disp / R$ CMV × 30, sem campo bruto do cubo."""

    def test_bloco_de_dde_usa_medidas(self):
        codigo = codigo_html()
        inicio = codigo.index("/* DDE_ITEM:INICIO */")
        fim = codigo.index("/* DDE_ITEM:FIM */")
        bloco = codigo[inicio:fim]
        for trecho in (
            "const cmv=Number(it.cmvMensal);",
            "if(!Number.isFinite(cmv)||cmv<=0)return null;",
            "const estoque=Number(it.estoqueRS);",
            "return estoque*DIAS_MES/cmv;",
        ):
            self.assertIn(trecho, bloco)
        self.assertIn("function diasEstoque(it){ const d=ddeItem(it);", codigo)

    def test_regras_dependentes_nao_usam_meta_fixa(self):
        codigo = codigo_html()
        permitidas = (
            "metaDias:120,",
            "const meta=Number(CFG.metaDias);",
            "metaEstoque:CFG.metaDias",
            "rowN('rMetaDias','Meta de estoque',metaEstoqueNum()",
            "CFG.metaDias=meta;",
            "CFG.metaDias=valido?v:NaN;",
            "// Meta de estoque: fonte",
            "Sem sa",
            "if(d>=CFG.metaDias)",
            "rMetaDias.value=metaEstoqueNum()==null?",
        )
        for linha in codigo.splitlines():
            if "CFG.metaDias" in linha and not any(pat in linha for pat in permitidas):
                self.fail(f"Uso de CFG.metaDias fora da fonte unica: {linha.strip()}")
    def test_campo_atualiza_resultados_sem_salvar(self):
        codigo = codigo_html()
        self.assertIn("addEventListener('input'", codigo)
        self.assertIn("const valido=raw!==''&&Number.isFinite(v)&&v>0", codigo)
        self.assertIn("CFG.metaDias=valido?v:NaN;", codigo)
        self.assertIn("addEventListener('change'", codigo)
        self.assertIn("limparCacheMotor();", codigo)
        self.assertIn("bindRegras();", codigo)

    def test_classificacao_exibida_na_tabela_e_no_detalhe(self):
        codigo = codigo_html()
        self.assertIn("const clsEstoque=classificacaoEstoque(it);", codigo)
        self.assertIn("<th class=\"c\">Classificação de estoque</th>", codigo)
        self.assertIn("<th class=\"c\">Classificação de estoque</th>", codigo)
        self.assertIn("<span class=\"k\">Classificação de estoque</span>", codigo)
        self.assertIn("${excessoFormatado(it)}", codigo)
        self.assertIn("Capital sem DDE", codigo)
        self.assertIn("const semDdeItens=base.filter(it=>ddeItem(it)==null);", codigo)
        self.assertIn("MovimentoDataUltimaCompra", codigo)
        self.assertIn("MovimentoDataUltimaVenda", codigo)
        self.assertIn("⏳ Sem venda > 12 meses", codigo)

    def test_colspan_da_tabela_atualizado(self):
        self.assertIn('colspan="12"', codigo_html())


class TestPrevisaoPorMovimento(unittest.TestCase):
    """Movimentos alimentam só a previsão; não entram mais no excesso."""

    def test_bloco_de_previsao_presente(self):
        codigo = codigo_html()
        inicio = codigo.index("/* EXCESSO_MOVIMENTO:INICIO */")
        fim = codigo.index("/* EXCESSO_MOVIMENTO:FIM */")
        bloco = codigo[inicio:fim]
        for trecho in (
            "function parado12m(it,hoje){",
            "return d==null||d>365;",
            "function classificacaoMovimento(it,hoje){",
            "if(d>365)return `Parado há ${d} dias`;",
            "if(d>=CFG.metaDias)",
        ):
            self.assertIn(trecho, bloco)
        self.assertNotIn("const porMovimento=excessoPorMovimento", codigo)

    def test_extrator_seleciona_as_datas(self):
        codigo = (RAIZ / "src" / "extrator_newparts.py").read_text(encoding="utf-8")
        self.assertIn("MovimentoDataUltimaCompra", codigo)
        self.assertIn("MovimentoDataUltimaVenda", codigo)
        self.assertIn("'ultimaCompra': e['ultima_compra']", codigo)
        self.assertIn("'ultimaVenda': e['ultima_venda']", codigo)


class TestCenariosExcesso(unittest.TestCase):
    """Nova fórmula: estoque − (meta × R$ CMV / 30), limitada a zero."""

    CENARIOS = [
        # (estoque, cmv mensal, [(meta, valor esperado)])
        ("200.00", "30.00", [(120, "80,00"), (90, "110,00"), (60, "140,00")]),
        ("103.22", "8.2267", [(120, "70,31"), (90, "78,54"), (60, "86,77")]),
        ("103.22", "0.00", [(120, "103,22"), (60, "103,22")]),
        ("10.00", "30.00", [(120, "0,00"), (60, "0,00")]),
    ]

    def test_valores_esperados(self):
        for estoque, cmv, casos in self.CENARIOS:
            for meta_dias, esperado in casos:
                valor = excesso_oficial(
                    Decimal(estoque), Decimal(cmv), Decimal(meta_dias)
                )
                self.assertEqual(
                    brl(valor),
                    esperado,
                    f"estoque={estoque}, cmv={cmv}, meta={meta_dias}",
                )

    def test_meta_invalida_nao_gera_valor_valido(self):
        codigo = codigo_html()
        self.assertIn("if(!Number.isFinite(meta)||meta<=0)return null;", codigo)
        self.assertIn("return v==null?'—':(v>0?BRL(v):'—');", codigo)
        self.assertIn("Meta inv", codigo)


if __name__ == "__main__":
    unittest.main(verbosity=2)
