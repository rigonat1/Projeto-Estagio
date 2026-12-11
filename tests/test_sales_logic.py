import datetime
import sys
import unittest
from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parents[1]
SRC_DIR = PROJECT_DIR / "src"
sys.path.insert(0, str(SRC_DIR))
sys.path.insert(0, str(PROJECT_DIR))

import extrator_newparts as script


class TestVendasSnapshot(unittest.TestCase):
    def setUp(self):
        self.original_query = script.query_ssas
        self.original_marca = script.MARCA
        self.original_loja = script.LOJA
        self.original_fonte_vendas = script._FONTE_VENDAS_ATIVA
        script._FONTE_VENDAS_ATIVA = None
        script.MARCA = "Newparts"
        script.LOJA = "Menil.Cotia"

    def tearDown(self):
        script.query_ssas = self.original_query
        script.MARCA = self.original_marca
        script.LOJA = self.original_loja
        script._FONTE_VENDAS_ATIVA = self.original_fonte_vendas

    def test_totais_d1_e_comparacao_outubro(self):
        esperado = {
            "v_jul": 220, "v_ago": 208, "v_set": 221,
            "v_out": 373, "v_mes_atual": 94,
        }
        esperado["registros"] = 80
        capturado = {}

        def fake_query(_p, conn, dax):
            capturado["conn"] = conn
            capturado["dax"] = dax
            return [esperado]

        script.query_ssas = fake_query
        snap = datetime.date(2026, 10, 19)
        resultado = script.buscar_totais_vendas_snapshot(
            None, snap, [(2026, 7), (2026, 8), (2026, 9)]
        )

        valores = [item["vendas"] for item in resultado["vendas_mensais_ano_anterior"]]
        self.assertEqual(valores, [220, 208, 221, 373])
        self.assertIn("DATE(2026,10,19)", capturado["dax"])
        self.assertIn("DIM_Empresa[NM_APELIDO]", capturado["dax"])
        self.assertIn("DIM_MARCA_PRODUTO[DS_MARCA]", capturado["dax"])
        self.assertIn("FAT_ESTOQUE_RUPTURA[MovimentoVendaMESATUAL]", capturado["dax"])

        self.assertEqual(resultado["vendas_mensais_ano_anterior"][0]["mes"], "2025-07")
        self.assertEqual(
            resultado["vendas_mensais_ano_anterior"][0]["campo"],
            "MovimentoVendaJUL",
        )
        self.assertNotIn("MovimentoVendaJAN", capturado["dax"])
        self.assertNotIn("MovimentoVendaFEV", capturado["dax"])

        comp = resultado["comparacao"]
        self.assertEqual(comp["mes_referencia"], "2026-10")
        self.assertEqual(comp["vendas_mes_atual"], 94)
        self.assertEqual(comp["vendas_mes_ano_anterior"], 373)
        self.assertEqual(comp["diferenca_absoluta"], -279)
        self.assertEqual(comp["variacao_percentual"], -74.8)

    def test_snapshot_prioriza_d1_quando_ha_dados(self):
        hoje = datetime.date.today()
        d1 = hoje - datetime.timedelta(days=1)
        chamadas = []

        def fake_query(_p, _conn, dax):
            chamadas.append(dax)
            return [{"registros": 10}]

        script.query_ssas = fake_query
        self.assertEqual(script.buscar_snapshot(None), d1)
        self.assertEqual(len(chamadas), 1, "D-1 com dados deve encerrar na primeira consulta")
        self.assertIn(f"DATE({d1.year},{d1.month},{d1.day})", chamadas[0])

    def test_snapshot_faz_fallback_para_d2_quando_d1_sem_registros(self):
        hoje = datetime.date.today()
        d1 = hoje - datetime.timedelta(days=1)
        d2 = hoje - datetime.timedelta(days=2)
        chamadas = []

        def fake_query(_p, _conn, dax):
            chamadas.append(dax)
            if f"DATE({d1.year},{d1.month},{d1.day})" in dax:
                return [{"registros": 0}]
            if f"DATE({d2.year},{d2.month},{d2.day})" in dax:
                return [{"registros": 5}]
            return [{"registros": 0}]

        script.query_ssas = fake_query
        self.assertEqual(script.buscar_snapshot(None), d2)
        self.assertEqual(len(chamadas), 2)
        self.assertIn(f"DATE({d1.year},{d1.month},{d1.day})", chamadas[0])
        self.assertIn(f"DATE({d2.year},{d2.month},{d2.day})", chamadas[1])

    def test_snapshot_faz_fallback_para_d3_quando_d1_e_d2_sem_registros(self):
        hoje = datetime.date.today()
        d1 = hoje - datetime.timedelta(days=1)
        d2 = hoje - datetime.timedelta(days=2)
        d3 = hoje - datetime.timedelta(days=3)
        chamadas = []

        def fake_query(_p, _conn, dax):
            chamadas.append(dax)
            if f"DATE({d1.year},{d1.month},{d1.day})" in dax:
                return [{"registros": 0}]
            if f"DATE({d2.year},{d2.month},{d2.day})" in dax:
                return []
            if f"DATE({d3.year},{d3.month},{d3.day})" in dax:
                return [{"registros": 1}]
            return [{"registros": 0}]

        script.query_ssas = fake_query
        self.assertEqual(script.buscar_snapshot(None), d3)
        self.assertEqual(len(chamadas), 3)
        self.assertIn(f"DATE({d3.year},{d3.month},{d3.day})", chamadas[2])

    def test_snapshot_nao_faz_fallback_em_erro_de_consulta(self):
        hoje = datetime.date.today()
        d1 = hoje - datetime.timedelta(days=1)
        chamadas = []

        def fake_query(_p, _conn, dax):
            chamadas.append(dax)
            raise RuntimeError("falha de conexao/autenticacao")

        script.query_ssas = fake_query
        with self.assertRaisesRegex(RuntimeError, "falha de conexao/autenticacao"):
            script.buscar_snapshot(None)
        # Apenas D-1 foi tentado; erro real não deve disparar fallback.
        self.assertEqual(len(chamadas), 1)
        self.assertIn(f"DATE({d1.year},{d1.month},{d1.day})", chamadas[0])

    def test_snapshot_erro_quando_nenhuma_data_tem_dados(self):
        script.query_ssas = lambda *_args: [{"registros": 0}]
        with self.assertRaisesRegex(RuntimeError, "Nao foi encontrada uma data valida"):
            script.buscar_snapshot(None)

    def test_descrever_dia_referencia(self):
        hoje = datetime.date(2026, 12, 7)
        self.assertEqual(script.descrever_dia_referencia(datetime.date(2026, 12, 6), hoje), "D-1")
        self.assertEqual(script.descrever_dia_referencia(datetime.date(2026, 12, 5), hoje), "D-2")
        self.assertEqual(script.descrever_dia_referencia(datetime.date(2026, 12, 4), hoje), "D-3")


    def test_mapeamento_muda_automaticamente_para_janeiro_e_novembro(self):
        casos = [
            (datetime.date(2026, 1, 19), "v_jan", "MovimentoVendaJAN", 400, 395),
            (datetime.date(2026, 11, 19), "v_nov", "MovimentoVendaNOV", 282, 100),
        ]
        for snap, alias_ref, campo_ref, vendas_ref, vendas_atual in casos:
            row = {"registros": 10, "v_mes_atual": vendas_atual}
            for _mes, (_campo, alias) in script.CAMPOS_VENDA_ANO_ANTERIOR.items():
                row[alias] = 0
            row[alias_ref] = vendas_ref
            script.query_ssas = lambda *_args, row=row: [row]

            resultado = script.buscar_totais_vendas_snapshot(None, snap)
            comparacao = resultado["comparacao"]
            self.assertEqual(comparacao["campo_vendas_ano_anterior"], campo_ref)
            self.assertEqual(comparacao["vendas_mes_ano_anterior"], vendas_ref)
            self.assertEqual(comparacao["vendas_mes_atual"], vendas_atual)

    def test_historico_usa_mes_atual_e_nao_campo_do_ano_anterior(self):
        rows = [
            {
                "CD_IDFORTBRAS": "ID1",
                "CD_PRODUTO": "PROD1",
                "DATA": datetime.date(2026, 1, 15),
                "v_mes_atual": 11,
                "v_jan": 999,
            },
            {
                "CD_IDFORTBRAS": "ID1",
                "CD_PRODUTO": "PROD1",
                "DATA": datetime.date(2026, 1, 30),
                "v_mes_atual": 15,
                "v_jan": 999,
            },
        ]
        script.query_ssas = lambda *_args: rows
        serie, por_produto = script.buscar_vendas(
            None,
            datetime.date(2026, 1, 30),
            [(2026, 1)],
        )
        self.assertEqual(serie["ID1"][(2026, 1)], 15)
        self.assertEqual(por_produto["PROD1"][(2026, 1)], 15)

    def test_consultas_de_vendas_priorizam_cubo_vendas(self):
        chamadas = []

        def fake_query(_p, conn, _dax):
            chamadas.append(conn)
            return [{"ok": True}]

        script.query_ssas = fake_query
        script._FONTE_VENDAS_ATIVA = None
        script.query_ssas_vendas(None, "EVALUATE ROW()")
        script.query_ssas_vendas(None, "EVALUATE ROW()")

        self.assertEqual(chamadas, [script.CONN_VENDA, script.CONN_VENDA])
        self.assertEqual(script._FONTE_VENDAS_ATIVA, "venda")

    def test_fallback_para_cubo_estoque_quando_cubo_vendas_nao_aceita_dax(self):
        chamadas = []

        def fake_query(_p, conn, _dax):
            chamadas.append(conn)
            if conn == script.CONN_VENDA:
                raise RuntimeError("campo não encontrado")
            return [{"ok": True}]

        script.query_ssas = fake_query
        script._FONTE_VENDAS_ATIVA = None
        resultado = script.query_ssas_vendas(None, "EVALUATE ROW()")
        segunda = script.query_ssas_vendas(None, "EVALUATE ROW()")

        self.assertEqual(resultado, [{"ok": True}])
        self.assertEqual(segunda, [{"ok": True}])
        self.assertEqual(
            chamadas,
            [script.CONN_VENDA, script.CONN_ESTOQUE, script.CONN_ESTOQUE],
        )
        self.assertEqual(script._FONTE_VENDAS_ATIVA, "estoque")

    def test_janela_padrao_consulta_tres_meses_completos(self):
        self.assertEqual(
            script.meses_completos(datetime.date(2026, 11, 17), 3),
            [(2026, 8), (2026, 9), (2026, 10)],
        )

    def test_valor_ausente_nao_vira_zero_confirmado(self):
        resultado = script.resumir_vendas_totais_por_mes(
            {
                "PROD1": {(2026, 1): None},
                "PROD2": {(2026, 1): None},
                "PROD3": {(2026, 2): 0},
            },
            [(2026, 1), (2026, 2)],
        )
        self.assertIsNone(resultado[0]["vendas"])
        self.assertEqual(resultado[1]["vendas"], 0)


if __name__ == "__main__":
    unittest.main()
