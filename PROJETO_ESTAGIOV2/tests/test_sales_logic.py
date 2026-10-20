import datetime
import sys
import unittest
from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_DIR))

import script_extrator_newparts_v3 as script


class TestVendasSnapshot(unittest.TestCase):
    def setUp(self):
        self.original_query = script.query_ssas
        self.original_marca = script.MARCA
        self.original_loja = script.LOJA
        script.MARCA = "Newparts"
        script.LOJA = "Menil.Cotia"

    def tearDown(self):
        script.query_ssas = self.original_query
        script.MARCA = self.original_marca
        script.LOJA = self.original_loja

    def test_totais_d1_e_comparacao_outubro(self):
        esperado = {
            "v_jan": 433, "v_fev": 309, "v_mar": 353, "v_abr": 223,
            "v_mai": 189, "v_jun": 269, "v_jul": 220, "v_ago": 208,
            "v_set": 221, "v_out": 373, "v_nov": 282, "v_dez": 334,
            "v_mes_atual": 94,
        }
        esperado["registros"] = 80
        capturado = {}

        def fake_query(_p, conn, dax):
            capturado["conn"] = conn
            capturado["dax"] = dax
            return [esperado]

        script.query_ssas = fake_query
        snap = datetime.date(2026, 10, 19)
        resultado = script.buscar_totais_vendas_snapshot(None, snap)

        valores = [item["vendas"] for item in resultado["vendas_mensais_ano_anterior"]]
        self.assertEqual(
            valores,
            [433, 309, 353, 223, 189, 269, 220, 208, 221, 373, 282, 334],
        )
        self.assertIn("DATE(2026,10,19)", capturado["dax"])
        self.assertIn("DIM_Empresa[NM_APELIDO]", capturado["dax"])
        self.assertIn("DIM_MARCA_PRODUTO[DS_MARCA]", capturado["dax"])
        self.assertIn("FAT_ESTOQUE_RUPTURA[MovimentoVendaMESATUAL]", capturado["dax"])

        self.assertEqual(resultado["vendas_mensais_ano_anterior"][0]["mes"], "2025-01")
        self.assertEqual(
            resultado["vendas_mensais_ano_anterior"][0]["campo"],
            "MovimentoVendaJAN",
        )

        comp = resultado["comparacao"]
        self.assertEqual(comp["mes_referencia"], "2026-10")
        self.assertEqual(comp["vendas_mes_atual"], 94)
        self.assertEqual(comp["vendas_mes_ano_anterior"], 373)
        self.assertEqual(comp["diferenca_absoluta"], -279)
        self.assertEqual(comp["variacao_percentual"], -74.8)

    def test_snapshot_exige_data_exata_e_nao_faz_fallback(self):
        data_ref = datetime.date.today() - datetime.timedelta(days=1)

        script.query_ssas = lambda *_args: [{
            "DATA": data_ref,
            "registros": 1,
            "qtd": 0,
        }]
        self.assertEqual(script.buscar_snapshot(None), data_ref)

        data_anterior = data_ref - datetime.timedelta(days=1)
        script.query_ssas = lambda *_args: [{
            "DATA": data_anterior,
            "registros": 10,
            "qtd": 100,
        }]
        with self.assertRaises(RuntimeError):
            script.buscar_snapshot(None)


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
