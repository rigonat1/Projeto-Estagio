import sys
import tempfile
import unittest
import datetime
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

PROJECT_DIR = Path(__file__).resolve().parents[1]
SRC_DIR = PROJECT_DIR / "src"
sys.path.insert(0, str(SRC_DIR))
sys.path.insert(0, str(PROJECT_DIR))

import extrator_newparts as script


HEADERS = [
    "CÓD", "LINHA/GRUPO", "REFERÊNCIA", "ID_FORTBRAS",
    "PRE.CUS", "PREVE4", "pvd com 20%",
]


class TestReferenciaBasePrecosMenil(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.xlsx_path = Path(self.temp.name) / "base_precos_menil_teste.xlsx"
        self._criar_xlsx(self.xlsx_path, [
            ["1168365", "ADITIVO RADIADOR", "NPD1004P DUP", "FO0000000001", 8.01, 21.50, 17.20],
            ["1168366", "FREIO", "TESTE-02", "FO0000000002", 10.00, 50.00, 40.00],
            ["1189444", "FREIO", "PRECO-ZERO", "FO0000000003", 12.34, 0.00, 0.00],
            ["00123", "LINHA TESTE", "CODIGO COM ZERO", "FO0000000004", 5.00, 20.00, 16.00],
            ["1168367", "DUPLICADO", "DUP-1", "FO0000000005", 10.00, 30.00, 24.00],
            ["1168367", "DUPLICADO", "DUP-2", "FO0000000005", 11.00, 35.00, 28.00],
        ])
        self.precos, self.duplicados, self.stats = script.carregar_precos_referencia(str(self.xlsx_path))

    def tearDown(self):
        self.temp.cleanup()

    @staticmethod
    def _criar_xlsx(caminho, registros):
        wb = Workbook()
        ws = wb.active
        ws.title = "Planilha1"
        ws.append([None] * len(HEADERS))
        ws.append(HEADERS)
        for linha in registros:
            ws.append(linha)
        ws["A6"].number_format = "@"
        wb.save(caminho)
        wb.close()

    def test_le_cabecalhos_por_nome_e_junta_por_id_fortbras(self):
        self.assertEqual(self.stats["aba"], "Planilha1")
        self.assertEqual(self.stats["codigos_duplicados"], 1)
        self.assertIn("FO0000000001", self.precos)
        self.assertNotIn("FO0000000005", self.precos)
        self.assertIn("FO0000000005", self.duplicados)
        self.assertEqual(self.stats["chave_juncao"], "ID_FORTBRAS (coluna BU da planilha)")

    def test_calcula_desconto_lucro_e_margem_sobre_preco_liquido_bh(self):
        r = self.precos["FO0000000001"]
        self.assertAlmostEqual(r["custo"], 8.01, places=2)
        self.assertAlmostEqual(r["preco_cheio"], 21.50, places=2)
        self.assertAlmostEqual(r["desconto"], 0.20, places=5)
        self.assertAlmostEqual(r["preco_liquido"], 17.20, places=2)
        self.assertAlmostEqual(r["lucro"], 9.19, places=5)
        self.assertAlmostEqual(r["margem_pct"], (17.20 - 8.01) / 17.20 * 100, places=5)
        self.assertAlmostEqual(r["margem"], (17.20 - 8.01) / 17.20, places=5)

    def test_linha_sem_preco_valido_fica_marcada_para_fallback(self):
        self.assertIn("FO0000000003", self.precos)
        self.assertFalse(self.precos["FO0000000003"]["linha_valida"])

    def test_codigo_erp_com_zero_a_esquerda_e_preservado_para_exibicao(self):
        self.assertIn("FO0000000004", self.precos)
        self.assertEqual(self.precos["FO0000000004"]["codigo"], "00123")

    def test_base_real_anexada_e_lida_pelo_extrator(self):
        arquivo = Path(script.PLANILHA_REFERENCIA)
        precos, duplicados, stats = script.carregar_precos_referencia(str(arquivo))
        self.assertTrue(stats["base_disponivel"])
        self.assertEqual(stats["arquivo"], "Base de preços - Menil.xlsx")
        self.assertEqual(stats["linhas_base"], 4031)
        self.assertGreater(stats["codigos_unicos_validos"], 4000)
        self.assertIn("FO0002238164", precos)
        r = precos["FO0002238164"]
        self.assertEqual(r["codigo"], "1106589")
        self.assertEqual(r["custo"], 11.36)
        self.assertEqual(r["preco_cheio"], 36.00)
        self.assertAlmostEqual(r["preco_liquido"], 28.80, places=2)
        self.assertAlmostEqual(r["margem"], (28.80 - 11.36) / 28.80, places=5)


class TestPrioridadeEFallbackPricing(unittest.TestCase):
    def setUp(self):
        self.ref = {
            "FO000123": {
                "codigo": "000123", "custo": 10.0, "preco_cheio": 25.0,
                "preco_liquido": 20.0, "desconto": 0.20, "lucro": 10.0,
                "margem": 0.50, "deducoes_impliticas": 0.0, "linha_valida": True,
            }
        }

    def test_base_tem_prioridade_sobre_valores_do_ssas(self):
        r = script.montar_dados_preco("FO000123", 99.0, 199.0, self.ref, set())
        self.assertEqual(r["fontePricing"], "BASE_PRECOS_MENIL")
        self.assertTrue(r["precoEncontradoPlanilha"])
        self.assertFalse(r["precoEncontradoBanco"])
        self.assertEqual(r["preco"], 25.0)
        self.assertEqual(r["precoLiquidoReferencia"], 20.0)
        self.assertEqual(r["custo"], 10.0)
        self.assertAlmostEqual(r["margemReferencia"], 0.50, places=5)

    def test_id_ausente_usa_preco_e_custo_do_ssas(self):
        r = script.montar_dados_preco("NAO-EXISTE", 12.34, 99.99, {}, set())
        self.assertEqual(r["fontePricing"], "BANCO_DADOS")
        self.assertTrue(r["precoEncontradoBanco"])
        self.assertTrue(r["custoEncontradoBanco"])
        self.assertEqual(r["preco"], 99.99)
        self.assertAlmostEqual(r["precoLiquidoReferencia"], 79.99, places=2)
        self.assertEqual(r["custo"], 12.34)

    def test_id_duplicado_dispara_fallback(self):
        r = script.montar_dados_preco("FO000123", 10.0, 40.0, self.ref, {"FO000123"})
        self.assertEqual(r["fontePricing"], "BANCO_DADOS")
        self.assertIn("CODIGO_DUPLICADO_NA_BASE_PRECOS_MENIL", r["precoReferenciaStatus"])
        self.assertEqual(r["preco"], 40.0)

    def test_valor_invalido_dispara_fallback(self):
        ref = {"FO000125": {"linha_valida": False}}
        r = script.montar_dados_preco("FO000125", 8.0, 22.0, ref, set())
        self.assertEqual(r["fontePricing"], "BANCO_DADOS")
        self.assertIn("VALORES_INVALIDOS_NA_BASE_PRECOS_MENIL", r["precoReferenciaStatus"])

    def test_sem_dados_nas_duas_fontes_fica_sem_fonte(self):
        r = script.montar_dados_preco("NAO-EXISTE", None, None, {}, set())
        self.assertEqual(r["fontePricing"], "SEM_FONTE")
        self.assertIsNone(r["preco"])
        self.assertIsNone(r["custo"])
        self.assertTrue(r["precoReferenciaStatus"].endswith("SEM_DADOS_NO_SSAS"))

    def test_id_com_zero_esquerda_nao_corresponde_sem_zero(self):
        r = script.montar_dados_preco("FO0000123", 10.0, 30.0, self.ref, set())
        self.assertFalse(r["precoEncontradoPlanilha"])
        self.assertEqual(r["fontePricing"], "BANCO_DADOS")
        self.assertEqual(r["preco"], 30.0)

    def test_consulta_ssas_fica_filtrada_por_ids_fallback(self):
        retorno = [{"CD_IDFORTBRAS": "90001", "VL_PRECO_BRUTO": 72.50}]
        with patch.object(script, "query_ssas", return_value=retorno) as consulta:
            resultado = script.buscar_atributo_opcional(
                None, "VL_PRECO_BRUTO", datetime.date(2026, 11, 24), codigos=["90001", "90002"]
            )
        self.assertEqual(resultado, {"90001": 72.50})
        self.assertEqual(consulta.call_count, 1)
        dax = consulta.call_args.args[2]
        self.assertIn('TREATAS({"90001","90002"}, DIM_PRODUTOS[CD_IDFORTBRAS])', dax)

    def test_ssas_nao_e_consultado_quando_nao_ha_fallback(self):
        with patch.object(script, "query_ssas") as consulta:
            resultado = script.buscar_atributo_opcional(
                None, "VL_PRECO_BRUTO", datetime.date(2026, 11, 24), codigos=[]
            )
        self.assertEqual(resultado, {})
        consulta.assert_not_called()

    def test_nao_escolhe_preco_arbitrario_quando_ssas_retorna_duplicidade(self):
        with patch.object(script, "query_ssas", return_value=[
            {"CD_IDFORTBRAS": "90001", "VL_PRECO_BRUTO": 72.50},
            {"CD_IDFORTBRAS": "90001", "VL_PRECO_BRUTO": 75.00},
        ]):
            resultado = script.buscar_atributo_opcional(
                None, "VL_PRECO_BRUTO", datetime.date(2026, 11, 24), codigos=["90001"]
            )
        self.assertNotIn("90001", resultado)


if __name__ == "__main__":
    unittest.main()
