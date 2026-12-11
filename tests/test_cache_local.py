import datetime
import re
import sys
import tempfile
import unittest
from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parents[1]
SRC_DIR = PROJECT_DIR / "src"
sys.path.insert(0, str(SRC_DIR))
sys.path.insert(0, str(PROJECT_DIR))

from cache_local import CacheLocal
import extrator_newparts as script


class TestCacheLocal(unittest.TestCase):
    def test_grava_le_e_expira(self):
        with tempfile.TemporaryDirectory() as pasta:
            caminho = Path(pasta) / "teste.sqlite3"
            cache = CacheLocal(caminho=caminho, validade_dias=7)

            cache.salvar("mes:2026-01", [{"produto": "001", "qtd": 12}])
            self.assertEqual(
                cache.obter("mes:2026-01"),
                [{"produto": "001", "qtd": 12}],
            )
            self.assertEqual(cache.estatisticas(), {"chaves": 1, "registros": 1})

            cache_zero = CacheLocal(caminho=caminho, validade_dias=0)
            self.assertIsNone(cache_zero.obter("mes:2026-01"))

    def test_validade_especifica_por_chave(self):
        with tempfile.TemporaryDirectory() as pasta:
            cache = CacheLocal(
                caminho=Path(pasta) / "teste.sqlite3",
                validade_dias=0,
            )
            cache.salvar("categorias", {"A": "MOTOR"})
            # validade padrão zero invalida, mas a validade informada na
            # consulta permite reutilizar mapeamentos de longa duração.
            self.assertIsNone(cache.obter("categorias"))
            self.assertEqual(
                cache.obter("categorias", validade_dias=30),
                {"A": "MOTOR"},
            )

    def test_cache_preserva_resultado_vazio(self):
        with tempfile.TemporaryDirectory() as pasta:
            cache = CacheLocal(
                caminho=Path(pasta) / "teste.sqlite3",
                validade_dias=7,
            )
            cache.salvar("mes:sem-registros", [])
            self.assertEqual(cache.obter("mes:sem-registros"), [])

    def test_busca_meses_completos_no_cache_e_mes_corrente_no_ssas(self):
        with tempfile.TemporaryDirectory() as pasta:
            cache = CacheLocal(
                caminho=Path(pasta) / "teste.sqlite3",
                validade_dias=7,
            )
            chamadas = []
            dados_por_mes = {
                (2026, 1): [
                    {"CD_IDFORTBRAS": "ID1", "CD_PRODUTO": "001",
                     "DATA": datetime.date(2026, 1, 10), "v_mes_atual": 3},
                    {"CD_IDFORTBRAS": "ID1", "CD_PRODUTO": "001",
                     "DATA": datetime.date(2026, 1, 30), "v_mes_atual": 7},
                ],
                (2026, 2): [
                    {"CD_IDFORTBRAS": "ID1", "CD_PRODUTO": "001",
                     "DATA": datetime.date(2026, 2, 26), "v_mes_atual": 5},
                ],
                (2026, 3): [
                    {"CD_IDFORTBRAS": "ID1", "CD_PRODUTO": "001",
                     "DATA": datetime.date(2026, 3, 19), "v_mes_atual": 9},
                ],
            }

            original_query = script.query_ssas
            original_marca = script.MARCA
            original_loja = script.LOJA
            try:
                script.MARCA = "Newparts"
                script.LOJA = "Menil.Cotia"

                def fake_query(_p, _conn, dax):
                    chamadas.append(dax)
                    match = re.search(
                        r"DIM_CALENDARIO\[DATA\]\s*>=\s*DATE\(\s*(\d+),\s*(\d+),\s*(\d+)\s*\)",
                        dax,
                    )
                    self.assertIsNotNone(match)
                    self.assertIn("GENERATE(", dax)
                    self.assertIn("CALCULATETABLE(", dax)
                    self.assertIn("MAX(DIM_CALENDARIO[DATA])", dax)
                    self.assertNotIn("        DIM_CALENDARIO[DATA],", dax)
                    self.assertIn("SUMMARIZECOLUMNS(", dax)
                    periodo = (int(match.group(1)), int(match.group(2)))
                    return dados_por_mes[periodo]

                script.query_ssas = fake_query
                snap = datetime.date(2026, 3, 19)
                meses = [(2026, 1), (2026, 2)]

                primeira = script.buscar_vendas(
                    None, snap, meses, cache=cache, usar_cache=True
                )
                self.assertEqual(len(chamadas), 3)  # Jan, Fev e Mar parcial
                self.assertEqual(primeira[0]["ID1"][(2026, 1)], 7)
                self.assertEqual(primeira[0]["ID1"][(2026, 2)], 5)
                self.assertEqual(primeira[0]["ID1"][(2026, 3)], 9)

                segunda = script.buscar_vendas(
                    None, snap, meses, cache=cache, usar_cache=True
                )
                # Jan/Fev vêm do cache consolidado e o mês parcial (Mar) do
                # cache genérico da consulta, ambos com a data do snapshot
                # na chave: nenhuma nova consulta ao SSAS.
                self.assertEqual(len(chamadas), 3)
                self.assertEqual(primeira, segunda)
                self.assertEqual(cache.estatisticas()["chaves"], 3)
            finally:
                script.query_ssas = original_query
                script.MARCA = original_marca
                script.LOJA = original_loja


if __name__ == "__main__":
    unittest.main()
