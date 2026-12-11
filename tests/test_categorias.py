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


_PRODUTOS = {
    "A": {"CD_IDFORTBRAS": "A", "ID_GESTOR_COMPRAS": "10",
          "DS_CATEGORIA": "PRODUTO A", "linhas": 1},
    "B": {"CD_IDFORTBRAS": "B", "ID_GESTOR_COMPRAS": "20",
          "DS_CATEGORIA": "PRODUTO B", "linhas": 1},
    "C": {"CD_IDFORTBRAS": "C", "ID_GESTOR_COMPRAS": "99",
          "DS_CATEGORIA": "N/A", "linhas": 1},
}


def _fake_query(dax):
    """Simula as duas consultas de categoria feitas pelo extrator."""
    if "DIM_GESTOR_COMPRAS[ID_GESTOR_COMPRAS]" in dax:
        return [
            {"ID_GESTOR_COMPRAS": "10", "DS_CATEGORIA": "MOTOR", "linhas": 5},
            {"ID_GESTOR_COMPRAS": "20", "DS_CATEGORIA": "N/A", "linhas": 5},
        ]
    if "DIM_PRODUTOS[CD_IDFORTBRAS]" in dax:
        ids = re.findall(r'"([^"]+)"', dax)
        return [_PRODUTOS[i] for i in ids if i in _PRODUTOS]
    return []


class TestCategorias(unittest.TestCase):
    def setUp(self):
        self.original_query = script.query_ssas
        self.chamadas = []

        def fake_query(_p, _conn, dax):
            self.chamadas.append(dax)
            return _fake_query(dax)

        script.query_ssas = fake_query

    def tearDown(self):
        script.query_ssas = self.original_query

    def test_categoria_valida_descarta_placeholders(self):
        self.assertEqual(script._categoria_valida("MOTOR"), "MOTOR")
        self.assertEqual(script._categoria_valida("  Freio  "), "Freio")
        for invalido in ("", None, "N/A", "na", "-1", "SEM CATEGORIA"):
            self.assertEqual(script._categoria_valida(invalido), "")

    def test_mapeia_gestor_com_fallback_para_produto(self):
        resultado = script.buscar_categorias(
            None, ["A", "B", "C"], cache=None, usar_cache=False
        )
        self.assertEqual(resultado["A"], "MOTOR")
        self.assertEqual(resultado["B"], "PRODUTO B")
        self.assertEqual(resultado["C"], "Sem categoria")

    def test_consulta_usa_ds_categoria_do_gestor_de_compras(self):
        script.buscar_categorias(None, ["A"], cache=None, usar_cache=False)
        consulta_gestor = [d for d in self.chamadas if "DIM_GESTOR_COMPRAS" in d]
        self.assertTrue(consulta_gestor)
        self.assertIn("DIM_GESTOR_COMPRAS[DS_CATEGORIA]", consulta_gestor[0])

    def test_cache_evita_reconsulta_e_forcar_atualizacao_reconsulta(self):
        with tempfile.TemporaryDirectory() as pasta:
            cache = CacheLocal(
                caminho=Path(pasta) / "teste.sqlite3",
                validade_dias=7,
            )
            primeira = script.buscar_categorias(
                None, ["A", "B", "C"], cache=cache, usar_cache=True
            )
            total_apos_primeira = len(self.chamadas)
            self.assertGreater(total_apos_primeira, 0)

            segunda = script.buscar_categorias(
                None, ["A", "B", "C"], cache=cache, usar_cache=True
            )
            self.assertEqual(segunda, primeira)
            self.assertEqual(len(self.chamadas), total_apos_primeira)

            terceira = script.buscar_categorias(
                None, ["A", "B", "C"], cache=cache, usar_cache=True,
                forcar_atualizacao=True,
            )
            self.assertEqual(terceira, primeira)
            self.assertGreater(len(self.chamadas), total_apos_primeira)

    def test_cache_incompleto_consulta_somente_ids_novos(self):
        with tempfile.TemporaryDirectory() as pasta:
            cache = CacheLocal(
                caminho=Path(pasta) / "teste.sqlite3",
                validade_dias=7,
            )
            script.buscar_categorias(
                None, ["A", "B"], cache=cache, usar_cache=True
            )
            self.chamadas.clear()

            resultado = script.buscar_categorias(
                None, ["A", "B", "C"], cache=cache, usar_cache=True
            )
            self.assertEqual(resultado["A"], "MOTOR")
            self.assertEqual(resultado["B"], "PRODUTO B")
            self.assertEqual(resultado["C"], "Sem categoria")

            consultas_produto = [
                d for d in self.chamadas if "DIM_PRODUTOS[CD_IDFORTBRAS]" in d
            ]
            self.assertEqual(len(consultas_produto), 1)
            self.assertIn('"C"', consultas_produto[0])
            self.assertNotIn('"A"', consultas_produto[0])
            self.assertNotIn('"B"', consultas_produto[0])

            # Também não deve reconsultar A/B no cache já atualizado.
            self.chamadas.clear()
            script.buscar_categorias(
                None, ["A", "B", "C"], cache=cache, usar_cache=True
            )
            self.assertEqual(self.chamadas, [])


if __name__ == "__main__":
    unittest.main()
