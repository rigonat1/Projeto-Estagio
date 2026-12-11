# -*- coding: utf-8 -*-
"""Testes do cache genérico das consultas ao SSAS.

Garante que repetir a execução no mesmo snapshot não volte a consultar o
banco de produção e que o cache pode ser forçado a atualizar.
"""

import datetime
import sys
import tempfile
import unittest
from contextlib import closing
from decimal import Decimal
from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parents[1]
SRC_DIR = PROJECT_DIR / "src"
sys.path.insert(0, str(SRC_DIR))
sys.path.insert(0, str(PROJECT_DIR))

from cache_local import CacheLocal
import extrator_newparts as script


class TestCacheConsultas(unittest.TestCase):
    def setUp(self):
        self.original_query = script.query_ssas
        self.original_marca = script.MARCA
        self.original_loja = script.LOJA
        script.MARCA = "Newparts"
        script.LOJA = "Menil.Cotia"
        self.pasta = tempfile.TemporaryDirectory()
        self.cache = CacheLocal(
            caminho=Path(self.pasta.name) / "teste.sqlite3",
            validade_dias=7,
        )
        script.configurar_cache_consultas(
            self.cache, usar_cache=True, forcar_atualizacao=False
        )

    def tearDown(self):
        script.query_ssas = self.original_query
        script.MARCA = self.original_marca
        script.LOJA = self.original_loja
        script.configurar_cache_consultas(None, usar_cache=False)
        self.pasta.cleanup()

    def test_repeticao_usa_sqlite_sem_consultar_novamente(self):
        chamadas = []

        def fake_query(_p, _conn, dax):
            chamadas.append(dax)
            return [{"CD_IDFORTBRAS": "ID1", "qtd": 5}]

        script.query_ssas = fake_query

        primeira = script.consultar_ssas_cacheado(
            None, "conn", "EVALUATE ROW()", rotulo="teste"
        )
        segunda = script.consultar_ssas_cacheado(
            None, "conn", "EVALUATE ROW()", rotulo="teste"
        )

        self.assertEqual(primeira, segunda)
        self.assertEqual(len(chamadas), 1)
        self.assertEqual(self.cache.estatisticas()["chaves"], 1)

    def test_forcar_atualizacao_ignora_cache(self):
        chamadas = []

        def fake_query(_p, _conn, _dax):
            chamadas.append(1)
            return [{"valor": len(chamadas)}]

        script.query_ssas = fake_query

        script.consultar_ssas_cacheado(
            None, "conn", "EVALUATE ROW()", rotulo="teste"
        )
        com_forca = script.consultar_ssas_cacheado(
            None, "conn", "EVALUATE ROW()", rotulo="teste",
            forcar_atualizacao=True,
        )

        self.assertEqual(len(chamadas), 2)
        self.assertEqual(com_forca, [{"valor": 2}])

    def test_sem_cache_mantem_comportamento_original(self):
        script.configurar_cache_consultas(None, usar_cache=False)
        chamadas = []

        def fake_query(_p, _conn, _dax):
            chamadas.append(1)
            return [{"valor": 1}]

        script.query_ssas = fake_query
        for _ in range(3):
            script.consultar_ssas_cacheado(
                None, "conn", "EVALUATE ROW()", rotulo="teste"
            )

        self.assertEqual(len(chamadas), 3)
        self.assertEqual(self.cache.estatisticas()["chaves"], 0)

    def test_preserva_datas_e_decimais_no_cache(self):
        data = datetime.date(2026, 11, 23)
        script.query_ssas = lambda *_args: [
            {"DATA": data, "vlr": Decimal("123.45"), "qtd": Decimal("2")}
        ]

        script.consultar_ssas_cacheado(
            None, "conn", "EVALUATE ROW(1)", rotulo="datas"
        )
        lido = script.consultar_ssas_cacheado(
            None, "conn", "EVALUATE ROW(1)", rotulo="datas"
        )

        self.assertEqual(lido[0]["DATA"], data)
        self.assertEqual(lido[0]["vlr"], 123.45)
        self.assertEqual(lido[0]["qtd"], 2.0)

    def test_falha_na_gravacao_nao_interrompe_a_consulta(self):
        class CacheComFalha:
            def obter(self, *_args, **_kwargs):
                return None

            def salvar(self, *_args, **_kwargs):
                raise RuntimeError("disco cheio")

        script.configurar_cache_consultas(CacheComFalha(), usar_cache=True)
        script.query_ssas = lambda *_args: [{"valor": 7}]

        self.assertEqual(
            script.consultar_ssas_cacheado(
                None, "conn", "EVALUATE ROW()", rotulo="teste"
            ),
            [{"valor": 7}],
        )

    def test_buscar_estoque_reaproveita_resultado_no_mesmo_snapshot(self):
        chamadas = []
        snap = datetime.date(2026, 11, 23)

        def fake_query(_p, _conn, _dax):
            chamadas.append(1)
            return [{
                "CD_IDFORTBRAS": "ID1",
                "CD_PRODUTO": "P1",
                "DS_AGRUPADOR": "AGRUPADOR",
                "CD_CURVA_CONTABIL": "A",
                "vlr": 100.0,
                "qtd": 10.0,
                "portfolio": 5.0,
                "cmv3m": 20.0,
                "cmv12m": 80.0,
                "mdmotor": 1.5,
                "bloq": 0,
                "diasEstoque": 30,
            }]

        script.query_ssas = fake_query

        primeira = script.buscar_estoque(None, snap)
        segunda = script.buscar_estoque(None, snap)

        self.assertEqual(len(chamadas), 1)
        self.assertEqual(primeira, segunda)
        self.assertEqual(primeira["ID1"]["qtd"], 10.0)


class TestPurgarAntigos(unittest.TestCase):
    def test_remove_apenas_entradas_antigas(self):
        with tempfile.TemporaryDirectory() as pasta:
            cache = CacheLocal(
                caminho=Path(pasta) / "teste.sqlite3",
                validade_dias=7,
            )
            cache.salvar("nova", [{"ok": True}])

            # Simula uma entrada antiga gravada há 120 dias.
            antiga = (
                datetime.datetime.now() - datetime.timedelta(days=120)
            ).isoformat(timespec="seconds")
            with closing(cache._conectar()) as conn:
                with conn:
                    conn.execute(
                        "INSERT INTO cache_dados "
                        "(chave, dados_json, atualizado_em, quantidade_registros) "
                        "VALUES (?, ?, ?, ?)",
                        ("antiga", "[]", antiga, 0),
                    )

            removidas = cache.purgar_antigos(90)

            self.assertEqual(removidas, 1)
            self.assertEqual(cache.estatisticas()["chaves"], 1)
            self.assertIsNotNone(cache.obter("nova"))


if __name__ == "__main__":
    unittest.main()
