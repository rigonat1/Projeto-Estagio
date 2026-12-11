# -*- coding: utf-8 -*-
"""Testes do comparativo de vendas das outras lojas Menil."""

import datetime
import sys
import unittest
from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parents[1]
SRC_DIR = PROJECT_DIR / "src"
sys.path.insert(0, str(SRC_DIR))
sys.path.insert(0, str(PROJECT_DIR))

import extrator_newparts as script


class FakeCache:
    def __init__(self, dados=None):
        self.dados = dados
        self.salvos = []
        self.consultas = []

    def obter(self, chave, validade_dias=None):
        self.consultas.append((chave, validade_dias))
        return self.dados

    def salvar(self, chave, dados):
        self.salvos.append((chave, dados))


class TestLojasMenilVendas(unittest.TestCase):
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

    def test_periodos_moveis_terminam_no_mes_anterior_ao_snapshot(self):
        periodos = script.periodos_vendas_moveis(datetime.date(2026, 12, 2))
        self.assertEqual(periodos[0]["mes"], "2025-12")
        self.assertEqual(periodos[0]["campo"], "MovimentoVendaDEZ")
        self.assertEqual(periodos[1]["mes"], "2026-01")
        self.assertEqual(periodos[-1]["mes"], "2026-11")
        self.assertEqual(periodos[-1]["campo"], "MovimentoVendaNOV")

        janeiro = script.periodos_vendas_moveis(datetime.date(2026, 1, 19))
        self.assertEqual(janeiro[0]["mes"], "2025-01")
        self.assertEqual(janeiro[-1]["mes"], "2025-12")
        self.assertEqual(janeiro[-1]["campo"], "MovimentoVendaDEZ")

    def test_agrega_vendas_por_loja_e_item(self):
        capturado = {}

        def fake_query(_p, conn, dax):
            capturado["dax"] = dax
            return [
                {
                    "NM_APELIDO": "Menil.Campinas",
                    "CD_IDFORTBRAS": "ID1",
                    "CD_PRODUTO": "P1",
                    "CD_CURVA_CONTABIL": "A",
                    "qtd": 5,
                    "vlr": 100,
                    "cmv3m": 30,
                    "v_dez": 2,
                    "v_jan": 3,
                    "v_nov": 4,
                    "v_mes_atual": 1,
                },
                {
                    "NM_APELIDO": "Menil.Campinas",
                    "CD_IDFORTBRAS": "ID1",
                    "CD_PRODUTO": "P2",
                    "CD_CURVA_CONTABIL": "B",
                    "qtd": 3,
                    "vlr": 50,
                    "cmv3m": 10,
                    "v_dez": 1,
                    "v_nov": 2,
                    "v_mes_atual": 1,
                },
                {
                    "NM_APELIDO": "Menil.Cotia",
                    "CD_IDFORTBRAS": "ID1",
                    "CD_PRODUTO": "P1",
                    "qtd": 99,
                    "v_nov": 99,
                },
                {
                    "NM_APELIDO": "Outra Rede",
                    "CD_IDFORTBRAS": "ID1",
                    "CD_PRODUTO": "P1",
                    "v_nov": 77,
                },
            ]

        script.query_ssas = fake_query
        resultado = script.buscar_estoque_outras_lojas_menil(
            None,
            datetime.date(2026, 12, 2),
            ids_interesse=["ID1"],
            usar_cache=False,
        )

        self.assertIn(
            'TREATAS({"ID1"}, DIM_PRODUTOS[CD_IDFORTBRAS])',
            capturado["dax"],
        )
        self.assertIn("FAT_ESTOQUE_RUPTURA[MovimentoVendaJAN]", capturado["dax"])
        self.assertIn("FAT_ESTOQUE_RUPTURA[MovimentoVendaDEZ]", capturado["dax"])
        self.assertIn("FAT_ESTOQUE_RUPTURA[MovimentoVendaMESATUAL]", capturado["dax"])

        self.assertEqual(list(resultado), ["ID1"])
        self.assertEqual(len(resultado["ID1"]), 1)
        loja = resultado["ID1"][0]
        self.assertEqual(loja["loja"], "Menil.Campinas")
        self.assertEqual(loja["estoque"], 8)
        self.assertEqual(loja["vendasMensais"][0], 3)      # dez/2025: 2 + 1
        self.assertEqual(loja["vendasMensais"][-1], 6)     # nov/2026: 4 + 2
        self.assertEqual(loja["vendas12m"], 12)
        self.assertEqual(loja["vendas3m"], 6)
        self.assertEqual(loja["mesesComVenda"], 3)
        self.assertEqual(loja["ultimaVenda"], "2026-11")
        self.assertEqual(loja["vendasMesAtual"], 2)

    def test_cache_evita_nova_consulta(self):
        dados = {"ID1": [{"loja": "Menil.Campinas", "vendas12m": 4}]}
        fake_cache = FakeCache(dados=dados)
        chamadas = []

        def fake_query(*_args):
            chamadas.append(1)
            return []

        script.query_ssas = fake_query
        resultado = script.buscar_estoque_outras_lojas_menil(
            None,
            datetime.date(2026, 12, 2),
            ids_interesse=["ID1"],
            cache=fake_cache,
            usar_cache=True,
        )

        self.assertEqual(resultado, dados)
        self.assertEqual(chamadas, [])
        self.assertEqual(fake_cache.salvos, [])
        self.assertEqual(fake_cache.consultas[0][1], script.CACHE_VALIDADE_LOJAS_DIAS)

    def test_cache_incompleto_e_gravado_apos_consulta(self):
        fake_cache = FakeCache(dados=None)
        script.query_ssas = lambda *_args: [{
            "NM_APELIDO": "Menil.Campinas",
            "CD_IDFORTBRAS": "ID1",
            "CD_PRODUTO": "P1",
            "CD_CURVA_CONTABIL": "A",
            "qtd": 1,
            "vlr": 10,
            "cmv3m": 1,
            "v_nov": 2,
        }]

        resultado = script.buscar_estoque_outras_lojas_menil(
            None,
            datetime.date(2026, 12, 2),
            ids_interesse=["ID1"],
            cache=fake_cache,
            usar_cache=True,
        )

        self.assertEqual(resultado["ID1"][0]["vendas3m"], 2)
        self.assertEqual(len(fake_cache.salvos), 1)
        chave, dados = fake_cache.salvos[0]
        self.assertIn("lojas_menil:v1", chave)
        self.assertEqual(dados, resultado)

    def test_cache_forcado_ignora_dados_existentes(self):
        fake_cache = FakeCache(dados={"ID1": [{"loja": "Cache antigo"}]})
        script.query_ssas = lambda *_args: []

        resultado = script.buscar_estoque_outras_lojas_menil(
            None,
            datetime.date(2026, 12, 2),
            ids_interesse=["ID1"],
            cache=fake_cache,
            usar_cache=True,
            forcar_atualizacao=True,
        )

        self.assertEqual(resultado, {})
        self.assertEqual(fake_cache.consultas, [])
        self.assertEqual(len(fake_cache.salvos), 1)


if __name__ == "__main__":
    unittest.main()
