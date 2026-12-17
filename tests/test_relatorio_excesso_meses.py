import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

import relatorio_excesso_meses as rel


class TestNormalizacaoMes(unittest.TestCase):
    def test_ano_mes_numerico_e_texto(self):
        self.assertEqual(rel.ano_mes(202612), (2026, 12))
        self.assertEqual(rel.ano_mes("2026-04"), (2026, 4))
        self.assertEqual(rel.ano_mes("202601"), (2026, 1))
        self.assertIsNone(rel.ano_mes(None))
        self.assertIsNone(rel.ano_mes("abc"))


class TestExcessoPorMes(unittest.TestCase):
    def test_mesma_conta_do_dashboard(self):
        # 24,68 - 120 * (8,2267 / 30) = -8,23 -> limitado a zero
        self.assertEqual(rel.excesso_mes(24.68, 8.2267, 120), 0.0)
        # 103,22 - 120 * (20 / 30) = 23,22
        self.assertAlmostEqual(rel.excesso_mes(103.22, 20, 120), 23.22, places=2)

    def test_sem_cmv_considera_apenas_estoque_positivo(self):
        self.assertEqual(rel.excesso_mes(0, 30, 120), 0.0)
        self.assertEqual(rel.excesso_mes(103.22, 0, 120), 103.22)


class TestSequenciaContínua(unittest.TestCase):
    def setUp(self):
        self.meses = [(2026, m) for m in range(1, 13)]

    def historico(self, valores):
        cid = "FO0000329639"
        historico = {}
        for mes, valor in zip(self.meses, valores):
            historico[mes] = {
                cid: {"codigo": "0749079", "estoque": valor, "cmv": 30, "qtd": 1}
            }
        return historico, cid

    def test_sequencia_que_termina_no_ultimo_mes(self):
        historico, cid = self.historico([0] * 8 + [200] * 4)
        seq = rel.meses_em_excesso(cid, historico, self.meses, 120)
        self.assertEqual(seq, [(2026, 9), (2026, 10), (2026, 11), (2026, 12)])

    def test_quebra_no_ultimo_mes_zera_a_sequencia(self):
        historico, cid = self.historico([200] * 11 + [0])
        self.assertEqual(rel.meses_em_excesso(cid, historico, self.meses, 120), [])

    def test_sem_dado_no_mes_corrente_nao_ha_confirmacao(self):
        historico, cid = self.historico([200] * 12)
        del historico[(2026, 12)]
        self.assertEqual(rel.meses_em_excesso(cid, historico, self.meses, 120), [])


class TestCabecalhoComMeses(unittest.TestCase):
    def test_meses_rotulos(self):
        self.assertEqual(rel.rotulo((2026, 1)), "2026-01")
        self.assertEqual(rel.rotulo((2026, 12)), "2026-12")


if __name__ == "__main__":
    unittest.main()
