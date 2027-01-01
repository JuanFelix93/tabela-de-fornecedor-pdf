"""python -m unittest test_conferencia      (sem IA)

Estraga de propósito uma leitura certa dos documentos inventados. Em todos os casos, alguém tem que ser avisado.
"""
import copy
import tempfile
import unittest
from pathlib import Path

import cenarios
import ler_tabela as t
from test_gatilho import ia_que_le


def achar(linhas, codigo, acabamento):
    return next(l for l in linhas if (l["codigo"], l["acabamento"]) == (codigo, acabamento))


def troca(a, b):
    def f(linhas):
        x, y = achar(linhas, *a), achar(linhas, *b)
        x["preco_impresso"], y["preco_impresso"] = y["preco_impresso"], x["preco_impresso"]
    return f


class ErroPlantado(unittest.TestCase):
    CASOS = {
        "coluna trocada": troca(("VRD-16", "Linho"), ("VRD-16", "Veludo")),
        "linha trocada": troca(("VRD-16", "Couro"), ("VRD-20", "Couro")),
        "página trocada": troca(("VRD-24", "Linho"), ("DUN-01", "Linho")),
        "preço inventado": lambda l: achar(l, "DUN-01", "Couro").update(preco_impresso="3.999,00"),
        "um número errado": lambda l: achar(l, "VRD-20", "Veludo").update(preco_impresso="5.940,00"),
        "preço esquecido": lambda l: l.remove(achar(l, "DUN-02", "Linho")),
        "produto inteiro esquecido": lambda l: [l.remove(x) for x in [x for x in l if x["codigo"] == "VRD-24"]],
        "correção inventada": lambda l: achar(l, "VRD-16", "Linho").update(preco_corrigido="4.210,00", aviso="?"),
        "data inventada": lambda l: achar(l, "VRD-16", "Linho").update(vale_ate="2027-05-10", aviso="?"),
    }

    @classmethod
    def setUpClass(cls):
        pasta = tempfile.TemporaryDirectory()
        cls.addClassCleanup(pasta.cleanup)
        cls.pdf = Path(pasta.name, "junto.pdf")
        cls.pdf.write_bytes(cenarios.juntar(cenarios.PARTE_1, cenarios.PARTE_2))
        cls.certa = ia_que_le(cls.pdf, [])

    def test_leitura_certa_nao_incomoda_ninguem(self):
        self.assertEqual({n["situacao"] for n in t.conferir(self.pdf, self.certa)}, {"Aprovado"})

    def test_nenhum_erro_passa_calado(self):
        for nome, estraga in self.CASOS.items():
            with self.subTest(nome):
                leitura = copy.deepcopy(self.certa)
                estraga(leitura["linhas"])
                self.assertTrue([m for n in t.conferir(self.pdf, leitura) for m in n["motivos"]])

    def test_digito_a_mais_fica_bloqueado(self):
        pdf = self.pdf.with_name("errado.pdf")
        pdf.write_bytes(cenarios.tabela("Lista 1", cenarios.VALE, {("VRD-20", "Sofá Vereda", "2,00 m"): (4780, 54900, 9140)}))
        linha = [n for n in t.conferir(pdf, ia_que_le(pdf, [])) if n["acabamento"] == "Veludo"][0]
        self.assertEqual((linha["preco"], linha["situacao"]), (None, "Bloqueado"))
        self.assertIn("R$ 5.490,00", linha["motivos"][0])


if __name__ == "__main__":
    unittest.main()
