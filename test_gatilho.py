"""python -m unittest test_gatilho      (não chama a IA nem o Gmail: os documentos são os inventados de cenarios.py)"""
import base64
import contextlib
import io
import re
import subprocess
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

import pymupdf
from openpyxl import load_workbook

import cenarios
import gatilho
import ler_tabela

HORIZONTE = "Estofaria Horizonte"
# o que uma IA certa responderia: tipo, tabela, edição, ordem, se é reenvio
CERTO = {"parte 1.pdf": ("precos", 1, "2027/1", 1, "nao"), "parte 2.pdf": ("precos", 1, "2027/1", 2, "nao"), gatilho.EMAIL: ("correcao", 1, "2027/1", 0, "nao"),
         "foto.jpg": ("precos", 1, "2027/1", 2, "parte"), "revisada.pdf": ("precos", 1, "2027/1", 0, "inteira"), "seguinte.pdf": ("precos", 2, "2027/2", 0, "nao"),
         "seguinte revisada.pdf": ("precos", 2, "2027/2", 0, "inteira"), "boleto.pdf": ("outro", 0, "", 0, "nao")}
JUNHO, AGOSTO = date(2027, 6, 15), date(2027, 8, 15)  # antes e depois de a lista 2027/2 começar


def ia_que_separa(lote, c, saida):
    return [dict(zip(("tipo", "tabela", "edicao", "ordem", "reenvio"), CERTO[d["nome"]]), documento=d["numero"], fornecedor=HORIZONTE, motivo="está escrito no título") for d in lote]


def ia_que_le(pdf, avisos):
    """Lê as tabelas inventadas pela posição das palavras e aplica a correção do e-mail, como a IA faz."""
    linhas = []
    with pymupdf.open(pdf) as doc:
        for pag in doc:
            por_altura = {}
            for x0, _, _, y1, palavra, *_ in pag.get_text("words"):
                por_altura.setdefault(round(y1), []).append((x0, palavra))
            for palavras in por_altura.values():
                coluna = lambda de, ate: " ".join(p for x, p in palavras if de <= x < ate)
                if pag.number + 1 not in avisos and coluna(0, 129)[:3] in ("VRD", "DUN"):
                    for tecido, de in zip(cenarios.TECIDOS, (400, 500, 600)):
                        linhas.append(dict.fromkeys(ler_tabela.LINHA, "") | {"pagina": pag.number + 1, "codigo": coluna(0, 129), "produto": coluna(129, 279),
                                                                             "configuracao": coluna(279, 399), "acabamento": tecido, "preco_impresso": coluna(de, de + 99)})
        texto = " ".join(" ".join(doc[p - 1].get_text().split()) for p in avisos)
        achar = lambda palavra: "-".join(reversed(m[1].split("/"))) if (m := re.search(palavra + r" (\d\d/\d\d/\d{4})", " ".join(p.get_text() for p in doc))) else ""
        inicio, fim = achar("partir de"), achar("até")
    if "2.980,00" in texto:
        for l in linhas:
            if (l["codigo"], l["acabamento"], l["preco_impresso"]) == ("DUN-02", "Veludo", "2.890,00"):
                l.update(preco_corrigido="2.980,00", aviso="O preço certo é R$ 2.980,00.")
    return {"fornecedor": HORIZONTE, "tabela": "2027", "vigencia": inicio, "vigencia_fim": fim, "condicoes": [], "linhas": linhas, "modelo": "teste", "segundos": 0, "custo_usd": 0}


def com(**campos):
    """A mesma IA de mentira, com um campo trocado em toda resposta."""
    return lambda lote, c, saida: [r | campos for r in ia_que_separa(lote, c, saida)]


class Base(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.saida = Path(tmp.name)

    def chegou(self, *documentos, separa=ia_que_separa, le=ia_que_le, onde="e-mail"):
        """Uma olhada com estes documentos. Devolve o que o programa avisou."""
        aviso = io.StringIO()
        with contextlib.redirect_stdout(aviso):
            gatilho.rodada(lambda c: [(nome, onde, x if isinstance(x, bytes) else x.encode()) for nome, x in documentos], self.saida, le, separa)
        return aviso.getvalue()

    def tabela(self, i=0):
        return gatilho.abrir(self.saida)["tabelas"][i]

    def aba(self, nome, tabela=0):
        return self.ler(self.tabela(tabela)["planilha"], nome)

    def ler(self, arquivo, nome):
        wb = load_workbook(self.saida / arquivo)
        linhas = [list(r) for r in wb[nome].iter_rows(min_row=2, values_only=True)]
        wb.close()
        return linhas

    def preco(self, codigo, tecido, tabela=0):
        return [(r[4], r[5]) for r in self.aba("Preços", tabela) if r[0] == codigo and r[2].endswith(tecido)]

    def decidir(self, decisao, certo=None, tabela=0, so=""):
        arquivo = self.saida / self.tabela(tabela)["planilha"]
        wb = load_workbook(arquivo)
        for r in wb["Conferir"].iter_rows(min_row=2, max_col=7):
            if so in f"{r[0].value} {r[1].value}":
                r[5].value, r[6].value = decisao, certo
        wb.save(arquivo)

    def fechar(self, hoje=JUNHO):
        """({(código, variação): (preço, quem aprovou)}, o que falta decidir, o que não entrou)"""
        gatilho.fechar(self.saida, hoje)
        pronto = {(r[2], r[4], str(r[6])[:10]): (r[8], r[9]) for r in self.ler("para_o_sistema.xlsx", "Preços")}
        return pronto, self.ler("para_o_sistema.xlsx", "Falta decidir"), self.ler("para_o_sistema.xlsx", "Chegou e não entrou")


class Chegada(Base):
    def test_partes_e_correcao_em_emails_diferentes_viram_uma_planilha(self):
        self.chegou(("parte 2.pdf", cenarios.PARTE_2))  # a segunda parte chegou antes
        aviso = self.chegou(("parte 1.pdf", cenarios.PARTE_1), (gatilho.EMAIL, cenarios.CORRECAO))
        self.assertIn("versão 2", aviso)
        self.assertEqual(len(gatilho.abrir(self.saida)["tabelas"]), 1)
        linhas = self.aba("Preços")
        self.assertEqual([r[0] for r in linhas[:15:3]], ["VRD-16", "VRD-20", "VRD-24", "DUN-01", "DUN-02"])  # na ordem das páginas, não da chegada
        self.assertEqual(len(linhas), 16)  # 15 preços e o aviso do fornecedor
        self.assertEqual(self.preco("DUN-02", "Veludo"), [(2980, "Conferir")])
        self.assertIn("Mudou por causa dele: DUN-02", linhas[-1][9])
        self.assertNotIn("não usei", linhas[-1][9])

    def test_aviso_que_nao_muda_item_nenhum_aparece(self):
        self.chegou(("parte 1.pdf", cenarios.PARTE_1), (gatilho.EMAIL, cenarios.REAJUSTE))
        self.assertTrue(any("reajuste de 4%" in r[4] and "decidir à mão" in r[4] for r in self.aba("Conferir")))

    def test_ia_apontou_para_a_tabela_de_outro_fornecedor(self):
        self.chegou(("parte 1.pdf", cenarios.PARTE_1))
        self.chegou(("parte 2.pdf", cenarios.PARTE_2), separa=com(fornecedor="Lume Iluminação"))
        self.assertEqual([len(t["lidos"]) for t in gatilho.abrir(self.saida)["tabelas"]], [1, 1])

    def test_nada_some_calado(self):
        aviso = self.chegou(("boleto.pdf", cenarios.boleto()), ("protegido.pdf", cenarios.com_senha()), ("lista.xlsx", b"PK\x03\x04"), ("cortado.pdf", cenarios.PARTE_1[:900]))
        for trecho in ("NÃO É TABELA DE PREÇO: boleto.pdf", "protegido.pdf (e-mail), porque pede senha", "lista.xlsx (e-mail), porque não é PDF, foto nem texto", "NÃO ABRIU: cortado.pdf"):
            self.assertIn(trecho, aviso)
        self.assertIn("AVISO SEM TABELA", self.chegou((gatilho.EMAIL, cenarios.CORRECAO)))
        _, falta, fora = self.fechar()
        self.assertEqual((falta[0][3], len(fora)), ("A TABELA INTEIRA", 3))

    def test_mesmo_arquivo_duas_vezes_conta_uma(self):
        self.chegou(("parte 1.pdf", cenarios.PARTE_1), ("copia.pdf", cenarios.PARTE_1))
        self.assertEqual(self.chegou(("parte 1.pdf", cenarios.PARTE_1)), "")
        self.assertEqual(len(gatilho.abrir(self.saida)["documentos"]), 1)

    def test_fornecedor_voltou_para_a_tabela_antiga(self):
        self.chegou(("revisada.pdf", cenarios.REVISADA_A))
        self.chegou(("revisada.pdf", cenarios.LISTA_REVISADA), onde="e-mail 2")
        self.assertIn("VOLTOU UMA TABELA ANTIGA", self.chegou(("revisada.pdf", cenarios.REVISADA_A), onde="e-mail 3"))
        self.assertEqual(self.chegou(("revisada.pdf", cenarios.REVISADA_A), onde="e-mail 3"), "")  # avisa uma vez só

    def test_ia_fora_do_ar_nao_perde_documento_nem_gasta_sem_parar(self):
        chamadas = []

        def quebra(pdf, avisos):
            chamadas.append(1)
            raise SystemExit("limite de uso")
        self.assertIn("NÃO LI AINDA", self.chegou(("parte 1.pdf", cenarios.PARTE_1), le=quebra))
        self.chegou(le=quebra)
        self.assertEqual(len(chamadas), 1)  # a segunda olhada respeita a espera
        c = gatilho.abrir(self.saida)
        c["tabelas"][0]["depois"] = 0
        gatilho.guardar(c, self.saida)
        self.assertIn("PRONTA", self.chegou())

    def test_duas_olhadas_ao_mesmo_tempo(self):
        (self.saida / "rodando.txt").touch()
        self.assertIn("ainda está rodando", self.chegou(("parte 1.pdf", cenarios.PARTE_1)))
        self.assertFalse((self.saida / "controle.json").exists())

    def test_caractere_de_controle_nao_impede_a_planilha(self):
        sujo = lambda pdf, avisos: (l := ia_que_le(pdf, avisos)) | {"linhas": [x | {"medidas": "2,00\x02 m"} for x in l["linhas"]]}
        self.assertIn("PRONTA", self.chegou(("parte 1.pdf", cenarios.PARTE_1), le=sujo))

    def test_saida_em_utf8_mesmo_redirecionada(self):
        entrada = self.saida / "entrada"
        entrada.mkdir()
        (entrada / "lista ✓.xlsx").write_bytes(b"PK")
        r = subprocess.run([sys.executable, str(Path(gatilho.__file__)), "--pasta", str(entrada), "--saida", str(self.saida / "s")], capture_output=True, env={"PYTHONUTF8": "0", **{
            k: v for k, v in __import__("os").environ.items() if k not in ("PYTHONUTF8", "PYTHONIOENCODING")}})
        self.assertIn("NÃO ABRIU: lista ✓.xlsx", r.stdout.decode("utf-8"))


class Reenvio(Base):
    def test_troca_a_antiga_e_mostra_o_que_mudou(self):
        self.chegou(("parte 1.pdf", cenarios.PARTE_1), ("parte 2.pdf", cenarios.PARTE_2))
        self.chegou(("revisada.pdf", cenarios.LISTA_REVISADA))
        self.assertEqual(len(self.aba("Preços")), 15)
        self.assertCountEqual([r[:4] for r in self.aba("O que mudou")], [["VRD-24", "2,40 m, Couro", 10400, 10900], ["DUN-02", "Giratória, Veludo", 2890, 2980]])
        self.assertEqual(self.preco("VRD-24", "Couro"), [(10900, "Conferir")])

    def test_se_a_ia_nao_percebe_o_item_com_dois_precos_aparece(self):
        self.chegou(("parte 1.pdf", cenarios.PARTE_1), ("parte 2.pdf", cenarios.PARTE_2))
        self.chegou(("revisada.pdf", cenarios.LISTA_REVISADA), separa=com(reenvio="nao"))
        self.assertEqual(self.preco("VRD-24", "Couro"), [(10400, "Conferir"), (10900, "Conferir")])
        self.assertEqual(self.preco("VRD-16", "Linho"), [(4120, "Aprovado")])  # preço igual nos dois conta uma vez

    def test_com_aviso_antigo_ja_aplicado(self):
        self.chegou(("parte 1.pdf", cenarios.PARTE_1), ("parte 2.pdf", cenarios.PARTE_2), (gatilho.EMAIL, cenarios.CORRECAO))
        self.chegou(("revisada.pdf", cenarios.LISTA_REVISADA))
        self.assertEqual(self.preco("DUN-02", "Veludo"), [(2980, "Aprovado")])
        self.assertIn("A tabela já está com R$ 2.980,00", self.aba("Preços")[-1][9])

    def test_tudo_de_uma_vez_e_fora_de_ordem(self):
        self.chegou(("revisada.pdf", cenarios.LISTA_REVISADA), ("parte 2.pdf", cenarios.PARTE_2), ("parte 1.pdf", cenarios.PARTE_1))
        self.assertEqual(len(self.aba("Preços")), 15)
        self.assertEqual(self.preco("VRD-24", "Couro"), [(10900, "Aprovado")])

    def test_de_tabela_sem_codigo(self):
        sem_codigo = lambda pdf, avisos: (l := ia_que_le(pdf, avisos)) | {"linhas": [x | {"codigo": ""} for x in l["linhas"]]}
        self.chegou(("parte 1.pdf", cenarios.PARTE_1), ("parte 2.pdf", cenarios.PARTE_2), ("revisada.pdf", cenarios.LISTA_REVISADA), le=sem_codigo)
        self.assertEqual([bool(d["fora"]) for d in gatilho.abrir(self.saida)["documentos"]], [True, True, False])
        self.chegou(("parte 1 de novo.pdf", cenarios.SO_UM_SOFA), le=sem_codigo, separa=lambda l, c, s: [dict(documento=l[0]["numero"], tipo="precos", tabela=1, fornecedor=HORIZONTE, edicao="2027/1", ordem=0, reenvio="parte", motivo="")])
        self.assertFalse(gatilho.abrir(self.saida)["documentos"][2]["fora"])  # um sofá não refaz a tabela inteira

    def test_foto_ou_pedaco_nao_apaga_a_tabela(self):
        self.chegou(("revisada.pdf", cenarios.LISTA_REVISADA), ("foto.jpg", cenarios.FOTO))
        self.chegou(("parte 2.pdf", cenarios.PARTE_2), separa=com(reenvio="parte"))
        self.assertFalse([d for d in gatilho.abrir(self.saida)["documentos"] if d["fora"]])
        self.assertEqual(self.preco("VRD-16", "Linho"), [(4120, "Aprovado")])

    def test_item_que_nao_veio_no_reenvio_vai_para_a_pessoa(self):
        self.chegou(("parte 1.pdf", cenarios.PARTE_1), ("parte 2.pdf", cenarios.PARTE_2))
        self.chegou(("revisada.pdf", cenarios.SEM_A_POLTRONA_FIXA))
        self.assertEqual([r[:4:3] for r in self.aba("Conferir") if "não veio agora" in r[4]], [["DUN-01", p] for p in (2310, 2640, 3990)])
        self.decidir("Está certo", so="Linho")
        self.decidir("Tirar", so="Fixa, Veludo")
        self.chegou((gatilho.EMAIL, cenarios.CORRECAO))  # a dúvida e a decisão continuam na versão seguinte
        pronto, falta, _ = self.fechar()
        self.assertEqual(pronto["DUN-01", "Fixa, Linho", "2027-02-01"], (2310, "pessoa"))
        self.assertNotIn(("DUN-01", "Fixa, Veludo", "2027-02-01"), pronto)
        self.assertEqual([f[3] for f in falta if f[2] == "DUN-01"], ["Poltrona Duna Fixa, Couro"])


class Comparacao(Base):
    def test_edicao_nova_so_leva_para_a_pessoa_quem_mudou_diferente_ou_nao_veio(self):
        self.chegou(("revisada.pdf", cenarios.LISTA_REVISADA))
        self.chegou(("seguinte.pdf", cenarios.LISTA_SEGUINTE))
        conferir = self.aba("Conferir", 1)
        self.assertEqual([r[0] for r in conferir], ["VRD-20", "DUN-01", "DUN-01", "DUN-01"])  # 5.819 digitado 5.189, e a poltrona fixa que saiu
        self.assertIn("Mudou -5,5% desde a tabela 2027/1, e o normal foi +6,0%", conferir[0][4])
        self.assertEqual(sum(r[3] == "sumiu" for r in self.aba("O que mudou", 1)), 3)

    def test_tamanho_em_outro_campo_nao_atrapalha(self):
        outro_campo = lambda pdf, avisos: (l := ia_que_le(pdf, avisos)) | {"linhas": [x | {"configuracao": "", "medidas": x["configuracao"]} for x in l["linhas"]]}
        self.chegou(("revisada.pdf", cenarios.LISTA_REVISADA))
        self.chegou(("seguinte.pdf", cenarios.LISTA_SEGUINTE), le=outro_campo)
        self.assertEqual([r[0] for r in self.aba("Conferir", 1)], ["VRD-20", "DUN-01", "DUN-01", "DUN-01"])
        self.assertFalse([r for r in self.aba("O que mudou", 1) if r[2] == "não existia"])

    def test_tamanho_em_outro_campo_nao_esconde_item_com_dois_precos(self):
        mistura = lambda pdf, avisos: (l := ia_que_le(pdf, avisos)) | {"linhas": [x | {"configuracao": "", "medidas": x["configuracao"]} if x["pagina"] == 3 else x for x in l["linhas"]]}
        self.chegou(("parte 1.pdf", cenarios.PARTE_1), ("parte 2.pdf", cenarios.PARTE_2), ("revisada.pdf", cenarios.LISTA_REVISADA), separa=com(reenvio="nao"), le=mistura)
        couro = [r for r in self.aba("Conferir") if r[0] == "VRD-24" and "Couro" in r[1]]
        self.assertEqual([(r[3], "aparece mais de uma vez" in r[4]) for r in couro], [(10400, True), (10900, True)])

    def test_tabela_velha_que_chega_atrasada_nao_derruba_a_nova(self):
        self.chegou(("seguinte.pdf", cenarios.LISTA_SEGUINTE), separa=com(tabela=1))
        self.assertIn("já existe a tabela 2027/2, mais nova", self.chegou(("revisada.pdf", cenarios.LISTA_REVISADA), separa=com(tabela=2)))
        pronto, _, _ = self.fechar(AGOSTO)
        self.assertEqual({k[2] for k in pronto}, {"2027-08-01"})


class Decisao(Base):
    def test_continua_valendo_na_versao_nova(self):
        self.chegou(("parte 2.pdf", cenarios.PARTE_2), (gatilho.EMAIL, cenarios.CORRECAO))
        self.decidir("Está certo")
        aviso = self.chegou(("parte 1.pdf", cenarios.PARTE_1))
        self.assertEqual([r[5] for r in self.aba("Conferir") if r[0] == "DUN-02"], ["Está certo"])
        self.assertIn("já decidida", aviso)

    def test_correcao_da_pessoa_sobrevive_ao_reenvio_com_o_mesmo_erro(self):
        self.chegou(("revisada.pdf", cenarios.LISTA_REVISADA))
        self.chegou(("seguinte.pdf", cenarios.LISTA_SEGUINTE))
        self.decidir("Corrigir", 5819, tabela=1, so="VRD-20")
        self.chegou(("seguinte revisada.pdf", cenarios.LISTA_SEGUINTE_REVISADA))
        self.assertEqual(self.fechar(AGOSTO)[0]["VRD-20", "2,00 m, Veludo", "2027-08-01"], (5819, "pessoa"))

    def test_correcao_da_pessoa_volta_a_ser_perguntada_se_o_motivo_sumiu(self):
        self.chegou(("revisada.pdf", cenarios.DIGITO_A_MAIS))
        self.decidir("Corrigir", 5490)
        folgado = lambda pdf, avisos: ia_que_le(pdf, avisos) | {"linhas": [l for l in ia_que_le(pdf, avisos)["linhas"] if l["codigo"] != "VRD-20" or l["acabamento"] == "Veludo"]}
        self.chegou(("parte 2.pdf", cenarios.PARTE_2), le=folgado)
        self.assertTrue([r for r in self.aba("Conferir") if r[0] == "VRD-20" and r[2] == "54.900,00"])

    def test_certo_sem_preco_nao_some(self):
        self.chegou(("revisada.pdf", cenarios.DIGITO_A_MAIS))
        self.assertEqual(self.preco("VRD-20", "Veludo"), [(None, "Bloqueado")])
        self.decidir("Está certo")
        _, falta, _ = self.fechar()
        self.assertEqual([(f[2], "Está sem preço" in f[4]) for f in falta], [("VRD-20", True)])

    def um_codigo_so(self, **mais):
        """O código é do modelo, e o tamanho só aparece nas medidas."""
        return lambda pdf, avisos: (l := ia_que_le(pdf, avisos)) | {"linhas": [x | {"codigo": "VRD", "configuracao": "", "medidas": x["configuracao"]} | mais for x in l["linhas"]]}

    def test_mesmo_codigo_em_tres_tamanhos(self):
        self.chegou(("parte 1.pdf", cenarios.PARTE_1), le=self.um_codigo_so())
        self.assertEqual(gatilho.fechar(self.saida, JUNHO), (9, 0, 0))

    def test_decidir_um_tamanho_nao_decide_os_outros(self):
        self.chegou(("parte 1.pdf", cenarios.PARTE_1), le=self.um_codigo_so(vale_ate="2027-12-31", aviso="Fim de linha."))  # a mesma dúvida em todos
        self.decidir("Corrigir", 111, so="1,60 m")
        self.assertEqual(gatilho.fechar(self.saida, JUNHO), (3, 6, 0))
        self.assertEqual({r[8] for r in self.ler("para_o_sistema.xlsx", "Preços")}, {111})


class Fechar(Base):
    def test_junta_os_aprovados_e_mostra_o_que_falta(self):
        self.chegou(("revisada.pdf", cenarios.LISTA_REVISADA))
        self.assertEqual(gatilho.fechar(self.saida, JUNHO), (15, 0, 0))
        self.chegou(("seguinte.pdf", cenarios.LISTA_SEGUINTE))
        self.assertEqual(gatilho.fechar(self.saida, AGOSTO), (11, 4, 0))  # a lista nova já vale: a velha sai
        self.decidir("Corrigir", 5819, tabela=1, so="VRD-20")
        self.decidir("Tirar", tabela=1, so="DUN-01")
        self.assertEqual(gatilho.fechar(self.saida, AGOSTO), (12, 0, 0))

    def test_lista_que_ainda_vai_valer_nao_tira_o_preco_de_hoje(self):
        self.chegou(("revisada.pdf", cenarios.LISTA_REVISADA))
        self.chegou(("seguinte.pdf", cenarios.LISTA_SEGUINTE))
        self.fechar(JUNHO)
        sofa = [(r[6].date(), r[7] and r[7].date(), r[8]) for r in self.ler("para_o_sistema.xlsx", "Preços") if r[2] == "VRD-16" and r[4].endswith("Linho")]
        self.assertEqual(sofa, [(date(2027, 2, 1), date(2027, 7, 31), 4120), (date(2027, 8, 1), None, 4367)])

    def test_correcao_que_chegou_e_nao_foi_lida_segura_a_tabela(self):
        def quebra(*_):
            raise SystemExit("IA fora do ar")
        self.chegou(("parte 2.pdf", cenarios.PARTE_2))
        self.chegou((gatilho.EMAIL, cenarios.CORRECAO), le=quebra)
        pronto, falta, _ = self.fechar()
        self.assertEqual((pronto, falta[0][3]), ({}, "A TABELA INTEIRA"))
        self.chegou(("seguinte.pdf", cenarios.LISTA_SEGUINTE), separa=quebra)
        self.assertEqual(self.fechar()[2][0][2], "Ainda não foi lido.")

    def test_planilha_aberta_no_excel(self):
        self.chegou(("parte 1.pdf", cenarios.PARTE_1))
        original, chamadas = gatilho.load_workbook, []

        def aberta(arquivo):
            raise PermissionError
        gatilho.load_workbook = aberta
        self.addCleanup(setattr, gatilho, "load_workbook", original)
        self.assertIn("está aberta no Excel", self.chegou(("parte 2.pdf", cenarios.PARTE_2), le=lambda *a: chamadas.append(1)))
        self.assertEqual(chamadas, [])  # não gastou a leitura
        c = gatilho.abrir(self.saida)
        c["tabelas"][0]["ler"] = False
        gatilho.guardar(c, self.saida)
        self.assertEqual(gatilho.fechar(self.saida, JUNHO), (0, 1, 0))

    def test_tabela_vencida(self):
        self.chegou(("revisada.pdf", cenarios.VENCIDA))
        pronto, falta, _ = self.fechar()
        self.assertEqual((pronto, "Venceu em 31/03/2027" in falta[0][4]), ({}, True))


class Gmail(unittest.TestCase):
    def setUp(self):
        self.addCleanup(setattr, gatilho, "gws", gatilho.gws)
        self.c = {"emails": [], "tropecos": {}}

    def carta(self, *anexos):
        b64 = lambda x: base64.urlsafe_b64encode(x).decode().rstrip("=")
        partes = [{"mimeType": "text/plain", "body": {"data": b64("Segue a tabela.\n> resposta antiga".encode())}}]
        partes += [{"mimeType": tipo, "filename": nome, "body": {"attachmentId": nome, "size": tamanho}} for nome, tipo, tamanho in anexos]
        corpo = {"internalDate": "1798700000000", "payload": {"mimeType": "multipart/mixed", "headers": [{"name": "From", "value": "Vendas <a@b.com>"}], "parts": partes}}
        return lambda *a: {"messages": [{"id": "novo"}, {"id": "velho"}]} if "list" in a else {"data": b64(b"%PDF-1")} if "attachments" in a else corpo

    def test_texto_anexo_foto_e_icone(self):
        gatilho.gws = self.carta(("lista.pdf", "application/pdf", 9), ("foto.jpg", "image/jpeg", 63_000), ("icone.png", "image/png", 900))
        achados = list(gatilho.do_gmail(["a@b.com"], self.c))
        self.assertEqual([n for n, _, _ in achados], ["lista.pdf", "foto.jpg", gatilho.EMAIL] * 2)
        self.assertEqual((achados[2][2], "a@b.com" in achados[0][1]), (b"Segue a tabela.", True))
        self.assertEqual((self.c["emails"], list(gatilho.do_gmail(["a@b.com"], self.c))), (["velho", "novo"], []))

    def test_anexo_que_sempre_falha_nao_para_os_outros(self):
        certo = self.carta(("lista.pdf", "application/pdf", 9))

        def falha(*a):
            if "get" in a and "velho" in a[-1]:
                raise RuntimeError("anexo quebrado")
            return certo(*a)
        gatilho.gws = falha
        self.assertEqual([n for n, _, _ in gatilho.do_gmail(["a@b.com"], self.c)], ["lista.pdf", gatilho.EMAIL])
        self.assertEqual(list(gatilho.do_gmail(["a@b.com"], self.c)), [])
        (nome, _, erro), = gatilho.do_gmail(["a@b.com"], self.c)  # na terceira vez, chama uma pessoa
        self.assertEqual((nome, str(erro)), ("e-mail velho", "anexo quebrado"))

    def test_remetente_estranho_e_recusado(self):
        with self.assertRaises(SystemExit):
            list(gatilho.do_gmail(["x@y.com OR in:anywhere"], self.c))


if __name__ == "__main__":
    unittest.main()
