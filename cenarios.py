"""Documentos inventados, do jeito que chegariam em algumas semanas: tabela em partes, correção por e-mail, reenvio, edição nova, boleto, link.

    python cenarios.py entrada      grava os documentos na pasta entrada, para testar o gatilho.py à mão
"""
import sys
from pathlib import Path

import pymupdf

TECIDOS = ("Linho", "Veludo", "Couro")
SOFAS = {("VRD-16", "Sofá Vereda", "1,60 m"): (4120, 4690, 7880), ("VRD-20", "Sofá Vereda", "2,00 m"): (4780, 5490, 9140), ("VRD-24", "Sofá Vereda", "2,40 m"): (5390, 6150, 10400)}
POLTRONAS = {("DUN-01", "Poltrona Duna", "Fixa"): (2310, 2640, 3990), ("DUN-02", "Poltrona Duna", "Giratória"): (2560, 2890, 4350)}
# reenvio com dois preços corrigidos
REVISADA = SOFAS | POLTRONAS | {("VRD-24", "Sofá Vereda", "2,40 m"): (5390, 6150, 10900), ("DUN-02", "Poltrona Duna", "Giratória"): (2560, 2980, 4350)}
# edição seguinte: tudo 6% mais caro, a poltrona fixa saiu, e um preço foi digitado com os números trocados (5.819 virou 5.189)
SEGUINTE = {item: tuple(round(p * 1.06) for p in ps) for item, ps in REVISADA.items() if item[0] != "DUN-01"}
SEGUINTE[("VRD-20", "Sofá Vereda", "2,00 m")] = (5067, 5189, 9688)


def impresso(v):
    return f"{v:,}".replace(",", ".") + ",00"


def tabela(titulo, aviso, itens, fornecedor="ESTOFARIA HORIZONTE"):
    """Uma página de tabela, com o preço de cada tecido numa coluna."""
    doc = pymupdf.open()
    pag = doc.new_page(width=842, height=595)
    texto = lambda x, y, t, tam=10, fonte="helv": pag.insert_text((x, y), t, fontsize=tam, fontname=fonte)
    texto(50, 50, fornecedor, 18, "hebo")
    texto(50, 70, titulo, 12, "hebo")
    texto(50, 86, aviso + " Documento fictício, criado para teste.", 9)
    for x, nome in zip((50, 130, 280, 400, 500, 600), ("Código", "Produto", "Modelo", *TECIDOS)):
        texto(x, 120, nome, 10, "hebo")
    for i, ((codigo, produto, modelo), ps) in enumerate(itens.items()):
        y = 145 + i * 26
        for x, t in zip((50, 130, 280, 400, 500, 600), (codigo, produto, modelo, *map(impresso, ps))):
            texto(x, y, t)
    return doc.tobytes()


def boleto():
    doc = pymupdf.open()
    pag = doc.new_page()
    for i, t in enumerate(("Banco Exemplo S.A.    Recibo do pagador    (documento fictício, criado para teste)", "Beneficiário: Estofaria Horizonte", "Vencimento: 15/02/2027",
                           "Valor do documento: R$ 1.842,50", "Referente ao pedido 5512. Não receber após 30 dias do vencimento.")):
        pag.insert_text((50, 80 + i * 24), t, fontsize=11)
    return doc.tobytes()


def com_senha():
    return pymupdf.open(stream=boleto(), filetype="pdf").tobytes(encryption=pymupdf.PDF_ENCRYPT_AES_256, owner_pw="dono", user_pw="1234")


VALE = "Válida a partir de 01/02/2027. Preços em reais, por unidade."
PARTE_1 = tabela("Lista de preços 2027/1, página 1 de 2", VALE, SOFAS)
PARTE_2 = tabela("Lista de preços 2027/1, página 2 de 2", VALE, POLTRONAS)
CORRECAO = "Bom dia!\n\nNa Lista 2027/1, a Poltrona Duna giratória (DUN-02) em veludo saiu com R$ 2.890,00. O preço certo é R$ 2.980,00.\n\nDesculpe o transtorno.\nEstofaria Horizonte"
REAJUSTE = "Prezados,\n\nInformamos que os couros da Lista 2027/1 terão reajuste de 4% sobre o preço da lista.\n\nEstofaria Horizonte"
LINK = "Olá!\n\nA nova lista da Lume Iluminação ficou grande para o e-mail. Baixe aqui: https://exemplo.com/lista-lume\n\nEquipe Lume"
CORTESIA = "Olá!\n\nSegue em anexo. Qualquer dúvida, estamos à disposição.\n\nAbraços,\nEstofaria Horizonte"
LISTA_REVISADA = tabela("Lista de preços 2027/1, REVISADA", VALE, REVISADA)
VALE_2 = "Válida a partir de 01/08/2027. Preços em reais, por unidade."
LISTA_SEGUINTE = tabela("Lista de preços 2027/2", VALE_2, SEGUINTE)

# variações para os testes
LISTA_SEGUINTE_REVISADA = tabela("Lista de preços 2027/2, REVISADA", VALE_2, SEGUINTE)
REVISADA_A = tabela("Lista de preços 2027/1, versão A", VALE, SOFAS | POLTRONAS)
SEM_A_POLTRONA_FIXA = tabela("Lista de preços 2027/1, sem a fixa", VALE, {i: p for i, p in REVISADA.items() if i[0] != "DUN-01"})
SO_UM_SOFA = tabela("Lista de preços 2027/1, sofá", VALE, {i: p for i, p in REVISADA.items() if i[0] == "VRD-16"})
DIGITO_A_MAIS = tabela("Lista de preços 2027/1, erro", VALE, REVISADA | {("VRD-20", "Sofá Vereda", "2,00 m"): (4780, 54900, 9140)})
VENCIDA = tabela("Lista de preços 2027/1, com fim", VALE + " Vale até 31/03/2027.", REVISADA)



def juntar(*pdfs):
    doc = pymupdf.open()
    for p in pdfs:
        doc.insert_pdf(pymupdf.open(stream=p, filetype="pdf"))
    return doc.tobytes()


MISTO = juntar(PARTE_1, tabela("Tabela 5", "Válida a partir de 01/03/2027.", {("LDS-1", "Banco Praia", "1,20 m"): (900, 980, 1450)}, "LUZ DO SUL MÓVEIS"))
FOTO = pymupdf.open(stream=PARTE_2, filetype="pdf")[0].get_pixmap(dpi=130).tobytes("jpg")

if __name__ == "__main__":
    pasta = Path(sys.argv[1] if len(sys.argv) > 1 else "entrada")
    pasta.mkdir(parents=True, exist_ok=True)
    for nome, conteudo in {"horizonte 1 de 2.pdf": PARTE_1, "horizonte 2 de 2.pdf": PARTE_2, "horizonte revisada.pdf": LISTA_REVISADA, "horizonte 2027-2.pdf": LISTA_SEGUINTE,
                           "boleto.pdf": boleto(), "protegido.pdf": com_senha(), "dois fornecedores.pdf": MISTO, "foto.jpg": FOTO}.items():
        (pasta / nome).write_bytes(conteudo)
        print(pasta / nome)
