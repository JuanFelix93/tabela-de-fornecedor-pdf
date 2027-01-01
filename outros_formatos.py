"""Dois fornecedores inventados, em formatos bem diferentes do exemplo, para testar se o programa lê sem mudar o código.

    python outros_formatos.py      cria formato_colunas.pdf e formato_lista.pdf
"""
from pathlib import Path

import pymupdf

AQUI = Path(__file__).parent

# Formato 1: o código fica no alto da coluna e o tecido na linha. Um preço tem um dígito a mais (5.490 virou 54.900).
COLUNAS = {"Sofá Vereda": (("VRD-16", "1,60 m"), ("VRD-20", "2,00 m"), ("VRD-24", "2,40 m")),
           "Poltrona Duna": (("DUN-01", "Fixa"), ("DUN-02", "Giratória"))}
PRECOS = {"Sofá Vereda": {"Linho": ("4.120,00", "4.780,00", "5.390,00"), "Veludo": ("4.690,00", "54.900,00", "6.150,00"), "Couro": ("7.880,00", "9.140,00", "consultar")},
          "Poltrona Duna": {"Linho": ("2.310,00", "2.560,00"), "Veludo": ("2.640,00", "2.890,00"), "Couro": ("3.990,00", "não tem")}}

# Formato 2: lista corrida, código com espaço no fim da linha, duas condições de pagamento e número no padrão americano.
LISTA = (("Pendente Aurora, latão escovado", "LM 310", "1,250.00", "1,340.00"), ("Pendente Aurora, preto fosco", "LM 311", "1,180.00", "1,265.00"),
         ("Arandela Brisa, branca", "LM 420", "690.00", "740.00"), ("Luminária de piso Farol, aço", "LM 505", "2,480.00", "2,655.00"),
         ("Plafon Orla 40 cm, vidro leitoso", "LM 610", "915.00", "980.00"), ("Plafon Orla 60 cm, vidro leitoso", "LM 611", "1,390.00", "1,490.00"))


def gabarito(nome):
    """(código, opção de preço, preço impresso) de cada PDF inventado."""
    if nome == "formato_lista":
        return [(cod, cond, p) for _, cod, *ps in LISTA for cond, p in zip(("À vista", "30/60/90"), ps)]
    return [(cod, tecido, p) for prod, linhas in PRECOS.items() for tecido, ps in linhas.items() for (cod, _), p in zip(COLUNAS[prod], ps)]


def criar():
    doc = pymupdf.open()
    pag = doc.new_page()
    texto = lambda x, y, t, tam=10, fonte="helv": pag.insert_text((x, y), t, fontsize=tam, fontname=fonte)
    texto(50, 60, "ESTOFARIA HORIZONTE", 18, "hebo")
    texto(50, 78, "Lista 2027/1. Válida de 01/02/2027 a 31/07/2027. Valores em reais, com IPI. Documento fictício, criado para teste.")
    y = 120
    for prod, colunas in COLUNAS.items():
        texto(50, y, prod, 14, "hebo")
        for i, (cod, med) in enumerate(colunas):
            texto(190 + i * 120, y + 22, cod, 10, "hebo")
            texto(190 + i * 120, y + 35, med)
        for j, (tecido, ps) in enumerate(PRECOS[prod].items()):
            texto(50, y + 58 + j * 20, tecido)
            for i, p in enumerate(ps):
                texto(190 + i * 120, y + 58 + j * 20, p)
        y += 170
    doc.save(AQUI / "formato_colunas.pdf")
    doc = pymupdf.open()
    pag = doc.new_page()
    texto(50, 60, "Lume Iluminação", 20, "tibo")
    texto(50, 78, "Price list / lista de preços. Vigência: 15/01/2027. Valores em R$. Documento fictício, criado para teste.", 10, "tiro")
    texto(330, 115, "À vista", 10, "tibo"), texto(400, 115, "30/60/90", 10, "tibo"), texto(480, 115, "Código", 10, "tibo")
    for i, (nome, cod, vista, prazo) in enumerate(LISTA):
        texto(50, 138 + i * 22, nome, 11, "tiro"), texto(330, 138 + i * 22, vista, 11, "tiro")
        texto(400, 138 + i * 22, prazo, 11, "tiro"), texto(480, 138 + i * 22, cod, 11, "tiro")
    texto(50, 300, "A Arandela Brisa branca (LM 420) sai de linha em 30/06/2027.", 10, "tiit")
    doc.save(AQUI / "formato_lista.pdf")


if __name__ == "__main__":
    criar()
