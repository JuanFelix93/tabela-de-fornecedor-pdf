"""Dá nota à IA que separa os documentos: ela percebe sozinha o que é cada um e de que tabela faz parte?

    python avaliar_chegada.py --vezes 3 claude-haiku-5-5

São 10 documentos inventados que chegam em 5 momentos, com nomes neutros ("anexo.pdf"): ela só acerta lendo o conteúdo.
"""
import argparse
import contextlib
import io
import tempfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import cenarios
import gatilho
from test_gatilho import ia_que_le  # os preços aqui são lidos por uma IA de mentira: a nota é só da separação

LUME = (Path(__file__).parent / "formato_lista.pdf").read_bytes()
E = gatilho.EMAIL
# nome, documento, tipo esperado, tabela esperada (H1 = Horizonte 2027/1) e se é reenvio
MOMENTOS = [
    [("anexo1.pdf", cenarios.PARTE_2, "precos", "H1", "nao"), ("anexo2.pdf", cenarios.boleto(), "outro", "", "nao"), (E, cenarios.CORTESIA, "outro", "", "nao")],
    [("anexo.pdf", cenarios.PARTE_1, "precos", "H1", "nao")],
    [(E, cenarios.CORRECAO, "correcao", "H1", "nao"), (E, cenarios.LINK, "link", "", "nao"), ("doc.pdf", LUME, "precos", "L1", "nao")],
    [("anexo1.pdf", cenarios.LISTA_REVISADA, "precos", "H1", "inteira")],
    [("anexo.pdf", cenarios.LISTA_SEGUINTE, "precos", "H2", "nao"), (E, cenarios.REAJUSTE, "correcao", "H1", "nao")]]


def nota(modelo):
    gatilho.TRIAGEM = modelo
    esperados, erros, tabelas = [d for m in MOMENTOS for d in m], [], {}
    with tempfile.TemporaryDirectory() as pasta:
        for i, momento in enumerate(MOMENTOS):
            gatilho.rodada(lambda c: [(nome, f"e-mail {i}", x if isinstance(x, bytes) else x.encode()) for nome, x, *_ in momento], Path(pasta), ia_que_le)
        for d, (nome, _, tipo, tabela, reenvio) in zip(gatilho.abrir(Path(pasta))["documentos"], esperados):
            if (d["tipo"], d["reenvio"] if tabela else "nao") != (tipo, reenvio) or tabela and tabelas.setdefault(tabela, d["tabela"]) != d["tabela"]:
                erros.append(f"{nome}: esperado {tipo} {tabela} {reenvio}, veio {d['tipo']} {d['tabela']} {d['reenvio']}. {d['motivo']}")
    return len(esperados) - len(erros), len(esperados), erros


if __name__ == "__main__":
    a = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    a.add_argument("modelos", nargs="+")
    a.add_argument("--vezes", type=int, default=1)
    a = a.parse_args()
    for modelo in a.modelos:
        with contextlib.redirect_stdout(io.StringIO()), ThreadPoolExecutor(3) as grupo:
            notas = list(grupo.map(nota, [modelo] * a.vezes))
        for certos, total, erros in notas:
            print(f"{modelo}: {certos} de {total} documentos", *erros, sep="\n    ")
