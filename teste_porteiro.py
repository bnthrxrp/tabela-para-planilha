"""Testa a regra do porteiro com respostas simuladas. Não chama o Gemini e não mede o acerto dele.

Uso: python teste_porteiro.py tabela.pdf leitura_ia.json
"""
import copy
import json
import re
import sys
from pathlib import Path

from porteiro import triar
from tabela_para_planilha import processar

pdf, leitura = Path(sys.argv[1]), json.loads(Path(sys.argv[2]).read_text(encoding="utf-8"))
base = processar(leitura, pdf)[0]
pendentes = lambda linhas: [x for x in linhas if x["motivos"]]


def rodar(responder):
    linhas = copy.deepcopy(base)
    return linhas, triar(linhas, pdf, responder)


def tudo_certo(pedido):
    q = pedido["questions"]
    assert 1 <= len(q) <= 1000 and all(re.fullmatch(r"[A-Za-z0-9_-]{1,64}", k) for k in q)  # limites da API
    return {k: {"noul": 0.99, "confidence": 0.95} for k in q}


linhas, (vistos, mandados) = rodar(tudo_certo)
assert mandados == 0 and len(pendentes(linhas)) == len(pendentes(base))
print(f"tudo certo: viu {vistos}, mandou {mandados}; as {len(pendentes(base))} pendências do código continuam")

um = lambda p, c: lambda pedido: tudo_certo(pedido) | {next(iter(pedido["questions"])): {"noul": p, "confidence": c}}
assert rodar(um(0.62, 0.95))[1][1] == 1 and rodar(um(0.95, 0.30))[1][1] == 1
print("chance baixa ou resposta pouco segura: o item vai para a pessoa")


def cai(pedido):
    raise OSError("sem rede")


linhas, (vistos, mandados) = rodar(cai)
assert mandados == vistos and len(pendentes(linhas)) == vistos + len(pendentes(base))
print(f"Gemini fora do ar: os {vistos} itens vão para a pessoa")
