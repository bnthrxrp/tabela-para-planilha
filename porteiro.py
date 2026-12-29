"""Porteiro: o Gemini Decision diz, item por item, a chance de nome e acabamento estarem certos.

O código já conferiu os preços. Aqui entra o que ele não sabe conferir: se o nome, a configuração e o
acabamento que a IA copiou são os que estão no PDF, ao lado daquele preço.

Três regras:
  1. O que o código parou continua com a pessoa. O porteiro nem pergunta sobre esses itens.
  2. Chance abaixo de CHANCE, ou resposta pouco segura, manda o item para a pessoa.
  3. Sem resposta, o item também vai para a pessoa.

Uso: python tabela_para_planilha.py tabela.pdf saida.xlsx --porteiro   (pede GEMINI_API_KEY no ambiente)
"""
import base64
import json
import os
import urllib.request
from pathlib import Path

URL = "https://generativelanguage.googleapis.com/v1beta/decisions"
MODELO = "gemini-decision-2"
CHANCE = 0.90     # ponto de partida: ajustar com as decisões que a pessoa tomar
SEGURANCA = 0.60  # idem


def montar_pedido(linhas, pdf: Path):
    """Uma pergunta de sim ou não por item que o código deixou passar. O PDF vai uma vez só."""
    perguntas = {}
    for n, x in enumerate(linhas):
        if x["situacao"] not in ("OK", "Não oferecido") or "Preço após a promoção" in x["obs"]:
            continue
        preco = "um traço, sem preço" if x["impresso"] == "—" else f"o preço {x['impresso']}"
        perguntas[f"item_{n}"] = {
            "type": "noul",
            "instructions": f"Na página {x['pagina']} do PDF, o código {x['codigo']} é do produto \"{x['produto']}\", "
                            f"e a variação \"{x['variacao']}\" aparece com {preco}?",
            "criteria": {"true_description": "Produto, variação e preço estão impressos assim, no mesmo item.",
                         "false_description": "O produto, a variação ou o preço é outro, ou está escrito diferente."}}
    documento = {"type": "document", "mime_type": "application/pdf", "resolution": "high",
                 "data": base64.b64encode(pdf.read_bytes()).decode()}
    return {"model": MODELO, "input": [documento], "questions": perguntas}


def perguntar(pedido):
    chave = os.environ.get("GEMINI_API_KEY")
    if not chave:
        raise RuntimeError("GEMINI_API_KEY não está no ambiente")
    r = urllib.request.Request(URL, json.dumps(pedido).encode(),
                               {"content-type": "application/json", "x-goog-api-key": chave})
    with urllib.request.urlopen(r, timeout=120) as resposta:
        return json.load(resposta)["answers"]


def triar(linhas, pdf: Path, responder=perguntar):
    """Marca como Conferir o que o porteiro não garante. Nunca melhora a situação de uma linha."""
    pedido = montar_pedido(linhas, pdf)
    try:
        respostas = responder(pedido)
    except Exception as erro:
        print(f"Porteiro sem resposta ({erro}): tudo o que ele veria vai para a pessoa.")
        respostas = {}
    mandados = 0
    for chave in pedido["questions"]:
        x, r = linhas[int(chave.split("_")[1])], respostas.get(chave)
        if r and r["noul"] >= CHANCE and r["confidence"] >= SEGURANCA:
            continue
        mandados += 1
        x["situacao"] = "Conferir"
        x["motivos"].append(f"O porteiro deu {r['noul']:.0%} de chance de nome e acabamento estarem certos." if r
                            else "O porteiro não respondeu: conferir nome e acabamento.")
    return len(pedido["questions"]), mandados
