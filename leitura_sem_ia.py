"""Lê a tabela sem IA, só com regras escritas para o layout deste fornecedor.

Uso: python leitura_sem_ia.py tabela.pdf leitura_regras.json [--comparar leitura_ia.json]

A saída tem o mesmo formato da leitura da IA, então a conferência, a planilha e a mesa são as mesmas.
Cada fornecedor com outro layout precisa de regras novas aqui.
"""
import argparse
import json
import re
import sys
import tempfile
import time
from pathlib import Path

import pdfplumber

from mesa_de_conferencia import palavras

CODIGO = re.compile(r"[A-Z]{3}-\d{2,3}")
PRECO = r"\d{1,3}(?:\.\d{3})*(?:,\d{2})?"
COLUNAS = ["Grade 1", "Grade 2", "Grade 3", "Grade 4", "Couro"]


def iso(texto):
    d, m, a = texto.split("/")
    return f"{a}-{m}-{d}"


def item(pagina, codigo, produto, configuracao, medidas, acabamento, preco, riscado=""):
    return dict(pagina=pagina, codigo=codigo, produto=produto, configuracao=configuracao, medidas=medidas,
                acabamento=acabamento, preco_impresso=preco, preco_riscado=riscado)


def capa(texto):
    if "TABELA DE PREÇOS Nº" not in texto:
        sys.exit("Layout desconhecido: 0 variações lidas. Este fornecedor precisa de regras próprias.")
    um = lambda padrao: (re.search(padrao, texto) or [None, ""])[1]
    return ({"fornecedor": um(r"^(.+?) TABELA DE PREÇOS"), "cnpj": um(r"CNPJ (\S+)"), "tabela": um(r"PREÇOS Nº (\d+)"),
             "substitui": um(r"Substitui a tabela nº (\d+)"), "vigencia_inicio": iso(um(r"partir de (\d\d/\d\d/\d{4})"))},
            re.findall(r"^\d\. (.+)$", texto, re.M))


def tabela_larga(pagina, n, produto):
    """Páginas 2 e 3: uma linha por código, um preço por coluna. As colunas saem da posição do cabeçalho.

    `produto` traz o nome da página anterior: a página 3 começa no meio do Sofá Ipê, sem repetir o nome.
    """
    linhas = pagina.extract_text_lines()
    cab = next(w for w in pagina.extract_words() if w["text"] == "Código")
    x = {w["text"]: w["x0"] for w in pagina.extract_words() if abs(w["top"] - cab["top"]) < 3}
    itens = []
    for linha in linhas:
        ws = [w for w in pagina.extract_words(keep_blank_chars=False) if abs(w["top"] - linha["top"]) < 3]
        if not ws or not CODIGO.fullmatch(ws[0]["text"]):
            continue
        faixa = lambda a, b: " ".join(w["text"] for w in ws if a - 2 <= w["x0"] < b - 2)
        produto = faixa(x["Produto"], x["Configuração"]) or produto
        precos = re.findall(rf"{PRECO}|—|sob consulta", faixa(x["Medidas"] + 90, 9999))
        for coluna, preco in zip(COLUNAS, precos, strict=True):
            itens.append(item(n, ws[0]["text"], produto, faixa(x["Configuração"], x["Medidas"]),
                              faixa(x["Medidas"], x["Medidas"] + 90), coluna, preco))
    return itens


def cartoes(pagina, n):
    """Página 4: duas colunas de cartões, um acabamento por linha."""
    itens, meio = [], pagina.width / 2
    for x0, x1 in ((0, meio), (meio, pagina.width)):
        produto = codigo = config = ""
        medida = False
        for linha in pagina.crop((x0, 0, x1, pagina.height)).extract_text_lines():
            t = linha["text"]
            if t.startswith("Correções"):
                break
            if m := re.fullmatch(rf"({CODIGO.pattern}) · (.+)", t):
                codigo, config = m[1], m[2].removesuffix(" cm")
                medida = "×" in config
            elif m := re.fullmatch(rf"(.+?)\*? \.{{3,}} (?:R\$ ({PRECO}) (?=R\$))?(?:R\$ )?({PRECO}|sob consulta)", t):
                itens.append(item(n, codigo, produto, "" if medida else config, config if medida else "",
                                  m[1], m[3], m[2] or ""))
            elif linha["chars"][0]["size"] > 10:
                produto = t
    return itens


def correcoes(texto, n):
    """Quadro de correções: três frases conhecidas. Uma frase nova passaria sem ser vista."""
    achadas, trecho = [], texto.split("Correções desta edição")[-1]
    for t in re.findall(rf"^\S+ (.+{CODIGO.pattern}\).+)$", trecho, re.M):
        base = {"pagina": n, "codigo": CODIGO.search(t)[0], "texto": t, "ate": "", "preco_impresso": ""}
        if m := re.search(rf"\), (\w+): R\$ ({PRECO})\. O valor impresso .+ errado", t):
            achadas.append(base | {"tipo": "troca_preco", "acabamento": m[1].capitalize(), "preco_impresso": m[2]})
        elif m := re.search(r" em (\w+) \(.+ sai de linha em (\S+)\.", t):
            achadas.append(base | {"tipo": "fim_de_linha", "acabamento": m[1], "ate": iso(m[2])})
        elif m := re.search(rf" em (\w+) \(.+ depois de (\S+), volta a valer R\$ ({PRECO})\.", t):
            achadas.append(base | {"tipo": "preco_depois", "acabamento": m[1], "ate": iso(m[2]), "preco_impresso": m[3]})
    return achadas


def escaneada(pagina, n):
    """Página 5: só imagem. O OCR dá as palavras e a posição; a regra monta as linhas."""
    with tempfile.TemporaryDirectory() as pasta:
        ws, _ = palavras(pagina, Path(pasta))
    limpo = lambda t: re.sub(r"[^\w×,.-]", "", t).strip(".-_—")
    itens, k = [], [i for i, w in enumerate(ws) if CODIGO.fullmatch(w[0])]
    for a, b in zip(k, k[1:] + [len(ws)]):
        codigo, y = ws[a][0], ws[a][2]
        bloco = [w for w in ws[a + 1:b] if abs(w[2] - y) < 0.03]
        nome = " ".join(limpo(w[0]) for w in bloco if w[1] < 0.34 and limpo(w[0]))
        medidas = " ".join(limpo(w[0]) for w in bloco if 0.34 < w[1] < 0.5 and limpo(w[0]))
        precos = [(w[1], m[0]) for w in bloco if (m := re.search(r"\d{1,3}\.\d{3},\d{2}", w[0]))]
        if len(precos) > 2:
            centros = dict(zip(COLUNAS, (0.51, 0.60, 0.69, 0.80, 0.87)))
            for coluna, c in centros.items():
                achado = [p for x, p in precos if abs(x - c) < 0.035]
                itens.append(item(n, codigo, nome, "", medidas, coluna, achado[0] if achado else "—"))
        else:
            nomes = [limpo(w[0]) for w in bloco if 0.57 < w[1] < 0.62 and len(limpo(w[0])) > 3]
            itens += [item(n, codigo, nome, "", medidas, a_, p) for a_, (_, p) in zip(nomes, precos)]
    return itens


def ler_com_regras(pdf):
    inicio = time.time()
    with pdfplumber.open(pdf) as doc:
        documento, condicoes = capa(doc.pages[0].extract_text())
        itens, erratas = [], []
        for n, pagina in enumerate(doc.pages[1:], 2):
            texto = pagina.extract_text() or ""
            if "Configuração" in texto:
                itens += tabela_larga(pagina, n, itens[-1]["produto"] if itens else "")
            elif "...." in texto:
                itens += cartoes(pagina, n)
                erratas += correcoes(texto, n)
            elif len(texto) < 50:
                itens += escaneada(pagina, n)
    return {"documento": documento, "condicoes": condicoes, "itens": itens, "correcoes": erratas,
            "execucao": {"modelo": "regras, sem IA", "segundos": round(time.time() - inicio), "custo_usd": 0}}


def comparar(regras, ia):
    """Item a item: o que as regras acertaram em relação à leitura da IA já conferida."""
    chave = lambda i: (i["pagina"], i["codigo"], i["preco_impresso"], i["preco_riscado"])
    texto = lambda i: (i["produto"], i["configuracao"], i["acabamento"])
    porpag = {}
    for n in sorted({i["pagina"] for i in ia["itens"]}):
        a = [i for i in ia["itens"] if i["pagina"] == n]
        b = [i for i in regras["itens"] if i["pagina"] == n]
        preco = sum(chave(x) == chave(y) for x, y in zip(a, b))
        nome = sum(texto(x) == texto(y) for x, y in zip(a, b))
        porpag[n] = {"itens": len(a), "lidos": len(b), "preco_certo": preco, "nome_certo": nome}
    return porpag


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("pdf", type=Path)
    p.add_argument("saida", type=Path)
    p.add_argument("--comparar", type=Path)
    a = p.parse_args()
    r = ler_com_regras(a.pdf)
    a.saida.write_text(json.dumps(r, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"{len(r['itens'])} variações lidas sem IA, {len(r['correcoes'])} correções.")
    if a.comparar:
        for n, v in comparar(r, json.loads(a.comparar.read_text(encoding="utf-8"))).items():
            print(f"  página {n}: {v}")
