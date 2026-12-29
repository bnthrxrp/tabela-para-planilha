"""Gera a mesa de conferência: uma página HTML que mostra, no próprio PDF, de onde saiu cada preço.

Uso: python mesa_de_conferencia.py tabela.pdf mesa.html --leitura leitura_ia.json
"""
import argparse
import base64
import csv
import io
import json
import re
import subprocess
import tempfile
from collections import defaultdict
from pathlib import Path

import pdfplumber

from tabela_para_planilha import PRECO, processar, reais, valor

AQUI = Path(__file__).parent


def palavras(pagina, pasta: Path):
    """Palavras da página com posição de 0 a 1. Em página escaneada, a posição vem do OCR."""
    achadas = pagina.extract_words(use_text_flow=True)
    if achadas:
        return [(w["text"], w["x0"] / pagina.width, w["top"] / pagina.height,
                 w["x1"] / pagina.width, w["bottom"] / pagina.height) for w in achadas], "texto"
    img = pagina.to_image(resolution=300).original
    alvo = pasta / "pagina.png"
    img.save(alvo)
    tsv = subprocess.run(["tesseract", str(alvo), "-", "--psm", "6", "tsv"], capture_output=True, text=True).stdout
    linhas = csv.DictReader(io.StringIO(tsv), delimiter="\t", quoting=csv.QUOTE_NONE)
    return [(l["text"], int(l["left"]) / img.width, int(l["top"]) / img.height,
             (int(l["left"]) + int(l["width"])) / img.width, (int(l["top"]) + int(l["height"])) / img.height)
            for l in linhas if (l["text"] or "").strip()], "ocr"


def caixas(pdf: Path, codigos):
    """Para cada página e código, a posição de cada preço na ordem em que aparece."""
    achadas, onde_codigo, origem = defaultdict(list), {}, {}
    with pdfplumber.open(pdf) as doc, tempfile.TemporaryDirectory() as pasta:
        for n, pagina in enumerate(doc.pages, 1):
            lista, origem[n] = palavras(pagina, Path(pasta))
            atual = None
            for k, (texto, *caixa) in enumerate(lista):
                limpo = texto.strip("().,:;")
                if origem[n] == "ocr" and (sujo := PRECO.search(texto)):
                    limpo = sujo.group()  # o OCR gruda ruído do papel no número
                if limpo in codigos:
                    atual = limpo
                    onde_codigo.setdefault((n, atual), caixa)
                elif atual and texto == "sob" and lista[k + 1][0].startswith("consulta"):
                    fim = lista[k + 1]
                    achadas[n, atual].append((None, [caixa[0], caixa[1], fim[3], fim[4]]))
                elif atual and (PRECO.fullmatch(limpo) or (texto == "—" and origem[n] == "texto")
                                or (lista[k - 1][0] == "R$" and valor(limpo))):
                    achadas[n, atual].append((valor(limpo), caixa))
    return achadas, onde_codigo, origem


def evidencias(leitura, pdf: Path):
    """Liga cada item e cada correção ao lugar do PDF em que o preço está impresso."""
    achadas, onde_codigo, origem = caixas(pdf, {i["codigo"] for i in leitura["itens"]})
    provas = defaultdict(list)

    def liga(chave, n, codigo, texto, rotulo):
        fila = achadas[n, codigo]
        if origem[n] == "ocr":  # o OCR pode pular um número: aqui vale o valor, não a ordem
            k = next((k for k, (v, _) in enumerate(fila) if v and v == valor(texto)), None)
        else:
            k = 0 if fila else None
        caixa = onde_codigo[n, codigo] if k is None else fila.pop(k)[1]
        if rotulo:
            provas[chave].append({"pagina": n, "caixa": [round(v, 4) for v in caixa], "rotulo": rotulo})

    for i in leitura["itens"]:
        chave = (i["codigo"], i["acabamento"].lower())
        if i["preco_riscado"]:
            liga(chave, i["pagina"], i["codigo"], i["preco_riscado"], None)
        liga(chave, i["pagina"], i["codigo"], i["preco_impresso"], f"Página {i['pagina']}")
    for c in leitura["correcoes"]:
        chave = (c["codigo"], c["acabamento"].lower())
        if c["preco_impresso"]:
            liga(chave, c["pagina"], c["codigo"], c["preco_impresso"], f"Correção, página {c['pagina']}")
    return provas


def pergunta(x, doc):
    """Mensagem pronta para o fornecedor."""
    item = f"{x['produto']} ({x['codigo']}), {x['variacao']}"
    base = f"Olá! Na tabela {doc['tabela']}, página {x['pagina']}, o item {item}"
    if not valor(x["impresso"]):
        return f"{base} está sob consulta. Qual é o preço e até quando ele vale?"
    if valor(x["impresso"]) != x["preco"]:
        return (f"{base} está com {reais(valor(x['impresso']))}, e a correção da mesma tabela diz {reais(x['preco'])}. "
                "O valor certo é o da correção?")
    if x["esperado"]:
        return f"{base} está com {reais(x['preco'])}, fora do padrão dos outros itens da mesma coluna. O preço está certo?"
    return f"{base} está com {reais(x['preco'])}. Vocês confirmam o preço e a validade?"


def main():
    a = argparse.ArgumentParser(description="Mesa de conferência em HTML")
    a.add_argument("pdf", type=Path)
    a.add_argument("saida", type=Path)
    a.add_argument("--leitura", type=Path, required=True)
    o = a.parse_args()

    leitura = json.loads(o.leitura.read_text(encoding="utf-8"))
    linhas, _, _, conferidos = processar(leitura, o.pdf)
    provas, doc = evidencias(leitura, o.pdf), leitura["documento"]

    dados = {"documento": doc, "conferidos": conferidos, "variacoes": len(leitura["itens"]), "linhas": [], "paginas": {}}
    for x in linhas:
        ligadas = provas[x["codigo"], x["acabamento"].lower()]
        if x["obs"] == ["Preço após a promoção"]:
            ligadas = ligadas[-1:]
        dados["linhas"].append({
            "codigo": x["codigo"], "produto": x["produto"], "variacao": x["variacao"], "situacao": x["situacao"],
            "preco": None if x["situacao"] in ("Bloqueado", "Sob consulta") else x["preco"], "impresso": x["impresso"],
            "de": x["de"].isoformat(), "ate": x["ate"].isoformat() if x["ate"] else None, "motivo": " ".join(x["motivos"]),
            "esperado": x["esperado"], "pergunta": pergunta(x, doc) if x["motivos"] else "", "provas": ligadas})
    with pdfplumber.open(o.pdf) as pdf:
        for n in sorted({p["pagina"] for x in dados["linhas"] for p in x["provas"]}):
            img = pdf.pages[n - 1].to_image(resolution=170).original.convert("RGB")
            saida = io.BytesIO()
            img.save(saida, "JPEG", quality=78, optimize=True)
            dados["paginas"][n] = {"w": img.width, "h": img.height,
                                   "src": "data:image/jpeg;base64," + base64.b64encode(saida.getvalue()).decode()}

    html = (AQUI / "mesa_modelo.html").read_text(encoding="utf-8")
    fonte = base64.b64encode((AQUI / "marca" / "Archivo-latin.woff2").read_bytes()).decode()
    logo = re.sub(r"<title>.*?</title>", "", (AQUI / "marca" / "bnthr-logo.svg").read_text(encoding="utf-8"))
    html = html.replace("__FONTE__", fonte).replace("__LOGO__", logo.replace('role="img"', 'role="img" aria-label="BNTHR"'))
    html = html.replace("__DADOS__", json.dumps(dados, ensure_ascii=False).replace("<", "\\u003c"))
    o.saida.write_text(html, encoding="utf-8")
    sem = [x["codigo"] for x in dados["linhas"] if not x["provas"]]
    print(f"{len(dados['linhas'])} linhas, {len(dados['paginas'])} páginas, {o.saida.stat().st_size / 1e6:.1f} MB. Sem posição: {sem}")


if __name__ == "__main__":
    main()
