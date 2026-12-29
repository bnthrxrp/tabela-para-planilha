"""Injeta erros na leitura da IA, um por vez, e mede quantos a conferência pega.

Uso: python teste_conferencia.py tabela.pdf leitura_ia.json
"""
import copy
import json
import sys
from pathlib import Path

from tabela_para_planilha import conferir_copia, montar_linhas, processar, segunda_leitura, valor

pdf, leitura = Path(sys.argv[1]), json.loads(Path(sys.argv[2]).read_text(encoding="utf-8"))
paginas = segunda_leitura(pdf)
com_preco = [n for n, i in enumerate(leitura["itens"]) if valor(i["preco_impresso"])]


def pega(muda, n):
    errada = copy.deepcopy(leitura)
    muda(errada["itens"], n)
    return bool(conferir_copia(errada, paginas)[0])


def digito(itens, n):
    p = itens[n]["preco_impresso"]
    itens[n]["preco_impresso"] = str((int(p[0]) % 9) + 1) + p[1:]


def esquece(itens, n):
    del itens[n]


def troca_com_vizinho(itens, n):
    a, b = itens[n], itens[n + 1]
    a["preco_impresso"], b["preco_impresso"] = b["preco_impresso"], a["preco_impresso"]


itens = leitura["itens"]
vizinhos = [n for n in com_preco if n + 1 in com_preco
            and itens[n]["preco_impresso"] != itens[n + 1]["preco_impresso"]]
for nome, muda, alvos in [("um dígito errado", digito, com_preco), ("um preço esquecido", esquece, com_preco),
                          ("dois preços vizinhos trocados", troca_com_vizinho, vizinhos)]:
    print(f"{nome}: pegou {sum(pega(muda, n) for n in alvos)} de {len(alvos)}")

# Correção esquecida ou copiada errado: todas as linhas do código têm que sair bloqueadas, inclusive a que só vale depois da promoção
def errata(k, **muda):
    errada = copy.deepcopy(leitura)
    if muda:
        errada["correcoes"][k] |= muda
    else:
        del errada["correcoes"][k]
    codigo = leitura["correcoes"][k]["codigo"]
    linhas = montar_linhas(errada, paginas, conferir_copia(errada, paginas)[0])
    return all(x["situacao"] == "Bloqueado" for x in linhas if x["codigo"] == codigo)


casos = [errata(k) for k in range(len(leitura["correcoes"]))]
for k, c in enumerate(leitura["correcoes"]):
    casos += [errata(k, preco_impresso="1" + c["preco_impresso"])] if c["preco_impresso"] else []
    casos += [errata(k, ate="2027-12-25")] if c["ate"] else []
print(f"correção esquecida ou errada: pegou {sum(casos)} de {len(casos)}")


# Erro do fornecedor: a cópia está fiel, o preço impresso é que está errado
def fornecedor(n, fator):
    errada = copy.deepcopy(leitura)
    i = errada["itens"][n]
    i["preco_impresso"] = f"{valor(i['preco_impresso']) * fator:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    linhas = montar_linhas(errada, paginas, [])
    return any(x["codigo"] == i["codigo"] and x["acabamento"] == i["acabamento"] and x["esperado"] for x in linhas)


sem_alerta = [n for n in com_preco if not fornecedor(n, 1)]  # tira os que já destoam no PDF original
for nome, fator in [("com um zero a menos", 0.1), ("com um zero a mais", 10), ("20% mais caro", 1.2)]:
    print(f"fornecedor imprimiu {nome}: avisou {sum(fornecedor(n, fator) for n in sem_alerta)} de {len(sem_alerta)}")

# Leitura correta: nenhuma divergência, e as regras do PDF de exemplo aplicadas
linhas, _, problemas, _ = processar(leitura, pdf)
assert not problemas
if leitura["documento"]["fornecedor"].startswith("Oficina Modelo"):
    por = {(x["codigo"], x["acabamento"], str(x["de"])): x for x in linhas}
    assert len(linhas) == 105  # 104 variações + a banqueta depois da promoção
    assert por["JAT-02", "Grade 2", "2027-01-04"]["situacao"] == "Bloqueado"
    assert por["CAM-01", "Couro", "2027-01-04"]["preco"] == 7940
    assert por["IPE-03", "Grade 1", "2027-01-04"]["produto"] == "Sofá Ipê"  # nome vem da página anterior
    assert por["QUA-45", "Travertino", "2027-01-04"]["preco"] == 2350
    assert str(por["QUA-45", "Travertino", "2027-01-04"]["ate"]) == "2027-03-31"
    assert por["ALE-65", "Freijó", "2027-01-04"]["preco"] == 1390
    assert por["ALE-65", "Freijó", "2027-02-01"]["preco"] == 1650
    assert por["JUC-01", "Couro", "2027-01-04"]["preco"] == 7350  # página escaneada
    print("regras do exemplo: ok")
