# Tabela de preços em PDF para planilha

Protótipo. Lê a tabela de um fornecedor em PDF e gera uma planilha com produto, variação e preço. O que deixa dúvida vai para uma lista separada, com o motivo, para uma pessoa decidir.

A divisão do trabalho:

- **A IA copia** o que está impresso. Não corrige e não calcula.
- **O código confere:** lê o PDF de novo sem IA, compara preço por preço, aplica as correções impressas pelo fornecedor e aponta o que foge do padrão dele.
- **O porteiro avalia** (opcional): o Gemini Decision dá a chance de nome e acabamento estarem certos, e manda para a pessoa o que não parece seguro. Nunca libera o que o código parou.
- **A pessoa decide** as pendências e aprova.

## Rodar

```bash
pip install pypdf pillow xlsxwriter pdfplumber
```

Gerar a planilha:

```bash
python tabela_para_planilha.py tabela.pdf saida.xlsx --leitura leitura_ia.json
```

Gerar a mesa de conferência, uma página HTML que mostra cada preço no próprio PDF:

```bash
python mesa_de_conferencia.py tabela.pdf mesa.html --leitura leitura_ia.json
```

Ligar o porteiro (pede `GEMINI_API_KEY` no ambiente; sem resposta dele, tudo vai para a pessoa):

```bash
python tabela_para_planilha.py tabela.pdf saida.xlsx --leitura leitura_ia.json --porteiro
```

Ler sem IA, com regras escritas só para o formato deste fornecedor, e comparar com a leitura da IA:

```bash
python leitura_sem_ia.py tabela.pdf leitura_regras.json --comparar leitura_ia.json
```

O arquivo que sai serve no lugar da leitura da IA, em `--leitura`.

Rodar os testes, que injetam um erro por vez na leitura e contam quantos a conferência pega:

```bash
python teste_conferencia.py tabela.pdf leitura_ia.json
```

```bash
python teste_porteiro.py tabela.pdf leitura_ia.json
```

O PDF do exemplo não está aqui: use o que você recebeu. Com `--leitura`, o script reusa a leitura já feita desse PDF e não precisa de acesso à IA. Sem `--leitura`, ele chama o Claude pelo Claude Code (`claude`, já com login) e grava a leitura nova ao lado da planilha.

Página escaneada precisa do `tesseract` instalado para a segunda leitura. Sem ele, os preços dessa página saem bloqueados.

## Resultado no PDF de exemplo

| | |
|---|---|
| Variações lidas | 104 |
| Preços impressos que bateram na segunda leitura | 103 de 103 |
| Variações que precisaram de uma pessoa | 7 |
| Erros de leitura injetados que a conferência pegou | 301 de 301 |
| Preço do fornecedor com um zero a mais ou a menos | avisou em 194 de 194 |
| Preço do fornecedor 20% mais caro | avisou em 58 de 97 |
| Tempo e custo da leitura | 73 segundos, cerca de US$ 0,33 |

Sem IA, só com regras: 103 de 103 preços certos, 97 de 104 nomes certos (os 7 errados estão na página escaneada) e nenhuma linha lida em outro formato.

### Com modelos menores

O padrão é o Opus 5.6. Para trocar, use `--modelo`, por exemplo `--modelo claude-sonnet-5-6`.

| Modelo | Itens com preço e nome certos | Quadro de correções | Itens para a pessoa | Custo por tabela |
|---|---|---|---|---|
| Opus 5.6 | 104 de 104 | certo | 7 | US$ 0,33 |
| Sonnet 5.6 (1 leitura) | 104 de 104 | certo | 7 | US$ 0,19 |
| Haiku 5.5 (3 leituras) | 104 de 104 nas três | com erro nas três | 13 a 15 | US$ 0,013 |

Os erros do Haiku foram bloqueados pela conferência.

## O que ele ainda não faz

- O código confere preço, não nome. O porteiro existe para isso, mas só foi testado com respostas simuladas: falta rodar com a conta do Google e medir o acerto.
- Não compara com a tabela do mês anterior.
- Depende de o fornecedor usar código de produto.
- Só foi testado em outro formato com uma tabela que eu mesmo criei.
- Para na planilha: não grava em sistema nenhum.

## Arquivos

| Arquivo | O que é |
|---|---|
| `tabela_para_planilha.py` | leitura, conferência e planilha |
| `mesa_de_conferencia.py`, `mesa_modelo.html` | a mesa de conferência |
| `leitura_ia.json` | o que a IA leu no PDF de exemplo |
| `leitura_sem_ia.py` | a versão só com regras |
| `porteiro.py` | a triagem com o Gemini Decision |
| `teste_conferencia.py`, `teste_porteiro.py` | os testes |
| `marca/` | logo e fonte usados na planilha e na mesa. A fonte é a Archivo, sob a licença em `marca/OFL.txt` |
