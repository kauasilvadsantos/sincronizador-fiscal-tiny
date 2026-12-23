# Sincronizador Fiscal

Lê uma planilha e atualiza NCM, CEST, origem, peso, medidas e localização dos produtos no ERP Tiny/Olist. Programa de Windows em Python, feito para a Z4 Auto Peças.

## O problema

Acertar o cadastro fiscal de centenas de produtos à mão são três telas por peça. Aqui é uma planilha e um clique.

## O que cuida para não estragar o cadastro

- **Só grava no SKU idêntico.** A pesquisa do Tiny devolve códigos parecidos; se o SKU exato não vier, o produto é pulado e aparece no log.
- **Lê o produto inteiro antes de gravar.** Sem o preço e o nome atuais em mãos, não grava.
- **Modo simulação.** Confere a planilha sem alterar nada.
- **Respeita o limite do Tiny.** Espaça as chamadas e, se o limite chegar, espera um minuto e tenta de novo.

## Usar

No Windows, dois cliques em `EXECUTAR.bat`. Ele instala o que faltar e abre o programa. Pelo terminal:

```bash
pip install -r requirements.txt
python sincronizar_tiny.py
```

Informe o token, escolha a planilha, rode primeiro com **Modo simulação** e depois para valer.

## A planilha

Só `SKU` é obrigatória. Os títulos podem ter acento e asterisco, e o cabeçalho não precisa estar na primeira linha.

| Coluna | Exemplo |
| --- | --- |
| SKU | MOT-001 |
| DESCRICAO | Motor elétrico 1/4cv |
| NCM | 85011010 |
| CEST | 01.076.00 |
| ORIGEM | 0 ou Nacional |
| UNIDADE, SITUACAO | UN, Ativo |
| PESO LIQUIDO (KG), PESO BRUTO (KG) | 0,35 |
| LARGURA (CM), ALTURA (CM), COMPRIMENTO (CM) | 12 |
| LOCALIZACAO, ESTOQUE MINIMO, ESTOQUE MAXIMO | A3, 5, 50 |

Peso e medidas são gravados só pela API v2.

## Como está organizado

```
sincronizar_tiny.py   abre o programa
sincronizador/
  fiscal.py           formato de NCM, CEST e origem
  planilha.py         leitura do Excel
  tiny.py             APIs v2 e v3 do Tiny
  tela.py             a janela
tests/                testes com um Tiny de mentira
```

## Segurança

O token fica em `config_tiny.json`, só no computador de quem usa. O arquivo e as planilhas estão no `.gitignore`.

---

Kauã Silva Santos
