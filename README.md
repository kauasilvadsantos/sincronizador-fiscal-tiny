# Sincronizador Fiscal

[![Testes](https://github.com/kauasilvadsantos/sincronizador-fiscal-tiny/actions/workflows/testes.yml/badge.svg)](https://github.com/kauasilvadsantos/sincronizador-fiscal-tiny/actions/workflows/testes.yml)

Lê uma planilha e atualiza NCM, CEST, origem, peso, medidas e localização dos produtos no ERP Tiny/Olist. É um programa de Windows em Python, feito para a Z4 Auto Peças.

**Nesta página:** [o problema](#o-problema) · [cuidados](#o-que-cuida-para-não-estragar-o-cadastro) · [instalar e usar](#instalar-e-usar) · [a planilha](#a-planilha) · [como funciona](#como-funciona) · [organização](#organização-do-código) · [testes](#testes) · [limites](#limites-conhecidos)

## O problema

Produto com NCM ou CEST errado trava a nota fiscal. Acertar o cadastro de centenas de peças à mão são três telas do ERP por produto. Aqui é uma planilha e um clique.

## O que cuida para não estragar o cadastro

| Risco | O que o programa faz |
| --- | --- |
| Gravar no produto errado | Só aceita o SKU idêntico. A pesquisa do Tiny devolve códigos parecidos; se o exato não vier, o produto é pulado e aparece no log |
| Zerar o preço | A API exige o preço em toda gravação. O programa lê o produto inteiro antes; se não conseguir ler, não grava |
| Apagar o que não está na planilha | Célula vazia não altera o campo |
| Errar em lote | O modo simulação confere a planilha inteira sem tocar no Tiny |
| Ser bloqueado pelo Tiny | Espaça as chamadas e, no limite (429), espera um minuto e repete |

## Instalar e usar

**No Windows, sem instalar nada antes:** baixe o repositório, extraia e dê dois cliques em `EXECUTAR.bat`. Ele instala o Python e as bibliotecas, se faltarem, e abre o programa.

**Pelo terminal**, com Python 3.10 ou mais novo:

```bash
git clone https://github.com/kauasilvadsantos/sincronizador-fiscal-tiny
cd sincronizador-fiscal-tiny
pip install -r requirements.txt
python sincronizar_tiny.py
```

**Passo a passo:**

1. Informe o token da API e escolha a versão. A v2 usa um token simples; a v3 usa Bearer OAuth2.
2. Escolha a planilha.
3. Marque **Modo simulação** e inicie. O log mostra o que está faltando.
4. Corrija a planilha, desmarque a simulação e inicie de novo.
5. Se algo falhar, **Salvar Log** guarda a lista. Marque **Mostrar só erros** para achar rápido em lote grande.

## A planilha

Só `SKU` é obrigatória. Os títulos podem ter acento e asterisco, e o cabeçalho não precisa estar na primeira linha.

| Coluna | Exemplo | Como é tratada |
| --- | --- | --- |
| SKU | MOT-001 | tem que ser idêntico ao do Tiny |
| DESCRICAO | Motor elétrico 1/4cv | troca o nome do produto |
| NCM | 8501.10.10 | vira 8 dígitos |
| CEST | 107600 | vira 01.076.00 |
| ORIGEM | 0 ou Nacional | aceita número de 0 a 8 ou texto |
| UNIDADE | UN | maiúsculas |
| SITUACAO | Ativo ou Inativo | |
| PESO LIQUIDO (KG), PESO BRUTO (KG) | 0,35 | vírgula ou ponto |
| LARGURA (CM), ALTURA (CM), COMPRIMENTO (CM) | 12 | medidas da embalagem |
| LOCALIZACAO | A3 | |
| ESTOQUE MINIMO, ESTOQUE MAXIMO | 5, 50 | |

Peso e medidas são gravados só pela API v2.

## Como funciona

```mermaid
flowchart TD
    P[Planilha] --> L[Lê e formata]
    L --> B{SKU idêntico<br>existe no Tiny?}
    B -->|não| X[Pula e registra no log]
    B -->|sim| C{Leu o produto<br>completo?}
    C -->|não| X
    C -->|sim| G[Junta o que já existe<br>com a planilha e grava]
```

## Organização do código

```
sincronizar_tiny.py   abre o programa
sincronizador/
  fiscal.py           formato de NCM, CEST e origem
  planilha.py         acha o cabeçalho e lê o Excel
  tiny.py             APIs v2 e v3, limite e gravação
  tela.py             a janela e o log
tests/                testes com um Tiny de mentira
EXECUTAR.bat          instala o que falta e abre
```

## Testes

```bash
pip install pytest -r requirements.txt
pytest
```

Usam um Tiny de mentira para provar que SKU parecido não é gravado, que o limite faz esperar e repetir, que token inválido é reconhecido e que, sem o produto completo, nada é gravado. Rodam no GitHub a cada envio.

## Segurança

O token fica em `config_tiny.json`, só no computador de quem usa. Esse arquivo, as planilhas e os logs estão no `.gitignore`.

## Limites conhecidos

- São três chamadas por produto, com cerca de dois segundos entre elas: cem produtos levam por volta de dez minutos.
- Não há desfazer. Guarde uma exportação do Tiny antes de um lote grande.

## Mudanças

**1.1.0**
- **Correção:** quando o SKU não existia, o programa usava o primeiro produto parecido da pesquisa. Agora só vale o idêntico.
- **Correção:** a espera do limite e o aviso de token inválido nunca aconteciam, por causa da forma como a resposta era testada.
- No limite, o produto é tentado de novo na mesma rodada.
- Código dividido em partes e testes novos.

---

Desenvolvido por [Kauã Silva Santos](https://kauasilvadsantos.github.io/portfolio/#fiscal)

[Portfólio](https://kauasilvadsantos.github.io/portfolio/) · [LinkedIn](https://www.linkedin.com/in/kau%C3%A3-santos-730109321/) · [Outros projetos](https://github.com/kauasilvadsantos)
