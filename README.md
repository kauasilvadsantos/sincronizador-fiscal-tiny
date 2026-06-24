# ⚙️ Sincronizador de Dados Fiscais — ERP Tiny

> Automação de atualização em massa de produtos via API Tiny · Python · Tkinter · API REST v2/v3

App desktop que lê uma planilha Excel e atualiza automaticamente os dados fiscais e cadastrais de produtos no ERP Tiny via API, eliminando 100% do processo manual.

Desenvolvido para operações de e-commerce em marketplaces (Mercado Livre, Shopee) onde manter NCM, CEST e origem corretos é requisito fiscal obrigatório.

---

## O problema

Atualizar campos fiscais de centenas de SKUs no Tiny (NCM, CEST, origem, peso, dimensões) manualmente é inviável em escala. Cada produto exige pelo menos 3 telas no ERP. Este script automatiza o fluxo completo via API: lê a planilha → busca o produto → preserva os dados existentes → aplica só o que mudou.

---

## Funcionalidades

- **Suporte a API v2 e v3** — detecta automaticamente pelo token; v2 usa token simples, v3 usa Bearer OAuth2
- **Modo simulação (dry-run)** — valida todos os dados da planilha sem alterar nada no Tiny
- **Preservação de dados** — busca o produto completo antes de alterar para não sobrescrever preço, nome ou estoque
- **Rate limiting automático** — respeita o limite da API (~30 req/min) com intervalo configurável entre chamadas
- **Retry em 429** — detecta rate limit e aguarda 60s automaticamente
- **Log colorido em tempo real** — verde = ok, vermelho = erro, laranja = aviso
- **Export de log** — salva o resultado da sincronização em `.txt`
- **Filtro "mostrar só erros"** — útil para reprocessar falhas em lotes grandes
- **Instalação zero-clique** — `EXECUTAR.bat` instala Python e dependências automaticamente se necessário

### Campos sincronizados

| Campo | Descrição |
|---|---|
| NCM | Código fiscal (8 dígitos, formatado automaticamente) |
| CEST | Código CEST (formato XX.XXX.XX) |
| Origem | 0–8 (aceita texto ou número, ex: "Nacional", "0", "Importado") |
| Unidade | UN, PC, KG etc. |
| Descrição | Nome do produto |
| Situação | Ativo / Inativo |
| Peso líquido / bruto | Em kg |
| Largura / Altura / Comprimento | Em cm (embalagem) |
| Localização | Endereço físico no estoque |
| Estoque mínimo / máximo | Controle de reposição |

---

## Como usar

### Opção 1 — Windows (sem configuração)

```
Duplo clique em EXECUTAR.bat
```

O `.bat` verifica se Python está instalado, instala automaticamente se necessário, instala `requests` e `openpyxl`, e abre o app.

### Opção 2 — Terminal

```bash
pip install requests openpyxl
python sincronizar_tiny.py
```

### Configuração

1. Copie `config_tiny.example.json` → `config_tiny.json`
2. Preencha seu token no app (campo "Token / Bearer da API Tiny")
3. Selecione a planilha Excel no botão 📂
4. Opcional: marque **Modo simulação** para validar antes de aplicar
5. Clique em **▶ INICIAR SINCRONIZAÇÃO**

---

## Estrutura da planilha Excel

A planilha deve conter uma linha de cabeçalho com as colunas abaixo (aceitam `*` no nome e variações de acento):

| Coluna | Obrigatório | Exemplo |
|---|---|---|
| SKU | ✅ | `MOT-001` |
| DESCRICAO | — | `Motor Elétrico 1/4cv` |
| NCM | — | `85011010` |
| CEST | — | `01.076.00` |
| ORIGEM | — | `0` ou `Nacional` |
| UNIDADE | — | `UN` |
| SITUACAO | — | `Ativo` |
| PESO LIQUIDO (KG) | — | `0.35` |
| PESO BRUTO (KG) | — | `0.45` |
| LARGURA (CM) | — | `12` |
| ALTURA (CM) | — | `8` |
| COMPRIMENTO (CM) | — | `20` |
| LOCALIZACAO | — | `Prateleira A3` |
| ESTOQUE MINIMO | — | `5` |
| ESTOQUE MAXIMO | — | `50` |

---

## Arquitetura

```
sincronizar_tiny.py
├── TinyAPI          # Cliente HTTP (v2 e v3): busca, leitura e atualização
│   ├── v2_buscar_por_sku()
│   ├── v2_obter_completo()   ← preserva preço/nome antes de alterar
│   ├── v2_atualizar()        ← payload exato conforme doc oficial Tiny
│   ├── v3_buscar_por_sku()
│   └── v3_atualizar()
├── ler_planilha()   # Leitura do Excel com mapeamento dinâmico de colunas
├── normalizar_origem()   # Aceita texto OU código numérico
├── formatar_ncm()        # Garante 8 dígitos
├── formatar_cest()       # Garante formato XX.XXX.XX
└── App (Tkinter)    # Interface desktop com log colorido e barra de progresso
```

---

## Stack

| | |
|---|---|
| Linguagem | Python 3.10+ |
| Interface | Tkinter (ttk) |
| HTTP | requests |
| Planilha | openpyxl |
| API | Tiny ERP v2 e v3 |
| Deploy | `.bat` auto-instalável (Windows) |

---

## Contexto

Desenvolvido para automação de operações fiscais na **Z4 Auto** (e-commerce de peças automotivas em SP). Integra com o ERP Tiny via API REST como parte de um pipeline maior de automação que inclui agentes de IA, n8n e integrações com Mercado Livre e Shopee.

---

## Segurança

O arquivo `config_tiny.json` contém o token da sua conta Tiny. Ele está bloqueado no `.gitignore` e **nunca deve ser commitado**. Use `config_tiny.example.json` como referência.

---

*Z4 Auto · São Paulo, SP*
