"""
╔══════════════════════════════════════════════════════════╗
║       SINCRONIZADOR DE DADOS FISCAIS — TINY ERP          ║
║  Lê a planilha Excel e atualiza os produtos via API      ║
╚══════════════════════════════════════════════════════════╝

Dependências (instale uma vez no terminal):
    pip install requests openpyxl

Uso: execute este arquivo com duplo clique ou:
    python sincronizar_tiny.py
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import requests
import openpyxl
import json
import time
import os
import unicodedata
from datetime import datetime


def _sem_acento(texto):
    """MAIÚSCULAS, sem acento e sem ' *', para casar cabeçalhos com segurança."""
    s = str(texto or "").strip().upper().replace(" *", "")
    return "".join(c for c in unicodedata.normalize("NFKD", s)
                   if not unicodedata.combining(c))

# ─────────────────────────────────────────────
#  CONFIGURAÇÃO DA API TINY
#  A API v2 usa token simples (campo "token")
#  A API v3 usa Bearer token (OAuth2)
#  Este script suporta ambas automaticamente.
# ─────────────────────────────────────────────
API_V2_BASE    = "https://api.tiny.com.br/api2"
API_V3_BASE    = "https://api.tiny.com.br/public-api/v3"
CONFIG_FILE    = "config_tiny.json"

# ──────────────────────────────────────────────
#  MAPEAMENTO DE ORIGEM
# ──────────────────────────────────────────────
ORIGEM_MAP = {
    "0": 0, "nacional": 0, "0 - nacional": 0,
    "1": 1, "estrangeira - importação direta": 1, "importado": 1, "1 - estrangeira": 1,
    "2": 2, "estrangeira - adquirida no mercado interno": 2, "2 - estrangeira": 2,
    "3": 3, "3 - nacional": 3,
    "4": 4, "4 - nacional": 4,
    "5": 5, "5 - nacional": 5,
    "6": 6, "6 - estrangeira": 6,
    "7": 7, "7 - estrangeira": 7,
    "8": 8, "8 - nacional": 8,
}

def normalizar_origem(valor):
    """Converte texto ou numero de origem para inteiro aceito pelo Tiny.
    Retorna o inteiro mesmo para valor 0 (antes retornava None e ignorava).
    """
    if valor is None or str(valor).strip() == "" or str(valor).strip() == "None":
        return None
    # Tenta converter direto para inteiro primeiro
    try:
        num = int(float(str(valor).strip()))
        if 0 <= num <= 8:
            return num
    except (ValueError, TypeError):
        pass
    # Tenta pelo mapa de texto
    return ORIGEM_MAP.get(str(valor).strip().lower(), None)

def formatar_ncm(ncm):
    """Remove pontos e deixa só os 8 dígitos."""
    return str(ncm).replace(".", "").replace("-", "").strip().zfill(8)[:8]

def formatar_cest(cest):
    """Formata CEST para o padrao XX.XXX.XX (7 digitos com zeros a esquerda).
    Aceita: 01.076.00 / 107600 / 0107600 / 1076000 etc.
    """
    if not cest:
        return None
    # Remove tudo que nao e digito
    apenas_digitos = str(cest).replace(".", "").replace("-", "").replace("/", "").strip()
    if not apenas_digitos or apenas_digitos == "None":
        return None
    # Garante 7 digitos com zero a esquerda
    apenas_digitos = apenas_digitos.zfill(7)[:7]
    # Retorna no formato XX.XXX.XX
    return f"{apenas_digitos[0:2]}.{apenas_digitos[2:5]}.{apenas_digitos[5:7]}"


# ══════════════════════════════════════════════
#  CLIENTE DA API TINY
# ══════════════════════════════════════════════
class TinyAPI:
    def __init__(self, token, versao="v2"):
        self.token  = token.strip()
        self.versao = versao
        self.session = requests.Session()
        # Intervalo entre chamadas para respeitar rate limit (~30 req/min na v2)
        self.intervalo = 2.1  # segundos

    # ── v2: buscar produto pelo código SKU ──
    def v2_buscar_por_sku(self, sku):
        resp = self.session.post(
            f"{API_V2_BASE}/produtos.pesquisa.php",
            data={
                "token":    self.token,
                "pesquisa": sku,
                "formato":  "JSON",
            },
            timeout=15,
        )
        resp.raise_for_status()
        data = resp.json()
        retorno = data.get("retorno", {})
        if retorno.get("status") != "OK":
            return None
        produtos = retorno.get("produtos", [])
        # Filtra exatamente pelo SKU (a pesquisa retorna parciais)
        for item in produtos:
            p = item.get("produto", {})
            if str(p.get("codigo", "")).strip() == str(sku).strip():
                return p
        # Se nao achou pelo codigo, tenta pelo id direto
        # Tiny as vezes retorna o produto sem "codigo" preenchido
        if produtos:
            return produtos[0].get("produto", {})
        return None

    # ── v2: obter produto COMPLETO (com todos os campos) pelo ID ──
    def v2_obter_completo(self, id_produto):
        resp = self.session.post(
            f"{API_V2_BASE}/produto.obter.php",
            data={
                "token":   self.token,
                "id":      str(id_produto),
                "formato": "JSON",
            },
            timeout=15,
        )
        resp.raise_for_status()
        data = resp.json()
        retorno = data.get("retorno", {})
        if retorno.get("status") != "OK":
            return None
        return retorno.get("produto", None)

    # ── v2: obter produto completo pelo ID interno ──
    def v2_obter_por_id(self, id_produto):
        resp = self.session.post(
            f"{API_V2_BASE}/produto.obter.php",
            data={
                "token":   self.token,
                "id":      id_produto,
                "formato": "JSON",
            },
            timeout=15,
        )
        resp.raise_for_status()
        data = resp.json()
        retorno = data.get("retorno", {})
        if retorno.get("status") != "OK":
            return None
        return retorno.get("produto", None)

    # ── v2: atualizar produto ──
    def v2_atualizar(self, produto_completo):
        """
        Layout CORRETO conforme documentacao oficial Tiny/Olist API v2:
        https://tiny.com.br/api-docs/api2-produtos-alterar

        O campo produto recebe JSON com estrutura:
        {"produtos": [{"produto": {"sequencia": 1, "id": 123, "nome": "...", ...}}]}

        Campos obrigatorios: sequencia, nome, unidade, preco, origem, situacao, tipo
        """
        import json as _json

        # Monta payload no formato exato da documentacao
        payload = {
            "produtos": [
                {
                    "produto": produto_completo
                }
            ]
        }

        produto_json = _json.dumps(payload, ensure_ascii=False)

        resp = self.session.post(
            f"{API_V2_BASE}/produto.alterar.php",
            data={
                "token":   self.token,
                "produto": produto_json,
                "formato": "JSON",
            },
            timeout=15,
        )
        resp.raise_for_status()
        raw = resp.text

        try:
            data = resp.json()
        except Exception:
            return False, [f"Resposta invalida: {raw[:300]}"]

        retorno = data.get("retorno", {})
        status  = retorno.get("status", "")

        if status == "OK":
            registros = retorno.get("registros", [])
            for reg in registros:
                r = reg.get("registro", {})
                if r.get("status") != "OK":
                    return False, [str(r.get("erros", r))]
            return True, []

        erros = [str(retorno.get("erros", raw[:300]))]
        return False, erros

    # ── v3: buscar produto pelo SKU ──
    def v3_buscar_por_sku(self, sku):
        resp = self.session.get(
            f"{API_V3_BASE}/produtos",
            headers={"Authorization": f"Bearer {self.token}"},
            params={"codigo": sku, "limit": 5},
            timeout=15,
        )
        resp.raise_for_status()
        data = resp.json()
        itens = data.get("itens", [])
        for item in itens:
            if str(item.get("codigo", "")).strip() == str(sku).strip():
                return item
        return None

    # ── v3: atualizar produto ──
    def v3_atualizar(self, id_produto, campos):
        resp = self.session.put(
            f"{API_V3_BASE}/produtos/{id_produto}",
            headers={
                "Authorization": f"Bearer {self.token}",
                "Content-Type":  "application/json",
            },
            json=campos,
            timeout=15,
        )
        resp.raise_for_status()
        return resp.status_code in (200, 204), []

    # ── Método unificado: buscar + atualizar ──
    def sincronizar_produto(self, sku, descricao, ncm, cest, origem, unidade, situacao, peso_liq="", peso_bruto="", largura="", altura="", comprimento="", localizacao="", estoque_min="", estoque_max=""):
        time.sleep(self.intervalo)

        if self.versao == "v2":
            # Passo 1: busca pelo SKU para obter o ID interno
            produto_resumo = self.v2_buscar_por_sku(sku)
            if not produto_resumo:
                return False, f"SKU '{sku}' nao encontrado no Tiny"

            id_produto = produto_resumo.get("id")
            if not id_produto:
                return False, f"SKU '{sku}' encontrado mas sem ID interno"

            # Passo 2: obtem produto completo (necessario para o alterar)
            time.sleep(self.intervalo)
            produto = self.v2_obter_completo(id_produto)
            if not produto:
                # SEGURANÇA: sem o produto completo não temos o preço/nome reais.
                # Como o produto.alterar exige o preço, prosseguir poderia GRAVAR
                # preço 0 no produto. Melhor abortar este SKU e avisar.
                return False, ("não li o produto completo (preço/nome) — pulei "
                               "para não arriscar sobrescrever o preço")

            # Passo 3: monta produto completo com todos os campos obrigatorios
            # Parte com dados do Tiny (base) + dados da planilha (alteracoes)
            preco_tiny = produto.get("preco", "0") or "0"
            try:
                preco_float = float(str(preco_tiny).replace(",", "."))
            except Exception:
                preco_float = 0.0

            campos = {
                "sequencia": 1,
                "id":        int(id_produto),
                "codigo":    str(produto.get("codigo", sku)),
                "nome":      str(produto.get("nome", "")),
                "unidade":   str(produto.get("unidade", "UN")),
                "preco":     preco_float,
                "situacao":  str(produto.get("situacao", "A")),
                "tipo":      str(produto.get("tipo", "P")),
                "origem":    str(produto.get("origem", "0")),
            }

            # ── Aplica SEMPRE os valores da planilha (sobrescreve o Tiny)
            # Nome/Descricao — sempre sobrescreve se vier preenchido na planilha
            descricao_limpa = str(descricao).strip() if descricao else ""
            if descricao_limpa and descricao_limpa.lower() != "none":
                campos["nome"] = descricao_limpa

            # NCM
            if ncm and str(ncm).strip():
                campos["ncm"] = formatar_ncm(ncm)

            # CEST
            if cest and str(cest).strip() not in ("", "None"):
                campos["cest"] = formatar_cest(cest)

            # Unidade
            if unidade and str(unidade).strip():
                campos["unidade"] = str(unidade).strip().upper()

            # Situacao
            if situacao and str(situacao).strip() in ("Ativo", "A"):
                campos["situacao"] = "A"
            elif situacao and str(situacao).strip() in ("Inativo", "I"):
                campos["situacao"] = "I"

            # Origem
            orig_num = normalizar_origem(origem)
            if orig_num is not None:
                campos["origem"] = orig_num

            # Peso liquido
            if peso_liq != "" and peso_liq is not None:
                try: campos["peso_liquido"] = float(str(peso_liq).replace(",", "."))
                except Exception: pass

            # Peso bruto
            if peso_bruto != "" and peso_bruto is not None:
                try: campos["peso_bruto"] = float(str(peso_bruto).replace(",", "."))
                except Exception: pass

            # Dimensoes da embalagem (em cm)
            if largura != "" and largura is not None:
                try: campos["largura_embalagem"] = float(str(largura).replace(",", "."))
                except Exception: pass

            if altura != "" and altura is not None:
                try: campos["altura_embalagem"] = float(str(altura).replace(",", "."))
                except Exception: pass

            if comprimento != "" and comprimento is not None:
                try: campos["comprimento_embalagem"] = float(str(comprimento).replace(",", "."))
                except Exception: pass

            # Localização física no estoque
            if localizacao and str(localizacao).strip() not in ("", "None"):
                campos["localizacao"] = str(localizacao).strip()

            # Estoque mínimo
            if estoque_min != "" and estoque_min is not None:
                try: campos["estoque_minimo"] = float(str(estoque_min).replace(",", "."))
                except Exception: pass

            # Estoque máximo
            if estoque_max != "" and estoque_max is not None:
                try: campos["estoque_maximo"] = float(str(estoque_max).replace(",", "."))
                except Exception: pass

            time.sleep(self.intervalo)

            ok, erros = self.v2_atualizar(campos)
            if ok:
                def val(k, sufixo=""):
                    v = campos.get(k)
                    return f"{v}{sufixo}" if v is not None and str(v).strip() not in ("", "None") else "—"

                detalhes = (
                    f"\n      NCM: {val('ncm')}"
                    f"  |  CEST: {val('cest')}"
                    f"  |  Origem: {val('origem')}"
                    f"\n      P.Liq: {val('peso_liquido','kg')}"
                    f"  |  P.Brt: {val('peso_bruto','kg')}"
                    f"  |  Largura: {val('largura_embalagem','cm')}"
                    f"  |  Altura: {val('altura_embalagem','cm')}"
                    f"  |  Comprimento: {val('comprimento_embalagem','cm')}"
                    f"\n      Localização: {val('localizacao')}"
                    f"  |  Est.Mín: {val('estoque_minimo')}"
                    f"  |  Est.Máx: {val('estoque_maximo')}"
                )
                return True, f"Atualizado (ID: {id_produto}){detalhes}"
            else:
                msgs = "; ".join([str(e) for e in erros]) if erros else "Erro desconhecido"
                return False, f"Erro ao atualizar: {msgs}"

        else:  # v3
            produto = self.v3_buscar_por_sku(sku)
            if not produto:
                return False, f"SKU '{sku}' não encontrado no Tiny"

            id_produto = produto.get("id")
            campos = {}
            if descricao: campos["descricao"] = descricao
            if ncm:       campos["ncm"]       = formatar_ncm(ncm)
            if cest:      campos["cest"]      = formatar_cest(cest)
            if unidade:   campos["unidade"]   = str(unidade).strip().upper()
            if situacao:  campos["situacao"]  = str(situacao).strip()

            orig_num = normalizar_origem(origem)
            if orig_num is not None:
                campos["origem"] = orig_num

            if localizacao and str(localizacao).strip() not in ("", "None"):
                campos["localizacao"] = str(localizacao).strip()
            if estoque_min != "" and estoque_min is not None:
                try: campos["estoque_minimo"] = float(str(estoque_min).replace(",", "."))
                except Exception: pass
            if estoque_max != "" and estoque_max is not None:
                try: campos["estoque_maximo"] = float(str(estoque_max).replace(",", "."))
                except Exception: pass

            time.sleep(self.intervalo)
            ok, erros = self.v3_atualizar(id_produto, campos)
            if ok:
                return True, f"✓ Atualizado (ID Tiny: {id_produto})"
            else:
                return False, f"Erro ao atualizar produto ID {id_produto}"


# ══════════════════════════════════════════════
#  LEITURA DA PLANILHA
# ══════════════════════════════════════════════
def ler_planilha(caminho):
    """Retorna lista de dicts com os dados de cada linha."""
    wb = openpyxl.load_workbook(caminho, data_only=True)
    ws = wb.active

    # Encontra linha de cabeçalho (linha com "SKU *" ou "SKU")
    header_row = None
    for row in ws.iter_rows():
        for cell in row:
            val = str(cell.value or "").strip().upper()
            if val in ("SKU *", "SKU"):
                header_row = cell.row
                break
        if header_row:
            break

    if not header_row:
        raise ValueError("Cabeçalho 'SKU' não encontrado na planilha.")

    # Mapeia colunas pelo cabeçalho (sem acento, MAIÚSCULAS, sem ' *')
    col_map = {}
    for cell in ws[header_row]:
        col_map[_sem_acento(cell.value)] = cell.column

    produtos = []
    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        sku = str(row[col_map.get("SKU", 1) - 1] or "").strip()
        if not sku or sku.lower() == "none":
            continue

        def get(nome, default=""):
            idx = col_map.get(nome, None)
            if idx is None:
                return default
            val = row[idx - 1]
            return str(val).strip() if val is not None else default

        def get_num(nome, default=""):
            idx2 = col_map.get(nome, None)
            if idx2 is None:
                return default
            val = row[idx2 - 1]
            if val is None or str(val).strip() in ("", "None"):
                return default
            try:
                # Remove separador de milhar e troca virgula por ponto
                # Ex: "1.350,500" -> "1350.500" | "0,350" -> "0.350"
                val_str = str(val).strip()
                # Se tem virgula E ponto: ponto e milhar, virgula e decimal
                if "." in val_str and "," in val_str:
                    val_str = val_str.replace(".", "").replace(",", ".")
                else:
                    val_str = val_str.replace(",", ".")
                return float(val_str)
            except Exception:
                return default

        produtos.append({
            "sku":           sku,
            "descricao":     get("DESCRICAO"),
            "ncm":           get("NCM"),
            "cest":          get("CEST"),
            "origem":        get("ORIGEM"),
            "unidade":       get("UNIDADE"),
            "situacao":      get("SITUACAO"),
            "peso_liq":      get_num("PESO LIQUIDO (KG)"),
            "peso_bruto":    get_num("PESO BRUTO (KG)"),
            "largura":       get_num("LARGURA (CM)"),
            "altura":        get_num("ALTURA (CM)"),
            "comprimento":   get_num("COMPRIMENTO (CM)"),
            "localizacao":   get("LOCALIZACAO"),
            "estoque_min":   get_num("ESTOQUE MINIMO"),
            "estoque_max":   get_num("ESTOQUE MAXIMO"),
        })

    return produtos


# ══════════════════════════════════════════════
#  INTERFACE GRÁFICA
# ══════════════════════════════════════════════
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Sincronizador Dados Fiscais — Tiny ERP")
        self.geometry("780x620")
        self.resizable(True, True)
        self.configure(bg="#0D2137")
        self.minsize(680, 500)

        self.config_data = self._carregar_config()
        self._build_ui()

    # ── Persistência de configuração ──
    def _carregar_config(self):
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE) as f:
                    return json.load(f)
            except Exception:
                pass
        return {"token": "", "versao": "v2", "planilha": ""}

    def _salvar_config(self):
        data = {
            "token":    self.entry_token.get().strip(),
            "versao":   self.var_versao.get(),
            "planilha": self.entry_planilha.get().strip(),
        }
        with open(CONFIG_FILE, "w") as f:
            json.dump(data, f, indent=2)

    # ── Construção da UI ──
    def _build_ui(self):
        PAD = 12
        BG  = "#0D2137"
        BG2 = "#152644"
        ACC = "#F97316"
        FG  = "#E8EEF8"
        FG2 = "#8BAED0"

        # ── Título
        tk.Label(self, text="SINCRONIZADOR TINY ERP", font=("Arial", 15, "bold"),
                 bg=BG, fg=ACC).pack(pady=(PAD, 2))
        tk.Label(self, text="NCM · CEST · Origem · Unidade · Descrição · Localização · Estoque Mín/Máx",
                 font=("Arial", 9), bg=BG, fg=FG2).pack(pady=(0, PAD))

        # ── Frame configurações
        frm = tk.Frame(self, bg=BG2, padx=PAD, pady=PAD, relief="flat")
        frm.pack(fill="x", padx=PAD, pady=(0, 8))

        # Token
        tk.Label(frm, text="Token / Bearer da API Tiny:", font=("Arial", 9, "bold"),
                 bg=BG2, fg=ACC).grid(row=0, column=0, sticky="w", pady=3)
        self.entry_token = tk.Entry(frm, width=55, show="*", font=("Courier", 9),
                                    bg="#0A1220", fg=FG, insertbackground=FG,
                                    relief="flat", bd=4)
        self.entry_token.grid(row=0, column=1, sticky="ew", padx=(6, 0), pady=3)
        self.entry_token.insert(0, self.config_data.get("token", ""))

        btn_show = tk.Button(frm, text="👁", font=("Arial", 9), bg=BG2, fg=FG2,
                             relief="flat", cursor="hand2",
                             command=self._toggle_token)
        btn_show.grid(row=0, column=2, padx=(4, 0))

        # Versão da API
        tk.Label(frm, text="Versão da API:", font=("Arial", 9, "bold"),
                 bg=BG2, fg=ACC).grid(row=1, column=0, sticky="w", pady=3)
        self.var_versao = tk.StringVar(value=self.config_data.get("versao", "v2"))
        frm_v = tk.Frame(frm, bg=BG2)
        frm_v.grid(row=1, column=1, sticky="w", padx=(6, 0))
        tk.Radiobutton(frm_v, text="API v2  (Token simples — mais comum)",
                       variable=self.var_versao, value="v2",
                       bg=BG2, fg=FG, selectcolor=BG, activebackground=BG2,
                       font=("Arial", 9)).pack(side="left")
        tk.Radiobutton(frm_v, text="API v3  (Bearer OAuth2)",
                       variable=self.var_versao, value="v3",
                       bg=BG2, fg=FG, selectcolor=BG, activebackground=BG2,
                       font=("Arial", 9)).pack(side="left", padx=(12, 0))

        # Planilha
        tk.Label(frm, text="Planilha Excel:", font=("Arial", 9, "bold"),
                 bg=BG2, fg=ACC).grid(row=2, column=0, sticky="w", pady=3)
        self.entry_planilha = tk.Entry(frm, width=55, font=("Arial", 9),
                                       bg="#0A1220", fg=FG, insertbackground=FG,
                                       relief="flat", bd=4)
        self.entry_planilha.grid(row=2, column=1, sticky="ew", padx=(6, 0), pady=3)
        self.entry_planilha.insert(0, self.config_data.get("planilha", ""))
        tk.Button(frm, text="📂 Procurar", font=("Arial", 9), bg=ACC, fg="white",
                  relief="flat", cursor="hand2", padx=6,
                  command=self._escolher_planilha).grid(row=2, column=2, padx=(4, 0))

        frm.columnconfigure(1, weight=1)

        # ── Opções
        frm_opt = tk.Frame(self, bg=BG, padx=PAD)
        frm_opt.pack(fill="x", padx=PAD, pady=(0, 6))

        self.var_dry = tk.BooleanVar(value=False)
        tk.Checkbutton(frm_opt, text="🔍 Modo simulação (não altera nada no Tiny — apenas testa)",
                       variable=self.var_dry, bg=BG, fg=FG,
                       selectcolor=BG2, activebackground=BG,
                       font=("Arial", 9)).pack(side="left")

        self.var_somente_erros = tk.BooleanVar(value=False)
        tk.Checkbutton(frm_opt, text="Mostrar só erros no log",
                       variable=self.var_somente_erros, bg=BG, fg=FG,
                       selectcolor=BG2, activebackground=BG,
                       font=("Arial", 9)).pack(side="left", padx=(16, 0))

        # ── Barra de progresso + status
        frm_prog = tk.Frame(self, bg=BG, padx=PAD)
        frm_prog.pack(fill="x", padx=PAD, pady=(0, 4))

        self.lbl_status = tk.Label(frm_prog, text="Aguardando...", font=("Arial", 9),
                                   bg=BG, fg=FG2, anchor="w")
        self.lbl_status.pack(fill="x")

        self.progress = ttk.Progressbar(frm_prog, mode="determinate", length=400)
        self.progress.pack(fill="x", pady=(2, 0))

        style = ttk.Style()
        style.theme_use("default")
        style.configure("TProgressbar", troughcolor="#152644",
                        background="#F97316", thickness=14)

        # ── Log
        tk.Label(self, text="LOG DE EXECUÇÃO", font=("Arial", 8, "bold"),
                 bg=BG, fg=FG2, anchor="w").pack(fill="x", padx=PAD)

        self.log = scrolledtext.ScrolledText(
            self, height=14, font=("Courier", 8),
            bg="#060D18", fg="#A8D8A8", insertbackground=FG,
            relief="flat", bd=0, padx=6, pady=4,
            state="disabled",
        )
        self.log.pack(fill="both", expand=True, padx=PAD, pady=(2, 6))
        # Tags de cor no log
        self.log.tag_config("ok",    foreground="#22C55E")
        self.log.tag_config("erro",  foreground="#EF4444")
        self.log.tag_config("info",  foreground="#93C5FD")
        self.log.tag_config("warn",  foreground="#F97316")
        self.log.tag_config("title", foreground="#FFFFFF", font=("Courier", 8, "bold"))

        # ── Botões
        frm_btn = tk.Frame(self, bg=BG, padx=PAD, pady=6)
        frm_btn.pack(fill="x")

        self.btn_iniciar = tk.Button(
            frm_btn, text="▶  INICIAR SINCRONIZAÇÃO", font=("Arial", 10, "bold"),
            bg=ACC, fg="white", relief="flat", padx=20, pady=6,
            cursor="hand2", command=self._iniciar,
        )
        self.btn_iniciar.pack(side="left")

        tk.Button(frm_btn, text="🗑 Limpar Log", font=("Arial", 9),
                  bg=BG2, fg=FG2, relief="flat", padx=10, pady=6,
                  cursor="hand2", command=self._limpar_log).pack(side="left", padx=(8, 0))

        tk.Button(frm_btn, text="💾 Salvar Log", font=("Arial", 9),
                  bg=BG2, fg=FG2, relief="flat", padx=10, pady=6,
                  cursor="hand2", command=self._salvar_log).pack(side="left", padx=(8, 0))

        self.lbl_resumo = tk.Label(frm_btn, text="", font=("Arial", 9, "bold"),
                                   bg=BG, fg=ACC, anchor="e")
        self.lbl_resumo.pack(side="right", padx=4)

    def _toggle_token(self):
        atual = self.entry_token.cget("show")
        self.entry_token.config(show="" if atual == "*" else "*")

    def _escolher_planilha(self):
        path = filedialog.askopenfilename(
            title="Selecionar planilha Excel",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos", "*.*")],
        )
        if path:
            self.entry_planilha.delete(0, tk.END)
            self.entry_planilha.insert(0, path)

    def _log(self, texto, tag="info"):
        self.log.config(state="normal")
        self.log.insert(tk.END, texto + "\n", tag)
        self.log.see(tk.END)
        self.log.config(state="disabled")

    def _limpar_log(self):
        self.log.config(state="normal")
        self.log.delete("1.0", tk.END)
        self.log.config(state="disabled")

    def _salvar_log(self):
        conteudo = self.log.get("1.0", tk.END)
        path = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("Texto", "*.txt")],
            initialfile=f"log_sync_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt",
        )
        if path:
            with open(path, "w", encoding="utf-8") as f:
                f.write(conteudo)
            messagebox.showinfo("Salvo", f"Log salvo em:\n{path}")

    def _set_status(self, texto):
        self.lbl_status.config(text=texto)
        self.update_idletasks()

    # ── Iniciar sincronização em thread separada ──
    def _iniciar(self):
        token    = self.entry_token.get().strip()
        versao   = self.var_versao.get()
        planilha = self.entry_planilha.get().strip()

        if not token:
            messagebox.showerror("Erro", "Informe o Token da API Tiny.")
            return
        if not planilha or not os.path.exists(planilha):
            messagebox.showerror("Erro", "Selecione uma planilha Excel válida.")
            return

        self._salvar_config()
        self.btn_iniciar.config(state="disabled", text="⏳ Sincronizando...")
        self._limpar_log()
        self.lbl_resumo.config(text="")

        thread = threading.Thread(
            target=self._executar,
            args=(token, versao, planilha),
            daemon=True,
        )
        thread.start()

    def _executar(self, token, versao, planilha):
        dry_run      = self.var_dry.get()
        so_erros     = self.var_somente_erros.get()
        hora_inicio  = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

        self._log(f"{'='*60}", "title")
        self._log(f"  SINCRONIZAÇÃO TINY ERP — {hora_inicio}", "title")
        self._log(f"  Modo: {'SIMULAÇÃO (dry-run)' if dry_run else 'REAL'} | API {versao.upper()}", "title")
        self._log(f"{'='*60}", "title")

        # Leitura da planilha
        try:
            self._set_status("📋 Lendo planilha...")
            produtos = ler_planilha(planilha)
            self._log(f"\n📋 {len(produtos)} produtos encontrados na planilha.\n", "info")
        except Exception as e:
            self._log(f"❌ Erro ao ler planilha: {e}", "erro")
            self._finalizar(0, 0, 0)
            return

        if not produtos:
            self._log("⚠️  Nenhum produto para sincronizar.", "warn")
            self._finalizar(0, 0, 0)
            return

        api = TinyAPI(token, versao)
        total  = len(produtos)
        ok     = 0
        erros  = 0
        pulados = 0

        self.progress["maximum"] = total
        self.progress["value"]   = 0

        for i, p in enumerate(produtos, start=1):
            sku = p["sku"]
            self._set_status(f"Processando {i}/{total} — SKU: {sku}")
            self.progress["value"] = i
            self.update_idletasks()

            if dry_run:
                # Modo simulação: só valida os dados
                orig = normalizar_origem(p["origem"])
                avisos = []
                if not p["ncm"]:
                    avisos.append("NCM vazio")
                if orig is None and p["origem"]:
                    avisos.append(f"Origem '{p['origem']}' inválida")
                if avisos:
                    msg = f"[{i}/{total}] SKU {sku} — ⚠ {', '.join(avisos)}"
                    self._log(msg, "warn")
                    erros += 1
                else:
                    if not so_erros:
                        self._log(f"[{i}/{total}] SKU {sku} — 🔍 OK (simulação)", "ok")
                    ok += 1
                continue

            try:
                sucesso, msg = api.sincronizar_produto(
                    sku          = p["sku"],
                    descricao    = p["descricao"],
                    ncm          = p["ncm"],
                    cest         = p["cest"],
                    origem       = p["origem"],
                    unidade      = p["unidade"],
                    situacao     = p["situacao"],
                    peso_liq     = p.get("peso_liq", ""),
                    peso_bruto   = p.get("peso_bruto", ""),
                    largura      = p.get("largura", ""),
                    altura       = p.get("altura", ""),
                    comprimento  = p.get("comprimento", ""),
                    localizacao  = p.get("localizacao", ""),
                    estoque_min  = p.get("estoque_min", ""),
                    estoque_max  = p.get("estoque_max", ""),
                )
                if sucesso:
                    ok += 1
                    if not so_erros:
                        self._log(f"[{i}/{total}] SKU {sku} — {msg}", "ok")
                else:
                    erros += 1
                    self._log(f"[{i}/{total}] SKU {sku} — ❌ {msg}", "erro")

            except requests.exceptions.ConnectionError:
                erros += 1
                self._log(f"[{i}/{total}] SKU {sku} — ❌ Sem conexão com a internet.", "erro")
            except requests.exceptions.HTTPError as e:
                erros += 1
                status = e.response.status_code if e.response else "?"
                if status == 401:
                    self._log(f"[{i}/{total}] SKU {sku} — ❌ Token inválido ou sem permissão (401).", "erro")
                elif status == 429:
                    self._log(f"[{i}/{total}] SKU {sku} — ⚠ Rate limit (429): aguardei 60s. "
                              f"Rode de novo depois para reprocessar os que falharam.", "warn")
                    time.sleep(60)
                else:
                    self._log(f"[{i}/{total}] SKU {sku} — ❌ Erro HTTP {status}: {e}", "erro")
            except Exception as e:
                erros += 1
                self._log(f"[{i}/{total}] SKU {sku} — ❌ {type(e).__name__}: {e}", "erro")

        self._finalizar(ok, erros, pulados, total)

    def _finalizar(self, ok, erros, pulados, total=0):
        self._log(f"\n{'='*60}", "title")
        self._log(f"  CONCLUÍDO — {datetime.now().strftime('%H:%M:%S')}", "title")
        if total:
            self._log(f"  ✅ Atualizados com sucesso: {ok}", "ok")
            if erros:
                self._log(f"  ❌ Com erro:               {erros}", "erro")
            self._log(f"  📊 Total processado:        {total}", "info")
        self._log(f"{'='*60}", "title")

        resumo = f"✅ {ok} ok"
        if erros:
            resumo += f"  ❌ {erros} erros"
        self.lbl_resumo.config(text=resumo)
        self._set_status("Sincronização concluída.")
        self.progress["value"] = total or 0
        self.btn_iniciar.config(state="normal", text="▶  INICIAR SINCRONIZAÇÃO")


# ══════════════════════════════════════════════
#  PONTO DE ENTRADA
# ══════════════════════════════════════════════
if __name__ == "__main__":
    # Verifica dependências antes de abrir a janela
    try:
        import requests
        import openpyxl
    except ImportError as e:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(
            "Dependência faltando",
            f"Instale as bibliotecas necessárias:\n\n"
            f"    pip install requests openpyxl\n\n"
            f"Erro: {e}"
        )
        raise SystemExit(1)

    app = App()
    app.mainloop()
