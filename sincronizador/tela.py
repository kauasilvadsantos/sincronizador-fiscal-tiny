"""A janela do programa (Tkinter)."""

import json
import os
import threading
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, scrolledtext, ttk

import requests

from .fiscal import normalizar_origem
from .planilha import ler_planilha
from .tiny import TinyAPI

CONFIG_FILE = "config_tiny.json"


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
                status = e.response.status_code if e.response is not None else "?"
                if status == 401:
                    self._log(f"[{i}/{total}] SKU {sku} — ❌ Token inválido ou sem permissão (401).", "erro")
                elif status == 429:
                    self._log(f"[{i}/{total}] SKU {sku} — ⚠ O Tiny manteve o limite de requisições (429) "
                              f"mesmo depois de esperar. Rode de novo mais tarde.", "warn")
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
