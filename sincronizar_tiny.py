"""Sincronizador de Dados Fiscais. Uso: python sincronizar_tiny.py"""

import tkinter as tk
from tkinter import messagebox


def main():
    try:
        from sincronizador.tela import App
    except ImportError as e:
        tk.Tk().withdraw()
        messagebox.showerror("Dependência faltando",
                             f"Instale as bibliotecas:\n\n    pip install -r requirements.txt\n\nErro: {e}")
        raise SystemExit(1)
    App().mainloop()


if __name__ == "__main__":
    main()
