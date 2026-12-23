"""Leitura da planilha: acha o cabeçalho e as colunas, com ou sem acento."""

import unicodedata

import openpyxl


def _sem_acento(texto):
    """MAIÚSCULAS, sem acento e sem ' *', para casar cabeçalhos com segurança."""
    s = str(texto or "").strip().upper().replace(" *", "")
    return "".join(c for c in unicodedata.normalize("NFKD", s)
                   if not unicodedata.combining(c))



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
