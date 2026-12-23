"""NCM, CEST e origem no formato que o Tiny aceita."""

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
