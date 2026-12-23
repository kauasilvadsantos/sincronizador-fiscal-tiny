import openpyxl
import pytest
import requests

from sincronizador import tiny
from sincronizador.fiscal import formatar_cest, formatar_ncm, normalizar_origem
from sincronizador.planilha import ler_planilha


class Resposta(requests.Response):
    def __init__(self, status, corpo=None):
        super().__init__()
        self.status_code, self._corpo = status, corpo or {}

    def json(self, **_):
        return self._corpo


@pytest.fixture
def api(monkeypatch):
    monkeypatch.setattr(tiny.time, "sleep", lambda s: None)
    api = tiny.TinyAPI("token-de-exemplo")
    api.fila, api.feitas = [], []

    def request(metodo, url, **o):
        api.feitas.append(url.rsplit("/", 1)[-1])
        return api.fila.pop(0)

    monkeypatch.setattr(api.session, "request", request)
    return api


def pesquisa(*codigos):
    return Resposta(200, {"retorno": {"status": "OK", "produtos": [
        {"produto": {"id": n, "codigo": c}} for n, c in enumerate(codigos, 1)]}})


def test_sku_parecido_nao_vale(api):
    api.fila = [pesquisa("MOT-0010", "MOT-0011")]
    ok, msg = api.sincronizar_produto("MOT-001", "", "85011010", "", "", "", "")
    assert not ok and "nao encontrado" in msg
    assert "produto.alterar.php" not in api.feitas


def test_limite_do_tiny_espera_e_repete(api):
    api.fila = [Resposta(429), pesquisa("MOT-001")]
    assert api.v2_buscar_por_sku("MOT-001")["id"] == 1


def test_token_invalido_chega_como_401(api):
    api.fila = [Resposta(401)]
    with pytest.raises(requests.HTTPError) as e:
        api.v2_buscar_por_sku("MOT-001")
    assert e.value.response.status_code == 401


def test_sem_produto_completo_nao_grava(api):
    api.fila = [pesquisa("MOT-001"), Resposta(200, {"retorno": {"status": "Erro"}})]
    ok, msg = api.sincronizar_produto("MOT-001", "", "85011010", "", "", "", "")
    assert not ok and "preço" in msg


def test_formatos_fiscais():
    assert formatar_ncm("8501.10.10") == "85011010"
    assert formatar_cest(107600) == formatar_cest("01.076.00") == "01.076.00"
    assert [normalizar_origem(v) for v in ("Nacional", 0, "5", "", "x")] == [0, 0, 5, None, None]


def test_planilha_com_acento_e_asterisco(tmp_path):
    wb = openpyxl.Workbook()
    wb.active.append(["Cadastro de exemplo"])
    wb.active.append(["SKU *", "DESCRIÇÃO", "NCM", "PESO LÍQUIDO (KG)"])
    wb.active.append(["MOT-001", "Motor 1/4cv", 85011010, "0,35"])
    wb.save(tmp_path / "p.xlsx")
    p = ler_planilha(tmp_path / "p.xlsx")
    assert (p[0]["sku"], p[0]["descricao"], p[0]["peso_liq"]) == ("MOT-001", "Motor 1/4cv", 0.35)
