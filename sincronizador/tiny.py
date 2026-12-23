"""Cliente das APIs v2 e v3 do Tiny: busca, leitura e gravação de produtos."""

import json
import time

import requests

from .fiscal import formatar_cest, formatar_ncm, normalizar_origem

API_V2_BASE = "https://api.tiny.com.br/api2"
API_V3_BASE = "https://api.tiny.com.br/public-api/v3"
TENTATIVAS_429 = 2
ESPERA_429 = 60  # segundos


class TinyAPI:
    def __init__(self, token, versao="v2"):
        self.token  = token.strip()
        self.versao = versao
        self.session = requests.Session()
        # Intervalo entre chamadas para respeitar rate limit (~30 req/min na v2)
        self.intervalo = 2.1  # segundos

    def _chamar(self, metodo, url, **opcoes):
        """Uma chamada ao Tiny. No limite de requisições (429), espera e repete."""
        for tentativa in range(TENTATIVAS_429 + 1):
            resp = self.session.request(metodo, url, **opcoes)
            if resp.status_code != 429 or tentativa == TENTATIVAS_429:
                resp.raise_for_status()
                return resp
            time.sleep(ESPERA_429)

    # ── v2: buscar produto pelo código SKU ──
    def v2_buscar_por_sku(self, sku):
        resp = self._chamar("POST", f"{API_V2_BASE}/produtos.pesquisa.php",
            data={
                "token":    self.token,
                "pesquisa": sku,
                "formato":  "JSON",
            },
            timeout=15,
        )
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
        # Só vale o SKU idêntico: a pesquisa do Tiny devolve parecidos, e gravar
        # no primeiro da lista trocaria o cadastro de outra peça.
        return None

    # ── v2: obter produto COMPLETO (com todos os campos) pelo ID ──
    def v2_obter_completo(self, id_produto):
        resp = self._chamar("POST", f"{API_V2_BASE}/produto.obter.php",
            data={
                "token":   self.token,
                "id":      str(id_produto),
                "formato": "JSON",
            },
            timeout=15,
        )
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
        # Monta payload no formato exato da documentacao
        payload = {
            "produtos": [
                {
                    "produto": produto_completo
                }
            ]
        }

        produto_json = json.dumps(payload, ensure_ascii=False)

        resp = self._chamar("POST", f"{API_V2_BASE}/produto.alterar.php",
            data={
                "token":   self.token,
                "produto": produto_json,
                "formato": "JSON",
            },
            timeout=15,
        )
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
        resp = self._chamar("GET", f"{API_V3_BASE}/produtos",
            headers={"Authorization": f"Bearer {self.token}"},
            params={"codigo": sku, "limit": 5},
            timeout=15,
        )
        data = resp.json()
        itens = data.get("itens", [])
        for item in itens:
            if str(item.get("codigo", "")).strip() == str(sku).strip():
                return item
        return None

    # ── v3: atualizar produto ──
    def v3_atualizar(self, id_produto, campos):
        resp = self._chamar("PUT", f"{API_V3_BASE}/produtos/{id_produto}",
            headers={
                "Authorization": f"Bearer {self.token}",
                "Content-Type":  "application/json",
            },
            json=campos,
            timeout=15,
        )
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
