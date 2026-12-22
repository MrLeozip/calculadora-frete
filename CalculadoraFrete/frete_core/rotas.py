"""Distância rodoviária pelo openrouteservice (HeiGIT), perfil caminhão (driving-hgv).

Endereço novo desde 2026: api.heigit.org (o antigo api.openrouteservice.org dá só 10% da cota).
Chave grátis em https://account.heigit.org – plano Standard: 2.000 rotas por dia.
"""
import json
import urllib.error
import urllib.request

URL_BASE = "https://api.heigit.org/openrouteservice"
PERFIL = "driving-hgv"


class ErroRota(Exception):
    pass


def _mensagem_http(codigo, corpo):
    detalhe = ""
    try:
        dados = json.loads(corpo)
        err = dados.get("error", dados)
        if isinstance(err, dict):
            detalhe = str(err.get("message") or err)
        else:
            detalhe = str(err)
    except Exception:
        detalhe = (corpo or "")[:200]
    if codigo in (401, 403):
        return f"Chave do openrouteservice recusada ({codigo}). Confira a chave em Configurações. {detalhe}"
    if codigo == 429:
        return "Limite de consultas do openrouteservice atingido (2.000 por dia / 40 por minuto). Tente mais tarde."
    return f"O serviço de rotas respondeu erro {codigo}: {detalhe}"


def distancia_km(chave, origem, destino, preferencia="recommended", base_url=URL_BASE, timeout=30):
    """origem/destino = (lat, lon). preferencia: 'recommended', 'fastest' ou 'shortest'.
    Retorna a distância em km (float)."""
    if not chave:
        raise ErroRota("Cadastre a chave do openrouteservice em Configurações.")
    url = f"{base_url}/v2/directions/{PERFIL}/json"
    corpo = {
        "coordinates": [[origem[1], origem[0]], [destino[1], destino[0]]],
        "preference": preferencia,
        "radiuses": [-1, -1],
    }
    req = urllib.request.Request(
        url,
        data=json.dumps(corpo).encode("utf-8"),
        headers={
            "Authorization": chave.strip(),
            "Content-Type": "application/json",
            "Accept": "application/json",
            "User-Agent": "CalculadoraFrete/1.0",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            dados = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        try:
            texto = e.read().decode("utf-8", "replace")
        except Exception:
            texto = ""
        raise ErroRota(_mensagem_http(e.code, texto)) from None
    except urllib.error.URLError as e:
        raise ErroRota(f"Sem conexão com o serviço de rotas ({e.reason}). Verifique a internet.") from None
    except TimeoutError:
        raise ErroRota("O serviço de rotas demorou demais para responder. Tente de novo.") from None
    try:
        metros = dados["routes"][0]["summary"].get("distance", 0.0)
    except (KeyError, IndexError, TypeError):
        raise ErroRota("Resposta inesperada do serviço de rotas.") from None
    return round(float(metros) / 1000.0, 1)
