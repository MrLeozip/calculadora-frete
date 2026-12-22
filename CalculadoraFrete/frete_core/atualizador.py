"""Atualização pelo GitHub Releases.

O endereço do repositório é gravado em frete_core/_repo.py quando o .exe é gerado no GitHub.
Sem esse arquivo (rodando o .py ou .exe gerado à mão) a atualização fica desligada.
"""
import hashlib
import json
import os
import re
import subprocess
import sys
import urllib.error
import urllib.request

from . import VERSAO

try:
    from ._repo import API, REPO
except ImportError:
    API, REPO = "https://api.github.com", ""

NOME_EXE = "CalculadoraFrete.exe"


class ErroAtualizacao(Exception):
    pass


def ligado():
    return bool(REPO) and bool(getattr(sys, "frozen", False))


def numero(versao):
    """'v1.10' -> (1, 10). Compara como número: 1.10 é maior que 1.9."""
    m = re.fullmatch(r"v?(\d+(?:\.\d+)*)", str(versao).strip())
    if not m:
        raise ErroAtualizacao(f"Versão publicada com número inválido: {versao}")
    partes = [int(x) for x in m.group(1).split(".")]
    while len(partes) > 1 and partes[-1] == 0:
        partes.pop()
    return tuple(partes)


def _abrir(url, timeout):
    req = urllib.request.Request(url, headers={"User-Agent": f"CalculadoraFrete/{VERSAO}"})
    try:
        return urllib.request.urlopen(req, timeout=timeout)
    except urllib.error.HTTPError as e:
        raise ErroAtualizacao(f"O GitHub respondeu erro {e.code}.") from None
    except OSError as e:
        raise ErroAtualizacao(f"Sem conexão com o GitHub ({getattr(e, 'reason', e)}).") from None


def procurar(api=None, repo=None, atual=VERSAO):
    """Retorna dict(versao, notas, url, url_sha) se houver versão mais nova; senão None."""
    api, repo = api or API, repo or REPO
    try:
        with _abrir(f"{api}/repos/{repo}/releases/latest", 15) as r:
            dados = json.loads(r.read().decode("utf-8"))
        versao = dados["tag_name"]
        arquivos = {a["name"]: a["browser_download_url"] for a in dados["assets"]}
    except ErroAtualizacao:
        raise
    except (ValueError, KeyError, TypeError, OSError):
        raise ErroAtualizacao("Resposta inesperada do GitHub.") from None
    if numero(versao) <= numero(atual):
        return None
    try:
        url, url_sha = arquivos[NOME_EXE], arquivos[NOME_EXE + ".sha256"]
    except KeyError:
        raise ErroAtualizacao("A versão nova ainda não tem o programa publicado.") from None
    if api == "https://api.github.com":
        prefixo = f"https://github.com/{repo}/releases/download/".lower()
        if not (url.lower().startswith(prefixo) and url_sha.lower().startswith(prefixo)):
            raise ErroAtualizacao("Endereço de download não reconhecido.")
    return {"versao": versao.lstrip("v"), "notas": (dados.get("body") or "").strip(),
            "url": url, "url_sha": url_sha}


def ambiente_limpo():
    """O .exe novo precisa abrir como programa independente do atual (exigência do PyInstaller)."""
    env = dict(os.environ)
    env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
    return env


def _apagar(caminho):
    try:
        os.remove(caminho)
    except OSError:
        pass


def baixar(info, exe, progresso=lambda pct: None):
    """Baixa ao lado do .exe atual e confere o SHA-256. Retorna o caminho do arquivo novo."""
    novo = os.path.join(os.path.dirname(exe), "CalculadoraFrete_nova.exe")
    try:
        with _abrir(info["url_sha"], 30) as r:
            esperado = r.read(200).decode("ascii", "replace").split()[0].lower()
        if not re.fullmatch(r"[0-9a-f]{64}", esperado):
            raise ErroAtualizacao("Código de conferência inválido.")
        h, lidos = hashlib.sha256(), 0
        with _abrir(info["url"], 60) as r, open(novo, "wb") as f:
            total = int(r.headers.get("Content-Length") or 0)
            while True:
                bloco = r.read(256 * 1024)
                if not bloco:
                    break
                f.write(bloco)
                h.update(bloco)
                lidos += len(bloco)
                if total:
                    progresso(int(lidos * 100 / total))
        if h.hexdigest() != esperado:
            raise ErroAtualizacao("O arquivo baixado veio incompleto ou alterado. Nada foi trocado.")
        os.chmod(novo, 0o755)
        return novo
    except ErroAtualizacao:
        _apagar(novo)
        raise
    except PermissionError:
        _apagar(novo)
        raise ErroAtualizacao("Sem permissão para gravar na pasta do programa.") from None
    except (OSError, IndexError) as e:
        _apagar(novo)
        raise ErroAtualizacao(f"O download falhou: {e}") from None


def testar(novo, timeout=180):
    """Roda o autoteste do .exe novo antes de trocar."""
    rel = novo + ".txt"
    try:
        subprocess.run([novo, "--autoteste", rel], env=ambiente_limpo(), timeout=timeout)
        with open(rel, encoding="utf-8") as f:
            ok = f.read().startswith("OK")
    except (OSError, subprocess.SubprocessError):
        ok = False
    _apagar(rel)
    if not ok:
        _apagar(novo)
        raise ErroAtualizacao("A versão nova não passou no teste neste computador. Você continua na atual.")


def trocar(novo, exe):
    """O Windows não deixa apagar um .exe aberto, mas deixa renomear. A versão atual fica guardada."""
    anterior = os.path.join(os.path.dirname(exe), "CalculadoraFrete_anterior.exe")
    try:
        os.replace(exe, anterior)
    except OSError as e:
        _apagar(novo)
        raise ErroAtualizacao(f"Não consegui trocar o programa: {e}") from None
    try:
        os.replace(novo, exe)
    except OSError as e:
        os.replace(anterior, exe)
        _apagar(novo)
        raise ErroAtualizacao(f"Não consegui trocar o programa: {e}") from None


def reabrir(exe):
    subprocess.Popen([exe], env=ambiente_limpo(), cwd=os.path.dirname(exe))
