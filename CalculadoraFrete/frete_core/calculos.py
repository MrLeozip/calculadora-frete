"""Contas do frete. Funções puras, sem tela e sem Excel, para poderem ser testadas."""
import re
from decimal import Decimal, ROUND_HALF_UP

from .dados import FATOR_RETORNO_VAZIO


def r2(valor):
    """Arredonda para centavos do mesmo jeito que o ARRED/ROUND do Excel (meio para cima)."""
    return float(Decimal(repr(float(valor))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def ler_numero(texto):
    """Lê número digitado no padrão brasileiro. Vazio -> None. Inválido -> ValueError.

    Aceita: 1234,56 · 1.234,56 · 1234.56 · R$ 1.234,56 · 12% · 1.500 (= mil e quinhentos).
    """
    if texto is None:
        return None
    if isinstance(texto, (int, float)):
        return float(texto)
    s = str(texto).strip()
    for ch in ("R$", "%", " ", "\u00a0"):
        s = s.replace(ch, "")
    if s == "":
        return None
    negativo = s.startswith("-")
    if negativo:
        s = s[1:]
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        if s.count(",") > 1:
            raise ValueError(texto)
        s = s.replace(",", ".")
    elif "." in s and re.fullmatch(r"\d{1,3}(\.\d{3})+", s):
        s = s.replace(".", "")
    if not re.fullmatch(r"\d+(\.\d+)?", s):
        raise ValueError(texto)
    v = float(s)
    return -v if negativo else v


def fmt_num(valor, casas=2):
    s = f"{valor:,.{casas}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def fmt_brl(valor):
    if valor is None:
        return "—"
    sinal = "-" if valor < 0 else ""
    return f"{sinal}R$ {fmt_num(abs(valor))}"


def fmt_pct(fracao, casas=2):
    if fracao is None:
        return "—"
    return f"{fmt_num(fracao * 100, casas)}%"


def coeficiente(tabela, tipo, eixos):
    """(ccd, cc, eixos_usados). Se não houver coeficiente para o nº de eixos, usa o nº de eixos
    imediatamente inferior ou, se não existir, o superior (Resolução ANTT 5.867/2020, art. 5º, § 5º).
    None se o tipo de carga não estiver na tabela."""
    for e in [*range(int(eixos), 1, -1), *range(int(eixos) + 1, 10)]:
        if (tipo, e) in tabela:
            ccd, cc = tabela[(tipo, e)]
            return ccd, cc, e
    return None


def piso_antt(km, ccd, cc, retorno_vazio=False):
    """Piso mínimo = km x CCD + CC (+ retorno vazio = 92% x CCD x km, quando marcado)."""
    valor = km * ccd + cc
    if retorno_vazio:
        valor += FATOR_RETORNO_VAZIO * ccd * km
    return r2(valor)


def valor_seguro(tipo, informado, valor_nf):
    """tipo: '' (sem seguro), 'R$' ou '% NF'. informado em R$ ou em fração (0,001 = 0,1%)."""
    if tipo == "R$":
        return r2(informado or 0)
    if tipo == "% NF":
        if valor_nf is None:
            raise ValueError("Para seguro em % é preciso informar o valor da NF.")
        return r2(valor_nf * (informado or 0))
    return 0.0


def icms_efetivo(icms, cbs_ibs, cbs_na_base_icms):
    """Alíquota de ICMS sobre o frete (sem CBS/IBS).

    Se a CBS/IBS entra na base do ICMS: ICMS = i x (frete + CBS/IBS) e CBS/IBS = t x (frete - ICMS)
    (a lei tira o ICMS da base da CBS/IBS - LC 214/2025, art. 12, § 2º, V).
    Resolvendo: ICMS = frete x i(1+t)/(1+i.t).
    """
    if cbs_na_base_icms and cbs_ibs:
        return icms * (1 + cbs_ibs) / (1 + icms * cbs_ibs)
    return icms


def calcular(piso, icms, coop, seguro=0.0, descarga=0.0, descarga_no_frete=False,
             pedagio=0.0, pedagio_no_frete=False, outros=0.0, outros_no_frete=False,
             valor_cooperado=None, frete_final=None, cbs=0.0, ibs=0.0, cbs_na_base_icms=False):
    """Monta o preço e a gordura. icms, coop, cbs e ibs em fração (0,12 = 12%).

    Itens 'no frete' entram na conta por dentro (pagam ICMS e Coop junto com o frete).
    Itens 'à parte' são somados só no total cobrado do cliente.
    CBS e IBS são por fora: somados em cima do frete no CT-e, sobre a base frete - ICMS.
    """
    descarga = descarga or 0.0
    pedagio = pedagio or 0.0
    outros = outros or 0.0
    seguro = seguro or 0.0
    cbs = cbs or 0.0
    ibs = ibs or 0.0
    no_frete = r2((descarga if descarga_no_frete else 0) + (pedagio if pedagio_no_frete else 0)
                  + (outros if outros_no_frete else 0))
    a_parte = r2((0 if descarga_no_frete else descarga) + (0 if pedagio_no_frete else pedagio)
                 + (0 if outros_no_frete else outros))
    i_ef = icms_efetivo(icms, cbs + ibs, cbs_na_base_icms)
    divisor = 1 - i_ef - coop
    if divisor <= 0:
        raise ValueError("ICMS + Coop precisam somar menos de 100%.")

    res = {
        "piso": piso,
        "seguro": r2(seguro),
        "itens_no_frete": no_frete,
        "itens_a_parte": a_parte,
        "icms_efetivo": i_ef,
        "frete_minimo_piso": r2((piso + seguro + no_frete) / divisor),
        "frete_minimo_cooperado": None,
        "cooperado_usado": valor_cooperado if valor_cooperado is not None else piso,
        "icms_rs": None, "coop_rs": None, "cbs_rs": None, "ibs_rs": None, "total_cte": None,
        "gordura": None, "gordura_pct": None, "total_cliente": None, "alertas": [],
    }
    if valor_cooperado is not None:
        res["frete_minimo_cooperado"] = r2((valor_cooperado + seguro + no_frete) / divisor)
        if valor_cooperado < piso:
            res["alertas"].append(
                f"Valor do cooperado está {fmt_brl(r2(piso - valor_cooperado))} abaixo do piso ANTT.")
    if frete_final is not None:
        f = frete_final
        res["icms_rs"] = r2(f * i_ef)
        res["coop_rs"] = r2(f * coop)
        base_cbs = f - res["icms_rs"]
        res["cbs_rs"] = r2(cbs * base_cbs)
        res["ibs_rs"] = r2(ibs * base_cbs)
        res["total_cte"] = r2(f + res["cbs_rs"] + res["ibs_rs"])
        res["gordura"] = r2(f - res["icms_rs"] - res["coop_rs"] - res["seguro"]
                            - res["cooperado_usado"] - no_frete)
        res["gordura_pct"] = res["gordura"] / f if f else None
        res["total_cliente"] = r2(res["total_cte"] + a_parte)
        if valor_cooperado is None:
            res["alertas"].append("Sem valor do cooperado: a gordura foi calculada com o piso ANTT.")
        if res["gordura"] < 0:
            res["alertas"].append("Gordura negativa: o frete final não cobre os custos.")
        if f < piso:
            res["alertas"].append("Frete final abaixo do piso ANTT.")
    return res
