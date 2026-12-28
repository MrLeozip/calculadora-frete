"""Planilha Excel: Carregamentos, Rotas, Pedágios e Parâmetros.

Cada gravação: abre o arquivo do disco, acrescenta/atualiza, grava numa cópia temporária e
substitui o original. Antes de substituir, guarda um backup na pasta 'backup'.
"""
import datetime as dt
import glob
import os
import shutil

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .dados import PORTARIA_ANTT, UFS, normalizar, tabela_a_inicial, tabela_b_inicial

ABA_CARGAS = "Carregamentos"
ABA_ROTAS = "Rotas"
ABA_PEDAGIOS = "Pedágios"
ABA_PARAM = "Parâmetros"
BACKUPS_MANTIDOS = 30

MOEDA = '"R$" #,##0.00;[Red]-"R$" #,##0.00'
PCT = "0.00%"
_FONTE = "Arial"
_AZUL_ESC = PatternFill("solid", fgColor="1F3864")
_AMARELO = PatternFill("solid", fgColor="FFF2CC")
_CINZA = PatternFill("solid", fgColor="D9E1F2")
_BORDA = Border(*(Side(style="thin", color="BFBFBF"),) * 4)

# (título, largura, formato) – a ordem define as colunas A, B, C...
COLUNAS_CARGAS = [
    ("Data", 11, "DD/MM/YYYY"),                          # A
    ("Cliente", 24, None),                               # B
    ("NF / CT-e", 14, None),                             # C
    ("Valor da NF (R$)", 15, MOEDA),                     # D
    ("Origem", 22, None),                                # E
    ("Destino", 22, None),                               # F
    ("Km", 9, "#,##0.0"),                                # G
    ("Eixos", 7, "0"),                                   # H
    ("Tipo de carga", 18, None),                         # I
    ("Retorno vazio", 9, None),                          # J
    ("CCD (R$/km)", 10, "0.0000"),                       # K
    ("CC (R$)", 10, "#,##0.00"),                         # L
    ("Piso ANTT (R$)", 14, MOEDA),                       # M
    ("ICMS %", 8, PCT),                                  # N
    ("Coop %", 8, PCT),                                  # O
    ("Seguro (tipo)", 9, None),                          # P
    ("Seguro informado", 11, None),                      # Q
    ("Seguro (R$)", 12, MOEDA),                          # R
    ("Descarga (R$)", 12, MOEDA),                        # S
    ("Descarga no frete?", 9, None),                     # T
    ("Pedágio (R$)", 12, MOEDA),                         # U
    ("Pedágio no frete?", 9, None),                      # V
    ("Outros custos (R$)", 12, MOEDA),                   # W
    ("Outros no frete?", 9, None),                       # X
    ("Itens dentro do frete (R$)", 13, MOEDA),           # Y
    ("Itens cobrados à parte (R$)", 13, MOEDA),          # Z
    ("Valor acertado com o cooperado (R$)", 15, MOEDA),  # AA
    ("Frete mínimo – cooperado no piso (R$)", 15, MOEDA),        # AB
    ("Frete mínimo – com valor do cooperado (R$)", 15, MOEDA),   # AC
    ("Frete final cobrado (R$)", 14, MOEDA),             # AD
    ("ICMS (R$)", 12, MOEDA),                            # AE
    ("Coop (R$)", 12, MOEDA),                            # AF
    ("Gordura (R$)", 13, MOEDA),                         # AG
    ("Gordura %", 9, PCT),                               # AH
    ("Total a cobrar do cliente (R$)", 15, MOEDA),       # AI
    ("Cooperado x piso", 14, None),                      # AJ
    ("Placa cavalo", 11, None),                          # AK
    ("Placa carreta", 11, None),                         # AL
    ("Motorista", 20, None),                             # AM
    ("Observação", 30, None),                            # AN
    # --- versão 1.1: reforma tributária (colunas no fim para não quebrar planilhas antigas)
    ("CBS %", 8, PCT),                                   # AO
    ("IBS %", 8, PCT),                                   # AP
    ("CBS/IBS na base do ICMS?", 10, None),              # AQ
    ("CBS (R$)", 12, MOEDA),                             # AR
    ("IBS (R$)", 12, MOEDA),                             # AS
    ("Total do CT-e (R$)", 14, MOEDA),                   # AT
    ("ICMS efetivo sobre o frete", 11, "0.0000%"),       # AU
    # --- versão 1.3
    ("Tipo de veículo", 20, None),                       # AV
    ("Composição veicular?", 12, None),                  # AW
]

# Padrões da reforma tributária (usados se a aba Parâmetros ainda não tiver o bloco)
CBS_PADRAO = 0.104          # Resolução do Senado nº 61/2026 (10,5%) menos 0,1 ponto em 2027-2028
IBS_PADRAO = 0.001
INICIO_CBS_PADRAO = dt.date(2027, 1, 1)
CBS_NA_BASE_ICMS_PADRAO = "Sim"


def _formulas(r):
    """Fórmulas da linha r (as contas ficam vivas no Excel)."""
    return {
        "M": f'=ROUND(G{r}*K{r}+L{r}+IF(J{r}="Sim",0.92*K{r}*G{r},0),2)',
        "R": f'=IF(P{r}="% NF",ROUND(D{r}*Q{r},2),IF(P{r}="R$",Q{r},0))',
        "Y": f'=IF(T{r}="Sim",S{r},0)+IF(V{r}="Sim",U{r},0)+IF(X{r}="Sim",W{r},0)',
        "Z": f'=IF(T{r}="Sim",0,S{r})+IF(V{r}="Sim",0,U{r})+IF(X{r}="Sim",0,W{r})',
        "AB": f"=ROUND((M{r}+R{r}+Y{r})/(1-AU{r}-O{r}),2)",
        "AC": f'=IF(AA{r}="","",ROUND((AA{r}+R{r}+Y{r})/(1-AU{r}-O{r}),2))',
        "AE": f'=IF(AD{r}="","",ROUND(AD{r}*AU{r},2))',
        "AF": f'=IF(AD{r}="","",ROUND(AD{r}*O{r},2))',
        "AG": f'=IF(AD{r}="","",AD{r}-AE{r}-AF{r}-R{r}-IF(AA{r}="",M{r},AA{r})-Y{r})',
        "AH": f'=IF(AG{r}="","",AG{r}/AD{r})',
        "AI": f'=IF(AD{r}="","",AT{r}+Z{r})',
        "AJ": f'=IF(AA{r}="","",IF(AA{r}>=M{r},"OK","ABAIXO DO PISO"))',
        "AR": f'=IF(AD{r}="","",ROUND(AO{r}*(AD{r}-AE{r}),2))',
        "AS": f'=IF(AD{r}="","",ROUND(AP{r}*(AD{r}-AE{r}),2))',
        "AT": f'=IF(AD{r}="","",AD{r}+AR{r}+AS{r})',
        "AU": f'=IF(AQ{r}="Sim",N{r}*(1+AO{r}+AP{r})/(1+N{r}*(AO{r}+AP{r})),N{r})',
    }


def _bloco_reforma(p):
    """Bloco da reforma tributária na aba Parâmetros (colunas I e J)."""
    f_b = Font(name=_FONTE, bold=True)
    f_n = Font(name=_FONTE)
    f_nota = Font(name=_FONTE, italic=True, size=9, color="595959")
    p["I5"] = "Reforma tributária (CBS/IBS)"
    for c in ("I5", "J5"):
        p[c].font = f_b
        p[c].fill = _CINZA
    linhas = [("I6", "CBS (%)", "J6", CBS_PADRAO, PCT),
              ("I7", "IBS (%)", "J7", IBS_PADRAO, PCT),
              ("I8", "Cobrar CBS/IBS a partir de", "J8", INICIO_CBS_PADRAO, "DD/MM/YYYY"),
              ("I9", "CBS/IBS entra na base do ICMS? (Sim/Não)", "J9", CBS_NA_BASE_ICMS_PADRAO, None)]
    for ci, rot, cj, val, fmt in linhas:
        p[ci] = rot
        p[ci].font = f_n
        p[cj] = val
        p[cj].font = Font(name=_FONTE, color="0000FF")
        p[cj].fill = _AMARELO
        p[cj].border = _BORDA
        if fmt:
            p[cj].number_format = fmt
    dv = DataValidation(type="list", formula1='"Sim,Não"', allow_blank=False)
    p.add_data_validation(dv)
    dv.add("J9")
    notas = ["2027 e 2028: CBS 10,4% + IBS 0,1% (alíquota de referência de 10,5% da Resolução do Senado nº 61/2026).",
             "CBS e IBS são por fora: somados em cima do frete, sobre a base frete − ICMS (LC 214/2025, art. 12, § 2º, V).",
             "Se a CBS/IBS entra ou não na base do ICMS ainda está em disputa entre os estados: confirme com a contabilidade.",
             "Cargas com data antes de 'Cobrar a partir de' ficam sem CBS/IBS."]
    for k, t in enumerate(notas, start=10):
        p.cell(k, 9, t).font = f_nota
    p.column_dimensions["H"].width = 4
    p.column_dimensions["I"].width = 40
    p.column_dimensions["J"].width = 13


TITULO_B = "Tipo de carga – Tabela B"


def _linhas_coeficientes(p, r, linhas):
    for tipo, eixos, ccd, cc in linhas:
        for j, (v, fmt) in enumerate(((tipo, None), (eixos, "0"), (ccd, "0.0000"), (cc, "#,##0.00")), start=1):
            c = p.cell(r, j, v)
            c.font = Font(name=_FONTE, color="0000FF") if j > 2 else Font(name=_FONTE)
            c.border = _BORDA
            if fmt:
                c.number_format = fmt
        r += 1


def _bloco_tabela_b(p):
    """Tabela B abaixo da Tabela A (colunas A a D), separada por linhas em branco."""
    r = p.max_row
    while r > 1 and all(p.cell(r, c).value in (None, "") for c in range(1, 5)):
        r -= 1
    r += 3
    p.cell(r, 1, "Tabela B – só o cavalo (Composição veicular = Não)").font = Font(name=_FONTE, bold=True)
    for j, t in enumerate([TITULO_B, "Eixos", "CCD (R$/km)", "CC (R$)"], start=1):
        c = p.cell(r + 1, j, t)
        c.font = Font(name=_FONTE, bold=True)
        c.fill = _CINZA
        c.border = _BORDA
    _linhas_coeficientes(p, r + 2, tabela_b_inicial())


def migrar(wb):
    """Atualiza uma planilha da versão 1.0: novas colunas em Carregamentos e bloco da reforma em Parâmetros.
    Não mexe em nenhuma carga já gravada. Retorna True se mudou algo."""
    mudou = False
    ws = wb[ABA_CARGAS]
    for j, (titulo, largura, _fmt) in enumerate(COLUNAS_CARGAS, start=1):
        c = ws.cell(1, j)
        if c.value in (None, ""):
            c.value = titulo
            c.font = Font(name=_FONTE, bold=True, color="FFFFFF")
            c.fill = _AZUL_ESC
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = _BORDA
            ws.column_dimensions[get_column_letter(j)].width = largura
            mudou = True
    if mudou:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUNAS_CARGAS))}1"
    p = wb[ABA_PARAM]
    if not any(p.cell(r, 9).value == "CBS (%)" for r in range(1, 30)):
        _bloco_reforma(p)
        mudou = True
    if not any(p.cell(r, 1).value == TITULO_B for r in range(1, p.max_row + 1)):
        _bloco_tabela_b(p)
        mudou = True
    return mudou


def _cabecalho(ws, titulos):
    for j, (titulo, largura, _fmt) in enumerate(titulos, start=1):
        c = ws.cell(1, j, titulo)
        c.font = Font(name=_FONTE, bold=True, color="FFFFFF")
        c.fill = _AZUL_ESC
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _BORDA
        ws.column_dimensions[get_column_letter(j)].width = largura
    ws.row_dimensions[1].height = 45
    ws.freeze_panes = "A2"


def criar_planilha(caminho):
    wb = Workbook()
    ws = wb.active
    ws.title = ABA_CARGAS
    _cabecalho(ws, COLUNAS_CARGAS)
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUNAS_CARGAS))}1"
    vermelho = PatternFill("solid", fgColor="F8CBAD")
    ws.conditional_formatting.add(
        "AJ2:AJ20000", CellIsRule(operator="equal", formula=['"ABAIXO DO PISO"'], fill=vermelho,
                                  font=Font(name=_FONTE, bold=True, color="9C0006")))

    wr = wb.create_sheet(ABA_ROTAS)
    _cabecalho(wr, [("Origem", 26, None), ("Destino", 26, None), ("Km", 10, "#,##0.0"),
                    ("Fonte", 26, None), ("Atualizado em", 14, "DD/MM/YYYY")])
    wp = wb.create_sheet(ABA_PEDAGIOS)
    _cabecalho(wp, [("Origem", 26, None), ("Destino", 26, None), ("Eixos", 8, "0"),
                    ("Pedágio (R$)", 14, MOEDA), ("Atualizado em", 14, "DD/MM/YYYY")])

    p = wb.create_sheet(ABA_PARAM)
    f_b = Font(name=_FONTE, bold=True)
    f_n = Font(name=_FONTE)
    f_nota = Font(name=_FONTE, italic=True, size=9, color="595959")
    p["A1"] = "Coeficientes ANTT – piso mínimo de frete"
    p["A1"].font = Font(name=_FONTE, bold=True, size=12)
    p["A2"] = PORTARIA_ANTT
    p["A2"].font = f_nota
    p["A3"] = "Quando a ANTT publicar nova tabela, troque os números abaixo (só CCD e CC)."
    p["A3"].font = f_nota
    for j, t in enumerate(["Tipo de carga", "Eixos", "CCD (R$/km)", "CC (R$)"], start=1):
        c = p.cell(5, j, t)
        c.font = f_b
        c.fill = _CINZA
        c.border = _BORDA
    r = 6
    for tipo, eixos, ccd, cc in tabela_a_inicial():
        p.cell(r, 1, tipo).font = f_n
        p.cell(r, 2, eixos).font = f_n
        c3 = p.cell(r, 3, ccd)
        c4 = p.cell(r, 4, cc)
        c3.number_format = "0.0000"
        c4.number_format = "#,##0.00"
        for c in (c3, c4):
            c.font = Font(name=_FONTE, color="0000FF")
        for j in range(1, 5):
            p.cell(r, j).border = _BORDA
        r += 1
    p.column_dimensions["A"].width = 34
    p.column_dimensions["B"].width = 7
    p.column_dimensions["C"].width = 13
    p.column_dimensions["D"].width = 12
    p.column_dimensions["E"].width = 4

    p["F5"] = "Padrões"
    p["F5"].font = f_b
    p["F5"].fill = _CINZA
    p["G5"].fill = _CINZA
    p["F6"] = "Coop (%)"
    p["G6"] = 0.06
    p["F7"] = "Origem padrão (ex.: Itajaí - SC)"
    p["G7"] = ""
    for c in ("F6", "F7"):
        p[c].font = f_n
    p["G6"].number_format = PCT
    for c in ("G6", "G7"):
        p[c].font = Font(name=_FONTE, color="0000FF")
        p[c].fill = _AMARELO
        p[c].border = _BORDA

    p["F10"] = "ICMS dentro do mesmo estado"
    p["F10"].font = f_b
    p["F10"].fill = _CINZA
    p["G10"].fill = _CINZA
    p["F11"] = "UF"
    p["G11"] = "Alíquota interna"
    for c in ("F11", "G11"):
        p[c].font = f_b
    linha = 12
    for uf in UFS:
        p.cell(linha, 6, uf).font = f_n
        c = p.cell(linha, 7, None)
        c.number_format = PCT
        c.font = Font(name=_FONTE, color="0000FF")
        c.fill = _AMARELO
        c.border = _BORDA
        linha += 1
    p.cell(linha + 1, 6, "Entre estados o programa usa a regra fixa: 7% de Sul/Sudeste (sem ES) "
                         "para N, NE, CO e ES; 12% nos demais casos.").font = f_nota
    p.cell(linha + 2, 6, "Preencha só os estados em que você faz frete dentro do estado "
                         "(confirme a alíquota com a contabilidade).").font = f_nota
    p.column_dimensions["F"].width = 30
    p.column_dimensions["G"].width = 16
    _bloco_reforma(p)
    _bloco_tabela_b(p)
    _salvar(wb, caminho, fazer_backup=False)


# ---------------------------------------------------------------- leitura

def _pct(v):
    """Aceita 0,06 ou 6 (=6%)."""
    if v is None or v == "":
        return None
    v = float(v)
    return v / 100 if v > 1 else v


def ler_parametros(caminho):
    wb = load_workbook(caminho, data_only=True, read_only=True)
    try:
        p = wb[ABA_PARAM]
        tabela, tabela_b, tipos = {}, {}, []
        destino = tabela
        coop, origem, internas = None, "", {}
        cbs, ibs, inicio, cbs_base = CBS_PADRAO, IBS_PADRAO, INICIO_CBS_PADRAO, CBS_NA_BASE_ICMS_PADRAO
        lendo_tabela = False
        lendo_icms = False
        for row in p.iter_rows(min_row=1, max_col=10, values_only=True):
            row = tuple(row) + (None,) * (10 - len(row))
            a, b, c, d = row[0], row[1], row[2], row[3]
            f, g = row[5], row[6]
            i_, j_ = row[8], row[9]
            if i_ == "CBS (%)" and j_ not in (None, ""):
                cbs = _pct(j_)
            elif i_ == "IBS (%)" and j_ not in (None, ""):
                ibs = _pct(j_)
            elif isinstance(i_, str) and i_.startswith("Cobrar CBS/IBS a partir de") and j_:
                inicio = j_.date() if isinstance(j_, dt.datetime) else (j_ if isinstance(j_, dt.date) else inicio)
            elif isinstance(i_, str) and i_.startswith("CBS/IBS entra na base do ICMS") and j_:
                cbs_base = "Sim" if str(j_).strip().lower().startswith("s") else "Não"
            if a in ("Tipo de carga", TITULO_B):
                lendo_tabela = True
                destino = tabela if a == "Tipo de carga" else tabela_b
            elif lendo_tabela:
                if a in (None, ""):
                    lendo_tabela = False
                elif b is not None and c is not None and d is not None:
                    tipo = str(a).strip()
                    destino[(tipo, int(b))] = (float(c), float(d))
                    if destino is tabela and tipo not in tipos:
                        tipos.append(tipo)
            if f == "Coop (%)":
                coop = _pct(g)
            elif isinstance(f, str) and f.startswith("Origem padrão"):
                origem = (g or "").strip() if isinstance(g, str) else ""
            elif f == "UF":
                lendo_icms = True
            elif lendo_icms:
                if f in UFS:
                    if g not in (None, ""):
                        internas[f] = _pct(g)
                elif f not in (None, ""):
                    lendo_icms = False
        if not tabela:
            raise ValueError("Não achei a tabela de coeficientes ANTT na aba Parâmetros.")
        if not tabela_b:            # planilha de versão anterior: ganha o bloco na próxima gravação
            tabela_b = {(t, e): (ccd, cc) for t, e, ccd, cc in tabela_b_inicial()}
        return {"tabela": tabela, "tabela_b": tabela_b, "tipos": tipos, "coop": coop if coop is not None else 0.0,
                "origem_padrao": origem, "icms_internas": internas,
                "cbs": cbs, "ibs": ibs, "inicio_cbs": inicio, "cbs_na_base_icms": cbs_base == "Sim"}
    finally:
        wb.close()


def ler_rotas(caminho):
    """{(origem, destino): (km, fonte, data)}"""
    wb = load_workbook(caminho, data_only=True, read_only=True)
    try:
        out = {}
        for row in wb[ABA_ROTAS].iter_rows(min_row=2, max_col=5, values_only=True):
            if row[0] and row[1] and row[2] not in (None, ""):
                out[(str(row[0]), str(row[1]))] = (float(row[2]), row[3] or "", row[4])
        return out
    finally:
        wb.close()


def ler_pedagios(caminho):
    """{(origem, destino, eixos): (valor, data)}"""
    wb = load_workbook(caminho, data_only=True, read_only=True)
    try:
        out = {}
        for row in wb[ABA_PEDAGIOS].iter_rows(min_row=2, max_col=5, values_only=True):
            if row[0] and row[1] and row[2] not in (None, "") and row[3] not in (None, ""):
                out[(str(row[0]), str(row[1]), int(row[2]))] = (float(row[3]), row[4])
        return out
    finally:
        wb.close()


def ler_clientes(caminho):
    wb = load_workbook(caminho, data_only=True, read_only=True)
    try:
        nomes = set()
        for row in wb[ABA_CARGAS].iter_rows(min_row=2, min_col=2, max_col=2, values_only=True):
            if row[0]:
                nomes.add(str(row[0]).strip())
        return sorted(nomes, key=str.upper)
    finally:
        wb.close()


# ---------------------------------------------------------------- gravação

class PlanilhaAberta(Exception):
    pass


def _salvar(wb, caminho, fazer_backup=True):
    pasta = os.path.dirname(os.path.abspath(caminho))
    tmp = os.path.join(pasta, "~gravando_" + os.path.basename(caminho))
    wb.save(tmp)
    try:
        if fazer_backup and os.path.exists(caminho):
            pasta_bkp = os.path.join(pasta, "backup")
            os.makedirs(pasta_bkp, exist_ok=True)
            nome = os.path.splitext(os.path.basename(caminho))[0]
            carimbo = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
            shutil.copy2(caminho, os.path.join(pasta_bkp, f"{nome}_{carimbo}.xlsx"))
            antigos = sorted(glob.glob(os.path.join(pasta_bkp, f"{nome}_*.xlsx")))
            for velho in antigos[:-BACKUPS_MANTIDOS]:
                try:
                    os.remove(velho)
                except OSError:
                    pass
        os.replace(tmp, caminho)
    except OSError as erro:
        try:
            os.remove(tmp)
        except OSError:
            pass
        bloqueado = isinstance(erro, PermissionError) or getattr(erro, "winerror", None) in (5, 32, 33)
        if not bloqueado:
            raise
        raise PlanilhaAberta(
            "Não consegui gravar: a planilha está aberta no Excel. Feche o arquivo e clique em Salvar de novo.")


def _abrir_para_gravar(caminho):
    try:
        return load_workbook(caminho)
    except PermissionError:
        raise PlanilhaAberta("A planilha está bloqueada por outro programa. Feche o Excel e tente de novo.")


def _ultima_linha(ws, max_col):
    r = ws.max_row
    while r > 1 and all(ws.cell(r, c).value in (None, "") for c in range(1, max_col + 1)):
        r -= 1
    return r


def _mesma_chave(ws, r, chave_cols, chave):
    """Compara sem diferenciar maiúscula, acento e espaços (ex.: 'itajai - sc' = 'Itajaí - SC')."""
    for c, k in zip(chave_cols, chave):
        v = ws.cell(r, c).value
        if v is None:
            return False
        if isinstance(k, (int, float)) and not isinstance(k, bool):
            try:
                if int(float(v)) != int(k):
                    return False
            except (TypeError, ValueError):
                return False
        elif normalizar(v) != normalizar(k):
            return False
    return True


def _linhas_da_chave(ws, chave_cols, chave):
    return [r for r in range(2, ws.max_row + 1) if _mesma_chave(ws, r, chave_cols, chave)]


def _upsert(ws, chave_cols, chave, valores, formatos):
    """Atualiza a linha com a mesma chave ou acrescenta no fim.
    Se a mesma rota estiver repetida (ex.: digitada de novo à mão no Excel), fica uma linha só."""
    linhas = _linhas_da_chave(ws, chave_cols, chave)
    if linhas:
        alvo = linhas[0]
        for r in reversed(linhas[1:]):
            ws.delete_rows(r, 1)
    else:
        alvo = _ultima_linha(ws, 5) + 1
    for c, v in valores.items():
        cel = ws.cell(alvo, c, v)
        cel.font = Font(name=_FONTE)
        if c in formatos:
            cel.number_format = formatos[c]
    return alvo


def salvar_carga(caminho, carga, rota=None, pedagio=None):
    """carga: dict com as chaves de COLUNAS_CARGAS (por letra). rota: (origem, destino, km, fonte).
    pedagio: (origem, destino, eixos, valor). Retorna o número da linha gravada."""
    wb = _abrir_para_gravar(caminho)
    migrar(wb)
    ws = wb[ABA_CARGAS]
    r = _ultima_linha(ws, len(COLUNAS_CARGAS)) + 1
    valores = dict(carga)
    valores.update(_formulas(r))
    for j, (_t, _w, fmt) in enumerate(COLUNAS_CARGAS, start=1):
        letra = get_column_letter(j)
        v = valores.get(letra)
        cel = ws.cell(r, j, v if v != "" else None)
        cel.font = Font(name=_FONTE)
        if fmt:
            cel.number_format = fmt
    if valores.get("P") == "% NF":
        ws[f"Q{r}"].number_format = "0.000%"
    elif valores.get("P") == "R$":
        ws[f"Q{r}"].number_format = MOEDA
    hoje = dt.date.today()
    if rota:
        o, d, km, fonte = rota
        _upsert(wb[ABA_ROTAS], (1, 2), (o, d), {1: o, 2: d, 3: km, 4: fonte, 5: hoje},
                {3: "#,##0.0", 5: "DD/MM/YYYY"})
    if pedagio:
        o, d, eixos, valor = pedagio
        _upsert(wb[ABA_PEDAGIOS], (1, 2, 3), (o, d, eixos), {1: o, 2: d, 3: eixos, 4: valor, 5: hoje},
                {4: MOEDA, 5: "DD/MM/YYYY"})
    _salvar(wb, caminho)
    return r


def excluir_linha(caminho, aba, chave):
    """Remove da aba Rotas (chave origem, destino) ou Pedágios (origem, destino, eixos)
    todas as linhas dessa rota, inclusive repetidas."""
    wb = _abrir_para_gravar(caminho)
    ws = wb[aba]
    cols = tuple(range(1, len(chave) + 1))
    chave = tuple(int(k) if i == 2 else k for i, k in enumerate(chave))
    linhas = _linhas_da_chave(ws, cols, chave)
    if not linhas:
        return False
    for r in reversed(linhas):
        ws.delete_rows(r, 1)
    _salvar(wb, caminho)
    return True
