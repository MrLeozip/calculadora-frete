"""Abre a janela de verdade (Xvfb), preenche o exemplo combinado, confere a tela e salva."""
import os, sys, subprocess, tempfile, time
AQUI = os.path.dirname(os.path.abspath(__file__))
APP = os.path.join(os.path.dirname(AQUI), "CalculadoraFrete")
sys.path.insert(0, APP)
PASTA = tempfile.mkdtemp()
os.environ["CALCFRETE_PASTA"] = PASTA
import tkinter as tk
import calc_frete as cf
from frete_core import planilha as pl

OUT = sys.argv[1] if len(sys.argv) > 1 else "/tmp"
raiz = tk.Tk()
try:
    tk.ttk = __import__("tkinter.ttk").ttk
except Exception:
    pass
app = cf.App(raiz)
raiz.update()

def foto(nome):
    raiz.update(); time.sleep(0.4); raiz.update()
    subprocess.run(["import", "-window", "root", os.path.join(OUT, nome)], check=True)

foto("01_inicio.png")
app.c_origem.var.set("blumenau - sc"); app.c_origem._confirmar()
app.c_destino.var.set("Caxias do Sul - RS"); app.c_destino._confirmar()
assert app.c_origem.var.get() == "Blumenau - SC", app.c_origem.var.get()
assert app.v_icms.get() == "12,00", app.v_icms.get()
app.v_km.set("443,7")
app.v_eixos.set("6"); app._mudou_rota()
app.v_data.set("21/12/2026")
app.v_cliente.set("Cliente Teste"); app.v_doc.set("CT-e 123"); app.v_nf.set("100.000,00")
app.v_seg_tipo.set("% NF"); app.v_seg.set("0,1")
app.v_desc.set("300"); app.v_ped.set("250")
app.v_coopdo.set("4.100"); app.v_final.set("5.800")
app.v_cavalo.set("abc1d23"); app.v_carreta.set("xyz9k87"); app.v_motorista.set("João da Silva")
app.recalcular(); raiz.update()
txt = {k: v["text"] for k, v in app.res.items()}
print(txt)
assert txt["piso"] == "R$ 4.015,08"
assert txt["min_piso"] == "R$ 5.018,39"
assert txt["icms"] == "R$ 696,00" and txt["coop"] == "R$ 348,00" and txt["seguro"] == "R$ 100,00"
assert txt["gordura"].startswith("R$ 556,00"), txt["gordura"]
assert txt["total"] == "R$ 6.350,00"
assert app.l_alertas["text"] == "", app.l_alertas["text"]
foto("02_exemplo_caxias.png")
app.salvar(); raiz.update()
print("status:", app.status.get())
cam = app.cfg["planilha"]
from openpyxl import load_workbook
ws = load_workbook(cam)[pl.ABA_CARGAS]
print([ws.cell(2, c).value for c in range(1, 12)])
assert ws["E2"].value == "Blumenau - SC" and ws["G2"].value == 443.7 and ws["AK2"].value == "ABC1D23"
assert pl.ler_pedagios(cam)[("Blumenau - SC", "Caxias do Sul - RS", 6)][0] == 250.0
assert pl.ler_rotas(cam)[("Blumenau - SC", "Caxias do Sul - RS")][0] == 443.7
# nova carga mesma rota: km e pedágio voltam sozinhos
app.nova_carga(); raiz.update()
app.c_destino.var.set("caxias do sul"); app.c_destino._confirmar()
print("destino digitado sem UF ->", repr(app.c_destino.var.get()))
app.c_destino.var.set("Caxias do Sul - RS"); app.c_destino._confirmar(); raiz.update()
assert app.v_km.get() == "443,7", app.v_km.get()
assert app.v_ped.get() == "250,00", app.v_ped.get()
# 3 eixos: pedágio salvo não serve, deve limpar
app.v_eixos.set("3"); app._mudou_rota(); raiz.update()
assert app.v_ped.get() == "", app.v_ped.get()
app.v_eixos.set("6"); app._mudou_rota(); raiz.update()
assert app.v_ped.get() == "250,00"
# dentro do estado sem ICMS interno -> pede para digitar
app.c_destino.var.set("Itajaí - SC"); app._icms_auto = True; app.c_destino._confirmar(); raiz.update()
assert app.v_icms.get() == "", app.v_icms.get()
print("icms label:", app.l_icms["text"])
app.v_km.set("45"); app.recalcular(); raiz.update()
print("falta:", app.l_falta["text"])
foto("03_dentro_de_sc.png")
# buscar km pela internet (servico simulado) -> fila -> tela
app.c_destino.var.set("Porto Alegre - RS"); app.c_destino._confirmar(); raiz.update()
cf.distancia_km = lambda chave, o, d, pref="recommended", **k: {"recommended": 593.3, "shortest": 570.8}[pref]
app.buscar_km()
for _ in range(50):
    raiz.update(); time.sleep(0.05)
    if app.v_km.get() == "593,3":
        break
assert app.v_km.get() == "593,3", app.v_km.get()
print("km internet:", app.l_km["text"])
# erro da internet aparece como mensagem (substitui messagebox para nao travar)
cf.messagebox.showerror = lambda *a, **k: print("MSGBOX:", a)
def falha(*a, **k):
    raise cf.ErroRota("Chave do openrouteservice recusada (403).")
cf.distancia_km = falha
app.buscar_km()
for _ in range(50):
    raiz.update(); time.sleep(0.05)
    if "recusada" in app.l_km["text"]:
        break
assert "recusada" in app.l_km["text"]
# cidade digitada sem UF
app.c_destino.var.set("caxias do sul"); app.c_destino._confirmar()
assert app.c_destino.var.get() == "Caxias do Sul - RS", app.c_destino.var.get()
# aba rotas
app.aba_calc.master.select(app.aba_rotas); foto("04_rotas.png")
app.aba_calc.master.select(app.aba_cfg); foto("05_config.png")
print("PASTA", PASTA)
raiz.destroy()
print("TELA OK")
