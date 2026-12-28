"""Tela: tipo de veículo, eixos e composição veicular (Tabela A x B)."""
import os, sys, subprocess, tempfile, time, json
AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(AQUI), "CalculadoraFrete"))
os.environ["CALCFRETE_PASTA"] = tempfile.mkdtemp()
OUT = sys.argv[1] if len(sys.argv) > 1 else "/tmp"
import tkinter as tk
from openpyxl import load_workbook
import calc_frete as cf
from frete_core import planilha as pl
def msg(*a, **k): raise AssertionError(a)
cf.messagebox.showerror = cf.messagebox.showwarning = msg
raiz = tk.Tk(); app = cf.App(raiz)
n = 0
def confere(c, m):
    global n
    assert c, m
    n += 1; print("OK -", m)
def escolher(v): app.v_veiculo.set(v); app._mudou_veiculo(); app.recalcular(); raiz.update()
app.v_data.set("28/12/2026")
for c, x in ((app.c_origem, "Blumenau - SC"), (app.c_destino, "Caxias do Sul - RS")): c.var.set(x); c._confirmar()
app.v_km.set("443,7"); app.recalcular(); raiz.update()
piso = lambda: app.res["piso"]["text"]
confere(app.v_comp.get() == "Sim" and piso() == "R$ 4.015,08", "padrão: carreta 6 eixos, composição Sim, mesmo piso da 1.2")
app.v_comp.set("Não"); app.recalcular(); raiz.update()
confere(piso() == "R$ 3.620,07" and "Tabela B" in app.l_piso["text"], f"só o cavalo: {piso()}")
app.v_coopdo.set("3700"); app.v_final.set("5000"); app.recalcular(); raiz.update()
subprocess.run(["import", "-window", "root", os.path.join(OUT, "07_veiculo.png")], check=True)
app.salvar(); raiz.update()
escolher("Truck (3 eixos)")
confere(app.v_eixos.get() == "3" and app.v_comp.get() == "Sim" and str(app.rb_comp[1]["state"]) == "disabled", "truck: 3 eixos, Tabela A, opção travada")
confere(piso() == "R$ 2.856,95", f"piso truck {piso()}")
app.salvar(); raiz.update()
escolher("Bitrem (7 eixos)")
confere(app.v_eixos.get() == "7" and app.v_veiculo.get() == "Bitrem (7 eixos)" and str(app.rb_comp[1]["state"]) == "normal", "bitrem fica bitrem (não vira carreta 7)")
app.v_eixos.set("9"); app._mudou_rota(); raiz.update()
confere(app.v_veiculo.get() == "Rodotrem (9 eixos)", "trocar só os eixos ajusta o veículo")
escolher("Carreta (4 eixos)")
confere(str(app.rb_comp[1]["state"]) == "normal", "carreta de 4 eixos permite só o cavalo")
escolher("Bitruck (4 eixos)")
confere(str(app.rb_comp[1]["state"]) == "disabled", "bitruck, também 4 eixos, trava na Tabela A")
cam = app.cfg["planilha"]
r = json.loads(subprocess.run([sys.executable, "/mnt/skills/public/xlsx/scripts/recalc.py", cam, "60"], capture_output=True, text=True).stdout)
ws = load_workbook(cam, data_only=True)[pl.ABA_CARGAS]
confere(r["status"] == "success" and [ws[f"{c}2"].value for c in ("AV", "AW", "M", "AJ")] == ["Carreta (6 eixos)", "Não", 3620.07, "OK"], "Excel: só o cavalo, piso 3.620,07")
confere([ws[f"{c}3"].value for c in ("AV", "AW", "M")] == ["Truck (3 eixos)", "Sim", 2856.95], "Excel: truck, piso 2.856,95")
escolher("Carreta (6 eixos)"); app.v_comp.set("Não"); app.nova_carga(); raiz.update()
confere(app.v_comp.get() == "Sim", "nova carga volta para composição completa")
raiz.destroy(); print(f"\nTODOS OS {n} TESTES DE TELA (VEÍCULO) PASSARAM")
