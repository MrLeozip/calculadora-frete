"""Tela: CBS/IBS automáticos pela data, opção da base do ICMS e gravação."""
import os, sys, subprocess, tempfile, time, json
AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(AQUI), "CalculadoraFrete"))
os.environ["CALCFRETE_PASTA"] = tempfile.mkdtemp()
OUT = sys.argv[1] if len(sys.argv) > 1 else "/tmp"
import tkinter as tk
from openpyxl import load_workbook
import calc_frete as cf
from frete_core import planilha as pl

cf.messagebox.showerror = lambda *a, **k: print("MSGBOX erro:", a)
cf.messagebox.showwarning = lambda *a, **k: print("MSGBOX aviso:", a)
raiz = tk.Tk()
app = cf.App(raiz)
def pump(n=5):
    for _ in range(n):
        raiz.update(); time.sleep(0.02)
ok = 0
def confere(cond, msg):
    global ok
    assert cond, msg
    ok += 1
    print("OK -", msg)

app.v_data.set("30/12/2026"); pump()
confere(app.v_cbs.get() == "0" and app.v_ibs.get() == "0", f"dezembro/2026: sem CBS/IBS ({app.v_cbs.get()}, {app.v_ibs.get()})")
app.v_data.set("05/01/2027"); pump()
confere(app.v_cbs.get() == "10,40" and app.v_ibs.get() == "0,10", f"janeiro/2027: CBS 10,40 e IBS 0,10 ({app.v_cbs.get()}, {app.v_ibs.get()})")
confere(app.v_cbs_base.get() is True, "padrão: CBS/IBS na base do ICMS = Sim (aba Parâmetros)")

app.c_origem.var.set("Blumenau - SC"); app.c_origem._confirmar()
app.c_destino.var.set("Caxias do Sul - RS"); app.c_destino._confirmar()
app.v_km.set("443,7"); app.v_eixos.set("6"); app._mudou_rota()
app.v_nf.set("100.000"); app.v_seg_tipo.set("% NF"); app.v_seg.set("0,1")
app.v_desc.set("300"); app.v_ped.set("250"); app.v_coopdo.set("4100"); app.v_final.set("5800")
app.recalcular(); pump()
t = {k: v["text"] for k, v in app.res.items()}
print(t)
confere(t["icms"].startswith("R$ 759,51"), f"ICMS com CBS na base: {t['icms']}")
confere(t["cbs"] == "R$ 529,25" and t["cte"] == "R$ 6.329,25", f"CBS+IBS {t['cbs']} · CT-e {t['cte']}")
confere(t["gordura"].startswith("R$ 492,49"), f"gordura {t['gordura']}")
confere(t["total"] == "R$ 6.879,25", f"total ao cliente {t['total']}")
subprocess.run(["import", "-window", "root", os.path.join(OUT, "06_cbs_na_base.png")], check=True)

app.v_cbs_base.set(False); app.recalcular(); pump()
t = {k: v["text"] for k, v in app.res.items()}
confere(t["icms"] == "R$ 696,00" and t["cte"] == "R$ 6.335,92" and t["gordura"].startswith("R$ 556,00"),
        f"sem CBS na base do ICMS: ICMS {t['icms']}, CT-e {t['cte']}, gordura {t['gordura']}")

# alterar CBS na mão: mudar a data não desfaz
app._cbs_digitado(type("E", (), {"char": "9", "keysym": "9"})()); app.v_cbs.set("9"); pump()
app.v_data.set("06/01/2027"); pump()
confere(app.v_cbs.get() == "9", "CBS digitada não é trocada ao mudar a data")
app.v_cbs.set("10,4"); pump()

app.v_cbs_base.set(True); pump()
app.salvar(); pump()
cam = app.cfg["planilha"]
ws = load_workbook(cam)[pl.ABA_CARGAS]
confere((ws["AO2"].value, ws["AP2"].value, ws["AQ2"].value) == (0.104, 0.001, "Sim"), f"gravou CBS/IBS: {ws['AO2'].value}, {ws['AP2'].value}, {ws['AQ2'].value}")
out = subprocess.run([sys.executable, "/mnt/skills/public/xlsx/scripts/recalc.py", cam, "60"], capture_output=True, text=True)
confere(json.loads(out.stdout)["status"] == "success", "planilha sem erro de fórmula")
wv = load_workbook(cam, data_only=True)[pl.ABA_CARGAS]
confere(round(wv["AT2"].value, 2) == 6329.25 and round(wv["AG2"].value, 2) == 492.49 and round(wv["AI2"].value, 2) == 6879.25,
        f"Excel = tela: CT-e {wv['AT2'].value}, gordura {wv['AG2'].value}, total {wv['AI2'].value}")

app.nova_carga(); pump()
confere(app.v_cbs.get() in ("0", "10,40"), "nova carga volta CBS para o automático")
raiz.destroy()
print(f"\nTODOS OS {ok} TESTES DE TELA (CBS) PASSARAM")
