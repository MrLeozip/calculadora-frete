"""Fotografa a tela no Windows (GitHub) em vários zooms. Uso: python foto_windows.py pasta"""
import os, subprocess, sys, tempfile, time
AQUI = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.abspath(sys.argv[1])
if len(sys.argv) == 2:
    os.makedirs(OUT, exist_ok=True)
    for z in ("1", "1.25", "1.5"):
        subprocess.run([sys.executable, __file__, OUT, z], env=dict(os.environ, CALCFRETE_ZOOM=z), check=True)
    sys.exit()
Z = sys.argv[2]
sys.path.insert(0, os.path.join(os.path.dirname(AQUI), "CalculadoraFrete"))
os.environ["CALCFRETE_PASTA"] = tempfile.mkdtemp()
import tkinter as tk
from PIL import ImageGrab
import calc_frete as cf
from frete_core import visual
visual.preparar()
raiz = tk.Tk(); app = cf.App(raiz)
print(Z, "esc", visual._esc, visual._titulo, "|", visual._texto, "| tela", raiz.winfo_screenwidth(), raiz.winfo_screenheight(), "| tk", raiz.tk.call("info", "patchlevel"))
raiz.attributes("-topmost", True)
def foto(n):
    for _ in range(12): raiz.update(); time.sleep(0.05)
    x, y = raiz.winfo_rootx(), raiz.winfo_rooty()
    ImageGrab.grab((x, y - 32, x + raiz.winfo_width(), y + raiz.winfo_height())).save(os.path.join(OUT, f"{n}_{Z}.png"))
    cortados = []
    def ver(w):
        for f in w.winfo_children():
            if f.winfo_ismapped() and f.winfo_class() in ("TLabel", "TButton", "TRadiobutton", "TCheckbutton"):
                dx = max(f.winfo_reqwidth() - f.winfo_width(), f.winfo_rootx() + f.winfo_width() - w.winfo_rootx() - w.winfo_width())
                dy = max(f.winfo_reqheight() - f.winfo_height(), f.winfo_rooty() + f.winfo_height() - w.winfo_rooty() - w.winfo_height())
                if dx > 1 or dy > 1: cortados.append((str(f["text"])[:40], dx, dy))
            ver(f)
    ver(raiz)
    print("  ", n, "cortados:", cortados)
foto("0_vazio")
app.v_data.set("05/01/2027")
for c, x in ((app.c_origem, "Blumenau - SC"), (app.c_destino, "Caxias do Sul - RS")): c.var.set(x); c._confirmar()
app.v_km.set("443,7"); app.v_cliente.set("Cliente Teste"); app.v_nf.set("100.000,00"); app.v_seg_tipo.set("% NF"); app.v_seg.set("0,1")
app.v_desc.set("300"); app.v_ped.set("250"); app.v_coopdo.set("4.100"); app.v_final.set("5.800"); app.v_motorista.set("João da Silva")
foto("1_exemplo")
app.salvar()
app.v_km.set("1.443,7"); app.v_veiculo.set("Rodotrem (9 eixos)"); app._mudou_veiculo(); app.v_comp.set("Não"); app.v_coopdo.set("9.100"); app.v_final.set("10.800")
app.c_destino.var.set("São José do Vale do Rio Preto - RJ"); app.c_destino._confirmar(); app.v_km.set("1.143,7"); app.v_icms.set("12")
foto("2_prejuizo")
app.c_destino.var.set("Caxias do Sul - RS"); app.c_destino._confirmar(); app.v_km.set("500"); app.v_eixos.set("6"); app._mudou_rota(); app.v_ped.set("999")
app._icms_auto = app._cbs_auto = False; app.v_icms.set("17"); app._mudou_rota(); app._cbs_padrao(); app.v_seg.set("0,1")
app.v_coopdo.set("1.000"); app.v_final.set("900")
foto("5_todos_avisos")
app.aba_calc.master.select(app.aba_rotas); foto("3_rotas")
app.aba_calc.master.select(app.aba_cfg); foto("4_config")
raiz.destroy()
