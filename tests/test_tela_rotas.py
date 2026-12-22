"""Rota repetida, edição no Excel com o programa aberto, km digitada diferente e troca de rota."""
import os, sys, tempfile, time
AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(AQUI), "CalculadoraFrete"))
os.environ["CALCFRETE_PASTA"] = tempfile.mkdtemp()
import tkinter as tk
from openpyxl import load_workbook
import calc_frete as cf
from frete_core import planilha as pl

cf.messagebox.showerror = lambda *a, **k: print("MSGBOX erro:", a)
cf.messagebox.showwarning = lambda *a, **k: print("MSGBOX aviso:", a)
raiz = tk.Tk()
app = cf.App(raiz)
cam = app.cfg["planilha"]

def pump(n=5):
    for _ in range(n):
        raiz.update(); time.sleep(0.02)

def editar_no_excel(func):
    wb = load_workbook(cam); func(wb); wb.save(cam)
    t = time.time() + 5; os.utime(cam, (t, t))   # garante data de modificação nova

def rota(o, d):
    app.c_origem.var.set(o); app.c_origem._confirmar()
    app.c_destino.var.set(d); app.c_destino._confirmar(); pump()

def linhas_rotas():
    ws = load_workbook(cam)[pl.ABA_ROTAS]
    return [tuple(c.value for c in r[:3]) for r in ws.iter_rows(min_row=2) if r[0].value]

ok = 0
def confere(cond, msg):
    global ok
    assert cond, msg
    ok += 1
    print("OK -", msg)

# 1) rota cadastrada à mão no Excel, com grafia diferente, com o programa ABERTO
editar_no_excel(lambda wb: (wb[pl.ABA_ROTAS].append(["blumenau - sc", "CAXIAS DO SUL - RS", 443.7, "à mão"]),
                            wb[pl.ABA_PEDAGIOS].append(["Blumenau - SC", "caxias do sul - rs", 6, 250])))
app.v_eixos.set("6")
rota("Blumenau - SC", "Caxias do Sul - RS")
confere(app.v_km.get() == "443,7", f"programa aberto enxerga rota digitada no Excel (km {app.v_km.get()})")
confere(app.v_ped.get() == "250,00", f"e o pedágio digitado no Excel (R$ {app.v_ped.get()})")

# 2) mudo a km no Excel com o programa aberto -> atualiza sozinho
editar_no_excel(lambda wb: wb[pl.ABA_ROTAS].cell(2, 3, 460))
app._mudou_rota(); pump()
confere(app.v_km.get() == "460,0", f"km alterada no Excel aparece sem fechar o programa ({app.v_km.get()})")

# 3) digito uma km diferente: o aviso aparece e trocar eixos NÃO desfaz
app.v_km.set("470"); pump()
confere("ao salvar a carga, a rota é atualizada" in app.l_km["text"], "aviso de km diferente da salva")
app.v_eixos.set("3"); app._mudou_rota(); pump()
confere(app.v_km.get() == "470", f"trocar eixos não desfaz a km digitada ({app.v_km.get()})")
confere(app.v_ped.get() == "", "pedágio de 6 eixos não vale para 3 eixos")
app.v_eixos.set("6"); app._mudou_rota(); pump()
confere(app.v_ped.get() == "250,00", "volta o pedágio de 6 eixos")

# 4) salvo -> a rota repetida é ATUALIZADA (uma linha só, 470 km)
app.v_icms.set("12"); app.v_coop.set("6"); pump()
app.salvar(); pump()
confere(linhas_rotas() == [("Blumenau - SC", "Caxias do Sul - RS", 470)], f"rota atualizada, sem duplicar: {linhas_rotas()}")
n_cargas = load_workbook(cam)[pl.ABA_CARGAS].max_row - 1
confere(n_cargas == 1, "carga gravada na aba Carregamentos")

# 5) alguém duplica a rota à mão no Excel; salvar de novo junta em uma linha
editar_no_excel(lambda wb: wb[pl.ABA_ROTAS].append(["Blumenau - SC", "Caxias do Sul - RS", 480, "repetida"]))
app._mudou_rota(); pump()
confere(app.v_km.get() == "470", "km digitada continua (era igual à salva antes da edição)" if app.v_km.get()=="470" else app.v_km.get())
app.v_km.set("475"); pump()
app.salvar(); pump()
confere(linhas_rotas() == [("Blumenau - SC", "Caxias do Sul - RS", 475)], f"duplicata juntada: {linhas_rotas()}")

# 6) troco para uma rota NÃO salva: km e pedágio da rota anterior NÃO ficam no campo
rota("Blumenau - SC", "Porto Alegre - RS")
confere(app.v_km.get() == "", f"km da rota anterior não passa para a nova ({app.v_km.get()!r})")
confere(app.v_ped.get() == "", f"pedágio da rota anterior não passa ({app.v_ped.get()!r})")
confere(app.res["piso"]["text"] == "—", "sem km não mostra piso errado")

# 7) volto para a rota salva: km e pedágio voltam
rota("Blumenau - SC", "Caxias do Sul - RS")
confere(app.v_km.get() == "475,0" and app.v_ped.get() == "250,00", f"rota salva volta ({app.v_km.get()}, {app.v_ped.get()})")

# 8) sentido inverso usa a km salva
rota("Caxias do Sul - RS", "Blumenau - SC")
confere(app.v_km.get() == "475,0" and "inverso" in app.l_km["text"], "sentido inverso usa a km salva")
confere(app.v_ped.get() == "", "pedágio do sentido inverso não é reaproveitado (pode ser diferente)")

raiz.destroy()
print(f"\nTODOS OS {ok} TESTES DE TELA PASSARAM")
