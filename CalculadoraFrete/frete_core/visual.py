"""Aparência: concreto, linhas pretas grossas e sinalização de rodovia. Nenhuma conta mora aqui."""
import glob
import os
import sys
import tkinter as tk
from tkinter import font as tkfont
from tkinter import ttk

from .dados import pasta_recursos

CONCRETO = "#D9DAD8"
PRETO = "#000000"
BRANCO = "#FFFFFF"
VERDE = "#00583A"        # placa de indicação
AMARELO = "#FFC20E"      # placa de advertência
VERMELHO = "#B3141E"
CINZA = "#454545"        # texto de apoio
CINZA_CLARO = "#A9ABA8"

LARGURA, ALTURA = 1240, 712      # tamanho de projeto, em px a 100%
_esc = 1.0
_titulo = _texto = "Arial"


def preparar():
    """Antes de criar a janela no Windows: nitidez em telas com zoom e fontes embutidas."""
    if not sys.platform.startswith("win"):
        return
    import ctypes
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except (AttributeError, OSError):
        pass
    try:
        for f in glob.glob(os.path.join(pasta_recursos(), "dados", "fontes", "*.ttf")):
            ctypes.windll.gdi32.AddFontResourceExW(f, 0x10, 0)      # 0x10 = só para este programa
    except (AttributeError, OSError):
        pass


def e(px):
    """Pixels de projeto -> pixels da tela."""
    return max(1, round(px * _esc)) if px else 0


def f_titulo(px):
    return (_titulo, -e(px))


def f_texto(px=15, negrito=False):
    return (_texto, -e(px), "bold") if negrito else (_texto, -e(px))


def aplicar(raiz):
    global _esc, _titulo, _texto
    # acompanha o zoom do Windows, mas nunca maior do que cabe na tela
    tela_w, tela_h = raiz.winfo_screenwidth(), raiz.winfo_screenheight()
    dpi = raiz.winfo_fpixels("1i") / 96 if sys.platform.startswith("win") else 1.0
    dpi = float(os.environ.get("CALCFRETE_ZOOM", dpi))
    barras = 80 * dpi
    _esc = max(0.8, min(max(dpi, 1.0), tela_w / LARGURA, (tela_h - barras) / ALTURA))
    familias = set(tkfont.families(raiz))
    _titulo = next((x for x in ("Archivo Black", "Arial Black", "Segoe UI Black") if x in familias), "Arial")
    _texto = next((x for x in ("IBM Plex Sans Condensed", "Segoe UI") if x in familias), "Arial")

    w, h = e(LARGURA), e(ALTURA)
    raiz.geometry(f"{w}x{h}+{max(0, (tela_w - w) // 2)}+{max(0, int((tela_h - barras - h) // 2))}")
    raiz.minsize(min(w, tela_w), e(ALTURA - 12))
    raiz.configure(bg=CONCRETO)
    try:
        raiz._icone = tk.PhotoImage(master=raiz, file=os.path.join(pasta_recursos(), "dados", "icone.png"))
        raiz.iconphoto(True, raiz._icone)
    except tk.TclError:
        pass
    for k, v in (("font", f_texto()), ("background", BRANCO), ("foreground", PRETO),
                 ("selectBackground", AMARELO), ("selectForeground", PRETO), ("borderWidth", 0)):
        raiz.option_add(f"*TCombobox*Listbox.{k}", v)

    s = ttk.Style(raiz)
    s.theme_use("clam")
    s.configure(".", background=CONCRETO, foreground=PRETO, font=f_texto(), bordercolor=PRETO,
                lightcolor=PRETO, darkcolor=PRETO, troughcolor=CONCRETO, focuscolor=PRETO,
                selectbackground=AMARELO, selectforeground=PRETO, insertcolor=PRETO)
    s.configure("Nota.TLabel", foreground=CINZA, font=f_texto(13))
    s.configure("Secao.TLabel", font=f_titulo(17))
    s.configure("Preto.TFrame", background=PRETO)
    s.configure("Status.TLabel", background=PRETO, foreground=BRANCO, font=f_texto(13), padding=(e(14), e(3)))

    # campos: branco, linha preta; amarelo quando está digitando nele
    campo = dict(fieldbackground=BRANCO, padding=(e(6), e(2)), borderwidth=e(2), insertwidth=e(2))
    s.configure("TEntry", **campo)
    s.map("TEntry", fieldbackground=[("focus", AMARELO)], bordercolor=[("focus", PRETO)],
          lightcolor=[("focus", PRETO)], selectbackground=[("focus", PRETO)], selectforeground=[("focus", BRANCO)])
    s.configure("Forte.TEntry", **campo)
    s.configure("TCombobox", arrowsize=e(14), arrowcolor=PRETO, background=BRANCO, **campo)
    s.map("TCombobox", fieldbackground=[("focus", AMARELO), ("readonly", BRANCO)],
          background=[("active", AMARELO)], bordercolor=[("focus", PRETO)], lightcolor=[("focus", PRETO)],
          selectbackground=[("readonly", "focus", AMARELO), ("readonly", BRANCO), ("focus", PRETO)],
          selectforeground=[("readonly", PRETO), ("focus", BRANCO)], foreground=[("readonly", PRETO)])

    # botões
    def botao(nome, fundo, letra, fonte, pad):
        s.configure(nome, background=fundo, foreground=letra, font=fonte, padding=pad, borderwidth=e(2),
                    relief="solid", anchor="center", focusthickness=e(2), focuscolor=fundo)
        s.map(nome, background=[("disabled", CINZA_CLARO), ("pressed", BRANCO), ("active", PRETO)],
              foreground=[("disabled", CINZA), ("pressed", PRETO), ("active", BRANCO)],
              focuscolor=[("focus", letra)], relief=[("pressed", "solid")],
              lightcolor=[("pressed", PRETO)], darkcolor=[("pressed", PRETO)])
    botao("TButton", BRANCO, PRETO, f_texto(15, True), (e(10), e(3)))
    botao("Principal.TButton", AMARELO, PRETO, f_titulo(16), (e(8), e(7)))
    botao("Alto.TButton", BRANCO, PRETO, f_texto(15, True), (e(8), e(8)))

    # escolha lado a lado (Sim | Não): o escolhido fica preto
    s.layout("Chave.TRadiobutton", [("Button.border", {"sticky": "nswe", "border": "1", "children": [
        ("Button.padding", {"sticky": "nswe", "children": [("Button.label", {"sticky": "nswe"})]})]})])
    s.configure("Chave.TRadiobutton", background=BRANCO, padding=(e(9), e(2)), borderwidth=e(2), relief="solid",
                font=f_texto(14), anchor="center")
    s.map("Chave.TRadiobutton",
          background=[("disabled", "selected", CINZA), ("disabled", CONCRETO), ("selected", PRETO),
                      ("focus", AMARELO), ("active", AMARELO)],
          foreground=[("disabled", "selected", BRANCO), ("disabled", CINZA), ("selected", "focus", AMARELO),
                      ("selected", BRANCO)])

    # caixa de marcar desenhada (igual em qualquer Windows)
    lado, b = e(17), e(2)
    raiz._marcas = [_caixa(raiz, lado, b, m, c) for m, c in ((False, BRANCO), (True, BRANCO), (False, AMARELO),
                                                             (True, AMARELO))]
    vazia, cheia, vazia_f, cheia_f = raiz._marcas
    if "Marca.indicator" not in s.element_names():
        s.element_create("Marca.indicator", "image", vazia, ("selected", "focus", cheia_f), ("selected", cheia),
                         ("focus", vazia_f), ("active", vazia_f), width=lado + e(8), sticky="w")
    s.layout("TCheckbutton", [("Checkbutton.padding", {"sticky": "nswe", "children": [
        ("Marca.indicator", {"side": "left", "sticky": ""}),
        ("Checkbutton.label", {"side": "left", "sticky": "nswe"})]})])
    s.map("TCheckbutton", background=[("active", CONCRETO)])

    # abas
    s.configure("TNotebook", background=PRETO, borderwidth=0, tabmargins=(e(10), e(6), e(10), 0))
    s.layout("TNotebook", [("Notebook.client", {"sticky": "nswe"})])
    s.configure("TNotebook.Tab", background=PRETO, foreground=BRANCO, font=f_titulo(15), borderwidth=0,
                padding=(e(16), e(5)), lightcolor=PRETO, bordercolor=PRETO)
    s.map("TNotebook.Tab", background=[("selected", CONCRETO), ("active", AMARELO)],
          foreground=[("selected", PRETO), ("active", PRETO)], lightcolor=[("selected", CONCRETO)],
          bordercolor=[("selected", CONCRETO)], padding=[("selected", (e(16), e(5)))],
          expand=[("selected", (0, 0, 0, 0))], focuscolor=[("focus", PRETO)])

    # tabelas
    s.configure("Treeview", background=BRANCO, fieldbackground=BRANCO, rowheight=e(27), borderwidth=e(2),
                font=f_texto(15))
    s.map("Treeview", background=[("selected", AMARELO)], foreground=[("selected", PRETO)])
    s.configure("Treeview.Heading", background=PRETO, foreground=BRANCO, font=f_texto(15, True), relief="flat",
                padding=(e(6), e(5)))
    s.map("Treeview.Heading", background=[("active", PRETO)])

    # resultado
    for nome, fundo, letra in (("Placa", VERDE, BRANCO), ("Conta", BRANCO, PRETO), ("Barra", PRETO, BRANCO),
                               ("Gordura", AMARELO, PRETO), ("Prejuizo", VERMELHO, BRANCO)):
        s.configure(f"{nome}.TFrame", background=fundo)
        s.configure(f"{nome}.TLabel", background=fundo, foreground=letra)
    s.configure("Aviso.TLabel", background=VERMELHO, foreground=BRANCO, font=f_texto(14, True),
                padding=(e(10), e(5)))
    return s


def _caixa(raiz, n, b, marcada, fundo):
    img = tk.PhotoImage(master=raiz, width=n, height=n)
    img.put(PRETO, to=(0, 0, n, n))
    img.put(fundo, to=(b, b, n - b, n - b))
    if marcada:
        r = b * 2
        img.put(PRETO, to=(r, r, n - r, n - r))
    return img


class Nota(ttk.Label):
    """Texto de apoio que quebra a linha conforme a largura disponível."""
    folga = 4

    def __init__(self, master, **kw):
        kw.setdefault("style", "Nota.TLabel")
        super().__init__(master, justify="left", **kw)
        self._larg = 0
        master.bind("<Configure>", self._ajustar, add="+")

    def _ajustar(self, _ev=None):
        larg = self.master.winfo_width() - e(self.folga)
        if larg > 50 and abs(larg - self._larg) > 2:
            self._larg = larg
            self.configure(wraplength=larg)


class Aviso(Nota):
    """Some da tela quando não há texto. Precisa ser posicionado com grid."""
    folga = 32

    def __setitem__(self, chave, valor):
        super().__setitem__(chave, valor)
        if chave == "text":
            if valor:
                self.grid()
            else:
                self.grid_remove()


def secao(coluna, titulo, primeira=False):
    """Título pesado sob uma linha preta grossa. Devolve o quadro do conteúdo."""
    if not primeira:
        ttk.Frame(coluna, style="Preto.TFrame", height=e(3)).pack(fill="x", pady=(e(5), 0))
    ttk.Label(coluna, text=titulo, style="Secao.TLabel").pack(fill="x", padx=e(14), pady=(e(5), e(2)))
    g = ttk.Frame(coluna)
    g.pack(fill="x", padx=e(14))
    return g


def chave(master, opcoes, variavel):
    """Botões lado a lado ligados a uma variável. Devolve (quadro, botões)."""
    q = ttk.Frame(master)
    bts = []
    for i, (texto, valor) in enumerate(opcoes):
        b = ttk.Radiobutton(q, text=texto, value=valor, variable=variavel, style="Chave.TRadiobutton")
        b.grid(row=0, column=i, sticky="nswe", padx=(0 if i == 0 else 0, 0))
        q.columnconfigure(i, weight=1)
        bts.append(b)
    return q, bts


# eixos: (cavalo ou caminhão, [implementos])
_DESENHO = {
    "Toco (2 eixos)": ((1, 1), []), "Truck (3 eixos)": ((1, 2), []), "Bitruck (4 eixos)": ((2, 2), []),
    "Carreta (4 eixos)": ((1, 1), [2]), "Carreta (5 eixos)": ((1, 1), [3]), "Carreta (6 eixos)": ((1, 2), [3]),
    "Carreta (7 eixos)": ((2, 2), [3]), "Bitrem (7 eixos)": ((1, 2), [2, 2]),
    "Composição (8 eixos)": ((1, 2), [2, 3]), "Rodotrem (9 eixos)": ((1, 2), [2, (2, 2)]),
}


class Caminhao(tk.Canvas):
    """Desenho do veículo: cada roda é um eixo; carreta tracejada = não entra na contratação."""

    def __init__(self, master):
        super().__init__(master, height=e(58), width=e(200), bg=CONCRETO, highlightthickness=0)
        self._estado = None
        self.bind("<Configure>", lambda ev: self._pintar())

    def mostrar(self, veiculo, composicao):
        if (veiculo, composicao) != self._estado:
            self._estado = (veiculo, composicao)
            self._pintar()

    def _pintar(self):
        self.delete("all")
        if not self._estado or self._estado[0] not in _DESENHO:
            return
        nome, comp = self._estado
        (diant, tras), impl = _DESENHO[nome]
        chao, r = e(52), e(6)
        passo = 2 * r + e(2)
        topo, base = e(6), chao - 2 * r + e(2)

        def rodas(x, n, cheia=True):
            for k in range(n):
                cx = x + r + k * passo
                self.create_oval(cx - r, chao - 2 * r, cx + r, chao, fill=PRETO if cheia else CONCRETO,
                                 outline=PRETO, width=e(2))
                if cheia:
                    self.create_oval(cx - e(2), chao - r - e(2), cx + e(2), chao - r + e(2), fill=CONCRETO, outline="")

        x = e(2)
        cab = max(e(32), diant * passo + e(6))
        # cabine
        self.create_rectangle(x, e(14), x + cab, base, fill=AMARELO, outline=PRETO, width=e(2))
        self.create_rectangle(x + e(5), e(19), x + e(17), e(29), fill=PRETO, outline="")
        fim_cab = x + cab
        if impl:                                        # cavalo mecânico: chassi curto
            chassi = tras * passo + e(8)
            self.create_rectangle(fim_cab, base - e(6), fim_cab + chassi, base, fill=PRETO, outline="")
            rodas(x + e(4), diant)
            rodas(fim_cab + e(5), tras)
            xc = fim_cab + e(5)
        else:                                           # caminhão simples: baú no próprio chassi
            compr = e(62) + tras * passo
            self._bau(fim_cab + e(3), compr, topo, base, True)
            rodas(x + e(4), diant)
            rodas(fim_cab + compr - tras * passo - e(4), tras)
        cheia = comp != "Não"
        for i, ei in enumerate(impl):
            frente, atras = ei if isinstance(ei, tuple) else (0, ei)
            compr = e(150) if len(impl) == 1 else e(100)
            self._bau(xc, compr, topo, base - e(5), cheia)
            if frente:
                rodas(xc + e(4), frente, cheia)
            rodas(xc + compr - atras * passo - e(4), atras, cheia)
            xc += compr + e(5)

    def _bau(self, x, compr, topo, base, cheia):
        self.create_rectangle(x, topo, x + compr, base, fill=BRANCO if cheia else "", outline=PRETO, width=e(2),
                              dash=() if cheia else (4, 4))
        if cheia:                                       # faixa refletiva, como na carreta de verdade
            t, y = e(10), base - e(6)
            k, px = 0, x + e(2)
            while px < x + compr - e(2):
                self.create_rectangle(px, y, min(px + t, x + compr - e(2)), base - e(2),
                                      fill=VERMELHO if k % 2 == 0 else BRANCO, outline="")
                px += t
                k += 1
