"""Calculadora de Frete – Coopertrac.

Calcula o piso ANTT da rota, o frete mínimo a cobrar (ICMS e Coop por dentro), a gordura sobre
o frete fechado e grava tudo numa planilha Excel (Carregamentos, Rotas, Pedágios, Parâmetros).
"""
import datetime as dt
import json
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from frete_core import VERSAO, atualizador
from frete_core import planilha as pl
from frete_core.calculos import (calcular, coeficiente, fmt_brl, fmt_num, fmt_pct, ler_numero,
                                 piso_antt, valor_seguro)
from frete_core.dados import EIXOS, VEICULOS, Municipios, icms_padrao, veiculo, veiculo_dos_eixos
from frete_core import visual as vis
from frete_core.visual import Aviso, Nota, chave, e as px, f_texto, f_titulo, secao
from frete_core.rotas import ErroRota, distancia_km

NOME_PLANILHA = "Fretes_Coopertrac.xlsx"


# ------------------------------------------------------------------ pastas e configuração

def pasta_do_programa():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def pasta_gravavel():
    pasta = os.environ.get("CALCFRETE_PASTA") or pasta_do_programa()
    teste = os.path.join(pasta, ".teste_escrita")
    try:
        with open(teste, "w") as f:
            f.write("ok")
        os.remove(teste)
        return pasta
    except OSError:
        alt = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "CalculadoraFrete")
        os.makedirs(alt, exist_ok=True)
        return alt


class Config:
    def __init__(self):
        self.pasta = pasta_gravavel()
        self.arquivo = os.path.join(self.pasta, "config.json")
        self.dados = {"planilha": os.path.join(self.pasta, NOME_PLANILHA), "chave_ors": "",
                      "ultima_origem": ""}
        try:
            with open(self.arquivo, encoding="utf-8") as f:
                self.dados.update(json.load(f))
        except (OSError, ValueError):
            pass

    def __getitem__(self, k):
        return self.dados.get(k)

    def __setitem__(self, k, v):
        self.dados[k] = v

    def salvar(self):
        with open(self.arquivo, "w", encoding="utf-8") as f:
            json.dump(self.dados, f, ensure_ascii=False, indent=2)


# ------------------------------------------------------------------ campo de cidade

class CampoCidade(ttk.Combobox):
    """Combobox que filtra os municípios enquanto você digita."""

    def __init__(self, master, municipios, ao_mudar, **kw):
        self.var = tk.StringVar()
        super().__init__(master, textvariable=self.var, width=32, **kw)
        self.municipios = municipios
        self.ao_mudar = ao_mudar
        self["values"] = municipios.itens[:80]
        self.bind("<KeyRelease>", self._filtrar)
        self.bind("<<ComboboxSelected>>", lambda e: self._confirmar())
        self.bind("<FocusOut>", lambda e: self._confirmar())
        self.bind("<Return>", lambda e: self._confirmar())

    def _filtrar(self, evento):
        if evento.keysym in ("Up", "Down", "Return", "Tab", "Escape"):
            return
        self["values"] = self.municipios.filtrar(self.var.get())

    def _confirmar(self):
        achado = self.municipios.achar(self.var.get())
        if achado and achado != self.var.get():
            self.var.set(achado)
        self.ao_mudar()

    def cidade(self):
        """Rótulo válido 'Nome - UF' ou None."""
        return self.municipios.achar(self.var.get())


# ------------------------------------------------------------------ aplicativo

class App:
    def __init__(self, raiz):
        self.raiz = raiz
        raiz.title(f"Calculadora de Frete – Coopertrac  (v{VERSAO})")
        vis.aplicar(raiz)
        self.cfg = Config()
        self.municipios = Municipios()
        self.params = None
        self.rotas = {}
        self.pedagios = {}
        self._mtime = None
        self._agendado = None
        self._icms_auto = True
        self._cbs_auto = True           # CBS/IBS seguem a data e a aba Parâmetros até você digitar
        self._pedagio_auto = None      # valor preenchido automaticamente (para saber se o usuário mudou)
        self._km_fonte = ""
        self._resultado = None
        self._km_internet = None        # (origem, destino, km) da última consulta na internet
        self._rota_atual = None         # rota que está na tela
        self._km_auto = None            # km preenchida pelo programa (rota salva ou internet)
        self._ped_chave_atual = None    # (origem, destino, eixos) do pedágio na tela
        self._fechando = False          # True quando a janela fecha para atualizar
        self._fila = queue.Queue()      # respostas das consultas em segundo plano

        self.status = tk.StringVar()
        abas = ttk.Notebook(raiz)
        ttk.Label(raiz, textvariable=self.status, anchor="w", style="Status.TLabel").pack(fill="x", side="bottom")
        abas.pack(fill="both", expand=True)
        self.aba_calc = ttk.Frame(abas)
        self.aba_rotas = ttk.Frame(abas, padding=px(16))
        self.aba_cfg = ttk.Frame(abas, padding=px(16))
        abas.add(self.aba_calc, text="Calcular frete")
        abas.add(self.aba_rotas, text="Rotas e pedágios salvos")
        abas.add(self.aba_cfg, text="Configurações")

        self._montar_calculo()
        self._montar_rotas()
        self._montar_config()
        self._carregar_planilha(inicial=True)
        self.raiz.after(100, self._ver_fila)
        if atualizador.ligado() and not os.environ.get("CALCFRETE_AUTOTESTE"):
            self.raiz.after(1500, self.procurar_atualizacao)

    # -------------------------------------------------------------- atualização
    def procurar_atualizacao(self, manual=False):
        if not atualizador.ligado():
            if manual:
                messagebox.showinfo("Atualização", "Este programa foi gerado à mão e não se atualiza sozinho. "
                                                   "Use o CalculadoraFrete.exe baixado do GitHub.")
            return
        self.bt_atualizar["state"] = "disabled"

        def tarefa():
            try:
                info, erro = atualizador.procurar(), None
            except atualizador.ErroAtualizacao as e:
                info, erro = None, str(e)
            self._fila.put(lambda: self._resposta_atualizacao(info, erro, manual))
        threading.Thread(target=tarefa, daemon=True).start()

    def _resposta_atualizacao(self, info, erro, manual):
        self.bt_atualizar["state"] = "normal"
        if erro or not info:
            if manual:
                if erro:
                    messagebox.showerror("Atualização", erro)
                else:
                    messagebox.showinfo("Atualização", f"Você já está na versão mais nova ({VERSAO}).")
            return
        notas = f"\n\nO que mudou:\n{info['notas'][:600]}" if info["notas"] else ""
        if not messagebox.askyesno("Atualização", f"Saiu a versão {info['versao']} (a sua é a {VERSAO})."
                                   f"{notas}\n\nAtualizar agora? O programa fecha e abre de novo sozinho. "
                                   "A planilha e as configurações não mudam. Se houver carga digitada e não salva, "
                                   "clique em Não e salve antes."):
            self.status.set(f"Versão {info['versao']} disponível: aba Configurações > Procurar atualização.")
            return
        self._baixar_atualizacao(info)

    def _baixar_atualizacao(self, info):
        self.bt_atualizar["state"] = "disabled"
        exe = sys.executable
        avisar = lambda txt: self._fila.put(lambda: self.status.set(txt))

        def tarefa():
            try:
                novo = atualizador.baixar(info, exe, lambda p: avisar(f"Baixando a versão {info['versao']}: {p}%"))
                avisar("Testando a versão nova antes de trocar...")
                atualizador.testar(novo)
                self._fila.put(lambda: self._aplicar_atualizacao(novo, exe))
            except atualizador.ErroAtualizacao as e:
                msg = str(e)
                self._fila.put(lambda: self._falha_atualizacao(msg))
        threading.Thread(target=tarefa, daemon=True).start()

    def _falha_atualizacao(self, msg):
        self.bt_atualizar["state"] = "normal"
        self.status.set("A atualização não foi feita.")
        messagebox.showerror("Atualização", msg)

    def _aplicar_atualizacao(self, novo, exe):
        try:
            atualizador.trocar(novo, exe)
        except atualizador.ErroAtualizacao as e:
            self._falha_atualizacao(str(e))
            return
        try:
            atualizador.reabrir(exe)
        except OSError:
            messagebox.showinfo("Atualização", "Versão nova instalada. Abra o programa de novo.")
        self._fechando = True
        self.raiz.destroy()

    def _ver_fila(self):
        try:
            while True:
                funcao = self._fila.get_nowait()
                funcao()
                if self._fechando:
                    return
        except queue.Empty:
            pass
        if not self._fechando:
            self.raiz.after(100, self._ver_fila)

    # -------------------------------------------------------------- helpers de tela
    def _var(self, padrao=""):
        v = tk.StringVar(value=padrao)
        v.trace_add("write", lambda *a: self._agendar())
        return v

    def _linha(self, frame, r, rotulo, widget):
        ttk.Label(frame, text=rotulo).grid(row=r, column=0, sticky="w", pady=px(2), padx=(0, px(8)))
        widget.grid(row=r, column=1, columnspan=3, sticky="we", pady=px(2))

    def _par(self, frame, r, rot1, w1, rot2, w2):
        """Dois campos curtos na mesma linha."""
        ttk.Label(frame, text=rot1).grid(row=r, column=0, sticky="w", pady=px(2), padx=(0, px(8)))
        w1.grid(row=r, column=1, sticky="we", pady=px(2))
        ttk.Label(frame, text=rot2).grid(row=r, column=2, sticky="e", pady=px(2), padx=px(8))
        w2.grid(row=r, column=3, sticky="we", pady=px(2))

    def _secao(self, coluna, titulo, rot=88, primeira=False):
        g = secao(coluna, titulo, primeira)
        g.columnconfigure(0, minsize=px(rot))
        g.columnconfigure(1, weight=1)
        g.columnconfigure(3, weight=1)
        return g

    def _campo(self, frame, var, larg=10, **kw):
        return ttk.Entry(frame, textvariable=var, width=larg, font=f_texto(), **kw)

    def _lista(self, frame, var, larg=10, **kw):
        return ttk.Combobox(frame, textvariable=var, width=larg, font=f_texto(), **kw)

    def _agendar(self):
        if self._agendado:
            self.raiz.after_cancel(self._agendado)
        self._agendado = self.raiz.after(120, self.recalcular)

    # -------------------------------------------------------------- aba calcular
    def _montar_calculo(self):
        f = self.aba_calc
        f.rowconfigure(0, weight=1)
        colunas = []
        for c in range(3):
            q = ttk.Frame(f)
            q.grid(row=0, column=c * 2, sticky="nswe")
            f.columnconfigure(c * 2, weight=1, uniform="col")
            q.pack_propagate(False)
            q.grid_propagate(False)
            colunas.append(q)
            if c < 2:
                ttk.Frame(f, style="Preto.TFrame", width=px(3)).grid(row=0, column=c * 2 + 1, sticky="ns")
        esq, meio, dir_ = colunas

        # --- Carga
        g = self._secao(esq, "Carga", primeira=True)
        self.v_data = self._var(dt.date.today().strftime("%d/%m/%Y"))
        self.v_data.trace_add("write", lambda *a: self._cbs_padrao())
        self.v_cliente = self._var()
        self.v_doc = self._var()
        self.v_nf = self._var()
        self.cb_cliente = self._lista(g, self.v_cliente)
        self._linha(g, 0, "Cliente", self.cb_cliente)
        self._par(g, 1, "Data", self._campo(g, self.v_data), "NF / CT-e", self._campo(g, self.v_doc))

        # --- Rota
        g = self._secao(esq, "Rota")
        self.c_origem = CampoCidade(g, self.municipios, self._mudou_rota, font=f_texto())
        self.c_destino = CampoCidade(g, self.municipios, self._mudou_rota, font=f_texto())
        self._linha(g, 0, "Origem", self.c_origem)
        self._linha(g, 1, "Destino", self.c_destino)
        self.v_km = self._var()
        self.v_km.trace_add("write", lambda *a: self._aviso_km_ped())
        linha_km = ttk.Frame(g)
        self._campo(linha_km, self.v_km, 9).pack(side="left", fill="y")
        self.bt_km = ttk.Button(linha_km, text="Buscar km na internet", command=self.buscar_km)
        self.bt_km.pack(side="left", padx=(px(8), 0), fill="x", expand=True)
        self._linha(g, 2, "Km", linha_km)
        self.l_km = Nota(g, text="")
        self.l_km.grid(row=3, column=0, columnspan=4, sticky="w")

        # --- Veículo
        g = self._secao(esq, "Veículo")
        self.v_eixos = self._var("6")
        self.v_veiculo = self._var("Carreta (6 eixos)")
        self.v_comp = self._var("Sim")
        self.v_eixos.trace_add("write", lambda *a: self._mudou_eixos())
        cb_veic = self._lista(g, self.v_veiculo, 18, values=[v[0] for v in VEICULOS], state="readonly", height=12)
        cb_veic.bind("<<ComboboxSelected>>", lambda e: self._mudou_veiculo())
        comp, self.rb_comp = chave(g, (("Sim, completa", "Sim"), ("Não, só o cavalo", "Não")), self.v_comp)
        self.v_tipo = self._var("Carga Geral")
        self.v_rv = tk.BooleanVar(value=False)
        self.v_rv.trace_add("write", lambda *a: self._agendar())
        cb_eixos = self._lista(g, self.v_eixos, 3, values=[str(e) for e in EIXOS], state="readonly")
        cb_eixos.bind("<<ComboboxSelected>>", lambda e: self._mudou_rota())
        self.cb_tipo = self._lista(g, self.v_tipo, state="readonly", height=12)
        self.desenho = vis.Caminhao(g)
        self.desenho.grid(row=0, column=0, columnspan=4, sticky="we", pady=(0, px(4)))
        self._par(g, 1, "Tipo", cb_veic, "Eixos", cb_eixos)
        self._linha(g, 2, "Composição", comp)
        self._linha(g, 3, "Carga", self.cb_tipo)
        ttk.Checkbutton(g, text="Retorno vazio (só contêiner ou frota dedicada)",
                        variable=self.v_rv).grid(row=4, column=0, columnspan=4, sticky="w", pady=px(2))
        self.l_piso = Nota(g, text="")
        self.l_piso.grid(row=5, column=0, columnspan=4, sticky="w")

        # --- Motorista
        g = self._secao(esq, "Motorista")
        self.v_cavalo = self._var()
        self.v_carreta = self._var()
        self.v_motorista = self._var()
        self._linha(g, 0, "Nome", self._campo(g, self.v_motorista))
        self._par(g, 1, "Placa cavalo", self._campo(g, self.v_cavalo, 9), "Carreta", self._campo(g, self.v_carreta, 9))

        # --- Impostos
        g = self._secao(meio, "Impostos e taxas", 62, primeira=True)
        self.v_icms = self._var()
        self.v_coop = self._var()
        e_icms = self._campo(g, self.v_icms, 7)
        e_icms.bind("<KeyPress>", self._icms_digitado)
        self._par(g, 0, "ICMS %", e_icms, "Coop %", self._campo(g, self.v_coop, 7))
        self.l_icms = Nota(g, text="")
        self.l_icms.grid(row=1, column=0, columnspan=4, sticky="w")
        self.v_cbs = self._var()
        self.v_ibs = self._var()
        self.v_cbs_base = tk.BooleanVar(value=True)
        self.v_cbs_base.trace_add("write", lambda *a: self._agendar())
        e_cbs = self._campo(g, self.v_cbs, 7)
        e_ibs = self._campo(g, self.v_ibs, 7)
        for ent in (e_cbs, e_ibs):
            ent.bind("<KeyPress>", self._cbs_digitado)
        self._par(g, 2, "CBS %", e_cbs, "IBS %", e_ibs)
        self.l_cbs = Nota(g, text="")
        self.l_cbs.grid(row=3, column=0, columnspan=4, sticky="w")
        ttk.Checkbutton(g, text="CBS/IBS entra na base do ICMS (ver Parâmetros)",
                        variable=self.v_cbs_base).grid(row=4, column=0, columnspan=4, sticky="w", pady=px(2))

        # --- Seguro
        g = self._secao(meio, "Seguro", 62)
        self.v_seg_tipo = self._var("")
        self.v_seg = self._var()
        tipo_seg, _b = chave(g, (("Sem seguro", ""), ("Valor em R$", "R$"), ("% da NF", "% NF")), self.v_seg_tipo)
        tipo_seg.grid(row=0, column=0, columnspan=4, sticky="we", pady=px(2))
        self._par(g, 1, "Valor", self._campo(g, self.v_seg, 9), "Valor da NF R$", self._campo(g, self.v_nf, 11))
        self.l_seg = Aviso(g, text="")
        self.l_seg.grid(row=2, column=0, columnspan=4, sticky="w")

        # --- Custos
        g = self._secao(meio, "Custos da viagem", 62)
        self.v_desc = self._var()
        self.v_desc_in = tk.BooleanVar(value=False)
        self.v_ped = self._var()
        self.v_ped_in = tk.BooleanVar(value=False)
        self.v_ped_salvar = tk.BooleanVar(value=True)
        self.v_out = self._var()
        self.v_out_in = tk.BooleanVar(value=False)
        for v in (self.v_desc_in, self.v_ped_in, self.v_out_in):
            v.trace_add("write", lambda *a: self._agendar())
        for r, (rot, var, var_in) in enumerate((("Descarga R$", self.v_desc, self.v_desc_in),
                                                ("Pedágio R$", self.v_ped, self.v_ped_in),
                                                ("Outros R$", self.v_out, self.v_out_in))):
            ttk.Label(g, text=rot).grid(row=r, column=0, sticky="w", pady=px(2), padx=(0, px(8)))
            self._campo(g, var, 10).grid(row=r, column=1, sticky="we", pady=px(2), padx=(0, px(8)))
            onde, _b = chave(g, (("À parte", 0), ("No frete", 1)), var_in)
            onde.grid(row=r, column=2, columnspan=2, sticky="we", pady=px(2))
        ttk.Checkbutton(g, text="Guardar este pedágio para a rota e nº de eixos",
                        variable=self.v_ped_salvar).grid(row=4, column=0, columnspan=4, sticky="w", pady=px(2))
        self.l_ped = Nota(g, text="")
        self.l_ped.grid(row=5, column=0, columnspan=4, sticky="w")

        # --- Negociação
        g = self._secao(meio, "Negociação", 62)
        self.v_coopdo = self._var()
        self.v_final = self._var()
        self.v_obs = self._var()
        self._linha(g, 0, "Valor acertado com o cooperado R$", self._campo(g, self.v_coopdo, 12))
        self._linha(g, 1, "Frete final cobrado do cliente R$", self._campo(g, self.v_final, 12))
        self._linha(g, 2, "Observação", self._campo(g, self.v_obs))

        self._montar_resultado(dir_)

    def _montar_resultado(self, col):
        """Placa de rodovia (destino, km, piso e mínimos), conta, gordura e total."""
        self.res = {}

        def linha(quadro, r, chave_, rotulo, estilo, fonte_rot, fonte_val, pady=1):
            ttk.Label(quadro, text=rotulo, style=estilo, font=fonte_rot).grid(
                row=r, column=0, sticky="w", padx=(px(14), 0), pady=px(pady))
            lab = ttk.Label(quadro, text="—", style=estilo, font=fonte_val, anchor="e")
            lab.grid(row=r, column=1, sticky="e", padx=(0, px(14)), pady=px(pady))
            quadro.columnconfigure(1, weight=1)
            self.res[chave_] = lab

        botoes = ttk.Frame(col, padding=(px(14), px(10)))
        botoes.pack(side="bottom", fill="x")
        botoes.columnconfigure(0, weight=1)
        for c, (txt, estilo, acao) in enumerate((("Salvar no Excel", "Principal.TButton", self.salvar),
                                                 ("Nova carga", "Alto.TButton", self.nova_carga),
                                                 ("Abrir planilha", "Alto.TButton", self.abrir_planilha))):
            ttk.Button(botoes, text=txt, style=estilo, command=acao, width=0).grid(
                row=0, column=c, sticky="nswe", padx=(px(8) if c else 0, 0))

        # a placa: verde, com o filete branco das placas de rodovia
        placa = ttk.Frame(col, style="Placa.TFrame", padding=px(7))
        placa.pack(fill="x")
        filete = tk.Frame(placa, bg=vis.VERDE, highlightthickness=px(3), highlightbackground=vis.BRANCO,
                          highlightcolor=vis.BRANCO)
        filete.pack(fill="both")
        self.l_destino = ttk.Label(filete, style="Placa.TLabel", font=f_titulo(23))
        self.l_destino.grid(row=0, column=0, columnspan=2, sticky="w", padx=px(14), pady=(px(7), 0))
        self.l_saida = ttk.Label(filete, style="Placa.TLabel", font=f_texto(15))
        self.l_saida.grid(row=1, column=0, columnspan=2, sticky="w", padx=px(14), pady=(0, px(6)))
        linha(filete, 2, "piso", "Piso ANTT", "Placa.TLabel", f_texto(16, True), f_titulo(18))
        linha(filete, 3, "min_piso", "Frete mínimo pagando o piso", "Placa.TLabel", f_texto(16, True), f_titulo(18))
        linha(filete, 4, "min_coop", "Frete mínimo com o valor acertado", "Placa.TLabel", f_texto(16, True),
              f_titulo(18))
        ttk.Frame(filete, style="Placa.TFrame", height=px(7)).grid(row=5, column=0)

        conta = ttk.Frame(col, style="Conta.TFrame", padding=(0, px(6)))
        conta.pack(fill="x")
        linha(conta, 0, "final", "Frete final cobrado", "Conta.TLabel", f_texto(15, True), f_texto(16, True), 0)
        for r, (k, rot) in enumerate((("icms", "menos ICMS"), ("coop", "menos Coop"), ("seguro", "menos seguro"),
                                      ("cooperado", "menos cooperado"),
                                      ("no_frete", "menos itens dentro do frete")), start=1):
            linha(conta, r, k, rot, "Conta.TLabel", f_texto(15), f_texto(16), 0)

        self.q_gordura = ttk.Frame(col, style="Gordura.TFrame", padding=(0, px(5)))
        self.q_gordura.pack(fill="x")
        linha(self.q_gordura, 0, "gordura", "Gordura", "Gordura.TLabel", f_titulo(20), f_titulo(24))

        conta = ttk.Frame(col, style="Conta.TFrame", padding=(0, px(6)))
        conta.pack(fill="x")
        for r, (k, rot) in enumerate((("cbs", "mais CBS + IBS (por fora)"), ("cte", "Total do CT-e"),
                                      ("a_parte", "mais itens cobrados à parte"))):
            linha(conta, r, k, rot, "Conta.TLabel", f_texto(15), f_texto(16), 0)
        barra = ttk.Frame(col, style="Barra.TFrame", padding=(0, px(6)))
        barra.pack(fill="x")
        linha(barra, 0, "total", "Total a cobrar do cliente", "Barra.TLabel", f_texto(16, True), f_titulo(20))

        avisos = ttk.Frame(col)
        avisos.pack(fill="x")
        avisos.columnconfigure(0, weight=1)
        self.l_alertas = Aviso(avisos, text="", style="Aviso.TLabel")
        self.l_alertas.grid(row=0, column=0, sticky="we")
        self.l_falta = Aviso(avisos, text="", padding=(px(14), px(6)))
        self.l_falta.grid(row=1, column=0, sticky="we")

    def _pintar_resultado(self, gordura=None):
        """Placa com a rota da tela e a gordura: amarela quando sobra, vermelha quando falta."""
        o, d = self.c_origem.cidade(), self.c_destino.cidade()
        km = self.v_km.get().strip()
        destino = d or "Escolha o destino"
        self.l_destino.configure(text=destino, font=f_titulo(23 if len(destino) <= 24 else 17 if len(destino) <= 33 else 13))
        self.l_saida["text"] = (f"{km} km saindo de {o}" if o and km else f"saindo de {o}" if o else "Escolha a origem")
        estilo = "Prejuizo" if gordura is not None and gordura < 0 else "Gordura"
        self.q_gordura.configure(style=f"{estilo}.TFrame")
        for w in self.q_gordura.winfo_children():
            w.configure(style=f"{estilo}.TLabel")
        self.desenho.mostrar(self.v_veiculo.get(), self.v_comp.get())

    # -------------------------------------------------------------- aba rotas
    def _montar_rotas(self):
        f = self.aba_rotas
        f.columnconfigure(0, weight=3)
        f.columnconfigure(1, weight=2)
        f.rowconfigure(1, weight=1)
        ttk.Label(f, text="Rotas", style="Secao.TLabel").grid(row=0, column=0, sticky="w", pady=(0, px(8)))
        ttk.Label(f, text="Pedágios por nº de eixos", style="Secao.TLabel").grid(
            row=0, column=1, sticky="w", padx=(px(16), 0), pady=(0, px(8)))
        self.tv_rotas = ttk.Treeview(f, columns=("o", "d", "km", "fonte", "data"), show="headings")
        for c, t, w in (("o", "Origem", 170), ("d", "Destino", 170), ("km", "Km", 60),
                        ("fonte", "Fonte", 180), ("data", "Atualizado", 90)):
            self.tv_rotas.heading(c, text=t)
            self.tv_rotas.column(c, width=px(w), anchor="e" if c == "km" else "w")
        self.tv_rotas.grid(row=1, column=0, sticky="nsew")
        self.tv_ped = ttk.Treeview(f, columns=("o", "d", "e", "v", "data"), show="headings")
        for c, t, w in (("o", "Origem", 140), ("d", "Destino", 140), ("e", "Eixos", 50),
                        ("v", "Pedágio", 90), ("data", "Atualizado", 90)):
            self.tv_ped.heading(c, text=t)
            self.tv_ped.column(c, width=px(w), anchor="e" if c in ("e", "v") else "w")
        self.tv_ped.grid(row=1, column=1, sticky="nsew", padx=(px(16), 0))
        b = ttk.Frame(f)
        b.grid(row=2, column=0, columnspan=2, sticky="w", pady=px(12))
        ttk.Button(b, text="Usar rota selecionada", command=self.usar_rota).pack(side="left", padx=(0, px(8)))
        ttk.Button(b, text="Excluir rota selecionada", command=lambda: self.excluir(pl.ABA_ROTAS)).pack(side="left", padx=(0, px(8)))
        ttk.Button(b, text="Excluir pedágio selecionado", command=lambda: self.excluir(pl.ABA_PEDAGIOS)).pack(side="left", padx=(0, px(8)))
        ttk.Button(b, text="Recarregar da planilha", command=lambda: self._carregar_planilha(forcar=True)).pack(side="left", padx=(0, px(8)))
        ttk.Label(f, text="Dica: você também pode corrigir km e pedágios direto nas abas Rotas e Pedágios do Excel.",
                  style="Nota.TLabel").grid(row=3, column=0, columnspan=2, sticky="w")

    # -------------------------------------------------------------- aba configurações
    def _montar_config(self):
        f = self.aba_cfg
        f.columnconfigure(1, weight=1)
        self.v_cfg_plan = tk.StringVar(value=self.cfg["planilha"])
        self.v_cfg_chave = tk.StringVar(value=self.cfg["chave_ors"])
        ttk.Label(f, text="Planilha e rotas", style="Secao.TLabel").grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, px(8)))
        larg = dict(padx=(px(8), 0), sticky="we")
        ttk.Label(f, text="Planilha Excel").grid(row=1, column=0, sticky="w", pady=px(4), padx=(0, px(16)))
        self._campo(f, self.v_cfg_plan).grid(row=1, column=1, sticky="we", pady=px(4))
        ttk.Button(f, text="Escolher planilha", command=self._escolher_planilha).grid(row=1, column=2, **larg)
        ttk.Label(f, text="Chave openrouteservice").grid(row=2, column=0, sticky="w", pady=px(4), padx=(0, px(16)))
        self._campo(f, self.v_cfg_chave).grid(row=2, column=1, sticky="we", pady=px(4))
        ttk.Button(f, text="Testar chave", command=self.testar_chave).grid(row=2, column=2, **larg)
        ttk.Label(f, text="Chave grátis: crie uma conta em https://account.heigit.org e gere uma chave do plano "
                          "Standard (2.000 rotas de caminhão por dia).", style="Nota.TLabel").grid(
            row=3, column=1, columnspan=2, sticky="w")
        ttk.Button(f, text="Salvar configurações", style="Principal.TButton", command=self._salvar_config).grid(
            row=4, column=1, sticky="w", pady=px(14))
        ttk.Frame(f, style="Preto.TFrame", height=px(3)).grid(row=5, column=0, columnspan=3, sticky="we", pady=px(8))
        ttk.Label(f, text="Em uso agora", style="Secao.TLabel").grid(row=6, column=0, columnspan=3, sticky="w")
        self.l_cfg = ttk.Label(f, text="", justify="left", wraplength=px(1180))
        self.l_cfg.grid(row=7, column=0, columnspan=3, sticky="w", pady=px(8))
        ttk.Frame(f, style="Preto.TFrame", height=px(3)).grid(row=8, column=0, columnspan=3, sticky="we", pady=px(8))
        ttk.Label(f, text=f"Versão {VERSAO}", style="Secao.TLabel").grid(row=9, column=0, sticky="w")
        self.bt_atualizar = ttk.Button(f, text="Procurar atualização",
                                       command=lambda: self.procurar_atualizacao(manual=True))
        self.bt_atualizar.grid(row=9, column=1, sticky="w", pady=px(8))

    def _cbs_digitado(self, evento):
        if evento.char and evento.char.isprintable() or evento.keysym in ("BackSpace", "Delete"):
            self._cbs_auto = False

    def _data_carga(self):
        try:
            return dt.datetime.strptime(self.v_data.get().strip(), "%d/%m/%Y").date()
        except ValueError:
            return None

    def _cbs_padrao(self, forcar=False):
        """Preenche CBS/IBS conforme a data da carga e a aba Parâmetros."""
        if not self.params or not hasattr(self, "v_cbs"):
            return
        data = self._data_carga()
        inicio = self.params["inicio_cbs"]
        if data is None:
            self.l_cbs["text"] = "Data inválida: use dd/mm/aaaa."
            return
        vale = data >= inicio
        if self._cbs_auto or forcar:
            self.v_cbs.set(fmt_num(self.params["cbs"] * 100, 2) if vale else "0")
            self.v_ibs.set(fmt_num(self.params["ibs"] * 100, 2) if vale else "0")
        if forcar:
            self.v_cbs_base.set(self.params["cbs_na_base_icms"])
        self.l_cbs["text"] = ((f"Automático: carga a partir de {inicio:%d/%m/%Y} paga CBS/IBS."
                               if vale else f"Carga antes de {inicio:%d/%m/%Y}: sem CBS/IBS.")
                              + ("" if self._cbs_auto else "  (você alterou)"))

    def _icms_digitado(self, evento):
        if evento.char and evento.char.isprintable() or evento.keysym in ("BackSpace", "Delete"):
            self._icms_auto = False

    def _escolher_planilha(self):
        cam = filedialog.asksaveasfilename(
            title="Planilha de fretes", defaultextension=".xlsx", initialfile=NOME_PLANILHA,
            filetypes=[("Excel", "*.xlsx")], confirmoverwrite=False)
        if cam:
            self.v_cfg_plan.set(cam)

    def _salvar_config(self):
        self.cfg["planilha"] = self.v_cfg_plan.get().strip()
        self.cfg["chave_ors"] = self.v_cfg_chave.get().strip()
        try:
            self.cfg.salvar()
        except OSError as e:
            messagebox.showerror("Configurações", f"Não consegui salvar as configurações: {e}")
            return
        self._carregar_planilha(forcar=True)
        self.status.set("Configurações salvas.")

    def testar_chave(self):
        chave = self.v_cfg_chave.get().strip()
        bl = self.municipios.dados("Blumenau - SC")
        it = self.municipios.dados("Itajaí - SC")

        def tarefa():
            try:
                km = distancia_km(chave, (bl[2], bl[3]), (it[2], it[3]))
                msg, ok = f"Chave funcionando: Blumenau → Itajaí = {fmt_num(km, 1)} km (rota de caminhão).", True
            except ErroRota as e:
                msg, ok = str(e), False
            self._fila.put(lambda: (messagebox.showinfo if ok else messagebox.showerror)("Testar chave", msg))
        threading.Thread(target=tarefa, daemon=True).start()
        self.status.set("Testando a chave...")

    # -------------------------------------------------------------- planilha
    def _reler_se_mudou(self):
        """Se a planilha foi alterada e salva no Excel com o programa aberto, relê antes de usar."""
        try:
            if self._mtime is not None and os.path.getmtime(self.cfg["planilha"]) != self._mtime:
                self._carregar_planilha(atualizar_tela=False)
                self.status.set("A planilha mudou no Excel: rotas, pedágios e parâmetros foram relidos.")
        except OSError:
            pass

    def _carregar_planilha(self, inicial=False, forcar=False, atualizar_tela=True):
        cam = self.cfg["planilha"]
        try:
            if not os.path.exists(cam):
                os.makedirs(os.path.dirname(os.path.abspath(cam)), exist_ok=True)
                pl.criar_planilha(cam)
                self.status.set(f"Planilha nova criada: {cam}")
            mtime = os.path.getmtime(cam)
            if not forcar and self._mtime == mtime:
                return True
            self.params = pl.ler_parametros(cam)
            achar = lambda nome: self.municipios.achar(nome) or nome
            self.rotas = {(achar(o), achar(d)): v for (o, d), v in pl.ler_rotas(cam).items()}
            self.pedagios = {(achar(o), achar(d), e): v for (o, d, e), v in pl.ler_pedagios(cam).items()}
            self.cb_cliente["values"] = pl.ler_clientes(cam)
            self._mtime = mtime
        except Exception as e:  # noqa: BLE001 – qualquer problema na planilha vira mensagem
            messagebox.showerror("Planilha", f"Não consegui ler a planilha:\n{cam}\n\n{e}")
            return False
        self.cb_tipo["values"] = self.params["tipos"]
        if self.v_tipo.get() not in self.params["tipos"] and self.params["tipos"]:
            self.v_tipo.set("Carga Geral" if "Carga Geral" in self.params["tipos"] else self.params["tipos"][0])
        if inicial or not self.v_coop.get().strip():
            self.v_coop.set(fmt_num(self.params["coop"] * 100, 2))
        self._cbs_padrao(forcar=inicial)
        if inicial:
            origem = self.cfg["ultima_origem"] or self.params["origem_padrao"]
            if origem and self.municipios.achar(origem):
                self.c_origem.var.set(self.municipios.achar(origem))
        self._preencher_listas()
        internas = ", ".join(f"{uf} {fmt_pct(v)}" for uf, v in sorted(self.params["icms_internas"].items())) or "nenhum"
        self.l_cfg["text"] = (
            f"Planilha em uso: {cam}\n"
            f"Coeficientes ANTT carregados: {len(self.params['tabela'])} (tipos de carga: {len(self.params['tipos'])})\n"
            f"Coop padrão: {fmt_pct(self.params['coop'])}    ·    ICMS interno cadastrado: {internas}\n"
            f"Reforma: CBS {fmt_pct(self.params['cbs'])} + IBS {fmt_pct(self.params['ibs'])} a partir de "
            f"{self.params['inicio_cbs']:%d/%m/%Y} · CBS/IBS na base do ICMS: "
            f"{'Sim' if self.params['cbs_na_base_icms'] else 'Não'}\n"
            f"Rotas salvas: {len(self.rotas)}    ·    Pedágios salvos: {len(self.pedagios)}\n"
            f"Configurações em: {self.cfg.arquivo}")
        if atualizar_tela:
            self._mudou_rota()
        return True

    def _preencher_listas(self):
        for tv in (self.tv_rotas, self.tv_ped):
            tv.delete(*tv.get_children())
        fdata = lambda d: d.strftime("%d/%m/%Y") if hasattr(d, "strftime") else (d or "")
        for (o, d), (km, fonte, data) in sorted(self.rotas.items()):
            self.tv_rotas.insert("", "end", values=(o, d, fmt_num(km, 1), fonte, fdata(data)))
        for (o, d, e), (v, data) in sorted(self.pedagios.items()):
            self.tv_ped.insert("", "end", values=(o, d, e, fmt_brl(v), fdata(data)))

    # -------------------------------------------------------------- rota, km, pedágio, ICMS
    def _mudou_rota(self):
        self._reler_se_mudou()
        o, d = self.c_origem.cidade(), self.c_destino.cidade()
        if not (o and d):
            self._rota_atual = None
            self._ped_chave_atual = None
        if o and d:
            # ---- km: rota salva (mesmo sentido ou inverso). Trocou de rota -> o campo é refeito.
            if (o, d) in self.rotas:
                km_s, fonte, _ = self.rotas[(o, d)]
                origem_km = f"Km da rota salva ({fonte})."
            elif (d, o) in self.rotas:
                km_s, fonte, _ = self.rotas[(d, o)]
                origem_km = "Km da rota salva no sentido inverso."
            else:
                km_s, origem_km = None, "Rota ainda não salva: clique em Buscar km ou digite."
            atual = self.v_km.get().strip()
            if (o, d) != self._rota_atual:
                self._rota_atual = (o, d)
                self._km_auto = km_s
                self.v_km.set(fmt_num(km_s, 1) if km_s is not None else "")
            elif km_s is not None and (atual == "" or (self._km_auto is not None and atual == fmt_num(self._km_auto, 1))):
                self._km_auto = km_s                      # mudou no Excel e você não tinha mexido: atualiza
                self.v_km.set(fmt_num(km_s, 1))
            atual = self.v_km.get().strip()
            if km_s is not None and atual and atual != fmt_num(km_s, 1):
                self.l_km["text"] = (f"Rota salva com {fmt_num(km_s, 1)} km. Você está usando outro valor: "
                                     "ao salvar a carga, a rota é atualizada com a km nova.")
            else:
                self.l_km["text"] = origem_km
            # ---- pedágio: só no mesmo sentido e mesmo nº de eixos
            try:
                eixos = int(self.v_eixos.get())
            except ValueError:
                eixos = None
            chave = (o, d, eixos)
            ped_s = self.pedagios[chave][0] if chave in self.pedagios else None
            atual = self.v_ped.get().strip()
            if chave != self._ped_chave_atual:
                self._ped_chave_atual = chave
                self._pedagio_auto = ped_s
                self.v_ped.set(fmt_num(ped_s) if ped_s is not None else "")
            elif ped_s is not None and (atual == "" or (self._pedagio_auto is not None and atual == fmt_num(self._pedagio_auto))):
                self._pedagio_auto = ped_s
                self.v_ped.set(fmt_num(ped_s))
            atual = self.v_ped.get().strip()
            if ped_s is None:
                self.l_ped["text"] = (f"Sem pedágio salvo para esta rota com {eixos} eixos. Consulte num site grátis "
                                      "(Rotas Brasil, QualP, Sem Parar) e digite.")
            elif atual and atual != fmt_num(ped_s):
                self.l_ped["text"] = (f"Pedágio salvo para {eixos} eixos: {fmt_brl(ped_s)}. Você está usando outro "
                                      "valor: ao salvar, o pedágio guardado é atualizado.")
            else:
                self.l_ped["text"] = f"Pedágio salvo para esta rota com {eixos} eixos: {fmt_brl(ped_s)}."
            # ICMS automático
            if self.params:
                aliq, txt = icms_padrao(self.municipios.dados(o)[1], self.municipios.dados(d)[1],
                                        self.params["icms_internas"])
                if self._icms_auto:
                    self.v_icms.set(fmt_num(aliq * 100, 2) if aliq is not None else "")
                self.l_icms["text"] = (f"Automático: {txt}" if aliq is not None else txt) + \
                    ("" if self._icms_auto else "  (você alterou)")
        self._agendar()

    def _aviso_km_ped(self):
        """Atualiza só os avisos de km/pedágio quando você digita (sem reler nada)."""
        o, d = self.c_origem.cidade(), self.c_destino.cidade()
        if not (o and d) or (o, d) != self._rota_atual:
            return
        salvo = self.rotas.get((o, d))
        atual = self.v_km.get().strip()
        if salvo and atual and atual != fmt_num(salvo[0], 1):
            self.l_km["text"] = (f"Rota salva com {fmt_num(salvo[0], 1)} km. Você está usando outro valor: "
                                 "ao salvar a carga, a rota é atualizada com a km nova.")

    def _mudou_veiculo(self):
        """Escolheu o veículo: preenche os eixos (e o pedágio daquele nº de eixos)."""
        v = veiculo(self.v_veiculo.get())
        if v:
            self.v_eixos.set(str(v[0]))
            self._mudou_rota()

    def _mudou_eixos(self):
        """Trocou os eixos: se não combinam com o veículo, sugere o veículo. Caminhão simples = sempre Tabela A."""
        try:
            eixos = int(self.v_eixos.get())
        except ValueError:
            return
        v = veiculo(self.v_veiculo.get())
        if not v or v[0] != eixos:
            self.v_veiculo.set(veiculo_dos_eixos(eixos))
            v = veiculo(self.v_veiculo.get())
        simples = bool(v and v[1])
        if simples:
            self.v_comp.set("Sim")
        for rb in self.rb_comp:
            rb["state"] = "disabled" if simples else "normal"

    def buscar_km(self):
        o, d = self.c_origem.cidade(), self.c_destino.cidade()
        if not o or not d:
            messagebox.showwarning("Buscar km", "Escolha origem e destino da lista de cidades.")
            return
        chave = self.cfg["chave_ors"]
        po, pd_ = self.municipios.dados(o), self.municipios.dados(d)
        self.bt_km["state"] = "disabled"
        self.l_km["text"] = "Consultando a rota de caminhão na internet..."

        def tarefa():
            try:
                rec = distancia_km(chave, (po[2], po[3]), (pd_[2], pd_[3]), "recommended")
                curta = distancia_km(chave, (po[2], po[3]), (pd_[2], pd_[3]), "shortest")
                self._fila.put(lambda: self._km_recebido(o, d, rec, curta, None))
            except ErroRota as e:
                msg = str(e)
                self._fila.put(lambda: self._km_recebido(o, d, None, None, msg))
        threading.Thread(target=tarefa, daemon=True).start()

    def _km_recebido(self, o, d, rec, curta, erro):
        self.bt_km["state"] = "normal"
        if erro:
            self.l_km["text"] = erro
            messagebox.showerror("Buscar km", erro)
            return
        if (self.c_origem.cidade(), self.c_destino.cidade()) != (o, d):
            return
        self.v_km.set(fmt_num(rec, 1))
        self._km_internet = (o, d, rec)
        self._km_auto = rec
        self._km_fonte = "internet – rota recomendada (caminhão)"
        self.l_km["text"] = (f"Internet (caminhão): recomendada {fmt_num(rec, 1)} km · mais curta {fmt_num(curta, 1)} km. "
                             "Usei a recomendada; se preferir, digite a outra. A km é salva junto com a carga.")

    # -------------------------------------------------------------- cálculo
    def _num(self, var, nome, erros, obrigatorio=False):
        try:
            v = ler_numero(var.get())
        except ValueError:
            erros.append(f"{nome}: número inválido")
            return None
        if v is None and obrigatorio:
            erros.append(f"Preencha {nome}")
        if v is not None and v < 0:
            erros.append(f"{nome} não pode ser negativo")
            return None
        return v

    def _ler_formulario(self):
        """Lê a tela. Retorna (entradas, erros)."""
        erros = []
        e = {}
        e["origem"], e["destino"] = self.c_origem.cidade(), self.c_destino.cidade()
        if not e["origem"]:
            erros.append("Escolha a origem da lista")
        if not e["destino"]:
            erros.append("Escolha o destino da lista")
        e["km"] = self._num(self.v_km, "Km", erros, obrigatorio=True)
        try:
            e["eixos"] = int(self.v_eixos.get())
        except ValueError:
            e["eixos"] = None
            erros.append("Escolha o nº de eixos")
        e["tipo"] = self.v_tipo.get()
        e["veiculo"], e["composicao"] = self.v_veiculo.get(), self.v_comp.get()
        e["rv"] = self.v_rv.get()
        icms = self._num(self.v_icms, "ICMS", erros, obrigatorio=True)
        coop = self._num(self.v_coop, "Coop", erros, obrigatorio=True)
        e["icms"] = icms / 100 if icms is not None else None
        e["coop"] = coop / 100 if coop is not None else None
        cbs = self._num(self.v_cbs, "CBS", erros) or 0.0
        ibs = self._num(self.v_ibs, "IBS", erros) or 0.0
        e["cbs"], e["ibs"] = cbs / 100, ibs / 100
        e["cbs_base"] = self.v_cbs_base.get()
        if e["cbs"] + e["ibs"] > 0.30:
            erros.append("CBS + IBS acima de 30%: confira se digitou em % (ex.: 10,4)")
        e["nf"] = self._num(self.v_nf, "Valor da NF", erros)
        e["seg_tipo"] = self.v_seg_tipo.get()
        seg = self._num(self.v_seg, "Seguro", erros) if e["seg_tipo"] else None
        e["seg_informado"] = (seg / 100 if (seg is not None and e["seg_tipo"] == "% NF") else seg)
        if e["seg_tipo"] and seg is None:
            erros.append("Preencha o valor do seguro ou marque 'Sem seguro'")
        e["descarga"] = self._num(self.v_desc, "Descarga", erros) or 0.0
        e["pedagio"] = self._num(self.v_ped, "Pedágio", erros) or 0.0
        e["outros"] = self._num(self.v_out, "Outros custos", erros) or 0.0
        e["coopdo"] = self._num(self.v_coopdo, "Valor do cooperado", erros)
        e["final"] = self._num(self.v_final, "Frete final", erros)
        return e, erros

    def recalcular(self):
        self._agendado = None
        self._resultado = None
        for lab in self.res.values():
            lab["text"] = "—"
        self._pintar_resultado()
        if not self.params:
            return
        e, erros = self._ler_formulario()
        # piso
        piso = coef = None
        if e["eixos"] and e["tipo"]:
            letra = "B" if e["composicao"] == "Não" else "A"
            coef = coeficiente(self.params["tabela_b" if letra == "B" else "tabela"], e["tipo"], e["eixos"])
            if coef is None:
                erros.append(f"A ANTT não tem coeficiente de '{e['tipo']}' na Tabela {letra}")
                self.l_piso["text"] = ""
            else:
                ccd, cc, usados = coef
                aviso = "" if usados == e["eixos"] else f"  · {e['eixos']} eixos não tem coeficiente: usando {usados} eixos"
                self.l_piso["text"] = f"Tabela {letra} · CCD R$ {fmt_num(ccd, 4)}/km · CC {fmt_brl(cc)}{aviso}"
                if e["km"] is not None:
                    piso = piso_antt(e["km"], ccd, cc, e["rv"])
        if piso is not None:
            self.res["piso"]["text"] = fmt_brl(piso)
        # seguro
        seguro = 0.0
        if e["seg_tipo"] and e["seg_informado"] is not None:
            try:
                seguro = valor_seguro(e["seg_tipo"], e["seg_informado"], e["nf"])
                self.l_seg["text"] = f"= {fmt_brl(seguro)}"
            except ValueError as ex:
                erros.append(str(ex))
                self.l_seg["text"] = ""
        else:
            self.l_seg["text"] = ""
        self.l_falta["text"] = ("Para calcular / salvar: " + "; ".join(erros) + ".") if erros else ""
        self.l_alertas["text"] = ""
        if piso is None or e["icms"] is None or e["coop"] is None:
            return
        try:
            r = calcular(piso, e["icms"], e["coop"], seguro, e["descarga"], self.v_desc_in.get(),
                         e["pedagio"], self.v_ped_in.get(), e["outros"], self.v_out_in.get(),
                         e["coopdo"], e["final"], e["cbs"], e["ibs"], e["cbs_base"])
        except ValueError as ex:
            self.l_alertas["text"] = str(ex)
            return
        self.res["min_piso"]["text"] = fmt_brl(r["frete_minimo_piso"])
        self.res["min_coop"]["text"] = fmt_brl(r["frete_minimo_cooperado"])
        self.res["seguro"]["text"] = fmt_brl(r["seguro"])
        self.res["no_frete"]["text"] = fmt_brl(r["itens_no_frete"])
        self.res["a_parte"]["text"] = fmt_brl(r["itens_a_parte"])
        self.res["cooperado"]["text"] = fmt_brl(r["cooperado_usado"])
        if e["final"] is not None:
            self.res["final"]["text"] = fmt_brl(e["final"])
            self.res["icms"]["text"] = fmt_brl(r["icms_rs"]) + (
                f"  ({fmt_pct(r['icms_efetivo'], 2)})" if abs(r["icms_efetivo"] - e["icms"]) > 1e-9 else "")
            self.res["cbs"]["text"] = fmt_brl(r["cbs_rs"] + r["ibs_rs"])
            self.res["cte"]["text"] = fmt_brl(r["total_cte"])
            self.res["coop"]["text"] = fmt_brl(r["coop_rs"])
            self.res["gordura"]["text"] = f"{fmt_brl(r['gordura'])}  ({fmt_pct(r['gordura_pct'], 1)})"
            self._pintar_resultado(r["gordura"])
            self.res["total"]["text"] = fmt_brl(r["total_cliente"])
        else:
            self.res["total"]["text"] = "digite o frete final"
        self.l_alertas["text"] = "\n".join(r["alertas"])
        self._resultado = (e, r, coef, piso, seguro)

    # -------------------------------------------------------------- salvar
    def salvar(self):
        self._reler_se_mudou()
        self.recalcular()
        e, erros = self._ler_formulario()
        if erros or not self._resultado:
            messagebox.showwarning("Salvar", "Corrija antes de salvar:\n\n" + "\n".join(erros or ["Confira os campos."]))
            return
        e, r, coef, piso, seguro = self._resultado
        try:
            data = dt.datetime.strptime(self.v_data.get().strip(), "%d/%m/%Y").date()
        except ValueError:
            messagebox.showwarning("Salvar", "Data inválida. Use dd/mm/aaaa.")
            return
        ccd, cc, _usados = coef
        sn = lambda b: "Sim" if b else "Não"
        carga = {
            "A": data, "B": self.v_cliente.get().strip(), "C": self.v_doc.get().strip(), "D": e["nf"],
            "E": e["origem"], "F": e["destino"], "G": e["km"], "H": e["eixos"], "I": e["tipo"],
            "J": sn(e["rv"]), "K": ccd, "L": cc, "N": e["icms"], "O": e["coop"],
            "P": e["seg_tipo"] or "", "Q": e["seg_informado"] if e["seg_tipo"] else None,
            "S": e["descarga"] or None, "T": sn(self.v_desc_in.get()),
            "U": e["pedagio"] or None, "V": sn(self.v_ped_in.get()),
            "W": e["outros"] or None, "X": sn(self.v_out_in.get()),
            "AA": e["coopdo"], "AD": e["final"],
            "AK": self.v_cavalo.get().strip().upper(), "AL": self.v_carreta.get().strip().upper(),
            "AM": self.v_motorista.get().strip(), "AN": self.v_obs.get().strip(),
            "AO": e["cbs"], "AP": e["ibs"], "AQ": sn(e["cbs_base"]),
            "AV": e["veiculo"], "AW": e["composicao"],
        }
        o, d, km = e["origem"], e["destino"], e["km"]
        salvo = self.rotas.get((o, d))
        inverso = self.rotas.get((d, o))
        if self._km_internet and self._km_internet[:2] == (o, d) and abs(self._km_internet[2] - km) < 0.05:
            fonte = "internet – rota recomendada (caminhão)"
        elif inverso and abs(inverso[0] - km) < 0.05:
            fonte = "igual ao sentido inverso"
        else:
            fonte = "digitada"
        rota = None if (salvo and abs(salvo[0] - km) < 0.05) else (o, d, km, fonte)
        pedagio = None
        if self.v_ped_salvar.get() and e["pedagio"]:
            pedagio = (e["origem"], e["destino"], e["eixos"], e["pedagio"])
        try:
            linha = pl.salvar_carga(self.cfg["planilha"], carga, rota, pedagio)
        except pl.PlanilhaAberta as ex:
            messagebox.showerror("Salvar", str(ex))
            return
        except Exception as ex:  # noqa: BLE001
            messagebox.showerror("Salvar", f"Erro ao gravar a planilha:\n{ex}")
            return
        self.cfg["ultima_origem"] = e["origem"]
        try:
            self.cfg.salvar()
        except OSError:
            pass
        self._carregar_planilha(forcar=True)
        self.status.set(f"Carga salva na linha {linha} da aba Carregamentos ({dt.datetime.now():%H:%M}).")

    def nova_carga(self):
        for v in (self.v_cliente, self.v_doc, self.v_nf, self.v_seg, self.v_desc, self.v_ped, self.v_out,
                  self.v_coopdo, self.v_final, self.v_cavalo, self.v_carreta, self.v_motorista, self.v_obs):
            v.set("")
        self.v_seg_tipo.set("")
        self.v_rv.set(False)
        self.v_comp.set("Sim")
        self.v_data.set(dt.date.today().strftime("%d/%m/%Y"))
        self.c_destino.var.set("")
        self.v_km.set("")
        self._km_fonte = ""
        self._icms_auto = True
        self._pedagio_auto = None
        self._rota_atual = None
        self._km_auto = None
        self._ped_chave_atual = None
        self._cbs_auto = True
        self._cbs_padrao(forcar=True)
        self.v_coop.set(fmt_num(self.params["coop"] * 100, 2) if self.params else "")
        self.l_km["text"] = ""
        self.status.set("Nova carga.")
        self._mudou_rota()

    def abrir_planilha(self):
        cam = self.cfg["planilha"]
        try:
            if sys.platform.startswith("win"):
                os.startfile(cam)  # noqa: S606
            elif sys.platform == "darwin":
                subprocess.Popen(["open", cam])
            else:
                subprocess.Popen(["xdg-open", cam])
        except OSError as ex:
            messagebox.showerror("Abrir planilha", str(ex))

    # -------------------------------------------------------------- aba rotas: ações
    def usar_rota(self):
        sel = self.tv_rotas.selection()
        if not sel:
            return
        o, d = self.tv_rotas.item(sel[0], "values")[:2]
        self.c_origem.var.set(o)
        self.c_destino.var.set(d)
        self._mudou_rota()
        self.aba_calc.master.select(self.aba_calc)

    def excluir(self, aba):
        tv = self.tv_rotas if aba == pl.ABA_ROTAS else self.tv_ped
        sel = tv.selection()
        if not sel:
            return
        vals = tv.item(sel[0], "values")
        chave = vals[:2] if aba == pl.ABA_ROTAS else (vals[0], vals[1], int(vals[2]))
        if not messagebox.askyesno("Excluir", f"Excluir da aba {aba}:\n{' → '.join(map(str, chave[:2]))}"
                                   + (f" ({chave[2]} eixos)" if len(chave) == 3 else "") + "?"):
            return
        try:
            pl.excluir_linha(self.cfg["planilha"], aba, chave)
        except pl.PlanilhaAberta as ex:
            messagebox.showerror("Excluir", str(ex))
            return
        self._carregar_planilha(forcar=True)


def _registrar_erro(texto):
    try:
        with open(os.path.join(pasta_gravavel(), "erro.log"), "a", encoding="utf-8") as f:
            f.write(f"\n--- {dt.datetime.now():%d/%m/%Y %H:%M:%S} ---\n{texto}\n")
    except OSError:
        pass


def autoteste(relatorio):
    """Abre a janela, faz o exemplo de Caxias, salva no Excel e confere. Usado antes de publicar/trocar versão."""
    import tempfile
    import traceback
    try:
        with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as pasta:
            os.environ["CALCFRETE_PASTA"] = pasta
            os.environ["CALCFRETE_AUTOTESTE"] = "1"

            def sem_mensagem(*a, **k):
                raise RuntimeError(f"mensagem inesperada: {a}")
            for nome in ("showerror", "showwarning", "showinfo", "askyesno"):
                setattr(messagebox, nome, sem_mensagem)
            vis.preparar()
            raiz = tk.Tk()
            app = App(raiz)
            app.v_data.set("05/01/2027")
            for campo, cidade in ((app.c_origem, "Blumenau - SC"), (app.c_destino, "Caxias do Sul - RS")):
                campo.var.set(cidade)
                campo._confirmar()
            for var, valor in ((app.v_km, "443,7"), (app.v_nf, "100.000"), (app.v_seg_tipo, "% NF"),
                               (app.v_seg, "0,1"), (app.v_desc, "300"), (app.v_ped, "250"),
                               (app.v_coopdo, "4100"), (app.v_final, "5800")):
                var.set(valor)
            app.recalcular()
            raiz.update()
            obtido = [app.res[k]["text"] for k in ("piso", "cte", "gordura", "total")]
            esperado = ["R$ 4.015,08", "R$ 6.329,25", "R$ 492,49  (8,5%)", "R$ 6.879,25"]
            if obtido != esperado:
                raise RuntimeError(f"conta diferente: {obtido}")
            app.v_comp.set("Não")
            app.recalcular()
            if app.res["piso"]["text"] != "R$ 3.620,07":
                raise RuntimeError(f"piso da Tabela B diferente: {app.res['piso']['text']}")
            app.v_comp.set("Sim")
            app.salvar()
            if len(pl.ler_rotas(app.cfg["planilha"])) != 1:
                raise RuntimeError("a rota não foi gravada na planilha")
            raiz.destroy()
        texto = f"OK {VERSAO}"
    except Exception:  # noqa: BLE001
        texto = "FALHOU\n" + traceback.format_exc()
    with open(relatorio, "w", encoding="utf-8") as f:
        f.write(texto)
    os._exit(0 if texto.startswith("OK") else 1)


def main():
    import traceback
    if len(sys.argv) == 3 and sys.argv[1] == "--autoteste":
        autoteste(sys.argv[2])
    vis.preparar()
    raiz = tk.Tk()

    def erro_na_tela(exc, val, tb):
        texto = "".join(traceback.format_exception(exc, val, tb))
        _registrar_erro(texto)
        messagebox.showerror("Erro inesperado", f"{val}\n\nOs detalhes foram gravados em erro.log, "
                                                "na pasta do programa. Mande esse arquivo para correção.")
    raiz.report_callback_exception = erro_na_tela
    try:
        App(raiz)
    except Exception:  # noqa: BLE001
        texto = traceback.format_exc()
        _registrar_erro(texto)
        messagebox.showerror("Erro ao abrir", f"O programa não conseguiu abrir.\n\n{texto[-800:]}")
        raiz.destroy()
        return
    raiz.mainloop()


if __name__ == "__main__":
    main()
