import http.server
import json
import os
import subprocess
import sys
import tempfile
import threading
import unittest

AQUI = os.path.dirname(os.path.abspath(__file__))
APP = os.path.join(os.path.dirname(AQUI), "CalculadoraFrete")
sys.path.insert(0, APP)

from frete_core import planilha as pl  # noqa: E402
from frete_core.calculos import (calcular, coeficiente, fmt_brl, ler_numero, piso_antt,  # noqa: E402
                                 r2, valor_seguro)
from frete_core.dados import Municipios, icms_padrao, tabela_a_inicial, tabela_b_inicial  # noqa: E402
from frete_core.rotas import ErroRota, distancia_km  # noqa: E402

# Transcrição independente da Tabela A (Portaria SUROC 22/2026) feita a partir de outra fonte (targetlog.tech)
FONTE_EXTERNA = """
granel sólido | CCD | 4,1056 | 5,2555 | 5,9476 | 6,8548 | 7,5641 | 8,2316 | 9,4318
granel sólido | CC | 460,59 | 552,24 | 597,00 | 664,83 | 680,01 | 820,34 | 908,91
granel líquido | CCD | 4,1796 | 5,3511 | 6,1019 | 7,0226 | 7,7372 | 8,3700 | 9,5909
granel líquido | CC | 471,98 | 569,57 | 621,52 | 693,08 | 709,72 | 840,50 | 934,76
frigorificada ou aquecida | CCD | 4,8234 | 6,1659 | 7,0345 | 8,0623 | 8,8911 | 9,8134 | 11,1479
frigorificada ou aquecida | CC | 520,07 | 623,27 | 686,63 | 757,98 | 772,35 | 982,76 | 1.067,06
conteinerizada | CCD | — | 5,2282 | 5,8755 | 6,7910 | 7,4986 | 8,2292 | 9,3486
conteinerizada | CC | — | 544,75 | 577,15 | 647,29 | 662,01 | 819,69 | 886,05
carga geral | CCD | 4,0738 | 5,2177 | 5,9180 | 6,8284 | 7,5347 | 8,2727 | 9,4114
carga geral | CC | 451,84 | 541,86 | 588,86 | 657,56 | 671,93 | 831,66 | 903,32
neogranel | CCD | 3,6743 | 5,2162 | 5,9453 | 6,8284 | 7,5347 | 8,2727 | 9,4114
neogranel | CC | 451,84 | 541,44 | 596,35 | 657,56 | 671,93 | 831,66 | 903,32
perigosa (granel sólido) | CCD | 4,8756 | 6,0354 | 6,7644 | 7,6715 | 8,3808 | 9,0666 | 10,2747
perigosa (granel sólido) | CC | 608,79 | 703,16 | 753,03 | 820,86 | 836,04 | 981,39 | 1.072,15
perigosa (granel líquido) | CCD | 4,9621 | 6,1436 | 6,8986 | 7,8193 | 8,5339 | 9,1849 | 10,4138
perigosa (granel líquido) | CC | 632,58 | 732,90 | 789,96 | 861,51 | 878,16 | 1.013,95 | 1.110,41
perigosa (frigorificada ou aquecida) | CCD | 5,4315 | 6,7869 | 7,6718 | 8,6996 | 9,5284 | 10,4745 | 11,8192
perigosa (frigorificada ou aquecida) | CC | 630,88 | 737,63 | 807,63 | 878,98 | 893,35 | 1.110,28 | 1.197,43
perigosa (conteinerizada) | CCD | — | 5,6126 | 6,2966 | 7,2121 | 7,9198 | 8,6686 | 9,7960
perigosa (conteinerizada) | CC | — | 645,45 | 682,95 | 753,10 | 767,81 | 930,51 | 999,06
perigosa (carga geral) | CCD | 4,4482 | 5,6021 | 6,3392 | 7,2495 | 7,9558 | 8,7121 | 9,8588
perigosa (carga geral) | CC | 549,81 | 642,55 | 694,66 | 763,36 | 777,73 | 942,48 | 1.016,33
carga granel pressurizada | CCD | — | — | — | 7,1929 | 7,9452 | — | 9,9531
carga granel pressurizada | CC | — | — | — | 757,81 | 784,82 | — | 1.052,26
"""


def tabela():
    return {(t, e): (ccd, cc) for t, e, ccd, cc in tabela_a_inicial()}


class TestTabelaANTT(unittest.TestCase):
    def test_bate_com_fonte_externa(self):
        nossa = {(t.lower(), e): (ccd, cc) for t, e, ccd, cc in tabela_a_inicial()}
        externa = {}
        for linha in FONTE_EXTERNA.strip().splitlines():
            p = [x.strip() for x in linha.split("|")]
            tipo, coef, vals = p[0], p[1], p[2:]
            for e, v in zip([2, 3, 4, 5, 6, 7, 9], vals):
                if v == "—":
                    continue
                num = float(v.replace(".", "").replace(",", "."))
                externa.setdefault((tipo, e), {})[coef] = num
        self.assertEqual(len(nossa), len(externa))
        for k, v in externa.items():
            self.assertIn(k, nossa, k)
            self.assertAlmostEqual(nossa[k][0], v["CCD"], places=4, msg=k)
            self.assertAlmostEqual(nossa[k][1], v["CC"], places=2, msg=k)

    def test_exemplos_publicados(self):
        t = tabela()
        # froxbr: carga geral/neogranel 500 km
        self.assertEqual(piso_antt(500, *t[("Carga Geral", 5)]), 4071.76)
        self.assertEqual(piso_antt(500, *t[("Carga Geral", 6)]), 4439.28)
        # paradatop: granel sólido, 6 eixos, 500 km
        self.assertEqual(piso_antt(500, *t[("Granel Sólido", 6)]), 4462.06)
        # movendobrasil: 6 eixos, 600 km
        self.assertEqual(piso_antt(600, *t[("Granel Sólido", 6)]), 5218.47)
        self.assertEqual(piso_antt(600, *t[("Frigorificada ou Aquecida", 6)]), 6107.01)
        self.assertEqual(piso_antt(600, *t[("Neogranel", 6)]), 5192.75)
        # retorno vazio: 92% do CCD x km
        self.assertEqual(piso_antt(500, *t[("Carga Geral", 5)], retorno_vazio=True), 7212.82)

    def test_eixos_sem_coeficiente(self):
        t = tabela()
        self.assertEqual(coeficiente(t, "Carga Geral", 8)[2], 7)
        self.assertEqual(coeficiente(t, "Carga Granel Pressurizada", 7)[2], 6)
        self.assertEqual(coeficiente(t, "Conteinerizada", 2)[2], 3)      # sem inferior: usa o superior
        self.assertEqual(coeficiente(t, "Carga Granel Pressurizada", 4)[2], 5)
        self.assertIsNone(coeficiente(t, "Inventada", 5))


class TestContas(unittest.TestCase):
    def test_exemplo_combinado_caxias(self):
        t = tabela()
        ccd, cc, _ = coeficiente(t, "Carga Geral", 6)
        piso = piso_antt(443.7, ccd, cc)
        self.assertEqual(piso, 4015.08)
        seguro = valor_seguro("% NF", 0.001, 100000)
        self.assertEqual(seguro, 100.0)
        r = calcular(piso, 0.12, 0.06, seguro, descarga=300, pedagio=250)
        self.assertEqual(r["frete_minimo_piso"], 5018.39)
        r = calcular(piso, 0.12, 0.06, seguro, descarga=300, pedagio=250,
                     valor_cooperado=4100, frete_final=5800)
        self.assertEqual(r["icms_rs"], 696.0)
        self.assertEqual(r["coop_rs"], 348.0)
        self.assertEqual(r["gordura"], 556.0)
        self.assertAlmostEqual(r["gordura_pct"], 556 / 5800)
        self.assertEqual(r["total_cliente"], 6350.0)
        self.assertEqual(r["frete_minimo_cooperado"], r2((4100 + 100) / 0.82))
        self.assertEqual(r["alertas"], [])

    def test_frete_minimo_zera_gordura(self):
        piso = 4015.08
        r = calcular(piso, 0.12, 0.06, 100, descarga=300, descarga_no_frete=True, pedagio=250)
        f = r["frete_minimo_piso"]
        r2_ = calcular(piso, 0.12, 0.06, 100, descarga=300, descarga_no_frete=True, pedagio=250,
                       frete_final=f)
        self.assertLessEqual(abs(r2_["gordura"]), 0.02)
        self.assertEqual(r2_["itens_no_frete"], 300)
        self.assertEqual(r2_["itens_a_parte"], 250)

    def test_alertas(self):
        r = calcular(4000, 0.12, 0.06, valor_cooperado=3900, frete_final=4500)
        self.assertTrue(any("abaixo do piso" in a for a in r["alertas"]))
        self.assertTrue(any("negativa" in a for a in r["alertas"]))

    def test_seguro(self):
        self.assertEqual(valor_seguro("", None, None), 0.0)
        self.assertEqual(valor_seguro("R$", 85.5, None), 85.5)
        with self.assertRaises(ValueError):
            valor_seguro("% NF", 0.001, None)

    def test_ler_numero(self):
        casos = {"1.234,56": 1234.56, "1234,56": 1234.56, "1234.56": 1234.56, "R$ 4.100": 4100.0,
                 "12%": 12.0, "0,15": 0.15, "443,7": 443.7, "443.7": 443.7, "1.500": 1500.0, "": None,
                 "6": 6.0}
        for txt, esperado in casos.items():
            self.assertEqual(ler_numero(txt), esperado, txt)
        for ruim in ("abc", "1,2,3", "1..2"):
            with self.assertRaises(ValueError):
                ler_numero(ruim)

    def test_formatos(self):
        self.assertEqual(fmt_brl(5018.39), "R$ 5.018,39")
        self.assertEqual(fmt_brl(-12.5), "-R$ 12,50")

    def test_icms(self):
        internas = {"SC": 0.12}
        self.assertEqual(icms_padrao("SC", "RS", internas)[0], 0.12)
        self.assertEqual(icms_padrao("SC", "BA", internas)[0], 0.07)
        self.assertEqual(icms_padrao("SC", "ES", internas)[0], 0.07)
        self.assertEqual(icms_padrao("SP", "GO", internas)[0], 0.07)
        self.assertEqual(icms_padrao("ES", "SC", internas)[0], 0.12)
        self.assertEqual(icms_padrao("BA", "SP", internas)[0], 0.12)
        self.assertEqual(icms_padrao("SP", "MG", internas)[0], 0.12)
        self.assertEqual(icms_padrao("SC", "SC", internas)[0], 0.12)
        self.assertIsNone(icms_padrao("SP", "SP", internas)[0])

    def test_municipios(self):
        m = Municipios()
        self.assertEqual(len(m.itens), 5571)
        self.assertEqual(m.achar("itajai - sc"), "Itajaí - SC")
        self.assertEqual(m.achar("Caxias do Sul - RS"), "Caxias do Sul - RS")
        self.assertEqual(m.filtrar("blume")[0], "Blumenau - SC")
        self.assertIsNone(m.achar("Cidade Inventada - XX"))


class _Servidor(http.server.BaseHTTPRequestHandler):
    ultimo = {}
    resposta = (200, {"routes": [{"summary": {"distance": 443712.3, "duration": 30000}}]})

    def do_POST(self):
        corpo = self.rfile.read(int(self.headers["Content-Length"]))
        _Servidor.ultimo = {"path": self.path, "auth": self.headers.get("Authorization"),
                            "ctype": self.headers.get("Content-Type"), "body": json.loads(corpo)}
        codigo, dados = _Servidor.resposta
        out = json.dumps(dados).encode()
        self.send_response(codigo)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(out)))
        self.end_headers()
        self.wfile.write(out)

    def log_message(self, *a):
        pass


class TestRotas(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.srv = http.server.HTTPServer(("127.0.0.1", 0), _Servidor)
        threading.Thread(target=cls.srv.serve_forever, daemon=True).start()
        cls.base = f"http://127.0.0.1:{cls.srv.server_port}/openrouteservice"

    @classmethod
    def tearDownClass(cls):
        cls.srv.shutdown()

    def test_requisicao_e_resposta(self):
        _Servidor.resposta = (200, {"routes": [{"summary": {"distance": 443712.3, "duration": 30000}}]})
        km = distancia_km("CHAVE123", (-26.9155, -49.0709), (-29.1629, -51.1792), "shortest", base_url=self.base)
        self.assertEqual(km, 443.7)
        u = _Servidor.ultimo
        self.assertEqual(u["path"], "/openrouteservice/v2/directions/driving-hgv/json")
        self.assertEqual(u["auth"], "CHAVE123")
        self.assertEqual(u["ctype"], "application/json")
        self.assertEqual(u["body"]["coordinates"], [[-49.0709, -26.9155], [-51.1792, -29.1629]])
        self.assertEqual(u["body"]["preference"], "shortest")
        self.assertEqual(u["body"]["radiuses"], [-1, -1])

    def test_erros(self):
        _Servidor.resposta = (403, {"error": "Access to this API has been disallowed"})
        with self.assertRaisesRegex(ErroRota, "Chave"):
            distancia_km("X", (0, 0), (1, 1), base_url=self.base)
        _Servidor.resposta = (429, {"error": "Rate limit exceeded"})
        with self.assertRaisesRegex(ErroRota, "Limite"):
            distancia_km("X", (0, 0), (1, 1), base_url=self.base)
        _Servidor.resposta = (404, {"error": {"code": 2010, "message": "Could not find routable point"}})
        with self.assertRaisesRegex(ErroRota, "routable"):
            distancia_km("X", (0, 0), (1, 1), base_url=self.base)
        with self.assertRaisesRegex(ErroRota, "chave"):
            distancia_km("", (0, 0), (1, 1), base_url=self.base)
        with self.assertRaisesRegex(ErroRota, "conexão"):
            distancia_km("X", (0, 0), (1, 1), base_url="http://127.0.0.1:1/openrouteservice", timeout=3)

    def test_endereco_padrao(self):
        from frete_core import rotas
        self.assertEqual(rotas.URL_BASE, "https://api.heigit.org/openrouteservice")


RECALC = "/mnt/skills/public/xlsx/scripts/recalc.py"


class TestPlanilha(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        self.cam = os.path.join(self.dir, "Fretes_Teste.xlsx")
        pl.criar_planilha(self.cam)

    def test_parametros(self):
        p = pl.ler_parametros(self.cam)
        self.assertEqual(len(p["tabela"]), 78)
        self.assertEqual(len(p["tipos"]), 12)
        self.assertEqual(p["coop"], 0.06)
        self.assertEqual(p["icms_internas"], {})
        self.assertEqual(p["tabela"][("Carga Geral", 6)], (7.5347, 671.93))

    @unittest.skipUnless(os.path.exists(RECALC), "sem LibreOffice")
    def test_grava_e_formulas_batem_com_o_programa(self):
        import datetime as dt
        from openpyxl import load_workbook
        t = tabela()
        ccd, cc, _ = coeficiente(t, "Carga Geral", 6)
        carga = {"A": dt.date(2026, 12, 21), "B": "Cliente Teste", "C": "123", "D": 100000.0,
                 "E": "Blumenau - SC", "F": "Caxias do Sul - RS", "G": 443.7, "H": 6, "I": "Carga Geral",
                 "J": "Não", "K": ccd, "L": cc, "N": 0.12, "O": 0.06, "P": "% NF", "Q": 0.001,
                 "S": 300.0, "T": "Não", "U": 250.0, "V": "Não", "W": None, "X": "Não",
                 "AA": 4100.0, "AD": 5800.0, "AK": "ABC1D23", "AL": "XYZ9K87", "AM": "João", "AN": "teste"}
        linha = pl.salvar_carga(self.cam, carga, ("Blumenau - SC", "Caxias do Sul - RS", 443.7, "digitada"),
                                ("Blumenau - SC", "Caxias do Sul - RS", 6, 250.0))
        self.assertEqual(linha, 2)
        # segunda carga sem frete final, sem cooperado, retorno vazio e descarga no frete
        carga2 = dict(carga, AA=None, AD=None, J="Sim", T="Sim", P="", Q=None)
        self.assertEqual(pl.salvar_carga(self.cam, carga2), 3)
        out = subprocess.run([sys.executable, RECALC, self.cam, "60"], capture_output=True, text=True)
        res = json.loads(out.stdout)
        self.assertEqual(res.get("status"), "success", out.stdout)
        ws = load_workbook(self.cam, data_only=True)[pl.ABA_CARGAS]
        v = {c: ws[f"{c}2"].value for c in ("M", "R", "Y", "Z", "AB", "AC", "AE", "AF", "AG", "AH", "AI", "AJ")}
        esperado = calcular(4015.08, 0.12, 0.06, 100.0, 300, False, 250, False, 0, False, 4100.0, 5800.0)
        self.assertAlmostEqual(v["M"], 4015.08, places=2)
        self.assertAlmostEqual(v["R"], 100.0, places=2)
        self.assertAlmostEqual(v["Y"], 0, places=2)
        self.assertAlmostEqual(v["Z"], 550.0, places=2)
        self.assertAlmostEqual(v["AB"], esperado["frete_minimo_piso"], places=2)
        self.assertAlmostEqual(v["AC"], esperado["frete_minimo_cooperado"], places=2)
        self.assertAlmostEqual(v["AE"], esperado["icms_rs"], places=2)
        self.assertAlmostEqual(v["AF"], esperado["coop_rs"], places=2)
        self.assertAlmostEqual(v["AG"], esperado["gordura"], places=2)
        self.assertAlmostEqual(v["AH"], esperado["gordura_pct"], places=6)
        self.assertAlmostEqual(v["AI"], esperado["total_cliente"], places=2)
        self.assertEqual(v["AJ"], "OK")
        # linha 3
        piso_rv = piso_antt(443.7, ccd, cc, True)
        esp3 = calcular(piso_rv, 0.12, 0.06, 0, 300, True, 250, False)
        self.assertAlmostEqual(ws["M3"].value, piso_rv, places=2)
        self.assertAlmostEqual(ws["AB3"].value, esp3["frete_minimo_piso"], places=2)
        self.assertIn(ws["AG3"].value, (None, ""))
        self.assertIn(ws["AJ3"].value, (None, ""))
        # rotas, pedágios, clientes
        self.assertEqual(pl.ler_rotas(self.cam)[("Blumenau - SC", "Caxias do Sul - RS")][0], 443.7)
        self.assertEqual(pl.ler_pedagios(self.cam)[("Blumenau - SC", "Caxias do Sul - RS", 6)][0], 250.0)
        self.assertEqual(pl.ler_clientes(self.cam), ["Cliente Teste"])
        # atualizar rota não duplica
        pl.salvar_carga(self.cam, carga, ("Blumenau - SC", "Caxias do Sul - RS", 450.0, "digitada"))
        rotas = pl.ler_rotas(self.cam)
        self.assertEqual(len(rotas), 1)
        self.assertEqual(rotas[("Blumenau - SC", "Caxias do Sul - RS")][0], 450.0)
        # backup feito
        self.assertTrue(os.listdir(os.path.join(self.dir, "backup")))
        # excluir
        self.assertTrue(pl.excluir_linha(self.cam, pl.ABA_PEDAGIOS, ("Blumenau - SC", "Caxias do Sul - RS", 6)))
        self.assertEqual(pl.ler_pedagios(self.cam), {})

    def test_icms_interno_e_percentual_inteiro(self):
        from openpyxl import load_workbook
        wb = load_workbook(self.cam)
        p = wb[pl.ABA_PARAM]
        for r in range(1, p.max_row + 1):
            if p.cell(r, 6).value == "SC":
                p.cell(r, 7).value = 0.12
            if p.cell(r, 6).value == "SP":
                p.cell(r, 7).value = 12      # digitado como 12 em vez de 12%
            if p.cell(r, 6).value == "Coop (%)":
                p.cell(r, 7).value = 6
        wb.save(self.cam)
        prm = pl.ler_parametros(self.cam)
        self.assertEqual(prm["icms_internas"], {"SC": 0.12, "SP": 0.12})
        self.assertEqual(prm["coop"], 0.06)


class TestPlanilhaBloqueada(unittest.TestCase):
    def test_mensagem_quando_excel_esta_com_o_arquivo(self):
        import unittest.mock as mock
        d = tempfile.mkdtemp()
        cam = os.path.join(d, "F.xlsx")
        pl.criar_planilha(cam)
        antes = os.path.getmtime(cam)
        with mock.patch("frete_core.planilha.os.replace", side_effect=PermissionError(13, "em uso")):
            with self.assertRaises(pl.PlanilhaAberta):
                pl.salvar_carga(cam, {"E": "A - SC", "F": "B - SC", "G": 10})
        self.assertEqual(os.path.getmtime(cam), antes)          # original intacto
        self.assertFalse([x for x in os.listdir(d) if x.startswith("~gravando_")])  # sem lixo


class TestCidadeSemUF(unittest.TestCase):
    def test_nome_unico_e_repetido(self):
        m = Municipios()
        self.assertEqual(m.achar("caxias do sul"), "Caxias do Sul - RS")
        self.assertEqual(m.achar("Itajai"), "Itajaí - SC")
        self.assertIsNone(m.achar("Bom Jesus"))   # existe em vários estados


class TestRotaRepetida(unittest.TestCase):
    def test_duplicatas_e_grafias_diferentes_viram_uma_linha(self):
        from openpyxl import load_workbook
        d = tempfile.mkdtemp()
        cam = os.path.join(d, "F.xlsx")
        pl.criar_planilha(cam)
        wb = load_workbook(cam)
        wr, wp = wb[pl.ABA_ROTAS], wb[pl.ABA_PEDAGIOS]
        wr.append(["blumenau - sc", "CAXIAS DO SUL - RS", 440, "digitada à mão"])
        wr.append(["Itajaí - SC", "Porto Alegre - RS", 560, "digitada à mão"])
        wr.append(["Blumenau - SC", "Caxias do Sul - RS", 445, "repetida à mão"])
        wp.append(["Blumenau - SC", "caxias do sul - rs", "6", 260])
        wp.append(["Blumenau - SC", "Caxias do Sul - RS", 6, 270])
        wp.append(["Blumenau - SC", "Caxias do Sul - RS", 3, 150])
        wb.save(cam)
        # leitura: a linha mais de baixo vale
        self.assertEqual(pl.ler_rotas(cam)[("Blumenau - SC", "Caxias do Sul - RS")][0], 445)
        # o programa grava a rota com km nova -> sobra uma linha só, com a km nova
        pl.salvar_carga(cam, {"E": "Blumenau - SC", "F": "Caxias do Sul - RS", "G": 450},
                        ("Blumenau - SC", "Caxias do Sul - RS", 450.0, "digitada"),
                        ("Blumenau - SC", "Caxias do Sul - RS", 6, 280.0))
        ws = load_workbook(cam)[pl.ABA_ROTAS]
        linhas = [tuple(c.value for c in row[:3]) for row in ws.iter_rows(min_row=2) if row[0].value]
        self.assertEqual(linhas, [("Blumenau - SC", "Caxias do Sul - RS", 450.0), ("Itajaí - SC", "Porto Alegre - RS", 560)])
        wsp = load_workbook(cam)[pl.ABA_PEDAGIOS]
        ped = [tuple(c.value for c in row[:4]) for row in wsp.iter_rows(min_row=2) if row[0].value]
        self.assertEqual(ped, [("Blumenau - SC", "Caxias do Sul - RS", 6, 280.0), ("Blumenau - SC", "Caxias do Sul - RS", 3, 150)])
        # excluir tira todas as repetidas daquela rota e eixo
        wb = load_workbook(cam)
        wb[pl.ABA_PEDAGIOS].append(["BLUMENAU - SC", "Caxias do Sul - RS", 6, 290])
        wb.save(cam)
        self.assertTrue(pl.excluir_linha(cam, pl.ABA_PEDAGIOS, ("Blumenau - SC", "Caxias do Sul - RS", "6")))
        self.assertEqual(list(pl.ler_pedagios(cam)), [("Blumenau - SC", "Caxias do Sul - RS", 3)])


class TestReformaCBS(unittest.TestCase):
    """CBS 10,4% + IBS 0,1% por fora, base = frete - ICMS (LC 214, art. 12, § 2º, V)."""
    base = dict(piso=4015.08, icms=0.12, coop=0.06, seguro=100.0, descarga=300, pedagio=250,
                valor_cooperado=4100, frete_final=5800, cbs=0.104, ibs=0.001)

    def test_cbs_fora_da_base_do_icms(self):
        r = calcular(**self.base, cbs_na_base_icms=False)
        self.assertEqual(r["icms_rs"], 696.0)
        self.assertEqual(r["cbs_rs"], 530.82)      # 10,4% x (5.800 - 696)
        self.assertEqual(r["ibs_rs"], 5.10)
        self.assertEqual(r["total_cte"], 6335.92)
        self.assertEqual(r["gordura"], 556.0)      # CBS/IBS por fora não mexe na gordura
        self.assertEqual(r["total_cliente"], 6885.92)

    def test_cbs_dentro_da_base_do_icms(self):
        r = calcular(**self.base, cbs_na_base_icms=True)
        self.assertEqual(r["icms_rs"], 759.51)
        self.assertEqual(r["cbs_rs"], 524.21)
        self.assertEqual(r["ibs_rs"], 5.04)
        self.assertEqual(r["total_cte"], 6329.25)
        # conferência: ICMS = 12% do CT-e inteiro (frete + CBS + IBS)
        self.assertLessEqual(abs(r["icms_rs"] - 0.12 * r["total_cte"]), 0.01)
        # conferência: CBS = 10,4% de (frete - ICMS)
        self.assertLessEqual(abs(r["cbs_rs"] - 0.104 * (5800 - r["icms_rs"])), 0.006)
        self.assertEqual(r["gordura"], 492.49)
        self.assertEqual(r["total_cliente"], 6879.25)

    def test_frete_minimo_com_cbs_zera_gordura(self):
        for na_base in (False, True):
            r = calcular(4015.08, 0.12, 0.06, 100.0, cbs=0.104, ibs=0.001, cbs_na_base_icms=na_base)
            f = r["frete_minimo_piso"]
            r2_ = calcular(4015.08, 0.12, 0.06, 100.0, frete_final=f, cbs=0.104, ibs=0.001,
                           cbs_na_base_icms=na_base)
            self.assertLessEqual(abs(r2_["gordura"]), 0.02, na_base)

    def test_sem_cbs_igual_versao_anterior(self):
        a = calcular(4015.08, 0.12, 0.06, 100.0, 300, False, 250, False, 0, False, 4100, 5800)
        b = calcular(4015.08, 0.12, 0.06, 100.0, 300, False, 250, False, 0, False, 4100, 5800,
                     cbs=0, ibs=0, cbs_na_base_icms=True)
        for k in ("frete_minimo_piso", "icms_rs", "gordura", "total_cliente"):
            self.assertEqual(a[k], b[k], k)
        self.assertEqual(a["total_cte"], 5800.0)

    def test_parametros_padrao_e_editados(self):
        from openpyxl import load_workbook
        import datetime as dt
        d = tempfile.mkdtemp()
        cam = os.path.join(d, "F.xlsx")
        pl.criar_planilha(cam)
        p = pl.ler_parametros(cam)
        self.assertEqual((p["cbs"], p["ibs"], p["inicio_cbs"], p["cbs_na_base_icms"]),
                         (0.104, 0.001, dt.date(2027, 1, 1), True))
        wb = load_workbook(cam)
        wp = wb[pl.ABA_PARAM]
        wp["J6"] = 10.4          # digitado sem o símbolo de %
        wp["J9"] = "Não"
        wb.save(cam)
        p = pl.ler_parametros(cam)
        self.assertAlmostEqual(p["cbs"], 0.104)
        self.assertFalse(p["cbs_na_base_icms"])

    @unittest.skipUnless(os.path.exists(RECALC), "sem LibreOffice")
    def test_excel_com_cbs_bate_com_o_programa(self):
        import datetime as dt
        from openpyxl import load_workbook
        d = tempfile.mkdtemp()
        cam = os.path.join(d, "F.xlsx")
        pl.criar_planilha(cam)
        t = tabela()
        ccd, cc, _ = coeficiente(t, "Carga Geral", 6)
        base = {"A": dt.date(2027, 1, 5), "B": "Cliente Teste", "D": 100000.0, "E": "Blumenau - SC",
                "F": "Caxias do Sul - RS", "G": 443.7, "H": 6, "I": "Carga Geral", "J": "Não", "K": ccd, "L": cc,
                "N": 0.12, "O": 0.06, "P": "% NF", "Q": 0.001, "S": 300.0, "T": "Não", "U": 250.0, "V": "Não",
                "X": "Não", "AA": 4100.0, "AD": 5800.0, "AO": 0.104, "AP": 0.001}
        pl.salvar_carga(cam, dict(base, AQ="Sim"))
        pl.salvar_carga(cam, dict(base, AQ="Não"))
        pl.salvar_carga(cam, dict(base, AQ="Sim", AD=None, AA=None))   # cotação
        out = subprocess.run([sys.executable, RECALC, cam, "60"], capture_output=True, text=True)
        self.assertEqual(json.loads(out.stdout).get("status"), "success", out.stdout)
        ws = load_workbook(cam, data_only=True)[pl.ABA_CARGAS]
        for linha, na_base in ((2, True), (3, False)):
            r = calcular(4015.08, 0.12, 0.06, 100.0, 300, False, 250, False, 0, False, 4100.0, 5800.0,
                         0.104, 0.001, na_base)
            for col, chave in (("AB", "frete_minimo_piso"), ("AC", "frete_minimo_cooperado"), ("AE", "icms_rs"),
                               ("AF", "coop_rs"), ("AG", "gordura"), ("AR", "cbs_rs"), ("AS", "ibs_rs"),
                               ("AT", "total_cte"), ("AI", "total_cliente")):
                self.assertAlmostEqual(ws[f"{col}{linha}"].value, r[chave], places=2, msg=f"{col}{linha}")
        r4 = calcular(4015.08, 0.12, 0.06, 100.0, 300, False, 250, False, 0, False, None, None, 0.104, 0.001, True)
        self.assertAlmostEqual(ws["AB4"].value, r4["frete_minimo_piso"], places=2)
        self.assertIn(ws["AT4"].value, (None, ""))


class TestAtualizacaoDaV10(unittest.TestCase):
    @unittest.skipUnless(os.path.exists(RECALC), "sem LibreOffice")
    def test_planilha_antiga_continua_igual_e_ganha_cbs(self):
        import datetime as dt
        import shutil as sh
        from openpyxl import load_workbook
        d = tempfile.mkdtemp()
        cam = os.path.join(d, "Fretes_Coopertrac.xlsx")
        sh.copy(os.path.join(AQUI, "fixtures", "planilha_v1_0.xlsx"), cam)
        antes = load_workbook(cam, data_only=True)[pl.ABA_CARGAS]
        valores_antes = {c: antes[f"{c}2"].value for c in ("M", "AB", "AC", "AE", "AG", "AI")}
        self.assertEqual(valores_antes["AG"], 556)
        p = pl.ler_parametros(cam)                       # sem o bloco novo: usa os padrões
        self.assertEqual(p["cbs"], 0.104)
        t = tabela()
        ccd, cc, _ = coeficiente(t, "Carga Geral", 6)
        linha = pl.salvar_carga(cam, {"A": dt.date(2027, 1, 5), "E": "Blumenau - SC", "F": "Caxias do Sul - RS",
                                      "G": 443.7, "H": 6, "I": "Carga Geral", "J": "Não", "K": ccd, "L": cc,
                                      "N": 0.12, "O": 0.06, "T": "Não", "V": "Não", "X": "Não",
                                      "AD": 5800.0, "AO": 0.104, "AP": 0.001, "AQ": "Não"})
        self.assertEqual(linha, 4)
        out = subprocess.run([sys.executable, RECALC, cam, "60"], capture_output=True, text=True)
        self.assertEqual(json.loads(out.stdout).get("status"), "success", out.stdout)
        wb = load_workbook(cam, data_only=True)
        ws = wb[pl.ABA_CARGAS]
        for c, v in valores_antes.items():
            self.assertAlmostEqual(ws[f"{c}2"].value, v, places=2, msg=f"linha antiga {c}")
        self.assertEqual(ws["AT1"].value, "Total do CT-e (R$)")
        self.assertAlmostEqual(ws["AR4"].value, 530.82, places=2)
        self.assertAlmostEqual(ws["AT4"].value, 6335.92, places=2)
        self.assertEqual(wb[pl.ABA_PARAM]["I6"].value, "CBS (%)")
        self.assertEqual(len(pl.ler_rotas(cam)), 2)       # rotas antigas preservadas


# Texto da Portaria SUROC 22/2026 (PDF), 12 tipos na ordem oficial: CCD e CC para 4, 5, 6, 7 e 9 eixos
PORTARIA_B = """
5,3538 6,0900 6,7863 7,2181 8,0379 533,40 594,62 608,99 720,31 773,22
5,4189 6,1551 6,8514 7,2832 8,1030 533,40 594,62 608,99 720,31 773,22
6,2988 7,1428 7,9617 8,4117 9,3892 584,04 645,26 659,62 775,96 831,06
5,3538 6,0900 6,7863 7,2181 8,0379 533,40 594,62 608,99 720,31 773,22
5,3538 6,0900 6,7863 7,2181 8,0379 533,40 594,62 608,99 720,31 773,22
5,3538 6,0900 6,7863 7,2181 8,0379 533,40 594,62 608,99 720,31 773,22
6,1705 6,9067 7,6030 8,0530 8,8808 689,44 750,65 765,02 881,36 936,46
6,2156 6,9518 7,6481 8,0981 8,9259 701,84 763,06 777,43 893,76 948,87
6,9361 7,7801 8,5990 9,0727 10,0606 705,04 766,25 780,62 903,48 961,43
5,7749 6,5111 7,2074 7,6574 8,4853 639,21 700,42 714,79 831,13 886,23
5,7749 6,5111 7,2074 7,6574 8,4853 639,21 700,42 714,79 831,13 886,23
- 6,0900 6,7863 - 8,0379 - 594,62 608,99 - 773,22
"""


class TestTabelaB(unittest.TestCase):
    def test_bate_com_a_portaria(self):
        tipos = list(dict.fromkeys(t for t, *_ in tabela_a_inicial()))
        esperado = []
        for tipo, linha in zip(tipos, PORTARIA_B.strip().splitlines()):
            v = [None if x == "-" else float(x.replace(",", ".")) for x in linha.split()]
            esperado += [(tipo, e, v[k], v[k + 5]) for k, e in enumerate((4, 5, 6, 7, 9)) if v[k]]
        self.assertEqual(tabela_b_inicial(), esperado)
        self.assertEqual(len(esperado), 58)

    def test_piso_so_cavalo(self):
        t = {(a, b): (c, d) for a, b, c, d in tabela_b_inicial()}
        self.assertEqual(piso_antt(443.7, *coeficiente(t, "Carga Geral", 6)[:2]), 3620.07)
        self.assertEqual(coeficiente(t, "Carga Geral", 8)[2], 7)

    def test_planilha_nova_antiga_e_editada(self):
        import shutil as sh
        from openpyxl import load_workbook
        d = tempfile.mkdtemp()
        cam = os.path.join(d, "F.xlsx")
        for origem in ("nova", "v1.0"):
            if origem == "nova":
                pl.criar_planilha(cam)
            else:
                sh.copy(os.path.join(AQUI, "fixtures", "planilha_v1_0.xlsx"), cam)
            p = pl.ler_parametros(cam)
            self.assertEqual((len(p["tabela"]), len(p["tabela_b"]), len(p["tipos"])), (78, 58, 12), origem)
            for _ in range(2):          # gravar duas vezes não duplica o bloco
                pl.salvar_carga(cam, {"E": "A - SC", "F": "B - SC", "G": 10, "AV": "Carreta (6 eixos)", "AW": "Não"})
            wb = load_workbook(cam)
            wp = wb[pl.ABA_PARAM]
            blocos = [r for r in range(1, wp.max_row + 1) if wp.cell(r, 1).value == pl.TITULO_B]
            self.assertEqual(len(blocos), 1, origem)
            self.assertEqual(wb[pl.ABA_CARGAS]["AW1"].value, "Composição veicular?")
            wp.cell(blocos[0] + 1, 3).value = 9.9
            wb.save(cam)
            p = pl.ler_parametros(cam)
            self.assertEqual(p["tabela_b"][("Granel Sólido", 4)][0], 9.9)
            self.assertEqual(p["tabela"][("Granel Sólido", 4)][0], 5.9476)     # a Tabela A não muda


if __name__ == "__main__":
    unittest.main(verbosity=2)
