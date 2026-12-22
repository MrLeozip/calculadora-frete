import functools, hashlib, http.server, json, os, sys, tempfile, threading, unittest
from unittest import mock
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "CalculadoraFrete"))
from frete_core import atualizador as at

class Quieto(http.server.SimpleHTTPRequestHandler):
    def log_message(self, *a): pass

class T(unittest.TestCase):
    def setUp(self):
        self.d = tempfile.mkdtemp(); self.p = tempfile.mkdtemp()
        self.srv = http.server.ThreadingHTTPServer(("127.0.0.1", 0), functools.partial(Quieto, directory=self.d))
        threading.Thread(target=self.srv.serve_forever, daemon=True).start()
        self.api = f"http://127.0.0.1:{self.srv.server_port}"
        self.exe = os.path.join(self.p, at.NOME_EXE)
        open(self.exe, "wb").write(b"velho")
    def tearDown(self): self.srv.shutdown(); self.srv.server_close()
    def publicar(self, tag, conteudo=b"novo" * 100000, sha=None):
        os.makedirs(f"{self.d}/repos/a/b/releases", exist_ok=True)
        open(f"{self.d}/{at.NOME_EXE}", "wb").write(conteudo)
        open(f"{self.d}/{at.NOME_EXE}.sha256", "w").write(sha or hashlib.sha256(conteudo).hexdigest())
        json.dump({"tag_name": tag, "body": "x", "assets": [{"name": n, "browser_download_url": f"{self.api}/{n}"}
                   for n in (at.NOME_EXE, at.NOME_EXE + ".sha256")]}, open(f"{self.d}/repos/a/b/releases/latest", "w"))
    def ver(self, atual): return at.procurar(self.api, "a/b", atual)
    def test_compara_numeros(self):
        self.publicar("v1.10")
        self.assertEqual(self.ver("1.9")["versao"], "1.10")
        self.assertIsNone(self.ver("1.10")); self.assertIsNone(self.ver("1.10.0")); self.assertIsNone(self.ver("2.0"))
    def test_troca_e_guarda_anterior(self):
        self.publicar("v9.0")
        at.trocar(at.baixar(self.ver("1.2"), self.exe), self.exe)
        self.assertTrue(open(self.exe, "rb").read().startswith(b"novo"))
        self.assertEqual(open(os.path.join(self.p, "CalculadoraFrete_anterior.exe"), "rb").read(), b"velho")
        self.assertEqual(len(os.listdir(self.p)), 2)
    def test_arquivo_alterado_nao_troca(self):
        self.publicar("v9.0", sha="0" * 64)
        with self.assertRaisesRegex(at.ErroAtualizacao, "alterado"): at.baixar(self.ver("1.2"), self.exe)
        self.assertEqual(os.listdir(self.p), [at.NOME_EXE])
    def test_exe_quebrado_e_recusado(self):
        self.publicar("v9.0")
        with self.assertRaisesRegex(at.ErroAtualizacao, "teste"): at.testar(at.baixar(self.ver("1.2"), self.exe))
        self.assertEqual(os.listdir(self.p), [at.NOME_EXE])
    def test_falha_na_troca_volta_atras(self):
        self.publicar("v9.0"); novo = at.baixar(self.ver("1.2"), self.exe); real = os.replace
        def falha(a, b):
            if a == novo: raise PermissionError("x")
            real(a, b)
        with mock.patch("frete_core.atualizador.os.replace", falha):
            with self.assertRaises(at.ErroAtualizacao): at.trocar(novo, self.exe)
        self.assertEqual(open(self.exe, "rb").read(), b"velho")
    def test_sem_internet_e_sem_repo(self):
        with self.assertRaises(at.ErroAtualizacao): at.procurar("http://127.0.0.1:1", "a/b", "1.2")
        with self.assertRaises(at.ErroAtualizacao): self.ver("1.2")
        self.assertFalse(at.ligado())
    def test_endereco_estranho_recusado(self):
        corpo = {"tag_name": "v9", "assets": [{"name": n, "browser_download_url": "https://outro.com/" + n}
                 for n in (at.NOME_EXE, at.NOME_EXE + ".sha256")]}
        import io
        with mock.patch.object(at, "_abrir", return_value=io.BytesIO(json.dumps(corpo).encode())):
            with self.assertRaisesRegex(at.ErroAtualizacao, "reconhecido"): at.procurar("https://api.github.com", "a/b", "1.2")

if __name__ == "__main__": unittest.main()
