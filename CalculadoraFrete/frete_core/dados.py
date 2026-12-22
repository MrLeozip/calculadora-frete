"""Dados fixos: coeficientes ANTT (valores iniciais da planilha), estados e regra do ICMS."""
import csv
import os
import sys
import unicodedata

PORTARIA_ANTT = "Portaria SUROC nº 22/2026 – vigente desde 30/09/2026 (Tabela A – carga lotação)"

# Retorno vazio: 92% do CCD x distância de retorno (Resolução ANTT 5.867/2020, art. 5º, § 6º).
# Só é obrigatório para contêiner e frota dedicada/fidelizada (art. 3º, § 4º).
FATOR_RETORNO_VAZIO = 0.92

EIXOS = [2, 3, 4, 5, 6, 7, 8, 9]

# Tabela A (carga lotação) – Portaria SUROC nº 22/2026. (CCD R$/km, CC R$) por nº de eixos.
# None = a ANTT não publica coeficiente para esse nº de eixos.
_TABELA_A_TXT = """
Granel Sólido|4,1056;460,59|5,2555;552,24|5,9476;597,00|6,8548;664,83|7,5641;680,01|8,2316;820,34|9,4318;908,91
Granel Líquido|4,1796;471,98|5,3511;569,57|6,1019;621,52|7,0226;693,08|7,7372;709,72|8,3700;840,50|9,5909;934,76
Frigorificada ou Aquecida|4,8234;520,07|6,1659;623,27|7,0345;686,63|8,0623;757,98|8,8911;772,35|9,8134;982,76|11,1479;1067,06
Conteinerizada|-|5,2282;544,75|5,8755;577,15|6,7910;647,29|7,4986;662,01|8,2292;819,69|9,3486;886,05
Carga Geral|4,0738;451,84|5,2177;541,86|5,9180;588,86|6,8284;657,56|7,5347;671,93|8,2727;831,66|9,4114;903,32
Neogranel|3,6743;451,84|5,2162;541,44|5,9453;596,35|6,8284;657,56|7,5347;671,93|8,2727;831,66|9,4114;903,32
Perigosa (Granel Sólido)|4,8756;608,79|6,0354;703,16|6,7644;753,03|7,6715;820,86|8,3808;836,04|9,0666;981,39|10,2747;1072,15
Perigosa (Granel Líquido)|4,9621;632,58|6,1436;732,90|6,8986;789,96|7,8193;861,51|8,5339;878,16|9,1849;1013,95|10,4138;1110,41
Perigosa (Frigorificada ou Aquecida)|5,4315;630,88|6,7869;737,63|7,6718;807,63|8,6996;878,98|9,5284;893,35|10,4745;1110,28|11,8192;1197,43
Perigosa (Conteinerizada)|-|5,6126;645,45|6,2966;682,95|7,2121;753,10|7,9198;767,81|8,6686;930,51|9,7960;999,06
Perigosa (Carga Geral)|4,4482;549,81|5,6021;642,55|6,3392;694,66|7,2495;763,36|7,9558;777,73|8,7121;942,48|9,8588;1016,33
Carga Granel Pressurizada|-|-|-|7,1929;757,81|7,9452;784,82|-|9,9531;1052,26
"""
_EIXOS_TABELA = [2, 3, 4, 5, 6, 7, 9]


def _num(s):
    return float(s.replace(",", "."))


def tabela_a_inicial():
    """Lista de (tipo, eixos, ccd, cc) na ordem da tabela."""
    linhas = []
    for linha in _TABELA_A_TXT.strip().splitlines():
        partes = linha.split("|")
        tipo = partes[0]
        for eixos, cel in zip(_EIXOS_TABELA, partes[1:]):
            if cel.strip() == "-":
                continue
            ccd, cc = cel.split(";")
            linhas.append((tipo, eixos, _num(ccd), _num(cc)))
    return linhas


UFS = ["AC", "AL", "AM", "AP", "BA", "CE", "DF", "ES", "GO", "MA", "MG", "MS", "MT", "PA", "PB",
       "PE", "PI", "PR", "RJ", "RN", "RO", "RR", "RS", "SC", "SE", "SP", "TO"]

# Sul e Sudeste, exceto Espírito Santo (Resolução do Senado nº 22/1989).
_SUL_SUDESTE_SEM_ES = {"PR", "SC", "RS", "SP", "RJ", "MG"}


def icms_interestadual(uf_origem, uf_destino):
    """Alíquota interestadual: 7% de Sul/Sudeste (sem ES) para N, NE, CO e ES; 12% nos demais casos."""
    if uf_origem in _SUL_SUDESTE_SEM_ES and uf_destino not in _SUL_SUDESTE_SEM_ES:
        return 0.07
    return 0.12


def icms_padrao(uf_origem, uf_destino, internas):
    """Retorna (alíquota ou None, explicação)."""
    if not uf_origem or not uf_destino:
        return None, ""
    if uf_origem == uf_destino:
        aliq = internas.get(uf_origem)
        if aliq is None:
            return None, f"ICMS dentro de {uf_origem} não cadastrado (aba Parâmetros) – digite"
        return aliq, f"ICMS interno {uf_origem} (aba Parâmetros)"
    aliq = icms_interestadual(uf_origem, uf_destino)
    return aliq, f"interestadual, de {uf_origem} para {uf_destino}"


def normalizar(texto):
    t = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode().upper()
    return " ".join(t.replace("'", " ").replace("-", " ").split())


def pasta_recursos():
    """Pasta dos arquivos embutidos (funciona no .exe do PyInstaller e rodando o .py)."""
    if getattr(sys, "frozen", False):
        return getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


class Municipios:
    """Lista de municípios do IBGE com coordenadas da sede."""

    def __init__(self, caminho=None):
        caminho = caminho or os.path.join(pasta_recursos(), "dados", "municipios.csv")
        self.itens = []          # rótulos "Nome - UF"
        self._por_rotulo = {}    # rótulo -> (nome, uf, lat, lon)
        self._por_norm = {}      # rótulo normalizado -> rótulo
        with open(caminho, encoding="utf-8") as f:
            for r in csv.DictReader(f, delimiter=";"):
                rotulo = f"{r['nome']} - {r['uf']}"
                self.itens.append(rotulo)
                self._por_rotulo[rotulo] = (r["nome"], r["uf"], float(r["lat"]), float(r["lon"]))
                self._por_norm[normalizar(rotulo)] = rotulo
        self._norm_lista = [(normalizar(x), x) for x in self.itens]
        self._por_nome = {}      # nome normalizado (sem UF) -> lista de rótulos
        for rotulo, (nome, _uf, _la, _lo) in self._por_rotulo.items():
            self._por_nome.setdefault(normalizar(nome), []).append(rotulo)

    def achar(self, texto):
        """Rótulo exato a partir do que foi digitado (aceita sem acento), ou None."""
        if not texto:
            return None
        if texto in self._por_rotulo:
            return texto
        achado = self._por_norm.get(normalizar(texto))
        if achado:
            return achado
        # só o nome, sem a UF: aceita se existir uma única cidade com esse nome
        candidatos = self._por_nome.get(normalizar(texto), [])
        return candidatos[0] if len(candidatos) == 1 else None

    def dados(self, rotulo):
        return self._por_rotulo.get(rotulo)

    def filtrar(self, texto, limite=80):
        n = normalizar(texto)
        if not n:
            return self.itens[:limite]
        comeca = [r for k, r in self._norm_lista if k.startswith(n)]
        contem = [r for k, r in self._norm_lista if n in k and not k.startswith(n)]
        return (comeca + contem)[:limite]
