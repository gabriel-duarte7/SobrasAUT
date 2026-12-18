# servidor_sobras.py
import datetime
import json
import os
import re
import threading
import time
import unicodedata
import urllib.parse
import urllib.request
import uuid
import traceback
import webbrowser
import sys
from collections import deque
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse, urlunparse

try:
    import openpyxl
except ImportError:
    raise SystemExit("Instale o openpyxl antes de rodar: pip install openpyxl")

PORTA = 8765

if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
    BUNDLE_DIR = getattr(sys, "_MEIPASS", BASE_DIR)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    BUNDLE_DIR = BASE_DIR

# Interface vem do bundle (ou da pasta local se existir override)
HTML_PATH = os.path.join(BASE_DIR, "index.html") if os.path.exists(os.path.join(BASE_DIR, "index.html")) else os.path.join(BUNDLE_DIR, "index.html")
CSS_PATH = os.path.join(BASE_DIR, "styles.css") if os.path.exists(os.path.join(BASE_DIR, "styles.css")) else os.path.join(BUNDLE_DIR, "styles.css")

CONFIG_PATH = os.path.join(BASE_DIR, "config_sobras.json")
CATALOGO_PATH = os.path.join(BASE_DIR, "catalogo_1707.json")
PENDENCIAS_PATH = os.path.join(BASE_DIR, "pendencias_sobras.json")
CODIGOS_ACUMULADOS_PATH = os.path.join(BASE_DIR, "codigos_acumulados.json")
HISTORICO_UNIVERSAL_PATH = os.path.join(BASE_DIR, "historico_universal.json")
CACHE_XLSX_PATH = os.path.join(BASE_DIR, "cache_planilha.xlsx")
META_CACHE_PATH = os.path.join(BASE_DIR, "meta_cache.json")

LOCAIS_PADRAO = ["REGIONAL", "LONDRINA", "MARINGÁ", "CASCAVEL", "PATO BRANCO"]

RE_TAG_AVARIA = re.compile(r"AVARIAS?", re.IGNORECASE)
RE_TAG_VENCIDO = re.compile(r"VENCID[OA]S?|\bVENC\.?\b", re.IGNORECASE)
RE_PARENTESES = re.compile(r"\([^)]*\)?")

MAPA_UNIDADES = {
    "UN": "UN",
    "UND": "UN",
    "UNI": "UN",
    "NU": "UN",
    "UNID": "UN",
    "UNIDADE": "UN",
    "UNIDADES": "UN",
    "U": "UN",
    "C": "CX",
    "CS": "CX",
    "CX": "CX",
    "CXS": "CX",
    "CAIXA": "CX",
    "CAIXAS": "CX",
    "KG": "KG",
    "KGS": "KG",
    "QUILO": "KG",
    "QUILOS": "KG",
    "KILO": "KG",
    "KILOS": "KG",
    "PT": "PT",
    "PTS": "PT",
    "POTE": "PT",
    "POTES": "PT",
    "P": "PT",
    "PS": "PT",
    "PO": "PT",
    "POS": "PT",
    "PC": "PC",
    "PCS": "PC",
    "PCT": "PC",
    "PCTS": "PC",
    "PACOTE": "PC",
    "PACOTES": "PC",
    "FD": "FD",
    "FDS": "FD",
    "FARDO": "FD",
    "FARDOS": "FD",
    "BD": "BD",
    "BDS": "BD",
    "B": "BD",
    "BS": "BD",
    "BANDEJA": "BD",
    "BANDEJAS": "BD",
    "BALDE": "BD",
    "BALDES": "BD",
    "GF": "GF",
    "GFS": "GF",
    "GARRAFA": "GF",
    "GARRAFAS": "GF",
    "GL": "GL",
    "GLS": "GL",
    "GALAO": "GL",
    "GALOES": "GL",
    "LT": "LT",
    "LTS": "LT",
    "LITRO": "LT",
    "LITROS": "LT",
    "ML": "ML",
    "MLS": "ML",
    "G": "G",
    "GR": "G",
    "GRS": "G",
    "GRAMA": "G",
    "GRAMAS": "G",
    "SC": "SC",
    "SCS": "SC",
    "SACO": "SC",
    "SACOS": "SC",
    "FR": "FR",
    "FRS": "FR",
    "FRASCO": "FR",
    "FRASCOS": "FR",
    "TB": "TB",
    "TBS": "TB",
    "TUBO": "TB",
    "TUBOS": "TB",
    "RL": "RL",
    "RLS": "RL",
    "ROLO": "RL",
    "ROLOS": "RL",
    "DP": "DP",
    "DPS": "DP",
    "DISPLAY": "DP",
    "CT": "CT",
    "CTS": "CT",
    "CARTELA": "CT",
    "LA": "LA",
    "LAS": "LA",
    "LATA": "LA",
    "LATAS": "LA",
    "DZ": "DZ",
    "DZS": "DZ",
    "DUZIA": "DZ",
    "BL": "BL",
    "BLS": "BL",
    "BLOCO": "BL",
    "CJ": "CJ",
    "CJS": "CJ",
    "CONJUNTO": "CJ",
    "KIT": "KIT",
    "KITS": "KIT",
    "PAR": "PAR",
    "PARES": "PAR",
}

UNIDADES_VALIDAS = set(MAPA_UNIDADES.values())
UNIDADES_EQUIVALENTES_UNITARIAS = {"UN", "PC", "PT", "FR", "TB", "GF", "LA", "RL", "DP", "CT", "BL", "PAR", "GL", "PO"}


def normalizar_texto(txt) -> str:
    s = str(txt or "").strip()
    if not s:
        return ""
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r"\s+", " ", s).strip().upper()
    return s


def limpar_sigla_unidade(un, padrao: str = "UN") -> str:
    norm = normalizar_texto(un)
    if not norm:
        return padrao
    norm = re.sub(r"[^A-Z]", "", norm)
    if not norm:
        return padrao
    if norm in MAPA_UNIDADES:
        return MAPA_UNIDADES[norm]
    if len(norm) > 1 and norm.endswith("S"):
        sem_s = norm[:-1]
        if sem_s in MAPA_UNIDADES:
            return MAPA_UNIDADES[sem_s]
        return sem_s
    return norm


def parse_numero(val) -> float:
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s:
        return 0.0
    s = re.sub(r"[^\d,.\-]", "", s)
    if not s:
        return 0.0
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def formatar_num_br(num: float) -> str:
    val = round(float(num or 0), 4)
    if abs(val - round(val)) < 1e-6:
        return str(int(round(val)))
    txt = f"{val:.4f}".rstrip("0").rstrip(".")
    return txt.replace(".", ",")


def formatar_qtd_celula(qtd: float, un: str) -> str:
    return f"{formatar_num_br(qtd)} {limpar_sigla_unidade(un)}"


def col_letra(idx_0based: int) -> str:
    n = int(idx_0based) + 1
    res = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res or "A"


def _limpar_texto_quantidade(texto_raw: str):
    bruto = str(texto_raw or "").strip()
    tem_avaria = bool(RE_TAG_AVARIA.search(bruto))
    tem_vencido = bool(RE_TAG_VENCIDO.search(bruto))

    sem_par = RE_PARENTESES.sub(" ", bruto)
    sem_par = RE_TAG_AVARIA.sub(" ", sem_par)
    sem_par = RE_TAG_VENCIDO.sub(" ", sem_par)
    sem_par = re.sub(r"(?:^|\s)E(?=\s|$)", " ", sem_par, flags=re.IGNORECASE)
    sem_par = re.sub(r"[+\-–—/:;|]+", " ", sem_par)
    sem_par = re.sub(r"\s+", " ", sem_par).strip()
    return sem_par, tem_avaria, tem_vencido


def parse_celula_quantidade(texto_raw, und_cadastro: str = "UN") -> dict:
    bruto = str(texto_raw or "").strip()
    if not bruto or not re.search(r"\d", bruto):
        return {
            "ok": True,
            "desconsiderar": True,
            "erro": "",
            "componentes": [],
            "tem_avaria": bool(RE_TAG_AVARIA.search(bruto)),
            "tem_vencido": bool(RE_TAG_VENCIDO.search(bruto)),
            "inline_un_por_cx": 0.0,
        }

    limpo, tem_avaria, tem_vencido = _limpar_texto_quantidade(bruto)
    und_cad_limpa = limpar_sigla_unidade(und_cadastro, "UN")
    if und_cad_limpa not in UNIDADES_VALIDAS:
        und_cad_limpa = "UN"

    if not limpo or not re.search(r"\d", limpo):
        return {
            "ok": True,
            "desconsiderar": True,
            "erro": "",
            "componentes": [],
            "tem_avaria": tem_avaria,
            "tem_vencido": tem_vencido,
            "inline_un_por_cx": 0.0,
        }

    token_re = re.compile(r"(\d+(?:[.,]\d+)?)\s*([A-Za-zÀ-ÿ]*)")
    pos = 0
    componentes = []
    n = len(limpo)

    while pos < n:
        while pos < n and limpo[pos].isspace():
            pos += 1
        if pos >= n:
            break
        m = token_re.match(limpo, pos)
        if not m:
            return {
                "ok": False,
                "desconsiderar": False,
                "erro": f"Formato não reconhecido em '{bruto}'",
                "componentes": [],
                "tem_avaria": tem_avaria,
                "tem_vencido": tem_vencido,
                "inline_un_por_cx": 0.0,
            }
        pos = m.end()
        num_str = m.group(1)
        qtd_val = parse_numero(num_str)
        un_raw = m.group(2).strip()

        if un_raw:
            norm_raw = re.sub(r"[^A-Z]", "", normalizar_texto(un_raw))
            if norm_raw in ("P", "PS", "PO", "POS"):
                if und_cad_limpa in UNIDADES_EQUIVALENTES_UNITARIAS and und_cad_limpa != "UN":
                    un_norm = und_cad_limpa
                else:
                    un_norm = "PT"
            else:
                un_norm = limpar_sigla_unidade(un_raw, "")
                if un_norm not in UNIDADES_VALIDAS:
                    return {
                        "ok": False,
                        "desconsiderar": False,
                        "erro": f"Unidade desconhecida '{un_raw}' em '{bruto}'",
                        "componentes": [],
                        "tem_avaria": tem_avaria,
                        "tem_vencido": tem_vencido,
                        "inline_un_por_cx": 0.0,
                    }
        else:
            if "," in num_str:
                un_norm = "KG"
            else:
                un_norm = und_cad_limpa

        if qtd_val <= 0:
            return {
                "ok": True,
                "desconsiderar": True,
                "erro": "",
                "componentes": [],
                "tem_avaria": tem_avaria,
                "tem_vencido": tem_vencido,
                "inline_un_por_cx": 0.0,
            }

        componentes.append({"qtd": round(qtd_val, 4), "un": un_norm})

    if not componentes:
        return {
            "ok": True,
            "desconsiderar": True,
            "erro": "",
            "componentes": [],
            "tem_avaria": tem_avaria,
            "tem_vencido": tem_vencido,
            "inline_un_por_cx": 0.0,
        }

    return {
        "ok": True,
        "desconsiderar": False,
        "erro": "",
        "componentes": componentes,
        "tem_avaria": tem_avaria,
        "tem_vencido": tem_vencido,
        "inline_un_por_cx": 0.0,
    }


def parse_entrada_lote(qtd_raw: str, un_padrao: str = "AUTO", un_sugerida: str = "UN"):
    bruto = str(qtd_raw or "").strip()
    if not bruto:
        return 0.0, "UN", "Quantidade vazia"

    sem_par = RE_PARENTESES.sub(" ", bruto)
    sem_par = re.sub(r"\s+", " ", sem_par).strip()

    m = re.match(r"^(\d+(?:[.,]\d+)?)\s*([A-Za-zÀ-ÿ]*)$", sem_par)
    if not m:
        return 0.0, "UN", f"Formato inválido '{bruto}'"

    num_str = m.group(1)
    qtd = parse_numero(num_str)
    if qtd <= 0:
        return 0.0, "UN", f"Quantidade deve ser maior que zero ('{bruto}')"

    un_digitada = m.group(2).strip()
    if un_digitada:
        un_final = limpar_sigla_unidade(un_digitada, "")
        if un_final not in UNIDADES_VALIDAS:
            return 0.0, "UN", f"Unidade desconhecida '{un_digitada}'"
    else:
        if "," in num_str:
            un_final = "KG"
        else:
            padrao_norm = normalizar_texto(un_padrao)
            if padrao_norm and padrao_norm != "AUTO":
                un_final = limpar_sigla_unidade(padrao_norm, "UN")
            else:
                un_final = limpar_sigla_unidade(un_sugerida, "UN")

    return round(qtd, 4), un_final, ""


def quantidades_equivalentes(raw_a: str, raw_b: str, und_cadastro: str = "UN") -> bool:
    pa = parse_celula_quantidade(raw_a, und_cadastro)
    pb = parse_celula_quantidade(raw_b, und_cadastro)
    if pa["ok"] and pb["ok"] and len(pa["componentes"]) == len(pb["componentes"]):
        for ca, cb in zip(pa["componentes"], pb["componentes"]):
            if ca["un"] != cb["un"] or abs(ca["qtd"] - cb["qtd"]) > 1e-4:
                return False
        return True
    return normalizar_texto(raw_a) == normalizar_texto(raw_b)


def _parse_data_celula(val):
    if val is None:
        return "", None, True
    if isinstance(val, datetime.datetime):
        d = val.date()
        return d.strftime("%d/%m/%Y"), d, True
    if isinstance(val, datetime.date):
        return val.strftime("%d/%m/%Y"), val, True

    s = str(val).strip()
    if not s:
        return "", None, True

    if RE_TAG_VENCIDO.search(s):
        return s.upper(), None, True

    if not re.search(r"\d", s):
        return "", None, True

    m = re.search(r"(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{2,4})", s)
    if m:
        dia = int(m.group(1))
        mes = int(m.group(2))
        ano = int(m.group(3))
        if ano < 100:
            ano += 2000
        try:
            d = datetime.date(ano, mes, dia)
            return d.strftime("%d/%m/%Y"), d, True
        except ValueError:
            return s, None, False

    return s, None, False


def _mapa_celulas_mescladas(ws) -> dict:
    mapa = {}
    try:
        for rng in ws.merged_cells.ranges:
            val_top = ws.cell(rng.min_row, rng.min_col).value
            if val_top is None:
                continue
            for r in range(rng.min_row, rng.max_row + 1):
                for c in range(rng.min_col, rng.max_col + 1):
                    mapa[(r, c)] = val_top
    except Exception:
        pass
    return mapa


def _valor_celula(ws, r: int, c: int, merged_map: dict):
    v = ws.cell(r, c).value
    if v is None and (r, c) in merged_map:
        return merged_map[(r, c)]
    return v


def _montar_urls_download_sharepoint(url: str) -> list:
    u = str(url or "").strip()
    if not u:
        return []
    if os.path.exists(u):
        return [u]

    candidatos = []
    parsed = urlparse(u)
    qs = parse_qs(parsed.query)

    qs_dl = dict(qs)
    qs_dl["download"] = ["1"]
    candidatos.append(urlunparse(parsed._replace(query=urllib.parse.urlencode(qs_dl, doseq=True))))

    if "action" in qs:
        qs_act = dict(qs)
        qs_act["action"] = ["download"]
        candidatos.append(urlunparse(parsed._replace(query=urllib.parse.urlencode(qs_act, doseq=True))))

    if "download=1" not in u:
        sep = "&" if "?" in u else "?"
        candidatos.append(f"{u}{sep}download=1")
    candidatos.append(u)

    vistos = set()
    unicos = []
    for c in candidatos:
        if c not in vistos:
            vistos.add(c)
            unicos.append(c)
    return unicos


class GestorSobrasService:
    def __init__(self):
        self._lock = threading.Lock()
        self.config = self._carregar_json(CONFIG_PATH, {"sharepoint_url": "", "ultimo_local": "PATO BRANCO"})
        url_salva = self._obter_url_salva()
        if url_salva and not self.config.get("sharepoint_url"):
            self.config["sharepoint_url"] = url_salva
        self.catalogo = self._carregar_json(CATALOGO_PATH, {})
        self.alteracoes_pendentes = self._carregar_json(PENDENCIAS_PATH, {})
        for reg_nome, lista in self.alteracoes_pendentes.items():
            for p in lista:
                if not p.get("regiao"):
                    p["regiao"] = reg_nome

        raw_acum = self._carregar_json(CODIGOS_ACUMULADOS_PATH, [])
        self.codigos_acumulados = [c for c in raw_acum if c.get("status") == "IMPRIMIR"]
        if len(self.codigos_acumulados) != len(raw_acum):
            self._salvar_json(CODIGOS_ACUMULADOS_PATH, self.codigos_acumulados)

        self.historico_universal = self._carregar_json(HISTORICO_UNIVERSAL_PATH, [])
        self._ultimo_mapa_cols = {"data": 0, "codigo": 1, "descricao": 2, "und": 3, "qtd": 4, "validade": 5, "avaria": 6}
        self._ultima_verificacao = ""

    def _obter_url_salva(self) -> str:
        return str(
            self.config.get("sharepoint_url")
            or self.config.get("url")
            or self.config.get("link")
            or ""
        ).strip()

    def _carregar_json(self, path: str, default):
        try:
            if os.path.exists(path):
                with open(path, "r", encoding="utf-8") as f:
                    return json.load(f)
        except Exception:
            pass
        return default

    def _salvar_json(self, path: str, dados):
        with open(path, "w", encoding="utf-8") as f:
            json.dump(dados, f, ensure_ascii=False, indent=2)

    def _listar_todas_pendencias(self) -> list:
        todas = []
        for regiao, lista in self.alteracoes_pendentes.items():
            for p in lista:
                item = dict(p)
                if not item.get("regiao"):
                    item["regiao"] = regiao
                todas.append(item)
        todas.sort(key=lambda x: (1 if x.get("concluido") else 0))
        return todas

    def _registrar_historico(
        self,
        regiao: str,
        codigo: str,
        descricao: str,
        pedido: str,
        resultado_lista: str,
        tipo_acao: str,
        detalhe: str,
    ):
        self.historico_universal.insert(0, {
            "id": uuid.uuid4().hex[:10],
            "hora": datetime.datetime.now().strftime("%H:%M"),
            "regiao": str(regiao or "").strip().upper(),
            "codigo": str(codigo or "").strip(),
            "descricao": str(descricao or "").strip().upper(),
            "pedido": str(pedido or "").strip(),
            "resultado_lista": str(resultado_lista or "").strip(),
            "tipo_acao": str(tipo_acao or "").strip(),
            "detalhe": str(detalhe or "").strip(),
        })
        if len(self.historico_universal) > 250:
            self.historico_universal = self.historico_universal[:250]
        self._salvar_json(HISTORICO_UNIVERSAL_PATH, self.historico_universal)

    def limpar_historico_universal(self) -> dict:
        self.historico_universal = []
        self._salvar_json(HISTORICO_UNIVERSAL_PATH, self.historico_universal)
        return {"ok": True, "historico_universal": self.historico_universal}

    def obter_config(self) -> dict:
        return {
            "sharepoint_url": self._obter_url_salva(),
            "ultimo_local": self.config.get("ultimo_local", "PATO BRANCO"),
            "locais_padrao": LOCAIS_PADRAO,
            "catalogo": self.catalogo,
            "codigos_acumulados": self.codigos_acumulados,
            "historico_universal": self.historico_universal,
            "pendencias_globais": self._listar_todas_pendencias(),
        }

    def _baixar_planilha_cache(self, url: str = "") -> tuple:
        alvo = str(url or self._obter_url_salva()).strip()
        if not alvo:
            return False, "Cole o link da planilha do Excel Online primeiro."

        urls = _montar_urls_download_sharepoint(alvo)
        ultimo_erro = "Não foi possível baixar a planilha."
        opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor())

        for cand in urls:
            try:
                if os.path.exists(cand):
                    with open(cand, "rb") as src, open(CACHE_XLSX_PATH, "wb") as dst:
                        dst.write(src.read())
                else:
                    req = urllib.request.Request(
                        cand,
                        headers={
                            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
                            "Accept": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,*/*",
                        },
                    )
                    with opener.open(req, timeout=25) as resp:
                        conteudo = resp.read()
                    if not conteudo or not conteudo.startswith(b"PK"):
                        ultimo_erro = "O link retornou uma página HTML em vez do arquivo .xlsx (verifique se o link está compartilhado para visualização)."
                        continue
                    with open(CACHE_XLSX_PATH, "wb") as f:
                        f.write(conteudo)

                wb_teste = openpyxl.load_workbook(CACHE_XLSX_PATH, read_only=True)
                wb_teste.close()
                self._salvar_json(META_CACHE_PATH, {"baixado_em": datetime.datetime.now().isoformat()})
                return True, ""
            except Exception as e:
                ultimo_erro = str(e)

        return False, f"Falha ao baixar planilha: {ultimo_erro}"

    def conectar_planilha(self, url: str) -> dict:
        u = str(url or "").strip()
        if not u:
            return {"ok": False, "erro": "Informe o link da planilha."}
        ok, err = self._baixar_planilha_cache(u)
        if not ok:
            return {"ok": False, "erro": err}
        self.config["sharepoint_url"] = u
        self.config["url"] = u
        self._salvar_json(CONFIG_PATH, self.config)
        return {"ok": True}

    def _encontrar_aba_real(self, wb, local_escolhido: str) -> str:
        alvo_norm = normalizar_texto(local_escolhido)
        if not wb.sheetnames:
            return local_escolhido
        for nome in wb.sheetnames:
            if normalizar_texto(nome) == alvo_norm:
                return nome
        for nome in wb.sheetnames:
            if alvo_norm and alvo_norm in normalizar_texto(nome):
                return nome
        return wb.sheetnames[0]

    def _detectar_colunas(self, ws) -> tuple:
        mapa = {"data": 0, "codigo": 1, "descricao": 2, "und": 3, "qtd": 4, "validade": 5, "avaria": 6}
        header_row = 1
        for r in range(1, min(10, ws.max_row + 1)):
            vals = [normalizar_texto(ws.cell(r, c).value) for c in range(1, min(15, ws.max_column + 1))]
            if any("COD" in v for v in vals) and any("QTD" in v or "QUANT" in v for v in vals):
                header_row = r
                for idx, v in enumerate(vals):
                    if "DATA" in v and "VAL" not in v:
                        mapa["data"] = idx
                    elif "COD" in v:
                        mapa["codigo"] = idx
                    elif "DESC" in v or "PROD" in v:
                        mapa["descricao"] = idx
                    elif v in ("UN", "UND", "UNID", "UNIDADE"):
                        mapa["und"] = idx
                    elif "QTD" in v or "QUANT" in v:
                        mapa["qtd"] = idx
                    elif "VAL" in v or "VENC" in v:
                        mapa["validade"] = idx
                    elif "AVAR" in v or "BON" in v or "OBS" in v:
                        mapa["avaria"] = idx
                break
        return header_row, mapa

    def _ler_linhas_brutas_aba(self, aba_real: str) -> list:
        if not os.path.exists(CACHE_XLSX_PATH):
            return []
        wb = openpyxl.load_workbook(CACHE_XLSX_PATH, data_only=True)
        try:
            aba = self._encontrar_aba_real(wb, aba_real)
            ws = wb[aba]
            merged_map = _mapa_celulas_mescladas(ws)
            header_row, cols = self._detectar_colunas(ws)
            linhas = []
            for r in range(header_row + 1, ws.max_row + 1):
                cod_val = _valor_celula(ws, r, cols["codigo"] + 1, merged_map)
                cod_str = str(cod_val or "").strip().replace(".0", "")
                if not cod_str:
                    continue
                data_str, _, _ = _parse_data_celula(_valor_celula(ws, r, cols["data"] + 1, merged_map))
                val_str, _, _ = _parse_data_celula(_valor_celula(ws, r, cols["validade"] + 1, merged_map))
                linhas.append({
                    "row_num": r,
                    "data": data_str,
                    "codigo": cod_str,
                    "descricao": str(_valor_celula(ws, r, cols["descricao"] + 1, merged_map) or "").strip().upper(),
                    "und": limpar_sigla_unidade(_valor_celula(ws, r, cols["und"] + 1, merged_map), "UN"),
                    "qtd_raw": str(_valor_celula(ws, r, cols["qtd"] + 1, merged_map) or "").strip(),
                    "validade": val_str,
                    "avaria": str(_valor_celula(ws, r, cols["avaria"] + 1, merged_map) or "").strip().upper(),
                })
            return linhas
        finally:
            wb.close()

    def _verificar_pendencias_na_planilha(self, aba_real: str, linhas_brutas: list):
        pends = self.alteracoes_pendentes.get(aba_real, [])
        if not pends:
            return
        mapa_por_row = {x["row_num"]: x for x in linhas_brutas}
        alterou = False

        for p in pends:
            if p.get("concluido"):
                continue
            tipo = p.get("tipo")
            row_num = int(p.get("row_num", 0))
            cod = str(p.get("codigo", "")).strip()
            extra = p.get("extra") or {}

            if tipo == "EDITAR":
                linha_atual = mapa_por_row.get(row_num)
                if linha_atual and linha_atual["codigo"] == cod:
                    if quantidades_equivalentes(linha_atual["qtd_raw"], p.get("depois", ""), extra.get("und_cadastro", "UN")):
                        p["concluido"] = True
                        p["detectado_auto"] = True
                        alterou = True
            elif tipo == "EXCLUIR":
                iguais_agora = [
                    x for x in linhas_brutas
                    if x["codigo"] == cod
                    and quantidades_equivalentes(x["qtd_raw"], p.get("antes", ""), extra.get("und_cadastro", "UN"))
                    and x["data"] == extra.get("data_orig", "")
                    and x["validade"] == extra.get("validade_orig", "")
                ]
                antes_cnt = int(extra.get("contagem_antes", 1))
                if len(iguais_agora) < antes_cnt:
                    p["concluido"] = True
                    p["detectado_auto"] = True
                    alterou = True
            elif tipo == "ADICIONAR":
                iguais_agora = [
                    x for x in linhas_brutas
                    if x["codigo"] == cod
                    and quantidades_equivalentes(x["qtd_raw"], extra.get("qtd_formatada", ""), extra.get("und_cadastro", "UN"))
                    and x["data"] == extra.get("data_orig", "")
                ]
                antes_cnt = int(extra.get("contagem_antes", 0))
                if len(iguais_agora) > antes_cnt:
                    p["concluido"] = True
                    p["detectado_auto"] = True
                    alterou = True

        if alterou:
            self._salvar_json(PENDENCIAS_PATH, self.alteracoes_pendentes)

    def carregar_linhas_local(self, local_escolhido: str, forcar_download: bool = False, url_opcional: str = "") -> dict:
        with self._lock:
            if url_opcional and str(url_opcional).strip() and not self._obter_url_salva():
                self.config["sharepoint_url"] = str(url_opcional).strip()
                self.config["url"] = str(url_opcional).strip()

            local = str(local_escolhido or self.config.get("ultimo_local") or "PATO BRANCO").strip()
            if local:
                self.config["ultimo_local"] = local
                self._salvar_json(CONFIG_PATH, self.config)

            if forcar_download or not os.path.exists(CACHE_XLSX_PATH):
                ok, err = self._baixar_planilha_cache(url_opcional)
                if not ok and not os.path.exists(CACHE_XLSX_PATH):
                    return {"ok": False, "erro": err}

            wb = openpyxl.load_workbook(CACHE_XLSX_PATH, data_only=True)
            try:
                aba_real = self._encontrar_aba_real(wb, local)
                ws = wb[aba_real]
                merged_map = _mapa_celulas_mescladas(ws)
                header_row, cols = self._detectar_colunas(ws)
                self._ultimo_mapa_cols = cols

                hoje = datetime.date.today()
                itens = []
                erros_planilha = []
                linhas_brutas = []
                ultima_linha_com_dados = header_row

                for r in range(header_row + 1, ws.max_row + 1):
                    cod_val = _valor_celula(ws, r, cols["codigo"] + 1, merged_map)
                    cod_str = str(cod_val or "").strip().replace(".0", "")
                    qtd_cell = _valor_celula(ws, r, cols["qtd"] + 1, merged_map)
                    qtd_raw = str(qtd_cell if qtd_cell is not None else "").strip()

                    if not cod_str and not qtd_raw:
                        continue
                    ultima_linha_com_dados = r
                    if not cod_str:
                        continue

                    data_str, data_dt, data_valida = _parse_data_celula(_valor_celula(ws, r, cols["data"] + 1, merged_map))
                    desc_str = str(_valor_celula(ws, r, cols["descricao"] + 1, merged_map) or "").strip().upper()
                    und_cad = limpar_sigla_unidade(_valor_celula(ws, r, cols["und"] + 1, merged_map), "UN")
                    val_str, val_dt, _ = _parse_data_celula(_valor_celula(ws, r, cols["validade"] + 1, merged_map))
                    avaria_cell = str(_valor_celula(ws, r, cols["avaria"] + 1, merged_map) or "").strip()

                    linhas_brutas.append({
                        "row_num": r,
                        "data": data_str,
                        "codigo": cod_str,
                        "descricao": desc_str,
                        "und": und_cad,
                        "qtd_raw": qtd_raw,
                        "validade": val_str,
                        "avaria": avaria_cell.upper(),
                    })

                    parsed_qtd = parse_celula_quantidade(qtd_raw, und_cad)
                    if parsed_qtd.get("desconsiderar"):
                        continue

                    tem_avaria = parsed_qtd["tem_avaria"] or bool(RE_TAG_AVARIA.search(avaria_cell))
                    avaria_final = "AVARIA" if tem_avaria else (avaria_cell.upper() if avaria_cell else "")

                    vencida = (
                        parsed_qtd["tem_vencido"]
                        or bool(RE_TAG_VENCIDO.search(val_str))
                        or bool(RE_TAG_VENCIDO.search(avaria_cell))
                        or (val_dt is not None and val_dt < hoje)
                    )
                    if vencida and not val_str:
                        val_str = "VENCIDO"

                    dias = (hoje - data_dt).days if data_dt else 0
                    expirada_1mes = bool(data_dt and dias > 30)

                    if expirada_1mes or vencida:
                        precisa_conferencia = False
                        erro_leitura = ""
                    else:
                        precisa_conferencia = not parsed_qtd["ok"]
                        erro_leitura = parsed_qtd["erro"]
                        if not precisa_conferencia and not data_valida:
                            precisa_conferencia = True
                            erro_leitura = f"Data não reconhecida ('{data_str}')"

                    componentes = parsed_qtd["componentes"]
                    qtd_principal = componentes[0]["qtd"] if componentes else 0.0
                    un_principal = componentes[0]["un"] if componentes else und_cad
                    qtd_texto_limpo = (
                        " + ".join(formatar_qtd_celula(c["qtd"], c["un"]) for c in componentes)
                        if componentes
                        else qtd_raw
                    )

                    item_dict = {
                        "row_num": r,
                        "data": data_str,
                        "data_iso": data_dt.isoformat() if data_dt else "9999-12-31",
                        "dias": max(0, dias),
                        "expirada_1mes": expirada_1mes,
                        "codigo": cod_str,
                        "descricao": desc_str,
                        "und_cadastro": und_cad,
                        "qtd_original": qtd_raw,
                        "qtd_texto": qtd_texto_limpo,
                        "qtd": qtd_principal,
                        "un": un_principal,
                        "componentes": componentes,
                        "inline_un_por_cx": 0.0,
                        "validade": val_str,
                        "validade_iso": val_dt.isoformat() if val_dt else ("0000-01-01" if vencida else "9999-12-31"),
                        "vencida": vencida,
                        "avaria": avaria_final,
                        "precisa_conferencia": precisa_conferencia,
                        "erro_leitura": erro_leitura,
                        "pendente_acao": "",
                        "pendente_ok": False,
                    }
                    itens.append(item_dict)
                    if precisa_conferencia:
                        erros_planilha.append(item_dict)

                self._verificar_pendencias_na_planilha(aba_real, linhas_brutas)
                self._ultima_verificacao = datetime.datetime.now().strftime("%H:%M:%S")

                pends_aba = self.alteracoes_pendentes.get(aba_real, [])
                mapa_pend_row = {int(p["row_num"]): p for p in pends_aba if p.get("tipo") in ("EDITAR", "EXCLUIR")}
                for it in itens:
                    p = mapa_pend_row.get(it["row_num"])
                    if p:
                        if p["tipo"] == "EXCLUIR":
                            it["pendente_acao"] = "EXCLUIDA_OK" if p.get("concluido") else "EXCLUIR"
                        else:
                            it["pendente_acao"] = f"→ {p.get('depois', '')}"
                        it["pendente_ok"] = bool(p.get("concluido"))

                return {
                    "ok": True,
                    "aba_real": aba_real,
                    "itens": itens,
                    "erros_identificacao_planilha": erros_planilha,
                    "pendencias": pends_aba,
                    "pendencias_globais": self._listar_todas_pendencias(),
                    "ultima_verificacao": self._ultima_verificacao,
                    "codigos_acumulados": self.codigos_acumulados,
                    "historico_universal": self.historico_universal,
                    "proxima_linha": ultima_linha_com_dados + 1,
                }
            finally:
                wb.close()

    def _total_pendencias_abertas(self) -> int:
        total = 0
        for lista in self.alteracoes_pendentes.values():
            total += sum(1 for p in lista if not p.get("concluido"))
        return total

    def loop_monitoramento_planilha(self):
        while True:
            time.sleep(6)
            try:
                if self._total_pendencias_abertas() > 0 and self._obter_url_salva():
                    regioes_abertas = [
                        reg for reg, lista in self.alteracoes_pendentes.items()
                        if any(not p.get("concluido") for p in lista)
                    ]
                    if regioes_abertas:
                        self.carregar_linhas_local(regioes_abertas[0], forcar_download=True)
                        for reg in regioes_abertas[1:]:
                            self.carregar_linhas_local(reg, forcar_download=False)
            except Exception:
                pass

    def obter_estado_rapido(self, local_escolhido: str) -> dict:
        aba = local_escolhido or self.config.get("ultimo_local") or "PATO BRANCO"
        if os.path.exists(CACHE_XLSX_PATH):
            try:
                wb = openpyxl.load_workbook(CACHE_XLSX_PATH, read_only=True)
                aba = self._encontrar_aba_real(wb, aba)
                wb.close()
            except Exception:
                pass
        return {
            "ok": True,
            "pendencias": self.alteracoes_pendentes.get(aba, []),
            "pendencias_globais": self._listar_todas_pendencias(),
            "ultima_verificacao": self._ultima_verificacao,
            "codigos_acumulados": self.codigos_acumulados,
            "historico_universal": self.historico_universal,
        }

    def _registrar_pendencia(
        self,
        aba_real: str,
        tipo: str,
        row_num: int,
        celula: str,
        codigo: str,
        descricao: str,
        antes: str,
        depois: str,
        novo_valor_copiar: str,
        extra: dict = None,
    ):
        lista = self.alteracoes_pendentes.setdefault(aba_real, [])
        if tipo in ("EDITAR", "EXCLUIR"):
            lista[:] = [p for p in lista if not (int(p.get("row_num", 0)) == int(row_num) and not p.get("concluido"))]
        lista.append({
            "id": uuid.uuid4().hex[:10],
            "regiao": aba_real,
            "tipo": tipo,
            "row_num": int(row_num),
            "celula": celula,
            "codigo": str(codigo),
            "descricao": str(descricao),
            "antes": str(antes),
            "depois": str(depois),
            "novo_valor_copiar": str(novo_valor_copiar),
            "concluido": False,
            "detectado_auto": False,
            "extra": extra or {},
        })
        self._salvar_json(PENDENCIAS_PATH, self.alteracoes_pendentes)

    def toggle_pendencia(self, local_escolhido: str, pend_id: str, regiao_alvo: str = "") -> dict:
        encontrado = False
        if regiao_alvo and regiao_alvo in self.alteracoes_pendentes:
            for p in self.alteracoes_pendentes[regiao_alvo]:
                if p.get("id") == pend_id:
                    p["concluido"] = not bool(p.get("concluido"))
                    p["detectado_auto"] = False
                    encontrado = True
                    break
        if not encontrado:
            for reg, lista in self.alteracoes_pendentes.items():
                for p in lista:
                    if p.get("id") == pend_id:
                        p["concluido"] = not bool(p.get("concluido"))
                        p["detectado_auto"] = False
                        encontrado = True
                        break
                if encontrado:
                    break
        self._salvar_json(PENDENCIAS_PATH, self.alteracoes_pendentes)
        return {
            "ok": True,
            "pendencias_globais": self._listar_todas_pendencias(),
            "ultima_verificacao": self._ultima_verificacao,
        }

    def limpar_pendencias(self, local_escolhido: str) -> dict:
        self.alteracoes_pendentes = {}
        self._salvar_json(PENDENCIAS_PATH, self.alteracoes_pendentes)
        return self.carregar_linhas_local(local_escolhido, forcar_download=False)

    def _registrar_codigo_acumulado(self, codigo: str, descricao: str, local: str, status: str, resultado: str):
        cod = str(codigo or "").strip()
        if not cod or cod == "—":
            return
        if status != "IMPRIMIR":
            return
        if any(c.get("codigo") == cod and c.get("local") == local for c in self.codigos_acumulados):
            return
        self.codigos_acumulados.append({
            "id": uuid.uuid4().hex[:10],
            "codigo": cod,
            "descricao": str(descricao or "").strip().upper(),
            "local": str(local or "").strip(),
            "status": "IMPRIMIR",
            "resultado": str(resultado or "").strip(),
            "hora": datetime.datetime.now().strftime("%H:%M"),
        })
        self._salvar_json(CODIGOS_ACUMULADOS_PATH, self.codigos_acumulados)

    def remover_codigos_acumulados(self, ids: list) -> dict:
        alvo = set(str(i) for i in (ids or []))
        self.codigos_acumulados = [c for c in self.codigos_acumulados if c.get("id") not in alvo]
        self._salvar_json(CODIGOS_ACUMULADOS_PATH, self.codigos_acumulados)
        return {"ok": True, "codigos_acumulados": self.codigos_acumulados}

    def limpar_codigos_acumulados(self) -> dict:
        self.codigos_acumulados = []
        self._salvar_json(CODIGOS_ACUMULADOS_PATH, self.codigos_acumulados)
        return {"ok": True, "codigos_acumulados": self.codigos_acumulados}

    def _converter_unidade(self, cod: str, qtd: float, un_orig: str, un_dest: str) -> tuple:
        u1 = limpar_sigla_unidade(un_orig)
        u2 = limpar_sigla_unidade(un_dest)
        if u1 == u2:
            return round(qtd, 4), True

        if u1 in UNIDADES_EQUIVALENTES_UNITARIAS and u2 in UNIDADES_EQUIVALENTES_UNITARIAS:
            return round(qtd, 4), True

        adj = {
            "KG": [("G", 1000.0)],
            "G": [("KG", 0.001)],
            "LT": [("ML", 1000.0)],
            "ML": [("LT", 0.001)],
        }

        def add_edge(a: str, b: str, fator: float):
            if fator and fator > 0:
                adj.setdefault(a, []).append((b, float(fator)))
                adj.setdefault(b, []).append((a, 1.0 / float(fator)))

        unit_list = sorted(UNIDADES_EQUIVALENTES_UNITARIAS)
        for i in range(len(unit_list) - 1):
            add_edge(unit_list[i], unit_list[i + 1], 1.0)

        fator = self.catalogo.get(str(cod).strip())
        if fator:
            peso_cx = float(fator.get("peso_cx") or 0)
            peso_un = float(fator.get("peso_un") or 0)
            un_por_cx = float(fator.get("un_por_cx") or 0)

            if un_por_cx <= 0 and peso_cx > 0 and peso_un > 0:
                un_por_cx = peso_cx / peso_un
            if peso_cx <= 0 and un_por_cx > 0 and peso_un > 0:
                peso_cx = un_por_cx * peso_un
            if peso_un <= 0 and peso_cx > 0 and un_por_cx > 0:
                peso_un = peso_cx / un_por_cx

            if un_por_cx > 0:
                add_edge("CX", "UN", un_por_cx)
            if peso_cx > 0:
                add_edge("CX", "KG", peso_cx)
            if peso_un > 0:
                add_edge("UN", "KG", peso_un)

            pares = fator.get("fatores_pares") or {}
            for chave, val in pares.items():
                if "->" in chave:
                    pa, pb = chave.split("->", 1)
                    add_edge(limpar_sigla_unidade(pa), limpar_sigla_unidade(pb), float(val or 0))

        fila = deque([(u1, 1.0)])
        visitados = {u1}
        while fila:
            atual, mult = fila.popleft()
            if atual == u2:
                return round(qtd * mult, 4), True
            for prox, f in adj.get(atual, []):
                if prox not in visitados:
                    visitados.add(prox)
                    fila.append((prox, mult * f))

        return 0.0, False

    def _somar_componentes_na_unidade(self, cod: str, item_ou_ln: dict, un_destino: str) -> tuple:
        comps = item_ou_ln.get("componentes") or []
        if not comps:
            conv, ok = self._converter_unidade(cod, float(item_ou_ln.get("qtd", 0)), item_ou_ln.get("un", "UN"), un_destino)
            return conv, ok, ("" if ok else item_ou_ln.get("un", "UN"))
        total = 0.0
        for c in comps:
            conv, ok = self._converter_unidade(cod, float(c["qtd"]), c["un"], un_destino)
            if not ok:
                return 0.0, False, c["un"]
            total += conv
        return round(total, 4), True, ""

    def _formatar_sobra_celula(self, cod: str, ln: dict, un_pedida: str, sobra_na_un_pedida: float) -> str:
        comps = ln.get("componentes") or []
        if len(comps) > 1:
            un_menor = limpar_sigla_unidade(comps[-1]["un"])
            sobra_menor, ok_m = self._converter_unidade(cod, sobra_na_un_pedida, un_pedida, un_menor)
            if ok_m:
                return formatar_qtd_celula(sobra_menor, un_menor)
            return formatar_qtd_celula(sobra_na_un_pedida, un_pedida)

        un_orig = limpar_sigla_unidade(ln.get("un") or un_pedida)
        sobra_orig, ok = self._converter_unidade(cod, sobra_na_un_pedida, un_pedida, un_orig)
        if ok:
            if un_orig == "CX" and abs(sobra_orig - round(sobra_orig)) > 1e-3:
                sobra_un, ok_un = self._converter_unidade(cod, sobra_orig, "CX", "UN")
                if ok_un and abs(sobra_un - round(sobra_un)) <= 1e-2:
                    return formatar_qtd_celula(round(sobra_un), "UN")
                sobra_kg, ok_kg = self._converter_unidade(cod, sobra_orig, "CX", "KG")
                if ok_kg:
                    return formatar_qtd_celula(sobra_kg, "KG")
            return formatar_qtd_celula(sobra_orig, un_orig)
        return formatar_qtd_celula(sobra_na_un_pedida, un_pedida)

    def consultar_codigo(self, local_escolhido: str, codigo: str, registrar_se_ausente: bool = True, url_opcional: str = ""):
        cod = str(codigo or "").strip().replace(".0", "")
        if not cod:
            return {"ok": False, "erro": "Digite um código para pesquisar."}

        dados = self.carregar_linhas_local(
            local_escolhido,
            forcar_download=not os.path.exists(META_CACHE_PATH),
            url_opcional=url_opcional,
        )
        if not dados.get("ok"):
            return dados

        todos_cod = [
            i for i in dados["itens"]
            if i["codigo"] == cod and i.get("pendente_acao") not in ("EXCLUIR", "EXCLUIDA_OK")
        ]
        com_erro_leitura = [i for i in todos_cod if i.get("precisa_conferencia")]
        validos = [
            i for i in todos_cod
            if not i.get("precisa_conferencia")
            and not i.get("expirada_1mes")
            and not i.get("vencida")
            and sum(c["qtd"] for c in (i.get("componentes") or [])) > 0
        ]
        expirados_ou_vencidos = [
            i for i in todos_cod
            if not i.get("precisa_conferencia") and (i.get("expirada_1mes") or i.get("vencida"))
        ]

        validos.sort(key=lambda x: (x["data_iso"], x["validade_iso"], x["row_num"]))

        if not validos:
            if com_erro_leitura:
                detalhes_erros = " | ".join(
                    f"Linha {e['row_num']}: {e['erro_leitura']}" for e in com_erro_leitura
                )
                msg = (
                    f"⚠️ Conferência manual necessária para o código {cod}: há linha(s) na aba {dados['aba_real']} "
                    f"que o sistema não conseguiu entender ({detalhes_erros}). Verifique manualmente!"
                )
                if registrar_se_ausente:
                    self._registrar_historico(
                        regiao=dados["aba_real"],
                        codigo=cod,
                        descricao=com_erro_leitura[0]["descricao"],
                        pedido="Consulta",
                        resultado_lista="CONFERIR",
                        tipo_acao="CONFERIR",
                        detalhe=f"Conferência manual ({detalhes_erros})",
                    )
                return {
                    "ok": True,
                    "encontrado": False,
                    "requer_conferencia_manual": True,
                    "erros_identificacao": com_erro_leitura,
                    "aba_real": dados["aba_real"],
                    "mensagem": msg,
                    "linhas": [],
                    "expirados": expirados_ou_vencidos,
                    "codigos_acumulados": self.codigos_acumulados,
                    "historico_universal": self.historico_universal,
                }

            tem_vencido = any(i.get("vencida") for i in expirados_ou_vencidos)
            if tem_vencido:
                msg = f"Produto vencido na aba {dados['aba_real']} (passou da validade — não usar) — Imprimir."
            elif expirados_ou_vencidos:
                msg = f"Sobra expirada (> 30d) na aba {dados['aba_real']} — Imprimir."
            else:
                msg = f"Sem saldo válido na aba {dados['aba_real']} — Imprimir."

            if registrar_se_ausente:
                desc_exp = expirados_ou_vencidos[0]["descricao"] if expirados_ou_vencidos else ""
                self._registrar_codigo_acumulado(cod, desc_exp, dados["aba_real"], "IMPRIMIR", "")
                self._registrar_historico(
                    regiao=dados["aba_real"],
                    codigo=cod,
                    descricao=desc_exp,
                    pedido="Consulta",
                    resultado_lista="",
                    tipo_acao="IMPRIMIR",
                    detalhe=msg,
                )
            return {
                "ok": True,
                "encontrado": False,
                "requer_conferencia_manual": False,
                "erros_identificacao": [],
                "aba_real": dados["aba_real"],
                "mensagem": msg,
                "linhas": [],
                "expirados": expirados_ou_vencidos,
                "codigos_acumulados": self.codigos_acumulados,
                "historico_universal": self.historico_universal,
            }

        primeiro = validos[0]
        comps_primeiro = primeiro.get("componentes") or []
        if len(comps_primeiro) > 1:
            un_base = limpar_sigla_unidade(comps_primeiro[-1]["un"])
        else:
            un_base = limpar_sigla_unidade(primeiro["un"])

        total_na_un_base = 0.0
        for item in validos:
            conv, ok_conv, _ = self._somar_componentes_na_unidade(cod, item, un_base)
            if ok_conv:
                total_na_un_base += conv
            else:
                total_na_un_base += sum(c["qtd"] for c in (item.get("componentes") or [{"qtd": item["qtd"]}]))

        return {
            "ok": True,
            "encontrado": True,
            "aba_real": dados["aba_real"],
            "codigo": cod,
            "descricao": validos[0]["descricao"],
            "und_cadastro": validos[0]["und_cadastro"],
            "un_sugerida": un_base,
            "total_disponivel": round(total_na_un_base, 4),
            "linhas": validos,
            "erros_identificacao": com_erro_leitura,
            "fator_1707": self.catalogo.get(cod),
            "codigos_acumulados": self.codigos_acumulados,
            "historico_universal": self.historico_universal,
        }

    def baixar_quantidade_codigo(self, local_escolhido: str, codigo: str, qtd_precisa_raw, un_precisa: str, url_opcional: str = ""):
        cod = str(codigo or "").strip().replace(".0", "")
        qtd_precisa, un_pedida, erro_qtd = parse_entrada_lote(str(qtd_precisa_raw or ""), un_precisa, un_precisa)

        if not cod or erro_qtd or qtd_precisa <= 0:
            return {"ok": False, "erro": erro_qtd or "Informe o código e uma quantidade maior que zero."}

        consulta = self.consultar_codigo(local_escolhido, cod, registrar_se_ausente=False, url_opcional=url_opcional)
        if not consulta.get("ok"):
            return consulta

        pedido_fmt = f"{formatar_num_br(qtd_precisa)} {un_pedida}"

        if not consulta.get("encontrado"):
            if consulta.get("requer_conferencia_manual"):
                self._registrar_historico(
                    regiao=consulta["aba_real"],
                    codigo=cod,
                    descricao="",
                    pedido=pedido_fmt,
                    resultado_lista="CONFERIR",
                    tipo_acao="CONFERIR",
                    detalhe=consulta["mensagem"],
                )
                return {
                    "ok": True,
                    "suficiente": False,
                    "requer_conferencia_manual": True,
                    "mensagem": consulta["mensagem"],
                    "codigos_acumulados": self.codigos_acumulados,
                    "historico_universal": self.historico_universal,
                }
            self._registrar_codigo_acumulado(cod, "", consulta["aba_real"], "IMPRIMIR", "")
            self._registrar_historico(
                regiao=consulta["aba_real"],
                codigo=cod,
                descricao="",
                pedido=pedido_fmt,
                resultado_lista="",
                tipo_acao="IMPRIMIR",
                detalhe=consulta["mensagem"],
            )
            return {
                "ok": True,
                "suficiente": False,
                "mensagem": consulta["mensagem"],
                "codigos_acumulados": self.codigos_acumulados,
                "historico_universal": self.historico_universal,
            }

        linhas = consulta["linhas"]
        erros_ident = consulta.get("erros_identificacao", [])
        aba_real = consulta["aba_real"]
        desc_prod = consulta.get("descricao", "")
        cols = self._ultimo_mapa_cols
        linhas_brutas = self._ler_linhas_brutas_aba(aba_real)

        linhas_convertidas = []
        total_disp = 0.0
        for ln in linhas:
            qtd_conv, ok_conv, un_falha = self._somar_componentes_na_unidade(cod, ln, un_pedida)
            if not ok_conv:
                un_orig_sigla = un_falha or ln["un"]
                detalhe_conv = f"Falta conversão no Catálogo 1707 ({un_orig_sigla} ↔ {un_pedida})"
                self._registrar_historico(
                    regiao=aba_real,
                    codigo=cod,
                    descricao=desc_prod,
                    pedido=pedido_fmt,
                    resultado_lista="CONFERIR",
                    tipo_acao="CATALOGO",
                    detalhe=detalhe_conv,
                )
                return {
                    "ok": False,
                    "precisa_conversao": True,
                    "codigo": cod,
                    "descricao": desc_prod,
                    "un_origem": ln["qtd_texto"],
                    "un_destino": un_pedida,
                    "un_orig_sigla": un_orig_sigla,
                    "un_dest_sigla": un_pedida,
                    "codigos_acumulados": self.codigos_acumulados,
                    "historico_universal": self.historico_universal,
                    "erro": f"Conversão não cadastrada para o código {cod}: planilha está em '{ln['qtd_texto']}' e você pediu em '{un_pedida}'.",
                }
            linhas_convertidas.append({**ln, "qtd_na_un_pedida": qtd_conv})
            total_disp += qtd_conv

        if qtd_precisa > total_disp + 1e-6:
            if erros_ident:
                detalhes = " | ".join(f"L{e['row_num']}: {e['erro_leitura']}" for e in erros_ident)
                msg_conf = f"Saldo legível insuficiente ({formatar_num_br(total_disp)} {un_pedida}), mas há erro de leitura ({detalhes}) — Conferir manual."
                self._registrar_historico(
                    regiao=aba_real,
                    codigo=cod,
                    descricao=desc_prod,
                    pedido=pedido_fmt,
                    resultado_lista="CONFERIR",
                    tipo_acao="CONFERIR",
                    detalhe=msg_conf,
                )
                return {
                    "ok": True,
                    "suficiente": False,
                    "requer_conferencia_manual": True,
                    "mensagem": msg_conf,
                    "codigos_acumulados": self.codigos_acumulados,
                    "historico_universal": self.historico_universal,
                }
            msg_insuf = f"Insuficiente (disponível: {formatar_num_br(total_disp)} {un_pedida}) — Imprimir."
            self._registrar_codigo_acumulado(cod, desc_prod, aba_real, "IMPRIMIR", "")
            self._registrar_historico(
                regiao=aba_real,
                codigo=cod,
                descricao=desc_prod,
                pedido=pedido_fmt,
                resultado_lista="",
                tipo_acao="IMPRIMIR",
                detalhe=msg_insuf,
            )
            return {
                "ok": True,
                "suficiente": False,
                "mensagem": msg_insuf,
                "codigos_acumulados": self.codigos_acumulados,
                "historico_universal": self.historico_universal,
            }

        restante_necessario = qtd_precisa
        consumidas = []
        qtd_apagadas = 0
        qtd_atualizadas = 0
        linhas_afetadas_info = []

        for ln in linhas_convertidas:
            if restante_necessario <= 1e-6:
                break

            disp_linha = ln["qtd_na_un_pedida"]
            consumidas.append(ln)

            if disp_linha <= restante_necessario + 1e-6:
                iguais = [
                    x for x in linhas_brutas
                    if x["codigo"] == ln["codigo"]
                    and quantidades_equivalentes(x["qtd_raw"], ln["qtd_original"], ln["und_cadastro"])
                    and x["data"] == ln["data"]
                    and x["validade"] == ln["validade"]
                ]
                self._registrar_pendencia(
                    aba_real=aba_real,
                    tipo="EXCLUIR",
                    row_num=ln["row_num"],
                    celula=f"Linha {ln['row_num']}",
                    codigo=ln["codigo"],
                    descricao=ln["descricao"],
                    antes=ln["qtd_original"],
                    depois="EXCLUIR LINHA",
                    novo_valor_copiar="",
                    extra={
                        "und_cadastro": ln["und_cadastro"],
                        "data_orig": ln["data"],
                        "validade_orig": ln["validade"],
                        "contagem_antes": max(1, len(iguais)),
                    },
                )
                qtd_apagadas += 1
                linhas_afetadas_info.append(f"L{ln['row_num']} excluir")
                restante_necessario = round(restante_necessario - disp_linha, 4)
            else:
                sobra_na_un_pedida = round(disp_linha - restante_necessario, 4)
                restante_necessario = 0.0
                valor_celula_e = self._formatar_sobra_celula(cod, ln, un_pedida, sobra_na_un_pedida)
                cel_ref = f"{col_letra(cols['qtd'])}{ln['row_num']}"
                self._registrar_pendencia(
                    aba_real=aba_real,
                    tipo="EDITAR",
                    row_num=ln["row_num"],
                    celula=f"{cel_ref} (Linha {ln['row_num']})",
                    codigo=ln["codigo"],
                    descricao=ln["descricao"],
                    antes=ln["qtd_original"],
                    depois=valor_celula_e,
                    novo_valor_copiar=valor_celula_e,
                    extra={"und_cadastro": ln["und_cadastro"]},
                )
                qtd_atualizadas += 1
                linhas_afetadas_info.append(f"L{ln['row_num']} → {valor_celula_e}")

        validades_consumidas = [
            c for c in consumidas if c["validade"] and c["validade_iso"] != "9999-12-31"
        ]
        tem_avaria = any(RE_TAG_AVARIA.search(normalizar_texto(c["avaria"])) for c in consumidas)

        if validades_consumidas:
            validades_consumidas.sort(key=lambda x: x["validade_iso"])
            resultado_lista = validades_consumidas[0]["validade"]
        elif tem_avaria:
            resultado_lista = "AVARIA"
        else:
            resultado_lista = "OK"

        if qtd_apagadas > 0 and qtd_atualizadas > 0:
            tipo_acao_hist = "EXCLUIR_E_EDITAR"
        elif qtd_apagadas > 0:
            tipo_acao_hist = "EXCLUIR"
        else:
            tipo_acao_hist = "EDITAR"

        detalhe_hist = f"Abatido ({', '.join(linhas_afetadas_info)})"
        self._registrar_historico(
            regiao=aba_real,
            codigo=cod,
            descricao=desc_prod,
            pedido=pedido_fmt,
            resultado_lista=resultado_lista,
            tipo_acao=tipo_acao_hist,
            detalhe=detalhe_hist,
        )

        return {
            "ok": True,
            "suficiente": True,
            "resultado_lista": resultado_lista,
            "linhas_apagadas": qtd_apagadas,
            "linhas_atualizadas": qtd_atualizadas,
            "pendencias": self.alteracoes_pendentes.get(aba_real, []),
            "pendencias_globais": self._listar_todas_pendencias(),
            "total_pendencias": self._total_pendencias_abertas(),
            "codigos_acumulados": self.codigos_acumulados,
            "historico_universal": self.historico_universal,
            "mensagem": f"Abatido! Alteração anotada para {aba_real} ({', '.join(linhas_afetadas_info)}).",
        }

    def baixar_lote_codigos(self, local_escolhido: str, itens_lote: list, un_padrao: str = "AUTO", url_opcional: str = ""):
        if not itens_lote:
            return {"ok": False, "erro": "Adicione pelo menos um código e quantidade."}

        dados = self.carregar_linhas_local(
            local_escolhido,
            forcar_download=not os.path.exists(META_CACHE_PATH),
            url_opcional=url_opcional,
        )
        if not dados.get("ok"):
            return dados

        aba_real = dados["aba_real"]
        cols = self._ultimo_mapa_cols
        linhas_brutas = self._ler_linhas_brutas_aba(aba_real)

        linhas_virtuais = []
        linhas_com_erro_por_cod = {}
        linhas_expiradas_por_cod = {}

        for item in dados["itens"]:
            if item.get("pendente_acao") in ("EXCLUIR", "EXCLUIDA_OK"):
                continue
            if item.get("precisa_conferencia"):
                linhas_com_erro_por_cod.setdefault(item["codigo"], []).append(item)
                continue
            if item.get("vencida") or item.get("expirada_1mes"):
                linhas_expiradas_por_cod.setdefault(item["codigo"], []).append(item)
                continue
            if sum(c["qtd"] for c in (item.get("componentes") or [])) > 0:
                linhas_virtuais.append({
                    **item,
                    "componentes": [dict(c) for c in (item.get("componentes") or [])],
                    "modificada": False,
                    "apagada": False,
                    "texto_final": item["qtd_texto"],
                })
        linhas_virtuais.sort(key=lambda x: (x["data_iso"], x["validade_iso"], x["row_num"]))

        resultados = []
        acumulados_pendentes = []
        historico_pendentes = []
        conversoes_pendentes = []
        conversoes_vistas = set()
        un_padrao_norm = normalizar_texto(un_padrao)

        for idx, entry in enumerate(itens_lote, start=1):
            ordem_item = int(entry.get("ordem") or idx)
            cod = str(entry.get("codigo", "")).strip().replace(".0", "")
            qtd_txt_raw = str(entry.get("qtd", "")).strip()

            if not cod:
                det_sem_cod = "Linha sem código — Conferir manual."
                resultados.append({
                    "ordem": ordem_item,
                    "codigo": "—",
                    "descricao": "—",
                    "qtd_raw": qtd_txt_raw,
                    "qtd_pedida_texto": qtd_txt_raw or "0",
                    "status_tipo": "CONFERIR",
                    "suficiente": False,
                    "resultado_lista": "CONFERIR",
                    "detalhe": det_sem_cod,
                })
                continue

            candidatas = [
                ln for ln in linhas_virtuais
                if ln["codigo"] == cod and not ln["apagada"] and sum(c["qtd"] for c in ln["componentes"]) > 1e-6
            ]
            erros_plan_cod = linhas_com_erro_por_cod.get(cod, [])
            expiradas_plan_cod = linhas_expiradas_por_cod.get(cod, [])
            desc_prod = (
                candidatas[0]["descricao"]
                if candidatas
                else (
                    erros_plan_cod[0]["descricao"]
                    if erros_plan_cod
                    else (expiradas_plan_cod[0]["descricao"] if expiradas_plan_cod else "Não encontrado")
                )
            )

            un_sugerida_plan = "UN"
            if candidatas:
                comps0 = candidatas[0]["componentes"]
                un_sugerida_plan = comps0[-1]["un"] if len(comps0) > 1 else candidatas[0]["un"]

            qtd_precisa, un_pedida, erro_input = parse_entrada_lote(qtd_txt_raw, un_padrao_norm, un_sugerida_plan)
            if erro_input:
                det_err_in = f"Erro na leitura do pedido ({erro_input}) — Conferir manual."
                resultados.append({
                    "ordem": ordem_item,
                    "codigo": cod,
                    "descricao": desc_prod,
                    "qtd_raw": qtd_txt_raw,
                    "qtd_pedida_texto": qtd_txt_raw or "—",
                    "status_tipo": "CONFERIR",
                    "suficiente": False,
                    "resultado_lista": "CONFERIR",
                    "detalhe": det_err_in,
                })
                historico_pendentes.append((aba_real, cod, desc_prod, qtd_txt_raw or "—", "CONFERIR", "CONFERIR", det_err_in))
                continue

            qtd_pedida_fmt = f"{formatar_num_br(qtd_precisa)} {un_pedida}"

            if not candidatas:
                if erros_plan_cod:
                    motivo_err = " | ".join(f"L{e['row_num']}: {e['erro_leitura']}" for e in erros_plan_cod)
                    det_err_pl = f"Erro de leitura na planilha ({motivo_err}) — Conferir manual."
                    resultados.append({
                        "ordem": ordem_item,
                        "codigo": cod,
                        "descricao": desc_prod,
                        "qtd_raw": qtd_txt_raw,
                        "qtd_pedida_texto": qtd_pedida_fmt,
                        "status_tipo": "CONFERIR",
                        "suficiente": False,
                        "resultado_lista": "CONFERIR",
                        "detalhe": det_err_pl,
                    })
                    historico_pendentes.append((aba_real, cod, desc_prod, qtd_pedida_fmt, "CONFERIR", "CONFERIR", det_err_pl))
                elif expiradas_plan_cod:
                    tem_venc = any(x.get("vencida") for x in expiradas_plan_cod)
                    motivo_exp = (
                        f"Produto vencido na aba {aba_real} (passou da validade — não usar) — Imprimir."
                        if tem_venc
                        else f"Sobra expirada (> 30d) na aba {aba_real} — Imprimir."
                    )
                    resultados.append({
                        "ordem": ordem_item,
                        "codigo": cod,
                        "descricao": desc_prod,
                        "qtd_raw": qtd_txt_raw,
                        "qtd_pedida_texto": qtd_pedida_fmt,
                        "status_tipo": "IMPRIMIR",
                        "suficiente": False,
                        "resultado_lista": "",
                        "detalhe": motivo_exp,
                    })
                    acumulados_pendentes.append((cod, desc_prod, aba_real, "IMPRIMIR", ""))
                    historico_pendentes.append((aba_real, cod, desc_prod, qtd_pedida_fmt, "", "IMPRIMIR", motivo_exp))
                else:
                    motivo_sem = f"Sem saldo válido na aba {aba_real} — Imprimir."
                    resultados.append({
                        "ordem": ordem_item,
                        "codigo": cod,
                        "descricao": desc_prod,
                        "qtd_raw": qtd_txt_raw,
                        "qtd_pedida_texto": qtd_pedida_fmt,
                        "status_tipo": "IMPRIMIR",
                        "suficiente": False,
                        "resultado_lista": "",
                        "detalhe": motivo_sem,
                    })
                    acumulados_pendentes.append((cod, "", aba_real, "IMPRIMIR", ""))
                    historico_pendentes.append((aba_real, cod, "", qtd_pedida_fmt, "", "IMPRIMIR", motivo_sem))
                continue

            linhas_convertidas = []
            total_disp = 0.0
            falta_conversao_info = None

            for ln in candidatas:
                qtd_conv, ok_conv, un_falha = self._somar_componentes_na_unidade(cod, ln, un_pedida)
                if not ok_conv:
                    un_orig_sigla = un_falha or ln["un"]
                    falta_conversao_info = {
                        "codigo": cod,
                        "descricao": desc_prod if desc_prod != "Não encontrado" else "",
                        "un_origem": ln["texto_final"],
                        "un_destino": un_pedida,
                        "un_orig_sigla": un_orig_sigla,
                        "un_dest_sigla": un_pedida,
                        "item_ordem": ordem_item,
                    }
                    break
                linhas_convertidas.append((ln, qtd_conv))
                total_disp += qtd_conv

            if falta_conversao_info:
                motivo_conv = f"Falta conversão no Catálogo 1707 ({falta_conversao_info['un_orig_sigla']} ↔ {un_pedida})"
                resultados.append({
                    "ordem": ordem_item,
                    "codigo": cod,
                    "descricao": desc_prod,
                    "qtd_raw": qtd_txt_raw,
                    "qtd_pedida_texto": qtd_pedida_fmt,
                    "status_tipo": "CONFERIR",
                    "precisa_conversao": True,
                    "un_origem": falta_conversao_info["un_origem"],
                    "un_destino": un_pedida,
                    "un_orig_sigla": falta_conversao_info["un_orig_sigla"],
                    "un_dest_sigla": un_pedida,
                    "suficiente": False,
                    "resultado_lista": "CONFERIR",
                    "detalhe": f"{motivo_conv} — Aguardando conversão.",
                })
                historico_pendentes.append((aba_real, cod, desc_prod, qtd_pedida_fmt, "CONFERIR", "CATALOGO", motivo_conv))
                if cod not in conversoes_vistas:
                    conversoes_vistas.add(cod)
                    conversoes_pendentes.append(falta_conversao_info)
                continue

            if qtd_precisa > total_disp + 1e-6:
                if erros_plan_cod:
                    motivo_err = " | ".join(f"L{e['row_num']}: {e['erro_leitura']}" for e in erros_plan_cod)
                    det_ins_err = f"Saldo legível insuficiente ({formatar_num_br(total_disp)} {un_pedida}), mas há erro de leitura ({motivo_err}) — Conferir manual."
                    resultados.append({
                        "ordem": ordem_item,
                        "codigo": cod,
                        "descricao": desc_prod,
                        "qtd_raw": qtd_txt_raw,
                        "qtd_pedida_texto": qtd_pedida_fmt,
                        "status_tipo": "CONFERIR",
                        "suficiente": False,
                        "resultado_lista": "CONFERIR",
                        "detalhe": det_ins_err,
                    })
                    historico_pendentes.append((aba_real, cod, desc_prod, qtd_pedida_fmt, "CONFERIR", "CONFERIR", det_ins_err))
                else:
                    det_ins = f"Insuficiente (disponível: {formatar_num_br(total_disp)} {un_pedida}) — Imprimir."
                    resultados.append({
                        "ordem": ordem_item,
                        "codigo": cod,
                        "descricao": desc_prod,
                        "qtd_raw": qtd_txt_raw,
                        "qtd_pedida_texto": qtd_pedida_fmt,
                        "status_tipo": "IMPRIMIR",
                        "suficiente": False,
                        "resultado_lista": "",
                        "detalhe": det_ins,
                    })
                    acumulados_pendentes.append((cod, desc_prod, aba_real, "IMPRIMIR", ""))
                    historico_pendentes.append((aba_real, cod, desc_prod, qtd_pedida_fmt, "", "IMPRIMIR", det_ins))
                continue

            restante_necessario = qtd_precisa
            consumidas = []
            linhas_afetadas_info = []
            teve_exclusao = False
            teve_edicao = False

            for ln, disp_linha in linhas_convertidas:
                if restante_necessario <= 1e-6:
                    break
                consumidas.append(ln)

                if disp_linha <= restante_necessario + 1e-6:
                    ln["componentes"] = []
                    ln["qtd"] = 0.0
                    ln["apagada"] = True
                    teve_exclusao = True
                    linhas_afetadas_info.append(f"L{ln['row_num']} excluir")
                    restante_necessario = round(restante_necessario - disp_linha, 4)
                else:
                    sobra_na_un_pedida = round(disp_linha - restante_necessario, 4)
                    restante_necessario = 0.0
                    novo_texto = self._formatar_sobra_celula(cod, ln, un_pedida, sobra_na_un_pedida)
                    reparsed = parse_celula_quantidade(novo_texto, ln["und_cadastro"])
                    ln["componentes"] = reparsed["componentes"]
                    ln["qtd"] = reparsed["componentes"][0]["qtd"] if reparsed["componentes"] else 0.0
                    ln["un"] = reparsed["componentes"][0]["un"] if reparsed["componentes"] else un_pedida
                    ln["texto_final"] = novo_texto
                    ln["modificada"] = True
                    teve_edicao = True
                    linhas_afetadas_info.append(f"L{ln['row_num']} → {novo_texto}")

            validades_consumidas = [
                c for c in consumidas if c["validade"] and c["validade_iso"] != "9999-12-31"
            ]
            tem_avaria = any(RE_TAG_AVARIA.search(normalizar_texto(c["avaria"])) for c in consumidas)

            if validades_consumidas:
                validades_consumidas.sort(key=lambda x: x["validade_iso"])
                resultado_lista = validades_consumidas[0]["validade"]
            elif tem_avaria:
                resultado_lista = "AVARIA"
            else:
                resultado_lista = "OK"

            if teve_exclusao and teve_edicao:
                tipo_acao_hist = "EXCLUIR_E_EDITAR"
            elif teve_exclusao:
                tipo_acao_hist = "EXCLUIR"
            else:
                tipo_acao_hist = "EDITAR"

            detalhe_ab = f"Abatido ({', '.join(linhas_afetadas_info)})"
            resultados.append({
                "ordem": ordem_item,
                "codigo": cod,
                "descricao": desc_prod,
                "qtd_raw": qtd_txt_raw,
                "qtd_pedida_texto": qtd_pedida_fmt,
                "status_tipo": "ABATIDO",
                "suficiente": True,
                "resultado_lista": resultado_lista,
                "detalhe": detalhe_ab,
            })
            historico_pendentes.append((aba_real, cod, desc_prod, qtd_pedida_fmt, resultado_lista, tipo_acao_hist, detalhe_ab))

        total_baixados = sum(1 for r in resultados if r.get("status_tipo") == "ABATIDO")
        total_conferir = sum(1 for r in resultados if r.get("status_tipo") == "CONFERIR")
        total_imprimir = sum(1 for r in resultados if r.get("status_tipo") == "IMPRIMIR")

        # Só grava nas listas definitivas (Imprimir, Atualizar no Excel e Histórico)
        # quando todas as conversões pendentes desta lista forem resolvidas.
        if conversoes_pendentes:
            return {
                "ok": True,
                "aguardando_conversao": True,
                "aba_real": aba_real,
                "resultados": resultados,
                "conversoes_pendentes": conversoes_pendentes,
                "total_baixados": total_baixados,
                "total_imprimir": total_imprimir,
                "total_conferir": total_conferir,
                "linhas_apagadas": 0,
                "linhas_atualizadas": 0,
                "pendencias": self.alteracoes_pendentes.get(aba_real, []),
                "pendencias_globais": self._listar_todas_pendencias(),
                "total_pendencias": self._total_pendencias_abertas(),
                "codigos_acumulados": self.codigos_acumulados,
                "historico_universal": self.historico_universal,
            }

        qtd_apagadas = 0
        qtd_atualizadas = 0
        for ln in linhas_virtuais:
            if ln["apagada"]:
                iguais = [
                    x for x in linhas_brutas
                    if x["codigo"] == ln["codigo"]
                    and quantidades_equivalentes(x["qtd_raw"], ln["qtd_original"], ln["und_cadastro"])
                    and x["data"] == ln["data"]
                    and x["validade"] == ln["validade"]
                ]
                self._registrar_pendencia(
                    aba_real=aba_real,
                    tipo="EXCLUIR",
                    row_num=ln["row_num"],
                    celula=f"Linha {ln['row_num']}",
                    codigo=ln["codigo"],
                    descricao=ln["descricao"],
                    antes=ln["qtd_original"],
                    depois="EXCLUIR LINHA",
                    novo_valor_copiar="",
                    extra={
                        "und_cadastro": ln["und_cadastro"],
                        "data_orig": ln["data"],
                        "validade_orig": ln["validade"],
                        "contagem_antes": max(1, len(iguais)),
                    },
                )
                qtd_apagadas += 1
            elif ln["modificada"] and sum(c["qtd"] for c in ln["componentes"]) > 1e-6:
                cel_ref = f"{col_letra(cols['qtd'])}{ln['row_num']}"
                self._registrar_pendencia(
                    aba_real=aba_real,
                    tipo="EDITAR",
                    row_num=ln["row_num"],
                    celula=f"{cel_ref} (Linha {ln['row_num']})",
                    codigo=ln["codigo"],
                    descricao=ln["descricao"],
                    antes=ln["qtd_original"],
                    depois=ln["texto_final"],
                    novo_valor_copiar=ln["texto_final"],
                    extra={"und_cadastro": ln["und_cadastro"]},
                )
                qtd_atualizadas += 1

        for ac in acumulados_pendentes:
            self._registrar_codigo_acumulado(*ac)

        for h in historico_pendentes:
            self._registrar_historico(*h)

        return {
            "ok": True,
            "aguardando_conversao": False,
            "aba_real": aba_real,
            "resultados": resultados,
            "conversoes_pendentes": conversoes_pendentes,
            "total_baixados": total_baixados,
            "total_imprimir": total_imprimir,
            "total_conferir": total_conferir,
            "linhas_apagadas": qtd_apagadas,
            "linhas_atualizadas": qtd_atualizadas,
            "pendencias": self.alteracoes_pendentes.get(aba_real, []),
            "pendencias_globais": self._listar_todas_pendencias(),
            "total_pendencias": self._total_pendencias_abertas(),
            "codigos_acumulados": self.codigos_acumulados,
            "historico_universal": self.historico_universal,
        }

    def salvar_item_catalogo(self, dados: dict):
        cod = str(dados.get("codigo", "")).strip()
        cod_orig = str(dados.get("codigo_original", "")).strip()
        if not cod:
            return {"ok": False, "erro": "Informe o código do produto."}

        peso_cx = parse_numero(dados.get("peso_cx", 0))
        peso_un = parse_numero(dados.get("peso_un", 0))
        un_por_cx = parse_numero(dados.get("un_por_cx", 0))

        par_de = limpar_sigla_unidade(dados.get("par_un_de", ""), "")
        par_para = limpar_sigla_unidade(dados.get("par_un_para", ""), "")
        par_fator = parse_numero(dados.get("par_fator", 0))

        existente = self.catalogo.get(cod_orig or cod) or self.catalogo.get(cod) or {}
        fatores_pares = dict(existente.get("fatores_pares") or {})

        if par_de and par_para and par_de != par_para and par_fator > 0:
            fatores_pares[f"{par_de}->{par_para}"] = round(par_fator, 6)
            if par_de == "CX" and par_para in UNIDADES_EQUIVALENTES_UNITARIAS and un_por_cx <= 0:
                un_por_cx = round(par_fator, 4)
            elif par_de in UNIDADES_EQUIVALENTES_UNITARIAS and par_para == "CX" and un_por_cx <= 0:
                un_por_cx = round(1.0 / par_fator, 4)

        if peso_cx <= 0 and peso_un <= 0 and un_por_cx <= 0 and not fatores_pares:
            return {
                "ok": False,
                "erro": "Preencha o fator de equivalência (ex: 1 FD = 12 UN) ou Peso 1 CX / Peso 1 UN / UN por CX.",
            }

        if un_por_cx <= 0 and peso_cx > 0 and peso_un > 0:
            un_por_cx = round(peso_cx / peso_un, 4)
        elif peso_cx <= 0 and un_por_cx > 0 and peso_un > 0:
            peso_cx = round(un_por_cx * peso_un, 4)

        if par_de and par_para and par_de != par_para and par_fator <= 0:
            if un_por_cx > 0 and par_de not in ("CX", "KG") and par_para in UNIDADES_EQUIVALENTES_UNITARIAS:
                fatores_pares[f"{par_de}->{par_para}"] = round(un_por_cx, 6)
            elif un_por_cx > 0 and par_para not in ("CX", "KG") and par_de in UNIDADES_EQUIVALENTES_UNITARIAS:
                fatores_pares[f"{par_para}->{par_de}"] = round(un_por_cx, 6)

        if cod_orig and cod_orig != cod and cod_orig in self.catalogo:
            del self.catalogo[cod_orig]

        desc_nova = str(dados.get("descricao", "")).strip().upper() or existente.get("descricao", "")

        self.catalogo[cod] = {
            "codigo": cod,
            "descricao": desc_nova,
            "peso_cx": peso_cx,
            "peso_un": peso_un,
            "un_por_cx": un_por_cx,
            "fatores_pares": fatores_pares,
        }
        self._salvar_json(CATALOGO_PATH, self.catalogo)
        return {"ok": True, "catalogo": self.catalogo}

    def remover_item_catalogo(self, cod: str):
        if cod in self.catalogo:
            del self.catalogo[cod]
            self._salvar_json(CATALOGO_PATH, self.catalogo)
        return {"ok": True, "catalogo": self.catalogo}


service = GestorSobrasService()


class RequestHandler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        hora = datetime.datetime.now().strftime("%H:%M:%S")
        print(f"[{hora}] {format % args}", flush=True)

    def _enviar_json(self, dados: dict, status: int = 200):
        payload = json.dumps(dados, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(payload)))
        self.end_headers()
        self.wfile.write(payload)

    def _enviar_arquivo(self, caminho: str, content_type: str):
        if not os.path.exists(caminho):
            self.send_error(404)
            return
        with open(caminho, "rb") as f:
            conteudo = f.read()
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(conteudo)))
        self.send_header("Cache-Control", "no-store, no-cache, must-revalidate, max-age=0")
        self.send_header("Pragma", "no-cache")
        self.send_header("Expires", "0")
        self.end_headers()
        self.wfile.write(conteudo)

    def do_GET(self):
        try:
            parsed = urlparse(self.path)
            if parsed.path in ("/", "/index.html"):
                self._enviar_arquivo(HTML_PATH, "text/html; charset=utf-8")
            elif parsed.path == "/styles.css":
                self._enviar_arquivo(CSS_PATH, "text/css; charset=utf-8")
            elif parsed.path == "/api/config":
                self._enviar_json(service.obter_config())
            elif parsed.path == "/api/estado_rapido":
                qs = parse_qs(parsed.query)
                local = (qs.get("local") or [""])[0]
                self._enviar_json(service.obter_estado_rapido(local))
            else:
                self.send_error(404)
        except Exception as e:
            self._enviar_json({"ok": False, "erro": f"Erro interno: {e}"})

    def do_POST(self):
        try:
            parsed = urlparse(self.path)
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length).decode("utf-8") or "{}")
            url_body = body.get("url", "")

            if parsed.path == "/api/conectar":
                self._enviar_json(service.conectar_planilha(url_body))
            elif parsed.path == "/api/listar":
                self._enviar_json(service.carregar_linhas_local(body.get("local", ""), body.get("forcar", False), url_body))
            elif parsed.path == "/api/consultar":
                self._enviar_json(service.consultar_codigo(body.get("local", ""), body.get("codigo", ""), url_opcional=url_body))
            elif parsed.path == "/api/baixar":
                self._enviar_json(
                    service.baixar_quantidade_codigo(
                        body.get("local", ""),
                        body.get("codigo", ""),
                        body.get("qtd", 0),
                        body.get("un", "UN"),
                        url_opcional=url_body,
                    )
                )
            elif parsed.path == "/api/baixar_lote":
                self._enviar_json(
                    service.baixar_lote_codigos(
                        body.get("local", ""),
                        body.get("itens", []),
                        body.get("un_padrao", "AUTO"),
                        url_opcional=url_body,
                    )
                )
            elif parsed.path == "/api/pendencias/toggle":
                self._enviar_json(service.toggle_pendencia(body.get("local", ""), body.get("id", ""), body.get("regiao", "")))
            elif parsed.path == "/api/pendencias/limpar":
                self._enviar_json(service.limpar_pendencias(body.get("local", "")))
            elif parsed.path == "/api/codigos_acumulados/remover":
                self._enviar_json(service.remover_codigos_acumulados(body.get("ids", [])))
            elif parsed.path == "/api/codigos_acumulados/limpar":
                self._enviar_json(service.limpar_codigos_acumulados())
            elif parsed.path == "/api/historico/limpar":
                self._enviar_json(service.limpar_historico_universal())
            elif parsed.path == "/api/catalogo/salvar":
                self._enviar_json(service.salvar_item_catalogo(body))
            elif parsed.path == "/api/catalogo/remover":
                self._enviar_json(service.remover_item_catalogo(body.get("codigo", "")))
            elif parsed.path == "/api/log_erro":
                print(f"\n[ERRO NAVEGADOR - {body.get('origem', 'JS')}] {body.get('mensagem', '')}", flush=True)
                if body.get("stack"):
                    print(body.get("stack"), flush=True)
                self._enviar_json({"ok": True})
            else:
                self.send_error(404)
        except Exception as e:
            traceback.print_exc()
            self._enviar_json({"ok": False, "erro": f"Erro interno: {e}"})


class ReusableThreadingHTTPServer(ThreadingHTTPServer):
    allow_reuse_address = True


if __name__ == "__main__":
    threading.Thread(target=service.loop_monitoramento_planilha, daemon=True).start()
    url_local = f"http://127.0.0.1:{PORTA}"
    server = ReusableThreadingHTTPServer(("127.0.0.1", PORTA), RequestHandler)
    print(f"Servidor rodando em {url_local} — Pressione Ctrl+C para encerrar.")
    threading.Timer(0.8, lambda: webbrowser.open(url_local)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        server.shutdown()