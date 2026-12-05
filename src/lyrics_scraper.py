"""Buscador automático de letras utilizando Requests e Beautiful Soup 4."""

from __future__ import annotations

import json
import re
import time
import unicodedata
from difflib import SequenceMatcher
from typing import Dict, List, Optional, Tuple
from urllib.parse import quote_plus

import requests
from bs4 import BeautifulSoup

from .models import ResultadoBuscaLetra


DEFAULT_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:128.0) "
        "Gecko/20100101 Firefox/128.0"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "pt-BR,pt;q=0.9,en;q=0.5",
}

_REGEX_TAGS_PERFORMANCE = re.compile(
    r"\s*[\(\[]\s*(?:"
    r"ao\s+vivo|live|ac[uú]stico|acoustic|clipe\s+oficial|official\s+video|"
    r"v[ií]deo\s+oficial|lyric\s+video|playback|instrumental|remaster(?:izado)?|"
    r"studio|est[uú]dio|vers[aã]o\s+[^)\]]+|part\.?\s+[^)\]]+|feat\.?\s+[^)\]]+|"
    r"ft\.?\s+[^)\]]+"
    r")\s*[\)\]]",
    re.IGNORECASE,
)

_REGEX_QUALQUER_PARENTESES = re.compile(r"\s*[\(\[][^\)\]]*[\)\]]")
_REGEX_SUFIXO_CANTOR = re.compile(
    r"\s*(?:-|–|—)\s*(?:ao\s+vivo|live|ac[uú]stico|oficial)\s*$",
    re.IGNORECASE,
)
_REGEX_TIMESTAMP_LRC = re.compile(r"^\s*\[\d{1,2}:\d{2}(?:\.\d{1,3})?\]\s*")
_REGEX_SECAO_GENIUS = re.compile(r"^\s*\[[^\]]{1,80}\]\s*$")


def remover_acentos(texto: str) -> str:
    nfkd = unicodedata.normalize("NFKD", texto)
    return "".join(c for c in nfkd if not unicodedata.combining(c))


def normalizar_texto_entrada(texto: str) -> str:
    """Normaliza Unicode para NFC, corrige apóstrofos soltos e espaços extras."""
    if not texto:
        return ""
    s = unicodedata.normalize("NFC", texto)
    s = s.replace("´", "'").replace("`", "'").replace("’", "'").replace("‘", "'")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def limpar_titulo_para_busca(titulo: str) -> str:
    """Remove sufixos de gravação como (Ao Vivo), (Acústico), (Part. ...) para melhorar a busca."""
    s = normalizar_texto_entrada(titulo)
    s = _REGEX_TAGS_PERFORMANCE.sub("", s)
    s = re.sub(r"^_+", "", s)
    s = re.sub(r"\s+", " ", s).strip(" -")
    return s


def limpar_cantor_para_busca(cantor: str) -> str:
    """Remove sufixos como '(Part. ...)' ou '- Ao Vivo' do nome do cantor."""
    s = normalizar_texto_entrada(cantor)
    s = _REGEX_TAGS_PERFORMANCE.sub("", s)
    s = _REGEX_SUFIXO_CANTOR.sub("", s)
    s = re.sub(r"\s+", " ", s).strip(" -")
    return s


def gerar_variantes_ortograficas(titulo: str) -> List[str]:
    """Gera variações corretivas para erros ortográficos comuns em português/gospel."""
    base = limpar_titulo_para_busca(titulo)
    if not base:
        return []
    variantes: List[str] = []

    def _add(v: str) -> None:
        v = re.sub(r"\s+", " ", v).strip()
        if v and v.lower() != base.lower() and v not in variantes:
            variantes.append(v)

    # Erros comuns: excência/escência -> essência, chanche -> chance, ouso -> ouço, dey -> dei
    corrigido = base
    substituicoes = [
        (r"\be[sx]c[eê]ncia\b", "Essência"),
        (r"\bchanche\b", "Chance"),
        (r"\bouso\b", "Ouço"),
        (r"\bdey\b", "Dei"),
        (r"\bpr[aá]\b", "Pra"),
        (r"\btocar\s+em\s+mim\b", "Toca em Mim"),
    ]
    for padrao, rep in substituicoes:
        corrigido = re.sub(padrao, rep, corrigido, flags=re.IGNORECASE)
    _add(corrigido)

    # Troca genérica de sc/xc antes de e/i por ss (ex.: escencia -> essencia)
    v_ss = re.sub(r"([sx])c([eêéií])", r"ss\2", base, flags=re.IGNORECASE)
    _add(v_ss)

    return variantes


def _remover_todos_parenteses(titulo: str) -> str:
    s = normalizar_texto_entrada(titulo)
    s = _REGEX_QUALQUER_PARENTESES.sub("", s)
    s = re.sub(r"\s+", " ", s).strip(" -")
    return s


def _extrair_texto_parenteses(titulo: str) -> str:
    match = re.search(r"[\(\[]([^\)\]]{5,})[\)\]]", normalizar_texto_entrada(titulo))
    if not match:
        return ""
    interno = match.group(1).strip()
    if _REGEX_TAGS_PERFORMANCE.fullmatch(f"({interno})"):
        return ""
    return interno


def _norm_comparacao(texto: str) -> str:
    s = limpar_titulo_para_busca(texto)
    s = re.sub(r"\s*-\s*\d+\s*$", "", s)
    s = remover_acentos(s.lower())
    s = s.replace("&", " e ")
    s = re.sub(r"[^a-z0-9\s]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _similaridade_texto(alvo: str, candidato: str) -> float:
    a = _norm_comparacao(alvo)
    b = _norm_comparacao(candidato)
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0

    seq = SequenceMatcher(None, a, b).ratio()
    toks_a = set(a.split())
    toks_b = set(b.split())
    inter = len(toks_a & toks_b)
    containment = inter / max(1, len(toks_a))
    jaccard = inter / max(1, len(toks_a | toks_b))
    score = max(seq, 0.55 * containment + 0.45 * jaccard)

    if len(a) >= 4 and (a in b or b in a):
        score = max(score, 0.78)
    return min(1.0, score)


def pontuar_candidato(
    titulo_alvo: str,
    cantor_alvo: str,
    titulo_cand: str,
    cantor_cand: str,
    exigir_cantor_se_informado: bool = False,
) -> float:
    """
    Calcula relevância de um candidato retornado por uma fonte externa.
    Retorna valor negativo (-1.0) quando o título/cantor não tem relação confiável com o alvo.
    """
    alvos_titulo = [titulo_alvo]
    sem_paren = _remover_todos_parenteses(titulo_alvo)
    if sem_paren and sem_paren != titulo_alvo:
        alvos_titulo.append(sem_paren)
    alvos_titulo.extend(gerar_variantes_ortograficas(titulo_alvo))

    sim_titulo = max(_similaridade_texto(t, titulo_cand) for t in alvos_titulo)
    interno = _extrair_texto_parenteses(titulo_alvo)
    if interno:
        sim_titulo = max(sim_titulo, _similaridade_texto(interno, titulo_cand) * 0.92)

    if sim_titulo < 0.62:
        return -1.0

    # Penaliza medleys quando o usuário pediu uma música única
    penalidade_medley = 0.0
    if ("/" in titulo_cand or "+" in titulo_cand) and (
        "/" not in titulo_alvo and "+" not in titulo_alvo
    ):
        penalidade_medley = 0.18

    cantor_limpo = limpar_cantor_para_busca(cantor_alvo)
    if cantor_limpo:
        sim_cantor = _similaridade_texto(cantor_limpo, cantor_cand)
        if exigir_cantor_se_informado and sim_cantor < 0.55:
            return -1.0

        return (sim_titulo * 1.4) + (sim_cantor * 1.1) - penalidade_medley

    return (sim_titulo * 1.5) - penalidade_medley


def slugificar(texto: str) -> str:
    """Converte nome de cantor ou música em slug de URL."""
    base = remover_acentos(normalizar_texto_entrada(texto).lower())
    base = base.replace("&", " e ")
    base = re.sub(r"[^a-z0-9\s-]", "", base)
    base = re.sub(r"[\s_-]+", "-", base).strip("-")
    return base


def normalizar_letra(texto: str) -> str:
    """Limpa espaços extras e padroniza quebras de estrofe."""
    if not texto:
        return ""
    texto = texto.replace("\r\n", "\n").replace("\r", "\n")
    linhas = [ln.strip() for ln in texto.split("\n")]
    resultado: List[str] = []
    vazia_anterior = False
    for ln in linhas:
        if not ln:
            if not vazia_anterior and resultado:
                resultado.append("")
                vazia_anterior = True
        else:
            resultado.append(ln)
            vazia_anterior = False
    while resultado and not resultado[-1]:
        resultado.pop()
    return "\n".join(resultado)


def _limpar_synced_lyrics(synced: str) -> str:
    """Converte letras sincronizadas LRC ([00:12.34] linha) em texto puro."""
    if not synced:
        return ""
    linhas = [_REGEX_TIMESTAMP_LRC.sub("", ln).strip() for ln in synced.splitlines()]
    return normalizar_letra("\n".join(linhas))


def _extrair_paragrafos_bs4(container) -> str:
    """Extrai texto preservando <p> como estrofes e <br> como quebras de linha."""
    if container is None:
        return ""
    paragrafos = container.find_all("p")
    if paragrafos:
        estrofes: List[str] = []
        for p in paragrafos:
            for br in p.find_all("br"):
                br.replace_with("\n")
            bloco = "\n".join(
                ln.strip() for ln in p.get_text().split("\n") if ln.strip()
            )
            if bloco:
                estrofes.append(bloco)
        return normalizar_letra("\n\n".join(estrofes))

    for br in container.find_all("br"):
        br.replace_with("\n")
    return normalizar_letra(container.get_text())


def extrair_letra_html_letras_com_br(html: str) -> str:
    """Extrai letra de uma página do Letras.com.br usando BeautifulSoup4."""
    soup = BeautifulSoup(html, "lxml")
    sec = soup.select_one("section.lyrics-section")
    if sec:
        return _extrair_paragrafos_bs4(sec)
    return ""


def extrair_letra_html_letras_mus_br(html: str) -> str:
    """Extrai letra de uma página do Letras.mus.br usando BeautifulSoup4."""
    soup = BeautifulSoup(html, "lxml")
    container = soup.select_one("div.lyric-original") or soup.select_one("div.cnt-letra")
    if container:
        return _extrair_paragrafos_bs4(container)
    return ""


def extrair_letra_html_vagalume(html: str) -> str:
    """Extrai letra de uma página do Vagalume usando BeautifulSoup4."""
    soup = BeautifulSoup(html, "lxml")
    container = soup.select_one("#lyrics")
    if container:
        return _extrair_paragrafos_bs4(container)
    return ""


def extrair_letra_html_kboing(html: str) -> str:
    """Extrai letra de uma página do Kboing usando BeautifulSoup4."""
    soup = BeautifulSoup(html, "lxml")
    container = soup.select_one(".lyric") or soup.select_one("#letra")
    if not container:
        return ""
    for tag in container.find_all(["h1", "h2", "h3", "script", "style", "aside"]):
        tag.decompose()
    return _extrair_paragrafos_bs4(container)


def extrair_letra_html_genius(html: str) -> str:
    """Extrai letra limpa de uma página do Genius usando BeautifulSoup4."""
    soup = BeautifulSoup(html, "lxml")
    for excl in soup.select("[data-exclude-from-selection='true']"):
        excl.decompose()
    containers = soup.select("[data-lyrics-container='true']")
    if not containers:
        return ""
    blocos: List[str] = []
    for cont in containers:
        for br in cont.find_all("br"):
            br.replace_with("\n")
        linhas_limpas = []
        for ln in cont.get_text().splitlines():
            s = ln.strip()
            if _REGEX_SECAO_GENIUS.match(s):
                linhas_limpas.append("")
            else:
                linhas_limpas.append(s)
        texto_bloco = normalizar_letra("\n".join(linhas_limpas))
        if texto_bloco:
            blocos.append(texto_bloco)
    return normalizar_letra("\n\n".join(blocos))


class LyricsScraper:
    """Motor de busca de letras com Requests + BeautifulSoup4 e múltiplas fontes."""

    def __init__(self, timeout: int = 10) -> None:
        self.timeout = timeout
        self.session = requests.Session()
        self.session.headers.update(DEFAULT_HEADERS)
        self._letras_mus_bloqueado = False

    def _get_response(
        self, url: str, params: Optional[dict] = None, tentativas: int = 2
    ) -> Optional[requests.Response]:
        for tentativa in range(tentativas):
            try:
                resp = self.session.get(url, params=params, timeout=self.timeout)
                if resp.status_code == 403 and "letras.mus.br" in url:
                    self._letras_mus_bloqueado = True
                    return None
                if resp.status_code in (429, 500, 502, 503, 504) and tentativa + 1 < tentativas:
                    time.sleep(0.6 * (tentativa + 1))
                    continue
                return resp
            except requests.RequestException:
                if tentativa + 1 < tentativas:
                    time.sleep(0.5)
                    continue
                return None
        return None

    def _get_html(self, url: str) -> Optional[str]:
        resp = self._get_response(url, tentativas=2)
        if resp is not None and resp.status_code == 200 and resp.text:
            resp.encoding = resp.encoding or "utf-8"
            if resp.encoding.lower() in ("iso-8859-1", "latin-1"):
                resp.encoding = resp.apparent_encoding or "utf-8"
            return resp.text
        return None

    def _buscar_sugestoes_solr(self, titulo: str, cantor: str) -> List[dict]:
        """Consulta índice público de sugestões para descobrir slugs exatos de artista/música."""
        consulta = f"{titulo} {cantor}".strip()
        if not consulta:
            return []
        url = (
            "https://solr.sscdn.co/letras/m1/"
            f"?q={quote_plus(consulta)}&wt=json&callback=LetrasSug"
        )
        resp = self._get_response(url, tentativas=2)
        if resp is None or resp.status_code != 200:
            return []
        try:
            raw = resp.text.strip()
            match = re.search(r"LetrasSug\((.*)\)\s*;?$", raw, re.DOTALL)
            if not match:
                return []
            data = json.loads(match.group(1))
            docs = data.get("response", {}).get("docs", [])
            candidatos = []
            for doc in docs:
                if doc.get("t") == "2" or (doc.get("dns") and doc.get("url")):
                    candidatos.append(
                        {
                            "titulo": (doc.get("txt") or "").strip(),
                            "cantor": (doc.get("art") or "").strip(),
                            "dns": (doc.get("dns") or "").strip("/"),
                            "url_slug": (doc.get("url") or "").strip("/"),
                        }
                    )
            return candidatos
        except Exception:
            return []

    def _coletar_candidatos_ranqueados(
        self, titulo: str, cantor: str
    ) -> List[dict]:
        """Executa consultas progressivas no índice Solr e ranqueia pela relevância real."""
        titulo_base = limpar_titulo_para_busca(titulo)
        cantor_base = limpar_cantor_para_busca(cantor)
        titulo_sem_paren = _remover_todos_parenteses(titulo)
        titulo_interno = _extrair_texto_parenteses(titulo)
        variantes_orto = gerar_variantes_ortograficas(titulo)

        consultas: List[Tuple[str, str]] = []
        brutas = [
            (titulo_base, cantor_base),
            (titulo, cantor_base),
            (titulo_sem_paren, cantor_base),
            *((v, cantor_base) for v in variantes_orto),
            (titulo_base, ""),
            (titulo_sem_paren, ""),
            *((v, "") for v in variantes_orto),
        ]
        if titulo_interno:
            brutas.extend([(titulo_interno, cantor_base), (titulo_interno, "")])

        for q_tit, q_can in brutas:
            q_tit = q_tit.strip()
            q_can = q_can.strip()
            if q_tit and (q_tit, q_can) not in consultas:
                consultas.append((q_tit, q_can))

        melhores_por_chave: Dict[Tuple[str, str], Tuple[float, dict]] = {}
        limiar_otimo = 2.05 if cantor_base else 1.32

        for q_tit, q_can in consultas:
            cands = self._buscar_sugestoes_solr(q_tit, q_can)
            for cand in cands:
                score = pontuar_candidato(
                    titulo,
                    cantor_base,
                    cand.get("titulo", ""),
                    cand.get("cantor", ""),
                )
                if score < 0:
                    continue
                chave = (cand.get("dns", ""), cand.get("url_slug", ""))
                if not chave[0] or not chave[1]:
                    continue
                atual = melhores_por_chave.get(chave)
                if atual is None or score > atual[0]:
                    melhores_por_chave[chave] = (score, cand)

            if melhores_por_chave:
                melhor_score = max(sc for sc, _ in melhores_por_chave.values())
                if melhor_score >= limiar_otimo:
                    break

        ordenados = sorted(
            melhores_por_chave.values(), key=lambda x: x[0], reverse=True
        )
        return [cand for _, cand in ordenados]

    def _gerar_pares_slug(
        self, titulo: str, cantor: str, candidatos_solr: List[dict]
    ) -> List[Tuple[str, str, str, str]]:
        """Retorna lista de tuplas (slug_cantor, slug_musica, cantor_label, titulo_label)."""
        pares: List[Tuple[str, str, str, str]] = []
        vistos = set()

        def _add_par(dns: str, slug: str, c_lbl: str, t_lbl: str) -> None:
            if dns and slug and (dns, slug) not in vistos:
                vistos.add((dns, slug))
                pares.append((dns, slug, c_lbl, t_lbl))

        cantor_base = limpar_cantor_para_busca(cantor)
        slug_cantor = slugificar(cantor_base)
        titulo_base = limpar_titulo_para_busca(titulo)
        slug_titulo_base = slugificar(titulo_base)
        slug_titulo_raw = slugificar(titulo)

        # 1. Candidatos ranqueados do Solr (converte IDs numéricos em slug textual
        #    e cruza com o slug do cantor do usuário caso haja pequena diferença como 'trazendo-arca' vs 'trazendo-a-arca')
        for cand in candidatos_solr[:6]:
            dns = cand.get("dns", "").strip("/")
            url_slug = cand.get("url_slug", "").strip("/")
            c_lbl = cand.get("cantor") or cantor_base
            t_lbl = cand.get("titulo") or titulo

            if not dns:
                continue

            if url_slug and not url_slug.isdigit():
                _add_par(dns, url_slug, c_lbl, t_lbl)
                if slug_cantor and slug_cantor != dns:
                    _add_par(slug_cantor, url_slug, c_lbl, t_lbl)

            titulo_cand_limpo = re.sub(
                r"\s*-\s*\d+\s*$", "", limpar_titulo_para_busca(t_lbl)
            )
            slug_cand = slugificar(titulo_cand_limpo)
            if slug_cand:
                _add_par(dns, slug_cand, c_lbl, t_lbl)
                if slug_cantor and slug_cantor != dns:
                    _add_par(slug_cantor, slug_cand, c_lbl, t_lbl)

        # 2. Fallback direto construído a partir da entrada do usuário (e variantes ortográficas)
        if slug_cantor:
            if slug_titulo_base:
                _add_par(slug_cantor, slug_titulo_base, cantor_base, titulo)
            for var in gerar_variantes_ortograficas(titulo):
                _add_par(slug_cantor, slugificar(var), cantor_base, var)
            if slug_titulo_raw:
                _add_par(slug_cantor, slug_titulo_raw, cantor_base, titulo)
            slug_sem_paren = slugificar(_remover_todos_parenteses(titulo))
            if slug_sem_paren:
                _add_par(slug_cantor, slug_sem_paren, cantor_base, titulo)

        return pares

    def _melhor_link_em_pagina_artista(
        self,
        html: str,
        titulo_alvo: str,
        dominio_base: str,
        prefixo_esperado: str,
        exigir_html: bool = False,
    ) -> Optional[str]:
        """Localiza por similaridade fuzzy o melhor link de música na página do artista."""
        soup = BeautifulSoup(html, "lxml")
        alvos = [titulo_alvo, limpar_titulo_para_busca(titulo_alvo)]
        alvos.extend(gerar_variantes_ortograficas(titulo_alvo))

        melhor_url: Optional[str] = None
        melhor_sim = 0.0
        vistos = set()

        for a in soup.find_all("a", href=True):
            href = a["href"].split("#")[0].strip()
            if not href:
                continue
            href_lower = href.lower()
            if any(
                ban in href_lower
                for ban in ("traducao", "espanol", "/videos", "/albuns", "/fotos", "/discografia")
            ):
                continue
            if exigir_html and not href_lower.endswith(".html"):
                continue
            if prefixo_esperado and prefixo_esperado not in href_lower:
                continue

            url_completa = href if href.startswith("http") else f"{dominio_base}{href}"
            if url_completa in vistos:
                continue
            vistos.add(url_completa)

            # Evita links que apontam para a própria raiz do artista
            caminho = url_completa.replace(dominio_base, "").strip("/")
            partes = [p for p in caminho.split("/") if p]
            if len(partes) < 2:
                continue

            slug_parte = partes[-1].replace(".html", "").replace("-", " ")
            texto_link = a.get_text(" ", strip=True)

            sim = max(
                max(_similaridade_texto(alvo, texto_link), _similaridade_texto(alvo, slug_parte))
                for alvo in alvos
                if alvo
            )
            if sim > melhor_sim:
                melhor_sim = sim
                melhor_url = url_completa

        if melhor_url and melhor_sim >= 0.64:
            return melhor_url
        return None

    def _tentar_letras_com_br(
        self,
        slug_cantor: str,
        slug_titulo: str,
        titulo_alvo: str = "",
        artistas_visitados: Optional[set] = None,
    ) -> Tuple[str, str]:
        if slug_titulo.isdigit():
            return "", ""
        url = f"https://www.letras.com.br/{slug_cantor}/{slug_titulo}"
        resp = self._get_response(url, tentativas=2)
        if resp is not None and resp.status_code == 200 and resp.text:
            html = resp.text
            letra = extrair_letra_html_letras_com_br(html)
            if len(letra) >= 40:
                return letra, resp.url

            # Se redirecionou para a página do artista, faz busca fuzzy nos links do artista!
            if (
                titulo_alvo
                and artistas_visitados is not None
                and slug_cantor not in artistas_visitados
                and f"/{slug_cantor}" in resp.url.lower()
            ):
                artistas_visitados.add(slug_cantor)
                song_url = self._melhor_link_em_pagina_artista(
                    html,
                    titulo_alvo,
                    "https://www.letras.com.br",
                    f"/{slug_cantor}/",
                )
                if song_url:
                    song_html = self._get_html(song_url)
                    if song_html:
                        letra2 = extrair_letra_html_letras_com_br(song_html)
                        if len(letra2) >= 40:
                            return letra2, song_url
        return "", ""

    def _tentar_letras_com_br_pagina_artista(
        self, slug_cantor: str, titulo_alvo: str, artistas_visitados: set
    ) -> Tuple[str, str]:
        if not slug_cantor or slug_cantor in artistas_visitados:
            return "", ""
        artistas_visitados.add(slug_cantor)
        artist_url = f"https://www.letras.com.br/{slug_cantor}"
        html = self._get_html(artist_url)
        if not html:
            return "", ""
        song_url = self._melhor_link_em_pagina_artista(
            html,
            titulo_alvo,
            "https://www.letras.com.br",
            f"/{slug_cantor}/",
        )
        if song_url:
            song_html = self._get_html(song_url)
            if song_html:
                letra = extrair_letra_html_letras_com_br(song_html)
                if len(letra) >= 40:
                    return letra, song_url
        return "", ""

    def _tentar_letras_mus_br(
        self, slug_cantor: str, slug_titulo: str
    ) -> Tuple[str, str]:
        if self._letras_mus_bloqueado:
            return "", ""
        url = f"https://www.letras.mus.br/{slug_cantor}/{slug_titulo}/"
        html = self._get_html(url)
        if html:
            letra = extrair_letra_html_letras_mus_br(html)
            if len(letra) >= 40:
                return letra, url
        return "", ""

    def _tentar_vagalume(
        self,
        slug_cantor: str,
        slug_titulo: str,
        titulo_alvo: str = "",
        artistas_visitados: Optional[set] = None,
    ) -> Tuple[str, str]:
        if not slug_titulo.isdigit():
            url = f"https://www.vagalume.com.br/{slug_cantor}/{slug_titulo}.html"
            html = self._get_html(url)
            if html:
                letra = extrair_letra_html_vagalume(html)
                if len(letra) >= 40:
                    return letra, url

        if artistas_visitados is not None and slug_cantor in artistas_visitados:
            return "", ""
        if artistas_visitados is not None:
            artistas_visitados.add(slug_cantor)

        artist_url = f"https://www.vagalume.com.br/{slug_cantor}/"
        artist_html = self._get_html(artist_url)
        if artist_html:
            song_url = self._melhor_link_em_pagina_artista(
                artist_html,
                titulo_alvo or slug_titulo.replace("-", " "),
                "https://www.vagalume.com.br",
                f"/{slug_cantor}/",
                exigir_html=True,
            )
            if song_url:
                song_html = self._get_html(song_url)
                if song_html:
                    letra = extrair_letra_html_vagalume(song_html)
                    if len(letra) >= 40:
                        return letra, song_url
        return "", ""

    def _tentar_kboing(
        self,
        slug_cantor: str,
        slug_titulo: str,
        titulo_alvo: str = "",
        artistas_visitados: Optional[set] = None,
    ) -> Tuple[str, str]:
        if not slug_titulo.isdigit():
            url = f"https://www.kboing.com.br/{slug_cantor}/{slug_titulo}/"
            resp = self._get_response(url, tentativas=2)
            if resp is not None and resp.status_code == 200 and resp.text:
                letra = extrair_letra_html_kboing(resp.text)
                if len(letra) >= 40:
                    return letra, resp.url

                if (
                    titulo_alvo
                    and artistas_visitados is not None
                    and slug_cantor not in artistas_visitados
                    and f"/{slug_cantor}/" in resp.url.lower()
                ):
                    artistas_visitados.add(slug_cantor)
                    song_url = self._melhor_link_em_pagina_artista(
                        resp.text,
                        titulo_alvo,
                        "https://www.kboing.com.br",
                        f"/{slug_cantor}/",
                    )
                    if song_url:
                        song_html = self._get_html(song_url)
                        if song_html:
                            letra2 = extrair_letra_html_kboing(song_html)
                            if len(letra2) >= 40:
                                return letra2, song_url
        return "", ""

    def _tentar_genius(
        self,
        titulo: str,
        cantor: str,
        cantores_extras: Optional[List[str]] = None,
    ) -> ResultadoBuscaLetra:
        titulo_base = limpar_titulo_para_busca(titulo)
        cantor_base = limpar_cantor_para_busca(cantor)
        consultas: List[str] = []
        candidatos_q = [
            f"{titulo_base} {cantor_base}".strip(),
            *(f"{v} {cantor_base}".strip() for v in gerar_variantes_ortograficas(titulo)),
        ]
        for c_extra in (cantores_extras or [])[:2]:
            c_limpo = limpar_cantor_para_busca(c_extra)
            if c_limpo:
                candidatos_q.append(f"{titulo_base} {c_limpo}".strip())
        candidatos_q.append(titulo_base)
        for q in candidatos_q:
            if q and q not in consultas:
                consultas.append(q)

        melhor_hit = None
        melhor_score = -1.0
        alvos_cantor = [cantor_base] + [
            limpar_cantor_para_busca(c) for c in (cantores_extras or [])[:2] if c
        ]
        alvos_cantor = [c for c in alvos_cantor if c]

        for q in consultas:
            resp = self._get_response(
                "https://genius.com/api/search/song",
                params={"q": q},
                tentativas=2,
            )
            if resp is None or resp.status_code != 200:
                continue
            try:
                data = resp.json()
            except Exception:
                continue

            for sec in data.get("response", {}).get("sections", []):
                for hit in sec.get("hits", []):
                    res = hit.get("result", {})
                    url = res.get("url") or ""
                    if not url or "genius.com/" not in url:
                        continue
                    if alvos_cantor:
                        score = max(
                            pontuar_candidato(
                                titulo,
                                c_alvo,
                                res.get("title") or "",
                                res.get("artist_names") or "",
                                exigir_cantor_se_informado=True,
                            )
                            for c_alvo in alvos_cantor
                        )
                    else:
                        score = pontuar_candidato(
                            titulo,
                            "",
                            res.get("title") or "",
                            res.get("artist_names") or "",
                        )
                    if score > melhor_score:
                        melhor_score = score
                        melhor_hit = res

            if melhor_hit is not None and melhor_score >= (1.75 if cantor_base else 1.15):
                break

        if melhor_hit is not None and melhor_score >= 0:
            url = melhor_hit.get("url", "")
            html = self._get_html(url)
            if html:
                letra = extrair_letra_html_genius(html)
                if len(letra) >= 40:
                    return ResultadoBuscaLetra(
                        encontrado=True,
                        letra=letra,
                        titulo_encontrado=melhor_hit.get("title") or titulo,
                        cantor_encontrado=melhor_hit.get("artist_names") or cantor_base,
                        fonte="Genius (BeautifulSoup4)",
                        url=url,
                        mensagem="Letra encontrada automaticamente no Genius.",
                    )
        return ResultadoBuscaLetra(encontrado=False)

    def _tentar_lrclib(
        self,
        titulo: str,
        cantor: str,
        cantores_extras: Optional[List[str]] = None,
    ) -> ResultadoBuscaLetra:
        titulo_base = limpar_titulo_para_busca(titulo)
        cantor_base = limpar_cantor_para_busca(cantor)
        titulo_sem_paren = _remover_todos_parenteses(titulo)

        tentativas: List[Dict[str, str]] = []
        if cantor_base:
            tentativas.append({"track_name": titulo_base, "artist_name": cantor_base})
            tentativas.append({"q": f"{titulo_base} {cantor_base}"})
        for c_extra in (cantores_extras or [])[:2]:
            c_limpo = limpar_cantor_para_busca(c_extra)
            if c_limpo and c_limpo.lower() != cantor_base.lower():
                tentativas.append({"q": f"{titulo_base} {c_limpo}"})
        tentativas.append({"q": titulo_base})
        for var in gerar_variantes_ortograficas(titulo):
            tentativas.append({"q": var})
        if titulo_sem_paren and titulo_sem_paren != titulo_base:
            tentativas.append({"q": titulo_sem_paren})

        melhor_item = None
        melhor_letra = ""
        melhor_score = -1.0
        alvos_cantor = [cantor_base] + [
            limpar_cantor_para_busca(c) for c in (cantores_extras or [])[:2] if c
        ]
        alvos_cantor = [c for c in alvos_cantor if c]

        for params in tentativas:
            resp = self._get_response(
                "https://lrclib.net/api/search", params=params, tentativas=2
            )
            if resp is None or resp.status_code != 200:
                continue
            try:
                itens = resp.json()
            except Exception:
                continue
            if not isinstance(itens, list):
                continue

            for item in itens:
                plain = (item.get("plainLyrics") or "").strip()
                if len(plain) < 40:
                    plain = _limpar_synced_lyrics(item.get("syncedLyrics") or "")
                if len(plain) < 40:
                    continue
                if alvos_cantor:
                    score = max(
                        pontuar_candidato(
                            titulo,
                            c_alvo,
                            item.get("trackName") or "",
                            item.get("artistName") or "",
                            exigir_cantor_se_informado=True,
                        )
                        for c_alvo in alvos_cantor
                    )
                else:
                    score = pontuar_candidato(
                        titulo,
                        "",
                        item.get("trackName") or "",
                        item.get("artistName") or "",
                    )
                if score > melhor_score:
                    melhor_score = score
                    melhor_item = item
                    melhor_letra = plain

            if melhor_item is not None and melhor_score >= (1.7 if cantor_base else 1.1):
                break

        if melhor_item is not None and melhor_score >= 0 and melhor_letra:
            return ResultadoBuscaLetra(
                encontrado=True,
                letra=normalizar_letra(melhor_letra),
                titulo_encontrado=melhor_item.get("trackName") or titulo,
                cantor_encontrado=melhor_item.get("artistName") or cantor_base,
                fonte="LRCLIB",
                url=f"https://lrclib.net/api/get/{melhor_item.get('id', '')}",
                mensagem="Letra encontrada via LRCLIB.",
            )
        return ResultadoBuscaLetra(encontrado=False)

    def buscar_letra(self, titulo: str, cantor: str = "") -> ResultadoBuscaLetra:
        """Executa busca automática combinando Requests + BeautifulSoup4 em múltiplas fontes."""
        titulo_limpo = normalizar_texto_entrada(titulo)
        cantor_limpo = normalizar_texto_entrada(cantor)
        cantor_base = limpar_cantor_para_busca(cantor_limpo)

        if not titulo_limpo:
            return ResultadoBuscaLetra(
                encontrado=False,
                mensagem="Informe o nome do louvor para pesquisar a letra.",
            )

        candidatos_solr = self._coletar_candidatos_ranqueados(titulo_limpo, cantor_base)
        pares = self._gerar_pares_slug(titulo_limpo, cantor_base, candidatos_solr)

        artistas_lcb: set = set()
        artistas_vag: set = set()
        artistas_kb: set = set()

        # 1) Letras.com.br (direto + busca fuzzy na página do artista)
        for slug_cantor, slug_titulo, cantor_lbl, titulo_lbl in pares[:5]:
            letra, url = self._tentar_letras_com_br(
                slug_cantor,
                slug_titulo,
                titulo_alvo=titulo_limpo,
                artistas_visitados=artistas_lcb,
            )
            if letra:
                return ResultadoBuscaLetra(
                    encontrado=True,
                    letra=letra,
                    titulo_encontrado=titulo_lbl,
                    cantor_encontrado=cantor_lbl,
                    fonte="Letras.com.br (BeautifulSoup4)",
                    url=url,
                    mensagem="Letra encontrada automaticamente no Letras.com.br.",
                    candidatos=candidatos_solr,
                )

        if cantor_base:
            letra, url = self._tentar_letras_com_br_pagina_artista(
                slugificar(cantor_base), titulo_limpo, artistas_lcb
            )
            if letra:
                return ResultadoBuscaLetra(
                    encontrado=True,
                    letra=letra,
                    titulo_encontrado=titulo_limpo,
                    cantor_encontrado=cantor_base,
                    fonte="Letras.com.br (BeautifulSoup4)",
                    url=url,
                    mensagem="Letra encontrada na página do artista no Letras.com.br.",
                    candidatos=candidatos_solr,
                )

        # 2) Vagalume (direto + busca fuzzy na página do artista)
        for slug_cantor, slug_titulo, cantor_lbl, titulo_lbl in pares[:3]:
            letra, url = self._tentar_vagalume(
                slug_cantor,
                slug_titulo,
                titulo_alvo=titulo_limpo,
                artistas_visitados=artistas_vag,
            )
            if letra:
                return ResultadoBuscaLetra(
                    encontrado=True,
                    letra=letra,
                    titulo_encontrado=titulo_lbl,
                    cantor_encontrado=cantor_lbl,
                    fonte="Vagalume (BeautifulSoup4)",
                    url=url,
                    mensagem="Letra encontrada automaticamente no Vagalume.",
                    candidatos=candidatos_solr,
                )

        # 3) Kboing (direto + busca fuzzy na página do artista)
        for slug_cantor, slug_titulo, cantor_lbl, titulo_lbl in pares[:3]:
            letra, url = self._tentar_kboing(
                slug_cantor,
                slug_titulo,
                titulo_alvo=titulo_limpo,
                artistas_visitados=artistas_kb,
            )
            if letra:
                return ResultadoBuscaLetra(
                    encontrado=True,
                    letra=letra,
                    titulo_encontrado=titulo_lbl,
                    cantor_encontrado=cantor_lbl,
                    fonte="Kboing (BeautifulSoup4)",
                    url=url,
                    mensagem="Letra encontrada automaticamente no Kboing.",
                    candidatos=candidatos_solr,
                )

        # 4) LRCLIB (texto plano ou sincronizado LRC, com validação de cantor/título)
        cantores_solr = [c.get("cantor", "") for c in candidatos_solr[:3] if c.get("cantor")]
        res_lrc = self._tentar_lrclib(titulo_limpo, cantor_base, cantores_extras=cantores_solr)
        if res_lrc.encontrado:
            res_lrc.candidatos = candidatos_solr
            return res_lrc

        # 5) Genius (API pública de busca + BeautifulSoup4, com validação estrita de cantor/título)
        res_genius = self._tentar_genius(titulo_limpo, cantor_base, cantores_extras=cantores_solr)
        if res_genius.encontrado:
            res_genius.candidatos = candidatos_solr
            return res_genius

        # 6) Letras.mus.br (pulado automaticamente se retornar 403)
        if not self._letras_mus_bloqueado:
            for slug_cantor, slug_titulo, cantor_lbl, titulo_lbl in pares[:2]:
                letra, url = self._tentar_letras_mus_br(slug_cantor, slug_titulo)
                if letra:
                    return ResultadoBuscaLetra(
                        encontrado=True,
                        letra=letra,
                        titulo_encontrado=titulo_lbl,
                        cantor_encontrado=cantor_lbl,
                        fonte="Letras.mus.br (BeautifulSoup4)",
                        url=url,
                        mensagem="Letra encontrada automaticamente no Letras.mus.br.",
                        candidatos=candidatos_solr,
                    )

        return ResultadoBuscaLetra(
            encontrado=False,
            mensagem=(
                "Não foi possível encontrar a letra automaticamente. "
                "Verifique o nome do louvor/cantor ou cole a letra manualmente."
            ),
            candidatos=candidatos_solr,
        )
