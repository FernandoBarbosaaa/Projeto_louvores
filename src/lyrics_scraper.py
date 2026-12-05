"""Buscador automático de letras utilizando Requests e Beautiful Soup 4."""

from __future__ import annotations

import json
import re
import unicodedata
from typing import List, Optional, Tuple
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


def remover_acentos(texto: str) -> str:
    nfkd = unicodedata.normalize("NFKD", texto)
    return "".join(c for c in nfkd if not unicodedata.combining(c))


def slugificar(texto: str) -> str:
    """Converte nome de cantor ou música em slug de URL."""
    base = remover_acentos(texto.lower().strip())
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


class LyricsScraper:
    """Motor de busca de letras com Requests + BeautifulSoup4 e múltiplas fontes."""

    def __init__(self, timeout: int = 12) -> None:
        self.timeout = timeout
        self.session = requests.Session()
        self.session.headers.update(DEFAULT_HEADERS)

    def _get_html(self, url: str) -> Optional[str]:
        try:
            resp = self.session.get(url, timeout=self.timeout)
            if resp.status_code == 200 and resp.text:
                resp.encoding = resp.encoding or "utf-8"
                if resp.encoding.lower() in ("iso-8859-1", "latin-1"):
                    resp.encoding = resp.apparent_encoding or "utf-8"
                return resp.text
        except requests.RequestException:
            return None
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
        try:
            resp = self.session.get(url, timeout=self.timeout)
            if resp.status_code != 200:
                return []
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
                            "titulo": doc.get("txt", ""),
                            "cantor": doc.get("art", ""),
                            "dns": doc.get("dns", ""),
                            "url_slug": doc.get("url", ""),
                        }
                    )
            return candidatos
        except Exception:
            return []

    def _gerar_pares_slug(
        self, titulo: str, cantor: str, candidatos_solr: List[dict]
    ) -> List[Tuple[str, str, str, str]]:
        """Retorna lista de tuplas (slug_cantor, slug_musica, cantor_label, titulo_label)."""
        pares: List[Tuple[str, str, str, str]] = []
        vistos = set()

        # 1. Candidatos do índice de busca (maior precisão para nomes com acentos/variações)
        for cand in candidatos_solr[:5]:
            dns = cand.get("dns", "").strip("/")
            url_slug = cand.get("url_slug", "").strip("/")
            if dns and url_slug and (dns, url_slug) not in vistos:
                vistos.add((dns, url_slug))
                pares.append(
                    (
                        dns,
                        url_slug,
                        cand.get("cantor") or cantor,
                        cand.get("titulo") or titulo,
                    )
                )

        # 2. Slugs diretos construídos a partir da entrada do usuário
        slug_cantor = slugificar(cantor)
        slug_titulo = slugificar(titulo)
        if slug_cantor and slug_titulo and (slug_cantor, slug_titulo) not in vistos:
            vistos.add((slug_cantor, slug_titulo))
            pares.append((slug_cantor, slug_titulo, cantor, titulo))

        return pares

    def _tentar_letras_com_br(
        self, slug_cantor: str, slug_titulo: str
    ) -> Tuple[str, str]:
        url = f"https://www.letras.com.br/{slug_cantor}/{slug_titulo}"
        html = self._get_html(url)
        if html:
            letra = extrair_letra_html_letras_com_br(html)
            if len(letra) >= 40:
                return letra, url
        return "", ""

    def _tentar_letras_mus_br(
        self, slug_cantor: str, slug_titulo: str
    ) -> Tuple[str, str]:
        url = f"https://www.letras.mus.br/{slug_cantor}/{slug_titulo}/"
        html = self._get_html(url)
        if html:
            letra = extrair_letra_html_letras_mus_br(html)
            if len(letra) >= 40:
                return letra, url
        return "", ""

    def _tentar_vagalume(
        self, slug_cantor: str, slug_titulo: str
    ) -> Tuple[str, str]:
        url = f"https://www.vagalume.com.br/{slug_cantor}/{slug_titulo}.html"
        html = self._get_html(url)
        if html:
            letra = extrair_letra_html_vagalume(html)
            if len(letra) >= 40:
                return letra, url

        # Tenta localizar link na página do artista no Vagalume via BeautifulSoup4
        artist_url = f"https://www.vagalume.com.br/{slug_cantor}/"
        artist_html = self._get_html(artist_url)
        if artist_html:
            soup = BeautifulSoup(artist_html, "lxml")
            alvo = slug_titulo.lower()
            for a in soup.find_all("a", href=True):
                href = a["href"]
                href_lower = href.lower()
                if (
                    alvo in href_lower
                    and href_lower.endswith(".html")
                    and "traducao" not in href_lower
                    and "espanol" not in href_lower
                ):
                    song_url = (
                        href
                        if href.startswith("http")
                        else f"https://www.vagalume.com.br{href}"
                    )
                    song_html = self._get_html(song_url)
                    if song_html:
                        letra = extrair_letra_html_vagalume(song_html)
                        if len(letra) >= 40:
                            return letra, song_url
        return "", ""

    def _tentar_lrclib(self, titulo: str, cantor: str) -> ResultadoBuscaLetra:
        params = {"track_name": titulo}
        if cantor.strip():
            params["artist_name"] = cantor.strip()
        try:
            resp = self.session.get(
                "https://lrclib.net/api/search", params=params, timeout=self.timeout
            )
            if resp.status_code != 200:
                return ResultadoBuscaLetra(encontrado=False)
            itens = resp.json()
            if not isinstance(itens, list):
                return ResultadoBuscaLetra(encontrado=False)

            cantor_norm = remover_acentos(cantor.lower().strip())
            melhor = None
            for item in itens:
                plain = (item.get("plainLyrics") or "").strip()
                if len(plain) < 40:
                    continue
                if cantor_norm:
                    artista_item = remover_acentos((item.get("artistName") or "").lower())
                    if cantor_norm in artista_item or artista_item in cantor_norm:
                        melhor = item
                        break
                if melhor is None:
                    melhor = item

            if melhor:
                return ResultadoBuscaLetra(
                    encontrado=True,
                    letra=normalizar_letra(melhor.get("plainLyrics", "")),
                    titulo_encontrado=melhor.get("trackName") or titulo,
                    cantor_encontrado=melhor.get("artistName") or cantor,
                    fonte="LRCLIB",
                    url=f"https://lrclib.net/api/get/{melhor.get('id', '')}",
                    mensagem="Letra encontrada via LRCLIB.",
                )
        except Exception:
            pass
        return ResultadoBuscaLetra(encontrado=False)

    def buscar_letra(self, titulo: str, cantor: str = "") -> ResultadoBuscaLetra:
        """Executa busca automática combinando Requests + BeautifulSoup4 em múltiplas fontes."""
        titulo_limpo = titulo.strip()
        cantor_limpo = cantor.strip()

        if not titulo_limpo:
            return ResultadoBuscaLetra(
                encontrado=False,
                mensagem="Informe o nome do louvor para pesquisar a letra.",
            )

        candidatos_solr = self._buscar_sugestoes_solr(titulo_limpo, cantor_limpo)
        pares = self._gerar_pares_slug(titulo_limpo, cantor_limpo, candidatos_solr)

        # 1) Letras.com.br (BeautifulSoup4)
        for slug_cantor, slug_titulo, cantor_lbl, titulo_lbl in pares[:3]:
            letra, url = self._tentar_letras_com_br(slug_cantor, slug_titulo)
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

        # 2) Vagalume (BeautifulSoup4)
        for slug_cantor, slug_titulo, cantor_lbl, titulo_lbl in pares[:2]:
            letra, url = self._tentar_vagalume(slug_cantor, slug_titulo)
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

        # 3) Letras.mus.br (BeautifulSoup4)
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

        # 4) Fallback LRCLIB
        res_lrc = self._tentar_lrclib(titulo_limpo, cantor_limpo)
        if res_lrc.encontrado:
            res_lrc.candidatos = candidatos_solr
            return res_lrc

        return ResultadoBuscaLetra(
            encontrado=False,
            mensagem=(
                "Não foi possível encontrar a letra automaticamente. "
                "Verifique o nome do louvor/cantor ou cole a letra manualmente."
            ),
            candidatos=candidatos_solr,
        )
