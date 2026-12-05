"""Importação em lote e importação individual de louvores via planilhas Excel (.xlsx)."""

from __future__ import annotations

import unicodedata
from pathlib import Path
from typing import Callable, Dict, List, Optional, Tuple

import openpyxl

from .database import DatabaseManager
from .lyrics_scraper import LyricsScraper
from .models import (
    ORIGEM_EXCEL,
    STATUS_LETRA_ENCONTRADA,
    STATUS_PENDENTE,
    STATUS_SEM_LETRA,
    Louvor,
)


def _norm_header(valor: object) -> str:
    if valor is None:
        return ""
    s = str(valor).strip().lower()
    s = unicodedata.normalize("NFKD", s)
    return "".join(c for c in s if not unicodedata.combining(c))


TITULO_CANDIDATOS = {
    "louvor",
    "nome do louvor",
    "musica",
    "nome da musica",
    "titulo",
    "nome",
    "cancao",
    "hino",
    "song",
    "title",
}

CANTOR_CANDIDATOS = {
    "cantor",
    "interprete",
    "cantor ou interprete",
    "cantor/interprete",
    "artista",
    "banda",
    "ministerio",
    "autor",
    "artist",
    "singer",
}

LETRA_CANDIDATOS = {
    "letra",
    "letras",
    "texto",
    "lyrics",
}


def ler_planilha_excel(caminho_arquivo: str | Path) -> List[Dict[str, str]]:
    """Lê uma planilha .xlsx e retorna registros estruturados com linha, titulo, cantor e letra."""
    caminho = Path(caminho_arquivo)
    if not caminho.exists():
        raise FileNotFoundError(f"Arquivo Excel não encontrado: {caminho}")

    wb = openpyxl.load_workbook(caminho, data_only=True)
    ws = wb.active

    linhas_raw = list(ws.iter_rows(values_only=True))
    if not linhas_raw:
        return []

    cabecalho = [_norm_header(c) for c in linhas_raw[0]]
    idx_titulo: Optional[int] = None
    idx_cantor: Optional[int] = None
    idx_letra: Optional[int] = None

    for idx, nome in enumerate(cabecalho):
        if idx_titulo is None and nome in TITULO_CANDIDATOS:
            idx_titulo = idx
        elif idx_cantor is None and nome in CANTOR_CANDIDATOS:
            idx_cantor = idx
        elif idx_letra is None and nome in LETRA_CANDIDATOS:
            idx_letra = idx

    tem_cabecalho = idx_titulo is not None or idx_cantor is not None
    if idx_titulo is None:
        idx_titulo = 0
    if idx_cantor is None and len(linhas_raw[0]) > 1:
        idx_cantor = 1

    inicio = 1 if tem_cabecalho else 0
    registros: List[Dict[str, str]] = []

    for num_linha, row in enumerate(linhas_raw[inicio:], start=inicio + 1):
        if not row:
            continue
        titulo = (
            str(row[idx_titulo]).strip()
            if idx_titulo < len(row) and row[idx_titulo] is not None
            else ""
        )
        cantor = (
            str(row[idx_cantor]).strip()
            if idx_cantor is not None
            and idx_cantor < len(row)
            and row[idx_cantor] is not None
            else ""
        )
        letra = (
            str(row[idx_letra]).strip()
            if idx_letra is not None
            and idx_letra < len(row)
            and row[idx_letra] is not None
            else ""
        )

        if not titulo:
            continue

        registros.append(
            {
                "linha": str(num_linha),
                "titulo": titulo,
                "cantor": cantor,
                "letra": letra,
            }
        )

    wb.close()
    return registros


def importar_musica_individual_excel(
    db: DatabaseManager,
    registro: Dict[str, str],
    buscar_letra: bool = False,
    scraper: Optional[LyricsScraper] = None,
) -> Tuple[Louvor, bool]:
    """
    Importa uma única música de uma planilha Excel sem processar a planilha inteira.
    Retorna (louvor, ja_existia).
    """
    titulo = registro.get("titulo", "").strip()
    cantor = registro.get("cantor", "").strip()
    letra = registro.get("letra", "").strip()
    fonte_url = ""

    existente = db.buscar_por_titulo_cantor(titulo, cantor)
    if existente:
        return existente, True

    status = STATUS_PENDENTE if letra else STATUS_SEM_LETRA

    if not letra and buscar_letra:
        motor = scraper or LyricsScraper()
        resultado = motor.buscar_letra(titulo, cantor)
        if resultado.encontrado and resultado.letra:
            letra = resultado.letra
            fonte_url = resultado.url
            status = STATUS_LETRA_ENCONTRADA

    louvor = db.adicionar_louvor(
        titulo=titulo,
        cantor=cantor,
        letra=letra,
        status=status,
        origem=ORIGEM_EXCEL,
        fonte_url=fonte_url,
    )
    return louvor, False


def importar_lote_excel(
    db: DatabaseManager,
    caminho_arquivo: str | Path,
    buscar_letras: bool = True,
    ignorar_duplicados: bool = True,
    adicionar_apresentacao: bool = False,
    on_progresso: Optional[Callable[[int, int, str], None]] = None,
    cancelar_flag: Optional[Callable[[], bool]] = None,
) -> Dict[str, object]:
    """Importa todos os louvores de uma planilha Excel em lote para o SQLite."""
    registros = ler_planilha_excel(caminho_arquivo)
    total = len(registros)
    scraper = LyricsScraper() if buscar_letras else None

    importados: List[Louvor] = []
    duplicados = 0
    letras_encontradas = 0
    sem_letra = 0

    for idx, reg in enumerate(registros, start=1):
        if cancelar_flag and cancelar_flag():
            break

        titulo = reg["titulo"]
        cantor = reg["cantor"]
        letra = reg["letra"]
        fonte_url = ""

        if on_progresso:
            on_progresso(idx, total, f"Processando ({idx}/{total}): {titulo} - {cantor}")

        if ignorar_duplicados:
            existente = db.buscar_por_titulo_cantor(titulo, cantor)
            if existente:
                duplicados += 1
                if adicionar_apresentacao and existente.id is not None:
                    db.adicionar_a_apresentacao(existente.id)
                continue

        status = STATUS_PENDENTE if letra else STATUS_SEM_LETRA

        if not letra and buscar_letras and scraper is not None:
            res = scraper.buscar_letra(titulo, cantor)
            if res.encontrado and res.letra:
                letra = res.letra
                fonte_url = res.url
                status = STATUS_LETRA_ENCONTRADA
                letras_encontradas += 1
            else:
                sem_letra += 1
        elif not letra:
            sem_letra += 1

        louvor = db.adicionar_louvor(
            titulo=titulo,
            cantor=cantor,
            letra=letra,
            status=status,
            origem=ORIGEM_EXCEL,
            fonte_url=fonte_url,
        )
        importados.append(louvor)

        if adicionar_apresentacao and louvor.id is not None:
            db.adicionar_a_apresentacao(louvor.id)

    return {
        "total_planilha": total,
        "importados": len(importados),
        "duplicados": duplicados,
        "letras_encontradas": letras_encontradas,
        "sem_letra": sem_letra,
        "louvores": importados,
    }


def criar_planilha_exemplo(caminho_destino: str | Path) -> Path:
    """Gera uma planilha Excel (.xlsx) modelo pronta para importação em lote ou individual."""
    destino = Path(caminho_destino)
    destino.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Louvores"

    ws.append(["Louvor", "Cantor", "Letra"])
    exemplos = [
        ("Lugar Secreto", "Gabriela Rocha", ""),
        ("Bondade de Deus", "Isaías Saad", ""),
        ("Porque Ele Vive", "Harpa Cristã", ""),
        ("Ousado Amor", "Isaías Saad", ""),
        ("A Casa É Sua", "Casa Worship", ""),
    ]
    for row in exemplos:
        ws.append(list(row))

    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 26
    ws.column_dimensions["C"].width = 40

    wb.save(destino)
    wb.close()
    return destino
