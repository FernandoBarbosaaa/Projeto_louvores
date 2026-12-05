"""Importação em lote e importação individual de louvores via planilhas Excel (.xlsx)."""

from __future__ import annotations

import re
import threading
import unicodedata
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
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
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = re.sub(r"\s+", " ", s).strip()
    return s


# Prioridade explícita: "Nome" para música e "Cantor" para cantor, mantendo aliases comuns
TITULO_CANDIDATOS = (
    "nome",
    "nome da musica",
    "nome do louvor",
    "louvor",
    "musica",
    "titulo",
    "cancao",
    "hino",
    "song",
    "title",
)

CANTOR_CANDIDATOS = (
    "cantor",
    "cantor/interprete",
    "cantor ou interprete",
    "interprete",
    "artista",
    "banda",
    "ministerio",
    "autor",
    "artist",
    "singer",
)

LETRA_CANDIDATOS = (
    "letra",
    "letras",
    "texto",
    "lyrics",
)

INDICE_CANDIDATOS = {
    "n",
    "no",
    "n°",
    "nº",
    "n.",
    "num",
    "numero",
    "#",
    "id",
    "item",
    "ordem",
    "seq",
}


def _match_melhor_coluna(cabecalho: List[str], candidatos: Tuple[str, ...]) -> Optional[int]:
    """Retorna o índice da coluna que casa com o candidato de maior prioridade."""
    for alvo in candidatos:
        for idx, nome in enumerate(cabecalho):
            if nome == alvo:
                return idx
    return None


def _detectar_cabecalho(
    linhas_raw: List[Tuple[object, ...]], max_linhas_busca: int = 15
) -> Tuple[Optional[int], Optional[int], Optional[int], Optional[int]]:
    """
    Procura a linha real de cabeçalho nas primeiras linhas da planilha.
    Retorna (idx_linha_cabecalho, idx_titulo, idx_cantor, idx_letra).
    """
    melhor_score = 0
    melhor_resultado: Tuple[Optional[int], Optional[int], Optional[int], Optional[int]] = (
        None,
        None,
        None,
        None,
    )

    for row_idx, row in enumerate(linhas_raw[:max_linhas_busca]):
        if not row:
            continue
        cabecalho = [_norm_header(c) for c in row]
        idx_titulo = _match_melhor_coluna(cabecalho, TITULO_CANDIDATOS)
        idx_cantor = _match_melhor_coluna(cabecalho, CANTOR_CANDIDATOS)
        idx_letra = _match_melhor_coluna(cabecalho, LETRA_CANDIDATOS)

        if idx_titulo is None and idx_cantor is None:
            continue

        score = 0
        if idx_titulo is not None:
            score += 12 if cabecalho[idx_titulo] == "nome" else 10
        if idx_cantor is not None:
            score += 12 if cabecalho[idx_cantor] == "cantor" else 10
        if idx_letra is not None:
            score += 5
        if any(c in INDICE_CANDIDATOS for c in cabecalho):
            score += 2

        if score > melhor_score:
            melhor_score = score
            melhor_resultado = (row_idx, idx_titulo, idx_cantor, idx_letra)

    return melhor_resultado


def _coluna_eh_numeracao(linhas_raw: List[Tuple[object, ...]], col_idx: int) -> bool:
    """Detecta se uma coluna contém majoritariamente índices numéricos (1, 2, 3...)."""
    amostras = 0
    numericas = 0
    for row in linhas_raw[:30]:
        if not row or col_idx >= len(row) or row[col_idx] is None:
            continue
        txt = str(row[col_idx]).strip()
        if not txt:
            continue
        amostras += 1
        if txt.isdigit():
            numericas += 1
    return amostras >= 3 and (numericas / amostras) >= 0.7


def ler_planilha_excel(caminho_arquivo: str | Path) -> List[Dict[str, str]]:
    """Lê uma planilha .xlsx e retorna registros estruturados com linha, titulo, cantor e letra."""
    caminho = Path(caminho_arquivo)
    if not caminho.exists():
        raise FileNotFoundError(f"Arquivo Excel não encontrado: {caminho}")

    wb = openpyxl.load_workbook(caminho, data_only=True)
    ws = wb.active

    linhas_raw = list(ws.iter_rows(values_only=True))
    if not linhas_raw:
        wb.close()
        return []

    idx_header, idx_titulo, idx_cantor, idx_letra = _detectar_cabecalho(linhas_raw)
    tem_cabecalho = idx_header is not None

    if not tem_cabecalho:
        max_cols = max((len(r) for r in linhas_raw[:20] if r), default=0)
        if max_cols >= 2 and _coluna_eh_numeracao(linhas_raw, 0):
            idx_titulo = 1
            idx_cantor = 2 if max_cols >= 3 else None
        else:
            idx_titulo = 0
            idx_cantor = 1 if max_cols >= 2 else None
        inicio = 0
    else:
        assert idx_header is not None
        if idx_titulo is None:
            # Se só encontrou Cantor, escolhe a primeira coluna não-índice diferente de Cantor
            cab = [_norm_header(c) for c in linhas_raw[idx_header]]
            for i, nome in enumerate(cab):
                if i != idx_cantor and nome not in INDICE_CANDIDATOS:
                    idx_titulo = i
                    break
            if idx_titulo is None:
                idx_titulo = 0
        inicio = idx_header + 1

    registros: List[Dict[str, str]] = []
    titulo_set = set(TITULO_CANDIDATOS)
    cantor_set = set(CANTOR_CANDIDATOS)

    for num_linha, row in enumerate(linhas_raw[inicio:], start=inicio + 1):
        if not row:
            continue
        titulo = (
            str(row[idx_titulo]).strip()
            if idx_titulo is not None
            and idx_titulo < len(row)
            and row[idx_titulo] is not None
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

        # Ignora linhas sem nome de música (linhas vazias, títulos de seção e legendas)
        if not titulo:
            continue

        # Ignora cabeçalhos repetidos no meio da planilha (ex.: Nº | Nome | Cantor)
        if _norm_header(titulo) in titulo_set and (
            not cantor or _norm_header(cantor) in cantor_set
        ):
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
            if not cantor and resultado.cantor_encontrado:
                cantor = resultado.cantor_encontrado.strip()

    louvor = db.adicionar_louvor(
        titulo=titulo,
        cantor=cantor,
        letra=letra,
        status=status,
        origem=ORIGEM_EXCEL,
        fonte_url=fonte_url,
    )
    return louvor, False


def _chave_duplicado(titulo: str, cantor: str) -> Tuple[str, str]:
    return (titulo.strip().lower(), cantor.strip().lower())


def importar_lote_excel(
    db: DatabaseManager,
    caminho_arquivo: str | Path,
    buscar_letras: bool = True,
    ignorar_duplicados: bool = True,
    adicionar_apresentacao: bool = False,
    on_progresso: Optional[Callable[[int, int, str], None]] = None,
    cancelar_flag: Optional[Callable[[], bool]] = None,
    max_workers: int = 5,
) -> Dict[str, object]:
    """Importa todos os louvores de uma planilha Excel em lote para o SQLite (com busca paralela)."""
    registros = ler_planilha_excel(caminho_arquivo)
    total = len(registros)

    importados: List[Louvor] = []
    duplicados = 0
    letras_encontradas = 0
    sem_letra = 0

    if not buscar_letras:
        for idx, reg in enumerate(registros, start=1):
            if cancelar_flag and cancelar_flag():
                break

            titulo = reg["titulo"]
            cantor = reg["cantor"]
            letra = reg["letra"]

            if on_progresso:
                on_progresso(idx, total, f"Importando ({idx}/{total}): {titulo} - {cantor}")

            if ignorar_duplicados:
                existente = db.buscar_por_titulo_cantor(titulo, cantor)
                if existente:
                    duplicados += 1
                    if adicionar_apresentacao and existente.id is not None:
                        db.adicionar_a_apresentacao(existente.id)
                    continue

            status = STATUS_PENDENTE if letra else STATUS_SEM_LETRA
            if not letra:
                sem_letra += 1

            louvor = db.adicionar_louvor(
                titulo=titulo,
                cantor=cantor,
                letra=letra,
                status=status,
                origem=ORIGEM_EXCEL,
                fonte_url="",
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

    # Modo com busca automática: filtra duplicados antes e paraleliza requisições HTTP
    pendentes: List[Dict[str, str]] = []
    chaves_na_fila = set()
    processados = 0

    for reg in registros:
        titulo = reg["titulo"]
        cantor = reg["cantor"]
        chave = _chave_duplicado(titulo, cantor)

        if ignorar_duplicados:
            if chave in chaves_na_fila:
                duplicados += 1
                processados += 1
                continue
            existente = db.buscar_por_titulo_cantor(titulo, cantor)
            if existente:
                duplicados += 1
                processados += 1
                if adicionar_apresentacao and existente.id is not None:
                    db.adicionar_a_apresentacao(existente.id)
                continue
            chaves_na_fila.add(chave)

        pendentes.append(reg)

    if on_progresso and duplicados > 0:
        on_progresso(
            processados,
            total,
            f"{duplicados} duplicado(s) ignorado(s). Iniciando busca de {len(pendentes)} música(s)...",
        )

    thread_local = threading.local()

    def _obter_scraper_thread() -> LyricsScraper:
        scraper = getattr(thread_local, "scraper", None)
        if scraper is None:
            scraper = LyricsScraper()
            thread_local.scraper = scraper
        return scraper

    def _buscar_item(reg: Dict[str, str]):
        if reg["letra"]:
            return reg, None
        scraper = _obter_scraper_thread()
        res = scraper.buscar_letra(reg["titulo"], reg["cantor"])
        return reg, res

    workers = max(1, min(max_workers, len(pendentes) or 1))
    iter_pendentes = iter(pendentes)
    em_andamento = set()

    with ThreadPoolExecutor(max_workers=workers) as executor:
        # Submete janela inicial de tarefas para responder rápido ao cancelamento
        for _ in range(workers):
            if cancelar_flag and cancelar_flag():
                break
            item = next(iter_pendentes, None)
            if item is None:
                break
            em_andamento.add(executor.submit(_buscar_item, item))

        while em_andamento:
            concluidas, em_andamento = wait(em_andamento, return_when=FIRST_COMPLETED)
            for fut in concluidas:
                processados += 1
                reg, res = fut.result()
                titulo = reg["titulo"]
                cantor = reg["cantor"]
                letra = reg["letra"]
                fonte_url = ""

                if letra:
                    status = STATUS_PENDENTE
                elif res is not None and res.encontrado and res.letra:
                    letra = res.letra
                    fonte_url = res.url
                    status = STATUS_LETRA_ENCONTRADA
                    letras_encontradas += 1
                    if not cantor and res.cantor_encontrado:
                        cantor = res.cantor_encontrado.strip()
                else:
                    status = STATUS_SEM_LETRA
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

                if on_progresso:
                    rotulo = f"{titulo} - {cantor}" if cantor else titulo
                    on_progresso(
                        processados,
                        total,
                        f"Processando ({processados}/{total}) | Encontradas: {letras_encontradas} | {rotulo}",
                    )

                if not (cancelar_flag and cancelar_flag()):
                    proximo = next(iter_pendentes, None)
                    if proximo is not None:
                        em_andamento.add(executor.submit(_buscar_item, proximo))

    return {
        "total_planilha": total,
        "importados": len(importados),
        "duplicados": duplicados,
        "letras_encontradas": letras_encontradas,
        "sem_letra": sem_letra,
        "louvores": importados,
    }


def buscar_letras_faltantes_biblioteca(
    db: DatabaseManager,
    louvor_ids: Optional[List[int]] = None,
    on_progresso: Optional[Callable[[int, int, str], None]] = None,
    cancelar_flag: Optional[Callable[[], bool]] = None,
    max_workers: int = 5,
) -> Dict[str, int]:
    """Re-busca letras online em paralelo para músicas sem letra já cadastradas na biblioteca."""
    if louvor_ids is not None:
        alvos = [
            l
            for lid in louvor_ids
            if (l := db.obter_louvor(lid)) is not None and not l.letra.strip()
        ]
    else:
        alvos = [l for l in db.listar_louvores() if not l.letra.strip()]

    total = len(alvos)
    if total == 0:
        return {"total": 0, "encontradas": 0, "nao_encontradas": 0}

    thread_local = threading.local()

    def _obter_scraper_thread() -> LyricsScraper:
        scraper = getattr(thread_local, "scraper", None)
        if scraper is None:
            scraper = LyricsScraper()
            thread_local.scraper = scraper
        return scraper

    def _buscar_louvor(louvor: Louvor):
        scraper = _obter_scraper_thread()
        res = scraper.buscar_letra(louvor.titulo, louvor.cantor)
        return louvor, res

    encontradas = 0
    nao_encontradas = 0
    processados = 0
    workers = max(1, min(max_workers, total))
    iter_alvos = iter(alvos)
    em_andamento = set()

    with ThreadPoolExecutor(max_workers=workers) as executor:
        for _ in range(workers):
            if cancelar_flag and cancelar_flag():
                break
            item = next(iter_alvos, None)
            if item is None:
                break
            em_andamento.add(executor.submit(_buscar_louvor, item))

        while em_andamento:
            concluidas, em_andamento = wait(em_andamento, return_when=FIRST_COMPLETED)
            for fut in concluidas:
                processados += 1
                louvor, res = fut.result()
                if res.encontrado and res.letra and louvor.id is not None:
                    cantor_final = louvor.cantor.strip() or res.cantor_encontrado.strip()
                    db.atualizar_louvor(
                        louvor_id=louvor.id,
                        titulo=louvor.titulo,
                        cantor=cantor_final,
                        letra=res.letra,
                        status=STATUS_LETRA_ENCONTRADA,
                        fonte_url=res.url,
                    )
                    encontradas += 1
                else:
                    nao_encontradas += 1

                if on_progresso:
                    rotulo = f"{louvor.titulo} - {louvor.cantor}" if louvor.cantor else louvor.titulo
                    on_progresso(
                        processados,
                        total,
                        f"Buscando ({processados}/{total}) | Encontradas: {encontradas} | {rotulo}",
                    )

                if not (cancelar_flag and cancelar_flag()):
                    proximo = next(iter_alvos, None)
                    if proximo is not None:
                        em_andamento.add(executor.submit(_buscar_louvor, proximo))

    return {
        "total": total,
        "encontradas": encontradas,
        "nao_encontradas": nao_encontradas,
    }


def criar_planilha_exemplo(caminho_destino: str | Path) -> Path:
    """Gera uma planilha Excel (.xlsx) modelo pronta para importação em lote ou individual."""
    destino = Path(caminho_destino)
    destino.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Louvores"

    ws.append(["Nome", "Cantor", "Letra"])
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
