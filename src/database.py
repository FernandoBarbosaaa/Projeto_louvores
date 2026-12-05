"""Camada de persistência SQLite para louvores, fila de apresentação e configurações visuais."""

from __future__ import annotations

import json
import sqlite3
from dataclasses import asdict
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional

from .models import (
    ORIGEM_EXCEL,
    ORIGEM_MANUAL,
    STATUS_APROVADO,
    STATUS_PENDENTE,
    STATUS_SEM_LETRA,
    ConfiguracaoVisual,
    ItemApresentacao,
    Louvor,
)


def _agora_iso() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


class DatabaseManager:
    """Gerencia o banco de dados SQLite permanente da aplicação."""

    def __init__(self, db_path: str | Path) -> None:
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._inicializar_tabelas()

    def _conectar(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys = ON;")
        return conn

    def _inicializar_tabelas(self) -> None:
        with self._conectar() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS louvores (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    titulo TEXT NOT NULL,
                    cantor TEXT NOT NULL DEFAULT '',
                    letra TEXT NOT NULL DEFAULT '',
                    status TEXT NOT NULL DEFAULT 'Pendente',
                    origem TEXT NOT NULL DEFAULT 'Manual',
                    fonte_url TEXT NOT NULL DEFAULT '',
                    criado_em TEXT NOT NULL,
                    atualizado_em TEXT NOT NULL
                );

                CREATE INDEX IF NOT EXISTS idx_louvores_titulo ON louvores(titulo);
                CREATE INDEX IF NOT EXISTS idx_louvores_cantor ON louvores(cantor);
                CREATE INDEX IF NOT EXISTS idx_louvores_origem ON louvores(origem);
                CREATE INDEX IF NOT EXISTS idx_louvores_status ON louvores(status);

                CREATE TABLE IF NOT EXISTS apresentacao_itens (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    louvor_id INTEGER NOT NULL,
                    ordem INTEGER NOT NULL,
                    FOREIGN KEY (louvor_id) REFERENCES louvores(id) ON DELETE CASCADE
                );

                CREATE INDEX IF NOT EXISTS idx_apresentacao_ordem ON apresentacao_itens(ordem);

                CREATE TABLE IF NOT EXISTS configuracoes_visuais (
                    chave TEXT PRIMARY KEY,
                    valor_json TEXT NOT NULL,
                    atualizado_em TEXT NOT NULL
                );
                """
            )

    @staticmethod
    def _row_para_louvor(row: sqlite3.Row) -> Louvor:
        return Louvor(
            id=row["id"],
            titulo=row["titulo"],
            cantor=row["cantor"],
            letra=row["letra"],
            status=row["status"],
            origem=row["origem"],
            fonte_url=row["fonte_url"],
            criado_em=row["criado_em"],
            atualizado_em=row["atualizado_em"],
        )

    # ------------------------------------------------------------------
    # CRUD de Louvores (Biblioteca independente do Excel)
    # ------------------------------------------------------------------

    def adicionar_louvor(
        self,
        titulo: str,
        cantor: str = "",
        letra: str = "",
        status: Optional[str] = None,
        origem: str = ORIGEM_MANUAL,
        fonte_url: str = "",
    ) -> Louvor:
        titulo_limpo = titulo.strip()
        cantor_limpo = cantor.strip()
        letra_limpa = letra.replace("\r\n", "\n").strip()

        if not titulo_limpo:
            raise ValueError("O nome do louvor é obrigatório.")

        if status is None:
            status = STATUS_PENDENTE if letra_limpa else STATUS_SEM_LETRA

        agora = _agora_iso()
        with self._conectar() as conn:
            cur = conn.execute(
                """
                INSERT INTO louvores (titulo, cantor, letra, status, origem, fonte_url, criado_em, atualizado_em)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    titulo_limpo,
                    cantor_limpo,
                    letra_limpa,
                    status,
                    origem,
                    fonte_url.strip(),
                    agora,
                    agora,
                ),
            )
            louvor_id = cur.lastrowid

        louvor = self.obter_louvor(int(louvor_id))
        assert louvor is not None
        return louvor

    def obter_louvor(self, louvor_id: int) -> Optional[Louvor]:
        with self._conectar() as conn:
            row = conn.execute("SELECT * FROM louvores WHERE id = ?", (louvor_id,)).fetchone()
        return self._row_para_louvor(row) if row else None

    def buscar_por_titulo_cantor(self, titulo: str, cantor: str = "") -> Optional[Louvor]:
        with self._conectar() as conn:
            row = conn.execute(
                """
                SELECT * FROM louvores
                WHERE LOWER(TRIM(titulo)) = LOWER(TRIM(?))
                  AND LOWER(TRIM(cantor)) = LOWER(TRIM(?))
                LIMIT 1
                """,
                (titulo, cantor),
            ).fetchone()
        return self._row_para_louvor(row) if row else None

    def listar_louvores(
        self,
        busca_titulo: str = "",
        busca_cantor: str = "",
        origem: str = "Todos",
        status: str = "Todos",
        busca_geral: str = "",
    ) -> List[Louvor]:
        query = "SELECT * FROM louvores WHERE 1=1"
        params: List[str] = []

        if busca_titulo.strip():
            query += " AND LOWER(titulo) LIKE LOWER(?)"
            params.append(f"%{busca_titulo.strip()}%")

        if busca_cantor.strip():
            query += " AND LOWER(cantor) LIKE LOWER(?)"
            params.append(f"%{busca_cantor.strip()}%")

        if busca_geral.strip():
            termo = f"%{busca_geral.strip()}%"
            query += " AND (LOWER(titulo) LIKE LOWER(?) OR LOWER(cantor) LIKE LOWER(?))"
            params.extend([termo, termo])

        if origem and origem != "Todos":
            query += " AND origem = ?"
            params.append(origem)

        if status and status != "Todos":
            query += " AND status = ?"
            params.append(status)

        query += " ORDER BY atualizado_em DESC, id DESC"

        with self._conectar() as conn:
            rows = conn.execute(query, params).fetchall()
        return [self._row_para_louvor(r) for r in rows]

    def atualizar_louvor(
        self,
        louvor_id: int,
        titulo: str,
        cantor: str,
        letra: str,
        status: str,
        fonte_url: Optional[str] = None,
    ) -> Louvor:
        titulo_limpo = titulo.strip()
        if not titulo_limpo:
            raise ValueError("O nome do louvor é obrigatório.")

        atual = self.obter_louvor(louvor_id)
        if atual is None:
            raise ValueError(f"Louvor ID {louvor_id} não encontrado.")

        agora = _agora_iso()
        url_final = atual.fonte_url if fonte_url is None else fonte_url.strip()

        with self._conectar() as conn:
            conn.execute(
                """
                UPDATE louvores
                SET titulo = ?, cantor = ?, letra = ?, status = ?, fonte_url = ?, atualizado_em = ?
                WHERE id = ?
                """,
                (
                    titulo_limpo,
                    cantor.strip(),
                    letra.replace("\r\n", "\n").strip(),
                    status,
                    url_final,
                    agora,
                    louvor_id,
                ),
            )

        atualizado = self.obter_louvor(louvor_id)
        assert atualizado is not None
        return atualizado

    def atualizar_status(self, louvor_id: int, novo_status: str) -> None:
        with self._conectar() as conn:
            conn.execute(
                "UPDATE louvores SET status = ?, atualizado_em = ? WHERE id = ?",
                (novo_status, _agora_iso(), louvor_id),
            )

    def excluir_louvor(self, louvor_id: int) -> None:
        with self._conectar() as conn:
            conn.execute("DELETE FROM louvores WHERE id = ?", (louvor_id,))
        self._normalizar_ordem_apresentacao()

    def limpar_biblioteca(self) -> int:
        """Exclui todos os louvores da biblioteca e limpa a fila de apresentação."""
        with self._conectar() as conn:
            total = conn.execute("SELECT COUNT(*) FROM louvores").fetchone()[0]
            conn.execute("DELETE FROM apresentacao_itens")
            conn.execute("DELETE FROM louvores")
        return int(total)

    def obter_estatisticas(self) -> Dict[str, int]:
        with self._conectar() as conn:
            total = conn.execute("SELECT COUNT(*) FROM louvores").fetchone()[0]
            aprovados = conn.execute(
                "SELECT COUNT(*) FROM louvores WHERE status = ?", (STATUS_APROVADO,)
            ).fetchone()[0]
            excel = conn.execute(
                "SELECT COUNT(*) FROM louvores WHERE origem = ?", (ORIGEM_EXCEL,)
            ).fetchone()[0]
            manual = conn.execute(
                "SELECT COUNT(*) FROM louvores WHERE origem = ?", (ORIGEM_MANUAL,)
            ).fetchone()[0]
            sem_letra = conn.execute(
                "SELECT COUNT(*) FROM louvores WHERE TRIM(letra) = ''"
            ).fetchone()[0]
            na_apresentacao = conn.execute("SELECT COUNT(*) FROM apresentacao_itens").fetchone()[0]

        return {
            "total": total,
            "aprovados": aprovados,
            "excel": excel,
            "manual": manual,
            "sem_letra": sem_letra,
            "na_apresentacao": na_apresentacao,
        }

    # ------------------------------------------------------------------
    # Fila da Apresentação PowerPoint (independente da exclusão da biblioteca)
    # ------------------------------------------------------------------

    def listar_apresentacao(self) -> List[ItemApresentacao]:
        with self._conectar() as conn:
            rows = conn.execute(
                """
                SELECT a.id AS item_id, a.ordem AS item_ordem, l.*
                FROM apresentacao_itens a
                INNER JOIN louvores l ON l.id = a.louvor_id
                ORDER BY a.ordem ASC, a.id ASC
                """
            ).fetchall()

        return [
            ItemApresentacao(
                item_id=row["item_id"],
                ordem=row["item_ordem"],
                louvor=self._row_para_louvor(row),
            )
            for row in rows
        ]

    def adicionar_a_apresentacao(
        self, louvor_id: int, permitir_duplicado: bool = False
    ) -> Optional[int]:
        if self.obter_louvor(louvor_id) is None:
            raise ValueError(f"Louvor ID {louvor_id} não encontrado na biblioteca.")

        with self._conectar() as conn:
            if not permitir_duplicado:
                existente = conn.execute(
                    "SELECT id FROM apresentacao_itens WHERE louvor_id = ?", (louvor_id,)
                ).fetchone()
                if existente:
                    return None

            max_ordem = conn.execute(
                "SELECT COALESCE(MAX(ordem), 0) FROM apresentacao_itens"
            ).fetchone()[0]
            cur = conn.execute(
                "INSERT INTO apresentacao_itens (louvor_id, ordem) VALUES (?, ?)",
                (louvor_id, max_ordem + 1),
            )
            return int(cur.lastrowid)

    def adicionar_varios_a_apresentacao(
        self, louvor_ids: List[int], permitir_duplicado: bool = False
    ) -> int:
        adicionados = 0
        for lid in louvor_ids:
            res = self.adicionar_a_apresentacao(lid, permitir_duplicado=permitir_duplicado)
            if res is not None:
                adicionados += 1
        return adicionados

    def remover_da_apresentacao(self, item_id: int) -> None:
        """Remove uma música apenas da apresentação, preservando-a na biblioteca."""
        with self._conectar() as conn:
            conn.execute("DELETE FROM apresentacao_itens WHERE id = ?", (item_id,))
        self._normalizar_ordem_apresentacao()

    def limpar_apresentacao(self) -> None:
        """Limpa toda a fila de apresentação sem excluir nenhuma música da biblioteca."""
        with self._conectar() as conn:
            conn.execute("DELETE FROM apresentacao_itens")

    def mover_item_apresentacao(self, item_id: int, direcao: str) -> bool:
        """Move item na apresentação: 'up', 'down', 'top' ou 'bottom'."""
        itens = self.listar_apresentacao()
        ids = [it.item_id for it in itens]
        if item_id not in ids:
            return False

        idx = ids.index(item_id)
        if direcao == "up":
            if idx == 0:
                return False
            ids[idx - 1], ids[idx] = ids[idx], ids[idx - 1]
        elif direcao == "down":
            if idx >= len(ids) - 1:
                return False
            ids[idx + 1], ids[idx] = ids[idx], ids[idx + 1]
        elif direcao == "top":
            if idx == 0:
                return False
            ids.insert(0, ids.pop(idx))
        elif direcao == "bottom":
            if idx >= len(ids) - 1:
                return False
            ids.append(ids.pop(idx))
        else:
            raise ValueError(f"Direção inválida: {direcao}")

        self.reordenar_apresentacao(ids)
        return True

    def reordenar_apresentacao(self, item_ids_ordenados: List[int]) -> None:
        with self._conectar() as conn:
            for nova_ordem, iid in enumerate(item_ids_ordenados, start=1):
                conn.execute(
                    "UPDATE apresentacao_itens SET ordem = ? WHERE id = ?",
                    (nova_ordem, iid),
                )

    def _normalizar_ordem_apresentacao(self) -> None:
        with self._conectar() as conn:
            rows = conn.execute(
                "SELECT id FROM apresentacao_itens ORDER BY ordem ASC, id ASC"
            ).fetchall()
            for nova_ordem, row in enumerate(rows, start=1):
                conn.execute(
                    "UPDATE apresentacao_itens SET ordem = ? WHERE id = ?",
                    (nova_ordem, row["id"]),
                )

    # ------------------------------------------------------------------
    # Configurações Visuais Salvas do PowerPoint
    # ------------------------------------------------------------------

    def obter_config_visual(self) -> ConfiguracaoVisual:
        padrao = ConfiguracaoVisual()
        with self._conectar() as conn:
            row = conn.execute(
                "SELECT valor_json FROM configuracoes_visuais WHERE chave = 'pptx_visual'"
            ).fetchone()

        if not row:
            return padrao

        try:
            dados = json.loads(row["valor_json"])
            campos_validos = asdict(padrao)
            for k, v in dados.items():
                if k in campos_validos:
                    campos_validos[k] = v
            return ConfiguracaoVisual(**campos_validos)
        except Exception:
            return padrao

    def salvar_config_visual(self, config: ConfiguracaoVisual) -> None:
        payload = json.dumps(asdict(config), ensure_ascii=False)
        agora = _agora_iso()
        with self._conectar() as conn:
            conn.execute(
                """
                INSERT INTO configuracoes_visuais (chave, valor_json, atualizado_em)
                VALUES ('pptx_visual', ?, ?)
                ON CONFLICT(chave) DO UPDATE SET
                    valor_json = excluded.valor_json,
                    atualizado_em = excluded.atualizado_em
                """,
                (payload, agora),
            )
