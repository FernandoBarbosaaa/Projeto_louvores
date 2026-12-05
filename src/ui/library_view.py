"""Tela 'MINHA BIBLIOTECA DE LOUVORES' + gerenciamento da Apresentação PowerPoint (Seções 11.3, 11.4 e 11.5)."""

from __future__ import annotations

import os
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Callable, List, Optional

import customtkinter as ctk

from ..database import DatabaseManager
from ..excel_importer import buscar_letras_faltantes_biblioteca
from ..models import ORIGEM_EXCEL, ORIGEM_MANUAL, STATUS_APROVADO, STATUS_OPTIONS, Louvor
from ..pptx_generator import gerar_apresentacoes_individuais_pptx
from .add_song_dialog import AddSongDialog
from .edit_song_dialog import EditSongDialog


def _configurar_estilo_treeview() -> None:
    style = ttk.Style()
    try:
        style.theme_use("clam")
    except Exception:
        pass
    style.configure(
        "Dark.Treeview",
        background="#1E293B",
        foreground="#F8FAFC",
        fieldbackground="#1E293B",
        rowheight=30,
        borderwidth=0,
        font=("Segoe UI", 10),
    )
    style.configure(
        "Dark.Treeview.Heading",
        background="#0F172A",
        foreground="#E2E8F0",
        relief="flat",
        font=("Segoe UI", 10, "bold"),
        padding=(6, 6),
    )
    style.map(
        "Dark.Treeview",
        background=[("selected", "#2563EB")],
        foreground=[("selected", "#FFFFFF")],
    )
    style.map(
        "Dark.Treeview.Heading",
        background=[("active", "#1E293B")],
    )


class LibraryView(ctk.CTkFrame):
    """Tela principal 'MINHA BIBLIOTECA DE LOUVORES' integrada com a fila de Apresentação."""

    def __init__(
        self,
        master,
        db: DatabaseManager,
        pasta_saida_padrao: Path,
        on_open_visual_config: Optional[Callable[[], None]] = None,
        on_status_message: Optional[Callable[[str], None]] = None,
    ) -> None:
        super().__init__(master, fg_color="transparent")
        self.db = db
        self.pasta_saida_padrao = pasta_saida_padrao
        self.on_open_visual_config = on_open_visual_config
        self.on_status_message = on_status_message
        self._buscando_faltantes = False
        self._cancelar_busca = False
        self._gerando_pptx = False

        _configurar_estilo_treeview()
        self._construir_ui()
        self.atualizar_tudo()

    def _construir_ui(self) -> None:
        self.grid_columnconfigure(0, weight=3)
        self.grid_columnconfigure(1, weight=2)
        self.grid_rowconfigure(2, weight=1)

        # ------------------------------------------------------------------
        # Linha 0: Título + Botão "ADICIONAR LOUVOR" + Cards de Estatísticas
        # ------------------------------------------------------------------
        topo = ctk.CTkFrame(self, fg_color="transparent")
        topo.grid(row=0, column=0, columnspan=2, sticky="ew", padx=16, pady=(14, 8))
        topo.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            topo,
            text="MINHA BIBLIOTECA DE LOUVORES",
            font=ctk.CTkFont(size=24, weight="bold"),
        ).grid(row=0, column=0, sticky="w")

        ctk.CTkLabel(
            topo,
            text=(
                "Biblioteca permanente no SQLite, totalmente independente do Excel. "
                "Pesquise, edite, aprove e monte apresentações sob medida."
            ),
            text_color="#94A3B8",
            font=ctk.CTkFont(size=12),
        ).grid(row=1, column=0, sticky="w", pady=(2, 0))

        ctk.CTkButton(
            topo,
            text="+ ADICIONAR LOUVOR",
            height=42,
            width=210,
            fg_color="#16A34A",
            hover_color="#15803D",
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self.abrir_modal_adicionar,
        ).grid(row=0, column=1, rowspan=2, sticky="e", padx=(12, 0))

        # Cards de estatísticas
        stats_bar = ctk.CTkFrame(self, fg_color="transparent")
        stats_bar.grid(row=1, column=0, columnspan=2, sticky="ew", padx=16, pady=(0, 10))
        stats_bar.grid_columnconfigure((0, 1, 2, 3, 4), weight=1)

        self.lbl_stat_total = self._criar_card_stat(stats_bar, 0, "Total na Biblioteca", "0", "#38BDF8")
        self.lbl_stat_aprov = self._criar_card_stat(stats_bar, 1, "Aprovados", "0", "#4ADE80")
        self.lbl_stat_excel = self._criar_card_stat(stats_bar, 2, "Origem: Excel", "0", "#0EA5E9")
        self.lbl_stat_manual = self._criar_card_stat(stats_bar, 3, "Origem: Manual", "0", "#C084FC")
        self.lbl_stat_apres = self._criar_card_stat(stats_bar, 4, "Na Apresentação", "0", "#FACC15")

        # ------------------------------------------------------------------
        # Coluna 0 (Esquerda): Biblioteca + Filtros + Ações
        # ------------------------------------------------------------------
        painel_bib = ctk.CTkFrame(self)
        painel_bib.grid(row=2, column=0, sticky="nsew", padx=(16, 8), pady=(0, 14))
        painel_bib.grid_columnconfigure(0, weight=1)
        painel_bib.grid_rowconfigure(2, weight=1)

        # Barra de pesquisa (Louvor + Cantor + Origem + Status)
        filtros = ctk.CTkFrame(painel_bib, fg_color="#0F172A", corner_radius=8)
        filtros.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 6))
        filtros.grid_columnconfigure((0, 1), weight=2)
        filtros.grid_columnconfigure((2, 3), weight=1)

        ctk.CTkLabel(filtros, text="Pesquisar louvor", font=ctk.CTkFont(size=11)).grid(
            row=0, column=0, sticky="w", padx=8, pady=(6, 0)
        )
        ctk.CTkLabel(filtros, text="Pesquisar cantor", font=ctk.CTkFont(size=11)).grid(
            row=0, column=1, sticky="w", padx=8, pady=(6, 0)
        )
        ctk.CTkLabel(filtros, text="Origem", font=ctk.CTkFont(size=11)).grid(
            row=0, column=2, sticky="w", padx=8, pady=(6, 0)
        )
        ctk.CTkLabel(filtros, text="Status", font=ctk.CTkFont(size=11)).grid(
            row=0, column=3, sticky="w", padx=8, pady=(6, 0)
        )

        self.entry_busca_titulo = ctk.CTkEntry(
            filtros, placeholder_text="Nome do louvor...", height=32
        )
        self.entry_busca_titulo.grid(row=1, column=0, sticky="ew", padx=8, pady=(2, 8))
        self.entry_busca_titulo.bind("<KeyRelease>", lambda _e: self.atualizar_biblioteca())

        self.entry_busca_cantor = ctk.CTkEntry(
            filtros, placeholder_text="Nome do cantor...", height=32
        )
        self.entry_busca_cantor.grid(row=1, column=1, sticky="ew", padx=8, pady=(2, 8))
        self.entry_busca_cantor.bind("<KeyRelease>", lambda _e: self.atualizar_biblioteca())

        self.opt_filtro_origem = ctk.CTkOptionMenu(
            filtros,
            values=["Todos", ORIGEM_EXCEL, ORIGEM_MANUAL],
            height=32,
            command=lambda _v: self.atualizar_biblioteca(),
        )
        self.opt_filtro_origem.set("Todos")
        self.opt_filtro_origem.grid(row=1, column=2, sticky="ew", padx=6, pady=(2, 8))

        self.opt_filtro_status = ctk.CTkOptionMenu(
            filtros,
            values=["Todos"] + STATUS_OPTIONS,
            height=32,
            command=lambda _v: self.atualizar_biblioteca(),
        )
        self.opt_filtro_status.set("Todos")
        self.opt_filtro_status.grid(row=1, column=3, sticky="ew", padx=6, pady=(2, 8))

        ctk.CTkButton(
            filtros,
            text="Limpar",
            width=68,
            height=32,
            fg_color="#334155",
            hover_color="#475569",
            command=self._limpar_filtros,
        ).grid(row=1, column=4, padx=(4, 8), pady=(2, 8))

        # Dica de seleção múltipla + botões Selecionar Todos / Desmarcar
        legenda = ctk.CTkFrame(painel_bib, fg_color="transparent")
        legenda.grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 4))
        legenda.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(
            legenda,
            text=(
                "Dica: duplo clique edita  |  Ctrl+A seleciona todos  |  Ctrl/Shift seleciona vários"
            ),
            text_color="#94A3B8",
            font=ctk.CTkFont(size=11),
        ).grid(row=0, column=0, sticky="w")

        self.lbl_contagem_filtro = ctk.CTkLabel(
            legenda, text="0 música(s)", text_color="#38BDF8", font=ctk.CTkFont(size=11, weight="bold")
        )
        self.lbl_contagem_filtro.grid(row=0, column=1, sticky="e", padx=(8, 8))

        ctk.CTkButton(
            legenda,
            text="Selecionar Todos",
            width=118,
            height=26,
            fg_color="#1D4ED8",
            hover_color="#1E40AF",
            font=ctk.CTkFont(size=11, weight="bold"),
            command=self._selecionar_todos_biblioteca,
        ).grid(row=0, column=2, padx=(0, 4))

        ctk.CTkButton(
            legenda,
            text="Desmarcar",
            width=82,
            height=26,
            fg_color="#334155",
            hover_color="#475569",
            font=ctk.CTkFont(size=11),
            command=self._desmarcar_todos_biblioteca,
        ).grid(row=0, column=3)

        # Tabela da Biblioteca
        tree_wrap = ctk.CTkFrame(painel_bib, fg_color="transparent")
        tree_wrap.grid(row=2, column=0, sticky="nsew", padx=10, pady=(0, 6))
        tree_wrap.grid_columnconfigure(0, weight=1)
        tree_wrap.grid_rowconfigure(0, weight=1)

        self.tree_bib = ttk.Treeview(
            tree_wrap,
            columns=("id", "titulo", "cantor", "status", "origem", "estrofes"),
            show="headings",
            style="Dark.Treeview",
            selectmode="extended",
        )
        colunas = [
            ("id", "ID", 46, "center"),
            ("titulo", "Louvor", 220, "w"),
            ("cantor", "Cantor / Intérprete", 160, "w"),
            ("status", "Status", 118, "center"),
            ("origem", "Origem", 78, "center"),
            ("estrofes", "Estrofes", 68, "center"),
        ]
        for cid, label, width, anchor in colunas:
            self.tree_bib.heading(cid, text=label)
            self.tree_bib.column(cid, width=width, minwidth=44, anchor=anchor)

        self.tree_bib.tag_configure("origem_excel", foreground="#7DD3FC")
        self.tree_bib.tag_configure("origem_manual", foreground="#E9D5FF")
        self.tree_bib.tag_configure("status_aprovado", foreground="#86EFAC")
        self.tree_bib.tag_configure("status_sem_letra", foreground="#FCA5A5")

        self.tree_bib.grid(row=0, column=0, sticky="nsew")
        self.tree_bib.bind("<Double-1>", lambda _e: self._editar_selecionada())
        self.tree_bib.bind("<Control-a>", self._selecionar_todos_biblioteca)
        self.tree_bib.bind("<Control-A>", self._selecionar_todos_biblioteca)
        self.tree_bib.bind("<<TreeviewSelect>>", lambda _e: self._atualizar_contagem_selecao())

        sb_bib = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree_bib.yview)
        self.tree_bib.configure(yscrollcommand=sb_bib.set)
        sb_bib.grid(row=0, column=1, sticky="ns")

        # Botões de ação da Biblioteca
        acoes_bib = ctk.CTkFrame(painel_bib, fg_color="transparent")
        acoes_bib.grid(row=3, column=0, sticky="ew", padx=10, pady=(2, 10))
        acoes_bib.grid_columnconfigure((0, 1, 2, 3), weight=1)

        ctk.CTkButton(
            acoes_bib,
            text="Editar / Alterar Letra",
            height=34,
            fg_color="#2563EB",
            hover_color="#1D4ED8",
            command=self._editar_selecionada,
        ).grid(row=0, column=0, sticky="ew", padx=(0, 4), pady=(0, 6))

        ctk.CTkButton(
            acoes_bib,
            text="Aprovar Selecionadas",
            height=34,
            fg_color="#0D9488",
            hover_color="#0F766E",
            command=self._aprovar_selecionadas,
        ).grid(row=0, column=1, sticky="ew", padx=4, pady=(0, 6))

        ctk.CTkButton(
            acoes_bib,
            text="Excluir da Biblioteca",
            height=34,
            fg_color="#B91C1C",
            hover_color="#991B1B",
            command=self._excluir_selecionadas,
        ).grid(row=0, column=2, sticky="ew", padx=4, pady=(0, 6))

        ctk.CTkButton(
            acoes_bib,
            text="PPTX só Selecionadas",
            height=34,
            fg_color="#7C3AED",
            hover_color="#6D28D9",
            command=self._gerar_pptx_somente_selecionadas_biblioteca,
        ).grid(row=0, column=3, sticky="ew", padx=(4, 0), pady=(0, 6))

        self.btn_buscar_faltantes = ctk.CTkButton(
            acoes_bib,
            text="Buscar Letras Faltantes",
            height=34,
            fg_color="#0284C7",
            hover_color="#0369A1",
            command=self._buscar_letras_faltantes,
        )
        self.btn_buscar_faltantes.grid(row=1, column=0, columnspan=2, sticky="ew", padx=(0, 4), pady=(0, 6))

        ctk.CTkButton(
            acoes_bib,
            text="Limpar Biblioteca",
            height=34,
            fg_color="#475569",
            hover_color="#334155",
            command=self._limpar_biblioteca,
        ).grid(row=1, column=2, columnspan=2, sticky="ew", padx=(4, 0), pady=(0, 6))

        ctk.CTkButton(
            acoes_bib,
            text="Adicionar Selecionada(s) à Apresentação PowerPoint  ➜",
            height=38,
            fg_color="#16A34A",
            hover_color="#15803D",
            font=ctk.CTkFont(size=13, weight="bold"),
            command=self._adicionar_selecionadas_apresentacao,
        ).grid(row=2, column=0, columnspan=4, sticky="ew")

        # ------------------------------------------------------------------
        # Coluna 1 (Direita): Lista da Apresentação PowerPoint (11.4 e 11.5)
        # ------------------------------------------------------------------
        painel_apres = ctk.CTkFrame(self)
        painel_apres.grid(row=2, column=1, sticky="nsew", padx=(8, 16), pady=(0, 14))
        painel_apres.grid_columnconfigure(0, weight=1)
        painel_apres.grid_rowconfigure(1, weight=1)

        topo_ap = ctk.CTkFrame(painel_apres, fg_color="transparent")
        topo_ap.grid(row=0, column=0, sticky="ew", padx=12, pady=(10, 6))
        topo_ap.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            topo_ap,
            text="APRESENTAÇÃO POWERPOINT",
            font=ctk.CTkFont(size=16, weight="bold"),
            text_color="#FACC15",
        ).grid(row=0, column=0, sticky="w")

        ctk.CTkLabel(
            topo_ap,
            text="Ordem exata dos slides. Remover daqui NÃO exclui da biblioteca.",
            text_color="#94A3B8",
            font=ctk.CTkFont(size=11),
        ).grid(row=1, column=0, sticky="w")

        # Lista da apresentação
        tree_ap_wrap = ctk.CTkFrame(painel_apres, fg_color="transparent")
        tree_ap_wrap.grid(row=1, column=0, sticky="nsew", padx=10, pady=(0, 6))
        tree_ap_wrap.grid_columnconfigure(0, weight=1)
        tree_ap_wrap.grid_rowconfigure(0, weight=1)

        self.tree_apres = ttk.Treeview(
            tree_ap_wrap,
            columns=("ordem", "titulo", "cantor", "status"),
            show="headings",
            style="Dark.Treeview",
            selectmode="extended",
        )
        for cid, label, width, anchor in [
            ("ordem", "#", 36, "center"),
            ("titulo", "Louvor", 170, "w"),
            ("cantor", "Cantor", 115, "w"),
            ("status", "Status", 95, "center"),
        ]:
            self.tree_apres.heading(cid, text=label)
            self.tree_apres.column(cid, width=width, minwidth=34, anchor=anchor)

        self.tree_apres.grid(row=0, column=0, sticky="nsew")
        self.tree_apres.bind("<Control-a>", self._selecionar_todos_apresentacao)
        self.tree_apres.bind("<Control-A>", self._selecionar_todos_apresentacao)
        sb_ap = ttk.Scrollbar(tree_ap_wrap, orient="vertical", command=self.tree_apres.yview)
        self.tree_apres.configure(yscrollcommand=sb_ap.set)
        sb_ap.grid(row=0, column=1, sticky="ns")

        # Controles de reordenação e remoção
        ord_bar = ctk.CTkFrame(painel_apres, fg_color="transparent")
        ord_bar.grid(row=2, column=0, sticky="ew", padx=10, pady=(2, 6))
        ord_bar.grid_columnconfigure((0, 1, 2, 3), weight=1)

        ctk.CTkButton(
            ord_bar, text="▲ Subir", height=30, fg_color="#334155", hover_color="#475569",
            command=lambda: self._mover_item_apresentacao("up")
        ).grid(row=0, column=0, sticky="ew", padx=(0, 3))

        ctk.CTkButton(
            ord_bar, text="▼ Descer", height=30, fg_color="#334155", hover_color="#475569",
            command=lambda: self._mover_item_apresentacao("down")
        ).grid(row=0, column=1, sticky="ew", padx=3)

        ctk.CTkButton(
            ord_bar, text="⤒ Topo", height=30, fg_color="#334155", hover_color="#475569",
            command=lambda: self._mover_item_apresentacao("top")
        ).grid(row=0, column=2, sticky="ew", padx=3)

        ctk.CTkButton(
            ord_bar, text="⤓ Fim", height=30, fg_color="#334155", hover_color="#475569",
            command=lambda: self._mover_item_apresentacao("bottom")
        ).grid(row=0, column=3, sticky="ew", padx=(3, 0))

        rem_bar = ctk.CTkFrame(painel_apres, fg_color="transparent")
        rem_bar.grid(row=3, column=0, sticky="ew", padx=10, pady=(0, 8))
        rem_bar.grid_columnconfigure((0, 1), weight=1)

        ctk.CTkButton(
            rem_bar,
            text="Remover da Apresentação",
            height=32,
            fg_color="#D97706",
            hover_color="#B45309",
            command=self._remover_da_apresentacao,
        ).grid(row=0, column=0, sticky="ew", padx=(0, 4))

        ctk.CTkButton(
            rem_bar,
            text="Limpar Lista",
            height=32,
            fg_color="#475569",
            hover_color="#334155",
            command=self._limpar_apresentacao,
        ).grid(row=0, column=1, sticky="ew", padx=(4, 0))

        # Resumo das Configurações Visuais Salvas
        cfg_box = ctk.CTkFrame(painel_apres, fg_color="#0F172A", corner_radius=8)
        cfg_box.grid(row=4, column=0, sticky="ew", padx=10, pady=(0, 8))
        cfg_box.grid_columnconfigure(0, weight=1)

        self.lbl_resumo_visual = ctk.CTkLabel(
            cfg_box,
            text="Visual salvo: ...",
            justify="left",
            anchor="w",
            text_color="#CBD5E1",
            font=ctk.CTkFont(size=11),
        )
        self.lbl_resumo_visual.grid(row=0, column=0, sticky="ew", padx=10, pady=8)

        if self.on_open_visual_config:
            ctk.CTkButton(
                cfg_box,
                text="Configurar Visual",
                width=120,
                height=28,
                fg_color="#334155",
                hover_color="#475569",
                command=self.on_open_visual_config,
            ).grid(row=0, column=1, padx=(4, 8), pady=8)

        # Botão principal de geração do PowerPoint
        self.btn_gerar_pptx = ctk.CTkButton(
            painel_apres,
            text="GERAR POWERPOINTS (1 POR LOUVOR)",
            height=46,
            fg_color="#2563EB",
            hover_color="#1D4ED8",
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self._gerar_pptx_da_fila,
        )
        self.btn_gerar_pptx.grid(row=5, column=0, sticky="ew", padx=10, pady=(0, 10))

    @staticmethod
    def _criar_card_stat(
        parent, col: int, titulo: str, valor: str, cor_valor: str
    ) -> ctk.CTkLabel:
        card = ctk.CTkFrame(parent, corner_radius=8)
        card.grid(row=0, column=col, sticky="ew", padx=4)
        ctk.CTkLabel(
            card, text=titulo, text_color="#94A3B8", font=ctk.CTkFont(size=11)
        ).pack(anchor="w", padx=10, pady=(6, 0))
        lbl_val = ctk.CTkLabel(
            card,
            text=valor,
            text_color=cor_valor,
            font=ctk.CTkFont(size=20, weight="bold"),
        )
        lbl_val.pack(anchor="w", padx=10, pady=(0, 6))
        return lbl_val

    # ------------------------------------------------------------------
    # Atualização de dados
    # ------------------------------------------------------------------

    def atualizar_tudo(self) -> None:
        self.atualizar_biblioteca()
        self.atualizar_apresentacao()
        self.atualizar_resumo_visual()
        self.atualizar_estatisticas()

    def atualizar_estatisticas(self) -> None:
        st = self.db.obter_estatisticas()
        self.lbl_stat_total.configure(text=str(st["total"]))
        self.lbl_stat_aprov.configure(text=str(st["aprovados"]))
        self.lbl_stat_excel.configure(text=str(st["excel"]))
        self.lbl_stat_manual.configure(text=str(st["manual"]))
        self.lbl_stat_apres.configure(text=str(st["na_apresentacao"]))

    def atualizar_resumo_visual(self) -> None:
        cfg = self.db.obter_config_visual()
        fundo_desc = (
            f"Imagem: {Path(cfg.imagem_fundo).name}"
            if cfg.imagem_fundo and Path(cfg.imagem_fundo).exists()
            else f"Cor sólida: {cfg.cor_fundo}"
        )
        resumo = (
            f"Config. Visual Salva ({cfg.proporcao_slide}): {cfg.fonte_nome} {cfg.tamanho_fonte_letra}pt "
            f"| {fundo_desc}\n"
            f"Alinhamento: {cfg.alinhamento_horizontal}/{cfg.alinhamento_vertical} "
            f"| Máx. {cfg.max_linhas_por_slide} linhas/slide"
        )
        self.lbl_resumo_visual.configure(text=resumo)

    def atualizar_biblioteca(self) -> None:
        titulo = self.entry_busca_titulo.get()
        cantor = self.entry_busca_cantor.get()
        origem = self.opt_filtro_origem.get()
        status = self.opt_filtro_status.get()

        louvores = self.db.listar_louvores(
            busca_titulo=titulo,
            busca_cantor=cantor,
            origem=origem,
            status=status,
        )

        for item in self.tree_bib.get_children():
            self.tree_bib.delete(item)

        for l in louvores:
            if not l.letra.strip():
                tag = "status_sem_letra"
            elif l.status == STATUS_APROVADO:
                tag = "status_aprovado"
            elif l.origem == ORIGEM_EXCEL:
                tag = "origem_excel"
            else:
                tag = "origem_manual"

            origem_txt = "Excel" if l.origem == ORIGEM_EXCEL else "Manual"
            self.tree_bib.insert(
                "",
                "end",
                iid=str(l.id),
                values=(l.id, l.titulo, l.cantor, l.status, origem_txt, l.contar_estrofes()),
                tags=(tag,),
            )

        self._total_exibido_bib = len(louvores)
        self._atualizar_contagem_selecao()

    def _atualizar_contagem_selecao(self) -> None:
        total = getattr(self, "_total_exibido_bib", len(self.tree_bib.get_children()))
        qtd_sel = len(self.tree_bib.selection())
        if qtd_sel > 0:
            self.lbl_contagem_filtro.configure(
                text=f"{total} exibida(s) | {qtd_sel} selecionada(s)"
            )
        else:
            self.lbl_contagem_filtro.configure(text=f"{total} música(s) exibida(s)")

    def _selecionar_todos_biblioteca(self, _event=None) -> str:
        todos = self.tree_bib.get_children()
        if todos:
            self.tree_bib.selection_set(todos)
            self.tree_bib.focus(todos[0])
        self._atualizar_contagem_selecao()
        return "break"

    def _desmarcar_todos_biblioteca(self) -> None:
        self.tree_bib.selection_remove(self.tree_bib.selection())
        self._atualizar_contagem_selecao()

    def _selecionar_todos_apresentacao(self, _event=None) -> str:
        todos = self.tree_apres.get_children()
        if todos:
            self.tree_apres.selection_set(todos)
            self.tree_apres.focus(todos[0])
        return "break"

    def atualizar_apresentacao(self, manter_selecao_item_id: Optional[int] = None) -> None:
        for item in self.tree_apres.get_children():
            self.tree_apres.delete(item)

        itens = self.db.listar_apresentacao()
        for it in itens:
            self.tree_apres.insert(
                "",
                "end",
                iid=str(it.item_id),
                values=(it.ordem, it.louvor.titulo, it.louvor.cantor, it.louvor.status),
            )

        if manter_selecao_item_id is not None and self.tree_apres.exists(str(manter_selecao_item_id)):
            self.tree_apres.selection_set(str(manter_selecao_item_id))
            self.tree_apres.see(str(manter_selecao_item_id))

    def _limpar_filtros(self) -> None:
        self.entry_busca_titulo.delete(0, "end")
        self.entry_busca_cantor.delete(0, "end")
        self.opt_filtro_origem.set("Todos")
        self.opt_filtro_status.set("Todos")
        self.atualizar_biblioteca()

    # ------------------------------------------------------------------
    # Ações da Biblioteca
    # ------------------------------------------------------------------

    def abrir_modal_adicionar(self) -> None:
        def on_saved(louvor: Louvor, adicionado_apresentacao: bool) -> None:
            self.atualizar_tudo()
            msg = f"Louvor '{louvor.titulo}' salvo na biblioteca SQLite."
            if adicionado_apresentacao:
                msg += " Também adicionado à apresentação!"
            if self.on_status_message:
                self.on_status_message(msg)

        AddSongDialog(self.winfo_toplevel(), self.db, on_saved=on_saved)

    def _editar_selecionada(self) -> None:
        sel = self.tree_bib.selection()
        if not sel:
            messagebox.showinfo("Selecione um louvor", "Selecione uma música na biblioteca para editar.")
            return
        louvor = self.db.obter_louvor(int(sel[0]))
        if not louvor:
            return

        def on_saved(atualizado: Louvor) -> None:
            self.atualizar_tudo()
            if self.on_status_message:
                self.on_status_message(f"Louvor '{atualizado.titulo}' atualizado (Status: {atualizado.status}).")

        EditSongDialog(self.winfo_toplevel(), self.db, louvor, on_saved=on_saved)

    def _aprovar_selecionadas(self) -> None:
        sel = self.tree_bib.selection()
        if not sel:
            messagebox.showinfo("Selecione músicas", "Selecione uma ou mais músicas para aprovar.")
            return
        for sid in sel:
            self.db.atualizar_status(int(sid), STATUS_APROVADO)
        self.atualizar_tudo()
        if self.on_status_message:
            self.on_status_message(f"{len(sel)} música(s) marcada(s) como Aprovado.")

    def _excluir_selecionadas(self) -> None:
        sel = self.tree_bib.selection()
        if not sel:
            messagebox.showinfo("Selecione músicas", "Selecione uma ou mais músicas para excluir.")
            return

        qtd = len(sel)
        if not messagebox.askyesno(
            "Confirmar exclusão permanente",
            f"Tem certeza que deseja excluir {qtd} música(s) permanentemente da biblioteca SQLite?",
        ):
            return

        for sid in sel:
            self.db.excluir_louvor(int(sid))
        self.atualizar_tudo()
        if self.on_status_message:
            self.on_status_message(f"{qtd} música(s) excluída(s) da biblioteca.")

    def _limpar_biblioteca(self) -> None:
        st = self.db.obter_estatisticas()
        if st["total"] == 0:
            messagebox.showinfo("Biblioteca vazia", "A biblioteca já está vazia.")
            return
        if not messagebox.askyesno(
            "Limpar toda a biblioteca",
            f"Tem certeza que deseja excluir TODAS as {st['total']} música(s) da biblioteca?\n"
            "Essa ação também limpa a lista da apresentação atual e não pode ser desfeita.",
        ):
            return
        removidos = self.db.limpar_biblioteca()
        self.atualizar_tudo()
        if self.on_status_message:
            self.on_status_message(f"Biblioteca limpa ({removidos} música(s) removida(s)).")

    def _buscar_letras_faltantes(self) -> None:
        if self._buscando_faltantes:
            self._cancelar_busca = True
            self.btn_buscar_faltantes.configure(text="Cancelando busca...")
            return

        sel = self.tree_bib.selection()
        if sel:
            selecionadas_ids = [int(sid) for sid in sel]
            alvos = [
                lid
                for lid in selecionadas_ids
                if (l := self.db.obter_louvor(lid)) is not None and not l.letra.strip()
            ]
            if not alvos:
                alvos = None
        else:
            alvos = None

        qtd_sem_letra = (
            len(alvos)
            if alvos is not None
            else self.db.obter_estatisticas()["sem_letra"]
        )
        if qtd_sem_letra == 0:
            messagebox.showinfo(
                "Tudo preenchido",
                "Não há músicas sem letra na biblioteca no momento.",
            )
            return

        escopo = (
            f"{qtd_sem_letra} música(s) selecionada(s) sem letra"
            if alvos is not None
            else f"todas as {qtd_sem_letra} música(s) sem letra da biblioteca"
        )
        if not messagebox.askyesno(
            "Buscar letras faltantes",
            f"Deseja buscar letras online automaticamente para {escopo}?",
        ):
            return

        self._buscando_faltantes = True
        self._cancelar_busca = False
        self.btn_buscar_faltantes.configure(
            text="Cancelar Busca de Letras",
            fg_color="#B91C1C",
            hover_color="#991B1B",
        )

        def on_prog(atual: int, total: int, texto: str) -> None:
            def _ui() -> None:
                if self.on_status_message:
                    self.on_status_message(texto)
                if atual % 10 == 0 or atual == total:
                    self.atualizar_tudo()

            self.after(0, _ui)

        def worker() -> None:
            try:
                resumo = buscar_letras_faltantes_biblioteca(
                    db=self.db,
                    louvor_ids=alvos,
                    on_progresso=on_prog,
                    cancelar_flag=lambda: self._cancelar_busca,
                )
                self.after(0, lambda: self._concluir_busca_faltantes(resumo, None))
            except Exception as exc:
                self.after(0, lambda: self._concluir_busca_faltantes(None, str(exc)))

        threading.Thread(target=worker, daemon=True).start()

    def _concluir_busca_faltantes(
        self, resumo: Optional[dict], erro: Optional[str]
    ) -> None:
        self._buscando_faltantes = False
        self._cancelar_busca = False
        self._gerando_pptx = False
        self.btn_buscar_faltantes.configure(
            text="Buscar Letras Faltantes",
            fg_color="#0284C7",
            hover_color="#0369A1",
        )
        self.atualizar_tudo()

        if erro:
            messagebox.showerror("Erro ao buscar letras", erro)
            return

        assert resumo is not None
        msg = (
            f"Busca concluída: {resumo['encontradas']} letra(s) encontrada(s) "
            f"de {resumo['total']} música(s) verificada(s)."
        )
        if self.on_status_message:
            self.on_status_message(msg)
        messagebox.showinfo("Busca de Letras Concluída", msg)

    # ------------------------------------------------------------------
    # Ações da Apresentação PowerPoint (11.4 e 11.5)
    # ------------------------------------------------------------------

    def _adicionar_selecionadas_apresentacao(self) -> None:
        sel = self.tree_bib.selection()
        if not sel:
            messagebox.showinfo(
                "Selecione músicas",
                "Selecione uma ou várias músicas na biblioteca para adicionar à apresentação.",
            )
            return

        ids = [int(sid) for sid in sel]
        adicionados = self.db.adicionar_varios_a_apresentacao(ids, permitir_duplicado=False)
        self.atualizar_apresentacao()
        self.atualizar_estatisticas()

        if adicionados == 0:
            messagebox.showinfo(
                "Já na apresentação",
                "As músicas selecionadas já estão na lista da apresentação atual.",
            )
        elif self.on_status_message:
            self.on_status_message(f"{adicionados} música(s) adicionada(s) à apresentação.")

    def _remover_da_apresentacao(self) -> None:
        sel = self.tree_apres.selection()
        if not sel:
            messagebox.showinfo(
                "Selecione na apresentação",
                "Selecione uma ou mais músicas na lista da apresentação para remover.",
            )
            return
        for iid in sel:
            self.db.remover_da_apresentacao(int(iid))
        self.atualizar_apresentacao()
        self.atualizar_estatisticas()
        if self.on_status_message:
            self.on_status_message(
                f"{len(sel)} música(s) removida(s) apenas da apresentação (mantidas na biblioteca)."
            )

    def _limpar_apresentacao(self) -> None:
        if not self.tree_apres.get_children():
            return
        if not messagebox.askyesno(
            "Limpar apresentação",
            "Deseja esvaziar a lista da apresentação?\n(As músicas continuarão salvas na biblioteca.)",
        ):
            return
        self.db.limpar_apresentacao()
        self.atualizar_apresentacao()
        self.atualizar_estatisticas()
        if self.on_status_message:
            self.on_status_message("Lista de apresentação limpa. Biblioteca preservada.")

    def _mover_item_apresentacao(self, direcao: str) -> None:
        sel = self.tree_apres.selection()
        if not sel:
            return
        item_id = int(sel[0])
        if self.db.mover_item_apresentacao(item_id, direcao):
            self.atualizar_apresentacao(manter_selecao_item_id=item_id)

    def _gerar_pptx_da_fila(self) -> None:
        itens = self.db.listar_apresentacao()
        if not itens:
            messagebox.showwarning(
                "Apresentação vazia",
                "Adicione pelo menos uma música da biblioteca à lista da apresentação antes de gerar o PowerPoint.",
            )
            return
        louvores = [it.louvor for it in itens]
        self._executar_geracao_pptx(louvores)

    def _gerar_pptx_somente_selecionadas_biblioteca(self) -> None:
        sel = self.tree_bib.selection()
        if not sel:
            messagebox.showinfo(
                "Selecione músicas",
                "Selecione uma ou mais músicas na tabela da biblioteca para gerar um PowerPoint somente com elas.",
            )
            return
        louvores: List[Louvor] = []
        for sid in sel:
            l = self.db.obter_louvor(int(sid))
            if l:
                louvores.append(l)
        self._executar_geracao_pptx(louvores)

    def _executar_geracao_pptx(self, louvores: List[Louvor]) -> None:
        if self._gerando_pptx:
            messagebox.showinfo(
                "Geração em andamento",
                "Aguarde terminar a geração atual de PowerPoints.",
            )
            return

        sem_letra = [l for l in louvores if not l.letra.strip()]
        com_letra = [l for l in louvores if l.letra.strip()]

        if sem_letra:
            amostra = "\n- ".join(l.titulo for l in sem_letra[:8])
            extra = (
                f"\n... e mais {len(sem_letra) - 8} música(s)."
                if len(sem_letra) > 8
                else ""
            )
            if com_letra:
                escolha = messagebox.askyesnocancel(
                    "Músicas sem letra na seleção",
                    f"{len(sem_letra)} música(s) ainda não possuem letra cadastrada:\n"
                    f"- {amostra}{extra}\n\n"
                    f"• Sim: pular as sem letra e gerar somente as {len(com_letra)} com letra\n"
                    f"• Não: gerar TODAS as {len(louvores)} (incluindo as sem letra)\n"
                    f"• Cancelar: voltar",
                )
                if escolha is None:
                    return
                if escolha is True:
                    louvores = com_letra
            else:
                if not messagebox.askyesno(
                    "Músicas sem letra",
                    f"As {len(sem_letra)} música(s) selecionada(s) não possuem letra cadastrada:\n"
                    f"- {amostra}{extra}\n\nDeseja gerar os arquivos PowerPoint mesmo assim?",
                ):
                    return

        config = self.db.obter_config_visual()
        pasta_inicial = (
            Path(config.pasta_saida)
            if config.pasta_saida and Path(config.pasta_saida).exists()
            else self.pasta_saida_padrao
        )
        pasta_inicial.mkdir(parents=True, exist_ok=True)

        pasta_escolhida = filedialog.askdirectory(
            title="Escolher Pasta para Salvar 1 PowerPoint (.pptx) por Louvor",
            initialdir=str(pasta_inicial),
        )
        if not pasta_escolhida:
            return

        pasta_destino = Path(pasta_escolhida)
        self._gerando_pptx = True
        self.btn_gerar_pptx.configure(state="disabled", text="Gerando PowerPoints...")

        def on_prog(atual: int, total: int, texto: str) -> None:
            if atual == 1 or atual % 5 == 0 or atual == total:
                self.after(
                    0,
                    lambda t=texto: self.on_status_message(t)
                    if self.on_status_message
                    else None,
                )

        def worker() -> None:
            try:
                arquivos, total_slides = gerar_apresentacoes_individuais_pptx(
                    louvores, config, pasta_destino, on_progresso=on_prog
                )
                self.after(
                    0,
                    lambda: self._concluir_geracao_pptx(
                        pasta_destino, config, arquivos, total_slides, None
                    ),
                )
            except Exception as exc:
                self.after(
                    0,
                    lambda err=str(exc): self._concluir_geracao_pptx(
                        pasta_destino, config, [], 0, err
                    ),
                )

        threading.Thread(target=worker, daemon=True).start()

    def _concluir_geracao_pptx(
        self,
        pasta_destino: Path,
        config,
        arquivos: List[Path],
        total_slides: int,
        erro: Optional[str],
    ) -> None:
        self._gerando_pptx = False
        self.btn_gerar_pptx.configure(
            state="normal", text="GERAR POWERPOINTS (1 POR LOUVOR)"
        )

        if erro:
            messagebox.showerror("Erro ao gerar PowerPoints", erro)
            return

        config.pasta_saida = str(pasta_destino)
        self.db.salvar_config_visual(config)

        msg = (
            f"{len(arquivos)} arquivo(s) PowerPoint (.pptx) gerado(s) em "
            f"'{pasta_destino}' ({total_slides} slides no total)."
        )
        if self.on_status_message:
            self.on_status_message(msg)

        abrir = messagebox.askyesno(
            "PowerPoints Gerados com Sucesso!",
            f"Pasta de destino:\n{pasta_destino}\n\n"
            f"Arquivos gerados (1 por louvor): {len(arquivos)}\n"
            f"Total de slides: {total_slides}\n"
            f"(Todas as configurações visuais salvas foram reutilizadas.)\n\n"
            "Deseja abrir a pasta com os arquivos agora?",
        )
        if abrir:
            os.startfile(str(pasta_destino))
