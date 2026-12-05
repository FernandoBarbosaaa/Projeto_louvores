"""Janela principal do aplicativo Gerenciador de Louvores e Apresentações PowerPoint."""

from __future__ import annotations

from pathlib import Path

import customtkinter as ctk

from ..database import DatabaseManager
from .excel_batch_view import ExcelBatchView
from .library_view import LibraryView
from .visual_config_view import VisualConfigView


class LouvoresApp(ctk.CTk):
    """Aplicação desktop completa com biblioteca SQLite independente, Excel em lote e PowerPoint."""

    def __init__(self, pasta_raiz: Path) -> None:
        super().__init__()
        self.pasta_raiz = pasta_raiz
        self.pasta_dados = pasta_raiz / "data"
        self.pasta_backgrounds = pasta_raiz / "assets" / "backgrounds"
        self.pasta_saida = pasta_raiz / "saida"

        self.pasta_dados.mkdir(parents=True, exist_ok=True)
        self.pasta_backgrounds.mkdir(parents=True, exist_ok=True)
        self.pasta_saida.mkdir(parents=True, exist_ok=True)

        self.db = DatabaseManager(self.pasta_dados / "louvores.db")

        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        self.title("Gerenciador de Louvores — Biblioteca SQLite & PowerPoint")
        self.geometry("1360x820")
        self.minsize(1160, 700)

        self._construir_layout()
        self._mostrar_tela("biblioteca")

    def _construir_layout(self) -> None:
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # Sidebar esquerda
        sidebar = ctk.CTkFrame(self, width=235, corner_radius=0, fg_color="#0F172A")
        sidebar.grid(row=0, column=0, rowspan=2, sticky="nsew")
        sidebar.grid_rowconfigure(7, weight=1)

        ctk.CTkLabel(
            sidebar,
            text="PROJETO\nLOUVORES",
            font=ctk.CTkFont(size=22, weight="bold"),
            text_color="#F8FAFC",
            justify="left",
        ).grid(row=0, column=0, sticky="w", padx=20, pady=(22, 4))

        ctk.CTkLabel(
            sidebar,
            text="Biblioteca SQLite + PPTX",
            font=ctk.CTkFont(size=12),
            text_color="#38BDF8",
        ).grid(row=1, column=0, sticky="w", padx=20, pady=(0, 20))

        # Botão global "ADICIONAR LOUVOR" sempre visível
        ctk.CTkButton(
            sidebar,
            text="+ ADICIONAR LOUVOR",
            height=42,
            fg_color="#16A34A",
            hover_color="#15803D",
            font=ctk.CTkFont(size=13, weight="bold"),
            command=self._atalho_adicionar_louvor,
        ).grid(row=2, column=0, sticky="ew", padx=16, pady=(0, 18))

        # Botões de navegação
        self.btn_nav_bib = self._criar_btn_nav(
            sidebar, "Minha Biblioteca", 3, lambda: self._mostrar_tela("biblioteca")
        )
        self.btn_nav_excel = self._criar_btn_nav(
            sidebar, "Importar Excel (Lote)", 4, lambda: self._mostrar_tela("excel")
        )
        self.btn_nav_visual = self._criar_btn_nav(
            sidebar, "Configurações Visuais", 5, lambda: self._mostrar_tela("visual")
        )

        # Rodapé da sidebar
        ctk.CTkLabel(
            sidebar,
            text="Fluxo rápido:\n1. Biblioteca\n2. Adicionar Louvor\n3. Pesquisar/Editar letra\n4. Aprovar\n5. Adicionar à lista\n6. Gerar PowerPoint",
            justify="left",
            text_color="#64748B",
            font=ctk.CTkFont(size=11),
        ).grid(row=8, column=0, sticky="sw", padx=18, pady=(0, 18))

        # Container principal de telas
        self.container = ctk.CTkFrame(self, fg_color="transparent")
        self.container.grid(row=0, column=1, sticky="nsew")
        self.container.grid_columnconfigure(0, weight=1)
        self.container.grid_rowconfigure(0, weight=1)

        # Barra de status inferior
        status_bar = ctk.CTkFrame(self, height=30, corner_radius=0, fg_color="#0B1120")
        status_bar.grid(row=1, column=1, sticky="ew")
        status_bar.grid_columnconfigure(0, weight=1)

        self.lbl_status = ctk.CTkLabel(
            status_bar,
            text=f"Banco SQLite ativo: {self.db.db_path}",
            text_color="#94A3B8",
            font=ctk.CTkFont(size=11),
            anchor="w",
        )
        self.lbl_status.grid(row=0, column=0, sticky="ew", padx=14, pady=4)

        # Instanciar telas
        self.view_biblioteca = LibraryView(
            self.container,
            db=self.db,
            pasta_saida_padrao=self.pasta_saida,
            on_open_visual_config=lambda: self._mostrar_tela("visual"),
            on_status_message=self.definir_status,
        )
        self.view_excel = ExcelBatchView(
            self.container,
            db=self.db,
            pasta_raiz=self.pasta_raiz,
            on_import_finished=self._apos_importacao_excel,
            on_status_message=self.definir_status,
        )
        self.view_visual = VisualConfigView(
            self.container,
            db=self.db,
            pasta_backgrounds=self.pasta_backgrounds,
            on_config_saved=self.view_biblioteca.atualizar_resumo_visual,
            on_status_message=self.definir_status,
        )

        self._telas = {
            "biblioteca": self.view_biblioteca,
            "excel": self.view_excel,
            "visual": self.view_visual,
        }

    @staticmethod
    def _criar_btn_nav(parent, texto: str, row: int, comando) -> ctk.CTkButton:
        btn = ctk.CTkButton(
            parent,
            text=texto,
            height=40,
            anchor="w",
            fg_color="transparent",
            hover_color="#1E293B",
            text_color="#E2E8F0",
            font=ctk.CTkFont(size=13, weight="bold"),
            command=comando,
        )
        btn.grid(row=row, column=0, sticky="ew", padx=14, pady=4)
        return btn

    def _mostrar_tela(self, nome: str) -> None:
        for tela in self._telas.values():
            tela.grid_forget()

        self._telas[nome].grid(row=0, column=0, sticky="nsew")

        botoes = {
            "biblioteca": self.btn_nav_bib,
            "excel": self.btn_nav_excel,
            "visual": self.btn_nav_visual,
        }
        for chave, btn in botoes.items():
            btn.configure(fg_color="#1D4ED8" if chave == nome else "transparent")

        if nome == "biblioteca":
            self.view_biblioteca.atualizar_tudo()

    def _atalho_adicionar_louvor(self) -> None:
        self._mostrar_tela("biblioteca")
        self.view_biblioteca.abrir_modal_adicionar()

    def _apos_importacao_excel(self) -> None:
        self.view_biblioteca.atualizar_tudo()

    def definir_status(self, mensagem: str) -> None:
        self.lbl_status.configure(text=mensagem)
