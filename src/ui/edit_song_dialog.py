"""Modal para editar músicas existentes, alterar letras, re-pesquisar online e aprovar."""

from __future__ import annotations

import threading
import tkinter as tk
from tkinter import messagebox
from typing import Callable, Optional

import customtkinter as ctk

from ..database import DatabaseManager
from ..lyrics_scraper import LyricsScraper, normalizar_letra
from ..models import STATUS_APROVADO, STATUS_EDITADO, STATUS_OPTIONS, Louvor


class EditSongDialog(ctk.CTkToplevel):
    """Janela de edição de louvor e letra armazenados no SQLite."""

    def __init__(
        self,
        master,
        db: DatabaseManager,
        louvor: Louvor,
        on_saved: Optional[Callable[[Louvor], None]] = None,
    ) -> None:
        super().__init__(master)
        self.db = db
        self.louvor = louvor
        self.on_saved = on_saved
        self.scraper = LyricsScraper()
        self._fonte_url = louvor.fonte_url
        self._buscando = False

        self.title(f"Editar Louvor — {louvor.titulo}")
        self.geometry("860x680")
        self.minsize(760, 580)
        self.transient(master)
        self.grab_set()

        self._construir_ui()
        self.after(100, self.focus_force)

    def _construir_ui(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(3, weight=1)

        # Cabeçalho com metadados (ID, Origem, Datas)
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", padx=20, pady=(16, 8))
        header.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            header,
            text=f"Editar Louvor #{self.louvor.id}",
            font=ctk.CTkFont(size=20, weight="bold"),
        ).grid(row=0, column=0, sticky="w")

        badge_color = "#0EA5E9" if self.louvor.origem == "Excel" else "#A855F7"
        ctk.CTkLabel(
            header,
            text=f"Origem: {self.louvor.origem}   |   Atualizado: {self.louvor.atualizado_em}",
            text_color=badge_color,
            font=ctk.CTkFont(size=12, weight="bold"),
        ).grid(row=1, column=0, sticky="w", pady=(2, 0))

        # Campos básicos
        form = ctk.CTkFrame(self)
        form.grid(row=1, column=0, sticky="ew", padx=20, pady=(0, 8))
        form.grid_columnconfigure((0, 1), weight=2)
        form.grid_columnconfigure(2, weight=1)

        ctk.CTkLabel(form, text="Nome do louvor *", font=ctk.CTkFont(weight="bold")).grid(
            row=0, column=0, sticky="w", padx=12, pady=(10, 2)
        )
        ctk.CTkLabel(
            form, text="Cantor ou intérprete", font=ctk.CTkFont(weight="bold")
        ).grid(row=0, column=1, sticky="w", padx=12, pady=(10, 2))
        ctk.CTkLabel(form, text="Status", font=ctk.CTkFont(weight="bold")).grid(
            row=0, column=2, sticky="w", padx=12, pady=(10, 2)
        )

        self.entry_titulo = ctk.CTkEntry(form, height=36)
        self.entry_titulo.insert(0, self.louvor.titulo)
        self.entry_titulo.grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 10))

        self.entry_cantor = ctk.CTkEntry(form, height=36)
        self.entry_cantor.insert(0, self.louvor.cantor)
        self.entry_cantor.grid(row=1, column=1, sticky="ew", padx=12, pady=(0, 10))

        self.opt_status = ctk.CTkOptionMenu(form, values=STATUS_OPTIONS, height=36)
        self.opt_status.set(
            self.louvor.status if self.louvor.status in STATUS_OPTIONS else STATUS_EDITADO
        )
        self.opt_status.grid(row=1, column=2, sticky="ew", padx=12, pady=(0, 10))

        # Barra de ferramentas da letra
        tools = ctk.CTkFrame(self, fg_color="transparent")
        tools.grid(row=2, column=0, sticky="ew", padx=20, pady=(4, 4))
        tools.grid_columnconfigure(1, weight=1)

        self.btn_pesquisar = ctk.CTkButton(
            tools,
            text="Pesquisar Letra Online",
            height=32,
            fg_color="#2563EB",
            hover_color="#1D4ED8",
            command=self._pesquisar_online,
        )
        self.btn_pesquisar.grid(row=0, column=0, sticky="w")

        self.lbl_status_busca = ctk.CTkLabel(
            tools, text="", text_color="#94A3B8", anchor="w"
        )
        self.lbl_status_busca.grid(row=0, column=1, sticky="ew", padx=10)

        self.lbl_estrofes = ctk.CTkLabel(tools, text="", text_color="#38BDF8")
        self.lbl_estrofes.grid(row=0, column=2, padx=8)

        ctk.CTkButton(
            tools,
            text="Colar",
            width=75,
            height=30,
            fg_color="#334155",
            hover_color="#475569",
            command=self._colar_letra,
        ).grid(row=0, column=3, padx=4)

        ctk.CTkButton(
            tools,
            text="Formatar Estrofes",
            width=130,
            height=30,
            fg_color="#334155",
            hover_color="#475569",
            command=self._formatar,
        ).grid(row=0, column=4, padx=(4, 0))

        # Editor de letra
        self.txt_letra = ctk.CTkTextbox(self, font=ctk.CTkFont(size=13))
        self.txt_letra.grid(row=3, column=0, sticky="nsew", padx=20, pady=(0, 10))
        self.txt_letra.insert("1.0", self.louvor.letra)
        self.txt_letra.bind("<KeyRelease>", lambda _e: self._atualizar_contador())
        self._atualizar_contador()

        # Rodapé
        rodape = ctk.CTkFrame(self)
        rodape.grid(row=4, column=0, sticky="ew", padx=20, pady=(0, 16))
        rodape.grid_columnconfigure(0, weight=1)

        ctk.CTkButton(
            rodape,
            text="Cancelar",
            width=100,
            fg_color="#475569",
            hover_color="#334155",
            command=self.destroy,
        ).grid(row=0, column=1, padx=6, pady=10)

        ctk.CTkButton(
            rodape,
            text="Salvar Alterações",
            width=160,
            height=36,
            fg_color="#2563EB",
            hover_color="#1D4ED8",
            font=ctk.CTkFont(weight="bold"),
            command=lambda: self._salvar(aprovar=False),
        ).grid(row=0, column=2, padx=6, pady=10)

        ctk.CTkButton(
            rodape,
            text="Aprovar e Salvar",
            width=170,
            height=36,
            fg_color="#16A34A",
            hover_color="#15803D",
            font=ctk.CTkFont(weight="bold"),
            command=lambda: self._salvar(aprovar=True),
        ).grid(row=0, column=3, padx=(6, 12), pady=10)

    def _atualizar_contador(self) -> None:
        texto = normalizar_letra(self.txt_letra.get("1.0", "end"))
        estrofes = [b for b in texto.split("\n\n") if b.strip()] if texto else []
        self.lbl_estrofes.configure(text=f"{len(estrofes)} estrofe(s)")

    def _formatar(self) -> None:
        texto = normalizar_letra(self.txt_letra.get("1.0", "end"))
        self.txt_letra.delete("1.0", "end")
        self.txt_letra.insert("1.0", texto)
        self._atualizar_contador()

    def _colar_letra(self) -> None:
        try:
            clip = self.clipboard_get()
        except tk.TclError:
            return
        self.txt_letra.delete("1.0", "end")
        self.txt_letra.insert("1.0", normalizar_letra(clip))
        self._atualizar_contador()

    def _pesquisar_online(self) -> None:
        if self._buscando:
            return
        titulo = self.entry_titulo.get().strip()
        cantor = self.entry_cantor.get().strip()
        if not titulo:
            messagebox.showwarning("Atenção", "Informe o nome do louvor.", parent=self)
            return

        self._buscando = True
        self.btn_pesquisar.configure(state="disabled", text="Pesquisando...")
        self.lbl_status_busca.configure(text="Buscando letra online...", text_color="#FACC15")

        def worker() -> None:
            res = self.scraper.buscar_letra(titulo, cantor)
            self.after(0, lambda: self._concluir_pesquisa(res))

        threading.Thread(target=worker, daemon=True).start()

    def _concluir_pesquisa(self, res) -> None:
        self._buscando = False
        self.btn_pesquisar.configure(state="normal", text="Pesquisar Letra Online")
        if res.encontrado and res.letra:
            self._fonte_url = res.url
            self.txt_letra.delete("1.0", "end")
            self.txt_letra.insert("1.0", res.letra)
            self._atualizar_contador()
            self.lbl_status_busca.configure(
                text=f"Letra carregada via {res.fonte}.", text_color="#4ADE80"
            )
        else:
            self.lbl_status_busca.configure(
                text=res.mensagem or "Letra não encontrada.", text_color="#F87171"
            )

    def _salvar(self, aprovar: bool) -> None:
        titulo = self.entry_titulo.get().strip()
        cantor = self.entry_cantor.get().strip()
        letra = normalizar_letra(self.txt_letra.get("1.0", "end"))

        if not titulo:
            messagebox.showwarning("Campo obrigatório", "Informe o nome do louvor.", parent=self)
            return

        status = STATUS_APROVADO if aprovar else self.opt_status.get()
        if aprovar and not letra:
            if not messagebox.askyesno(
                "Letra vazia",
                "A letra está vazia. Deseja aprovar mesmo assim?",
                parent=self,
            ):
                return

        assert self.louvor.id is not None
        atualizado = self.db.atualizar_louvor(
            louvor_id=self.louvor.id,
            titulo=titulo,
            cantor=cantor,
            letra=letra,
            status=status,
            fonte_url=self._fonte_url,
        )
        if self.on_saved:
            self.on_saved(atualizado)
        self.destroy()
