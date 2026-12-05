"""Tela modal 'ADICIONAR LOUVOR' com 3 modos: Pesquisa Automática, Inserção Manual e Importação Individual."""

from __future__ import annotations

import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Callable, Dict, List, Optional

import customtkinter as ctk

from ..database import DatabaseManager
from ..excel_importer import importar_musica_individual_excel, ler_planilha_excel
from ..lyrics_scraper import LyricsScraper, normalizar_letra
from ..models import (
    ORIGEM_MANUAL,
    STATUS_APROVADO,
    STATUS_LETRA_ENCONTRADA,
    STATUS_PENDENTE,
    STATUS_SEM_LETRA,
    Louvor,
)


class AddSongDialog(ctk.CTkToplevel):
    """Modal completa para adicionar novos louvores (Seções 11.1 e 11.2)."""

    def __init__(
        self,
        master,
        db: DatabaseManager,
        on_saved: Optional[Callable[[Louvor, bool], None]] = None,
    ) -> None:
        super().__init__(master)
        self.db = db
        self.on_saved = on_saved
        self.scraper = LyricsScraper()

        self._fonte_url_auto: str = ""
        self._buscando = False
        self._excel_registros: List[Dict[str, str]] = []
        self._excel_caminho: str = ""

        self.title("ADICIONAR LOUVOR")
        self.geometry("920x740")
        self.minsize(820, 640)
        self.transient(master)
        self.grab_set()

        self._construir_ui()
        self._carregar_musicas_banco()
        self.after(100, self.focus_force)

    def _construir_ui(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        # Cabeçalho
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", padx=20, pady=(16, 8))
        header.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            header,
            text="ADICIONAR LOUVOR",
            font=ctk.CTkFont(size=22, weight="bold"),
        ).grid(row=0, column=0, sticky="w")

        ctk.CTkLabel(
            header,
            text=(
                "Escolha uma das três formas de adicionar uma música à biblioteca "
                "(armazenada permanentemente no SQLite, independente do Excel)."
            ),
            text_color="#94A3B8",
            font=ctk.CTkFont(size=12),
        ).grid(row=1, column=0, sticky="w", pady=(2, 0))

        # Abas das 3 opções (11.2)
        self.tabview = ctk.CTkTabview(self)
        self.tabview.grid(row=1, column=0, sticky="nsew", padx=20, pady=(0, 16))

        self.tab_auto = self.tabview.add("1. Pesquisa Automática")
        self.tab_manual = self.tabview.add("2. Inserção Manual")
        self.tab_individual = self.tabview.add("3. Importação Individual")

        self._construir_aba_automatica()
        self._construir_aba_manual()
        self._construir_aba_individual()

    # ------------------------------------------------------------------
    # Aba 1 — Pesquisa Automática (Requests + BeautifulSoup4 + Editor)
    # ------------------------------------------------------------------

    def _construir_aba_automatica(self) -> None:
        frame = self.tab_auto
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(3, weight=1)

        campos = ctk.CTkFrame(frame)
        campos.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 8))
        campos.grid_columnconfigure((0, 1), weight=1)

        ctk.CTkLabel(campos, text="Nome do louvor *", font=ctk.CTkFont(weight="bold")).grid(
            row=0, column=0, sticky="w", padx=12, pady=(10, 2)
        )
        ctk.CTkLabel(
            campos, text="Nome do cantor ou intérprete", font=ctk.CTkFont(weight="bold")
        ).grid(row=0, column=1, sticky="w", padx=12, pady=(10, 2))

        self.entry_auto_titulo = ctk.CTkEntry(
            campos, placeholder_text="Ex.: Lugar Secreto", height=36
        )
        self.entry_auto_titulo.grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 10))

        self.entry_auto_cantor = ctk.CTkEntry(
            campos, placeholder_text="Ex.: Gabriela Rocha", height=36
        )
        self.entry_auto_cantor.grid(row=1, column=1, sticky="ew", padx=12, pady=(0, 10))

        # Barra de pesquisa automática
        barra_busca = ctk.CTkFrame(frame, fg_color="transparent")
        barra_busca.grid(row=1, column=0, sticky="ew", padx=10, pady=(2, 6))
        barra_busca.grid_columnconfigure(1, weight=1)

        self.btn_pesquisar_auto = ctk.CTkButton(
            barra_busca,
            text="Pesquisar Letra Automaticamente (Requests + BS4)",
            height=38,
            fg_color="#2563EB",
            hover_color="#1D4ED8",
            font=ctk.CTkFont(weight="bold"),
            command=self._iniciar_busca_automatica,
        )
        self.btn_pesquisar_auto.grid(row=0, column=0, sticky="w")

        self.lbl_status_auto = ctk.CTkLabel(
            barra_busca,
            text="Informe o louvor e cantor e clique em pesquisar.",
            text_color="#94A3B8",
            anchor="w",
        )
        self.lbl_status_auto.grid(row=0, column=1, sticky="ew", padx=(12, 0))

        # Ferramentas do editor antes de salvar
        barra_ed = ctk.CTkFrame(frame, fg_color="transparent")
        barra_ed.grid(row=2, column=0, sticky="ew", padx=10, pady=(4, 4))
        barra_ed.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            barra_ed,
            text="Letra encontrada (você pode revisar e editar antes de salvar):",
            font=ctk.CTkFont(weight="bold"),
        ).grid(row=0, column=0, sticky="w")

        self.lbl_info_auto = ctk.CTkLabel(
            barra_ed, text="0 estrofes", text_color="#38BDF8"
        )
        self.lbl_info_auto.grid(row=0, column=1, padx=10)

        ctk.CTkButton(
            barra_ed,
            text="Formatar Estrofes",
            width=130,
            height=28,
            fg_color="#334155",
            hover_color="#475569",
            command=lambda: self._formatar_textbox(self.txt_auto_letra, self.lbl_info_auto),
        ).grid(row=0, column=2, padx=(4, 0))

        ctk.CTkButton(
            barra_ed,
            text="Colar",
            width=80,
            height=28,
            fg_color="#334155",
            hover_color="#475569",
            command=lambda: self._colar_no_textbox(self.txt_auto_letra, self.lbl_info_auto),
        ).grid(row=0, column=3, padx=(6, 0))

        self.txt_auto_letra = ctk.CTkTextbox(frame, font=ctk.CTkFont(size=13))
        self.txt_auto_letra.grid(row=3, column=0, sticky="nsew", padx=10, pady=(0, 8))
        self.txt_auto_letra.bind(
            "<KeyRelease>",
            lambda _e: self._atualizar_contador(self.txt_auto_letra, self.lbl_info_auto),
        )

        # Rodapé de salvamento
        rodape = ctk.CTkFrame(frame)
        rodape.grid(row=4, column=0, sticky="ew", padx=10, pady=(0, 8))
        rodape.grid_columnconfigure(2, weight=1)

        self.var_auto_aprovar = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            rodape,
            text="Aprovar louvor ao salvar",
            variable=self.var_auto_aprovar,
        ).grid(row=0, column=0, padx=12, pady=10)

        self.var_auto_apresentacao = tk.BooleanVar(value=False)
        ctk.CTkCheckBox(
            rodape,
            text="Já adicionar à apresentação PowerPoint",
            variable=self.var_auto_apresentacao,
        ).grid(row=0, column=1, padx=12, pady=10)

        ctk.CTkButton(
            rodape,
            text="Cancelar",
            width=100,
            fg_color="#475569",
            hover_color="#334155",
            command=self.destroy,
        ).grid(row=0, column=3, padx=(8, 6), pady=10)

        ctk.CTkButton(
            rodape,
            text="Salvar Louvor na Biblioteca",
            width=210,
            height=36,
            fg_color="#16A34A",
            hover_color="#15803D",
            font=ctk.CTkFont(weight="bold"),
            command=self._salvar_aba_automatica,
        ).grid(row=0, column=4, padx=(6, 12), pady=10)

    def _iniciar_busca_automatica(self) -> None:
        if self._buscando:
            return
        titulo = self.entry_auto_titulo.get().strip()
        cantor = self.entry_auto_cantor.get().strip()
        if not titulo:
            messagebox.showwarning(
                "Campo obrigatório",
                "Informe o nome do louvor antes de pesquisar a letra.",
                parent=self,
            )
            return

        self._buscando = True
        self.btn_pesquisar_auto.configure(state="disabled", text="Pesquisando...")
        self.lbl_status_auto.configure(
            text="Buscando letra online com Requests + BeautifulSoup4...",
            text_color="#FACC15",
        )

        def worker() -> None:
            resultado = self.scraper.buscar_letra(titulo, cantor)
            self.after(0, lambda: self._concluir_busca_automatica(resultado))

        threading.Thread(target=worker, daemon=True).start()

    def _concluir_busca_automatica(self, resultado) -> None:
        self._buscando = False
        self.btn_pesquisar_auto.configure(
            state="normal", text="Pesquisar Letra Automaticamente (Requests + BS4)"
        )

        if resultado.encontrado and resultado.letra:
            self._fonte_url_auto = resultado.url
            self.txt_auto_letra.delete("1.0", "end")
            self.txt_auto_letra.insert("1.0", resultado.letra)
            self._atualizar_contador(self.txt_auto_letra, self.lbl_info_auto)

            if not self.entry_auto_cantor.get().strip() and resultado.cantor_encontrado:
                self.entry_auto_cantor.insert(0, resultado.cantor_encontrado)

            self.lbl_status_auto.configure(
                text=f"Encontrada via {resultado.fonte}! Revise/edite abaixo antes de salvar.",
                text_color="#4ADE80",
            )
        else:
            self.lbl_status_auto.configure(
                text=resultado.mensagem or "Letra não encontrada. Cole manualmente abaixo.",
                text_color="#F87171",
            )

    def _salvar_aba_automatica(self) -> None:
        titulo = self.entry_auto_titulo.get().strip()
        cantor = self.entry_auto_cantor.get().strip()
        letra = normalizar_letra(self.txt_auto_letra.get("1.0", "end"))

        if not titulo:
            messagebox.showwarning(
                "Campo obrigatório", "Informe o nome do louvor.", parent=self
            )
            return

        if self.var_auto_aprovar.get() and letra:
            status = STATUS_APROVADO
        elif letra and self._fonte_url_auto:
            status = STATUS_LETRA_ENCONTRADA
        elif letra:
            status = STATUS_PENDENTE
        else:
            status = STATUS_SEM_LETRA

        louvor = self.db.adicionar_louvor(
            titulo=titulo,
            cantor=cantor,
            letra=letra,
            status=status,
            origem=ORIGEM_MANUAL,
            fonte_url=self._fonte_url_auto,
        )
        add_apres = self.var_auto_apresentacao.get()
        if add_apres and louvor.id is not None:
            self.db.adicionar_a_apresentacao(louvor.id)

        if self.on_saved:
            self.on_saved(louvor, add_apres)
        self.destroy()

    # ------------------------------------------------------------------
    # Aba 2 — Inserção Manual (colar/digitar e editar letra)
    # ------------------------------------------------------------------

    def _construir_aba_manual(self) -> None:
        frame = self.tab_manual
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(2, weight=1)

        campos = ctk.CTkFrame(frame)
        campos.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 8))
        campos.grid_columnconfigure((0, 1), weight=1)

        ctk.CTkLabel(campos, text="Nome do louvor *", font=ctk.CTkFont(weight="bold")).grid(
            row=0, column=0, sticky="w", padx=12, pady=(10, 2)
        )
        ctk.CTkLabel(
            campos, text="Nome do cantor ou intérprete", font=ctk.CTkFont(weight="bold")
        ).grid(row=0, column=1, sticky="w", padx=12, pady=(10, 2))

        self.entry_man_titulo = ctk.CTkEntry(
            campos, placeholder_text="Ex.: Porque Ele Vive", height=36
        )
        self.entry_man_titulo.grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 10))

        self.entry_man_cantor = ctk.CTkEntry(
            campos, placeholder_text="Ex.: Harpa Cristã", height=36
        )
        self.entry_man_cantor.grid(row=1, column=1, sticky="ew", padx=12, pady=(0, 10))

        barra = ctk.CTkFrame(frame, fg_color="transparent")
        barra.grid(row=1, column=0, sticky="ew", padx=10, pady=(4, 4))
        barra.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            barra,
            text="Cole ou digite a letra completa (separe estrofes com uma linha em branco):",
            font=ctk.CTkFont(weight="bold"),
        ).grid(row=0, column=0, sticky="w")

        self.lbl_info_manual = ctk.CTkLabel(barra, text="0 estrofes", text_color="#38BDF8")
        self.lbl_info_manual.grid(row=0, column=1, padx=8)

        ctk.CTkButton(
            barra,
            text="Colar Letra",
            width=100,
            height=28,
            fg_color="#2563EB",
            hover_color="#1D4ED8",
            command=lambda: self._colar_no_textbox(self.txt_man_letra, self.lbl_info_manual),
        ).grid(row=0, column=2, padx=4)

        ctk.CTkButton(
            barra,
            text="Carregar .TXT",
            width=110,
            height=28,
            fg_color="#334155",
            hover_color="#475569",
            command=self._carregar_txt_manual,
        ).grid(row=0, column=3, padx=4)

        ctk.CTkButton(
            barra,
            text="Formatar",
            width=85,
            height=28,
            fg_color="#334155",
            hover_color="#475569",
            command=lambda: self._formatar_textbox(self.txt_man_letra, self.lbl_info_manual),
        ).grid(row=0, column=4, padx=4)

        ctk.CTkButton(
            barra,
            text="Limpar",
            width=75,
            height=28,
            fg_color="#7F1D1D",
            hover_color="#991B1B",
            command=lambda: self._limpar_textbox(self.txt_man_letra, self.lbl_info_manual),
        ).grid(row=0, column=5, padx=(4, 0))

        self.txt_man_letra = ctk.CTkTextbox(frame, font=ctk.CTkFont(size=13))
        self.txt_man_letra.grid(row=2, column=0, sticky="nsew", padx=10, pady=(0, 8))
        self.txt_man_letra.bind(
            "<KeyRelease>",
            lambda _e: self._atualizar_contador(self.txt_man_letra, self.lbl_info_manual),
        )

        rodape = ctk.CTkFrame(frame)
        rodape.grid(row=3, column=0, sticky="ew", padx=10, pady=(0, 8))
        rodape.grid_columnconfigure(2, weight=1)

        self.var_man_aprovar = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            rodape,
            text="Aprovar louvor ao salvar",
            variable=self.var_man_aprovar,
        ).grid(row=0, column=0, padx=12, pady=10)

        self.var_man_apresentacao = tk.BooleanVar(value=False)
        ctk.CTkCheckBox(
            rodape,
            text="Já adicionar à apresentação PowerPoint",
            variable=self.var_man_apresentacao,
        ).grid(row=0, column=1, padx=12, pady=10)

        ctk.CTkButton(
            rodape,
            text="Cancelar",
            width=100,
            fg_color="#475569",
            hover_color="#334155",
            command=self.destroy,
        ).grid(row=0, column=3, padx=(8, 6), pady=10)

        ctk.CTkButton(
            rodape,
            text="Salvar Louvor Manual",
            width=200,
            height=36,
            fg_color="#16A34A",
            hover_color="#15803D",
            font=ctk.CTkFont(weight="bold"),
            command=self._salvar_aba_manual,
        ).grid(row=0, column=4, padx=(6, 12), pady=10)

    def _carregar_txt_manual(self) -> None:
        caminho = filedialog.askopenfilename(
            parent=self,
            title="Selecionar arquivo de texto com a letra",
            filetypes=[("Arquivos de texto", "*.txt"), ("Todos os arquivos", "*.*")],
        )
        if not caminho:
            return
        try:
            conteudo = Path(caminho).read_text(encoding="utf-8", errors="replace")
            self.txt_man_letra.delete("1.0", "end")
            self.txt_man_letra.insert("1.0", normalizar_letra(conteudo))
            self._atualizar_contador(self.txt_man_letra, self.lbl_info_manual)
            if not self.entry_man_titulo.get().strip():
                self.entry_man_titulo.insert(0, Path(caminho).stem)
        except Exception as exc:
            messagebox.showerror("Erro ao ler arquivo", str(exc), parent=self)

    def _salvar_aba_manual(self) -> None:
        titulo = self.entry_man_titulo.get().strip()
        cantor = self.entry_man_cantor.get().strip()
        letra = normalizar_letra(self.txt_man_letra.get("1.0", "end"))

        if not titulo:
            messagebox.showwarning(
                "Campo obrigatório", "Informe o nome do louvor.", parent=self
            )
            return

        if self.var_man_aprovar.get() and letra:
            status = STATUS_APROVADO
        elif letra:
            status = STATUS_PENDENTE
        else:
            status = STATUS_SEM_LETRA

        louvor = self.db.adicionar_louvor(
            titulo=titulo,
            cantor=cantor,
            letra=letra,
            status=status,
            origem=ORIGEM_MANUAL,
        )
        add_apres = self.var_man_apresentacao.get()
        if add_apres and louvor.id is not None:
            self.db.adicionar_a_apresentacao(louvor.id)

        if self.on_saved:
            self.on_saved(louvor, add_apres)
        self.destroy()

    # ------------------------------------------------------------------
    # Aba 3 — Importação Individual (Banco existente OU 1 linha de Excel)
    # ------------------------------------------------------------------

    def _construir_aba_individual(self) -> None:
        frame = self.tab_individual
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(1, weight=1)
        frame.grid_rowconfigure(3, weight=1)

        # Parte A: Selecionar música já existente no banco de dados
        sec_a = ctk.CTkFrame(frame)
        sec_a.grid(row=0, column=0, sticky="ew", padx=10, pady=(8, 4))
        sec_a.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            sec_a,
            text="A) Selecionar música já existente no banco SQLite:",
            font=ctk.CTkFont(size=13, weight="bold"),
        ).grid(row=0, column=0, sticky="w", padx=10, pady=8)

        self.entry_ind_busca = ctk.CTkEntry(
            sec_a, placeholder_text="Filtrar por louvor ou cantor...", height=32
        )
        self.entry_ind_busca.grid(row=0, column=1, sticky="ew", padx=8, pady=8)
        self.entry_ind_busca.bind("<KeyRelease>", lambda _e: self._carregar_musicas_banco())

        ctk.CTkButton(
            sec_a,
            text="Enviar para Apresentação",
            height=32,
            fg_color="#16A34A",
            hover_color="#15803D",
            command=self._enviar_existente_apresentacao,
        ).grid(row=0, column=2, padx=(4, 6), pady=8)

        ctk.CTkButton(
            sec_a,
            text="Carregar no Editor Manual",
            height=32,
            fg_color="#2563EB",
            hover_color="#1D4ED8",
            command=self._carregar_existente_no_editor,
        ).grid(row=0, column=3, padx=(0, 10), pady=8)

        tree_a_wrap = ctk.CTkFrame(frame)
        tree_a_wrap.grid(row=1, column=0, sticky="nsew", padx=10, pady=(0, 10))
        tree_a_wrap.grid_columnconfigure(0, weight=1)
        tree_a_wrap.grid_rowconfigure(0, weight=1)

        self.tree_banco = ttk.Treeview(
            tree_a_wrap,
            columns=("id", "titulo", "cantor", "status", "origem"),
            show="headings",
            height=6,
        )
        for col, texto, w in [
            ("id", "ID", 50),
            ("titulo", "Louvor", 290),
            ("cantor", "Cantor", 210),
            ("status", "Status", 130),
            ("origem", "Origem", 90),
        ]:
            self.tree_banco.heading(col, text=texto)
            self.tree_banco.column(col, width=w, anchor="center" if col in ("id", "origem", "status") else "w")
        self.tree_banco.grid(row=0, column=0, sticky="nsew")

        sb_a = ttk.Scrollbar(tree_a_wrap, orient="vertical", command=self.tree_banco.yview)
        self.tree_banco.configure(yscrollcommand=sb_a.set)
        sb_a.grid(row=0, column=1, sticky="ns")

        # Parte B: Importar apenas 1 música específica de uma planilha Excel
        sec_b = ctk.CTkFrame(frame)
        sec_b.grid(row=2, column=0, sticky="ew", padx=10, pady=(2, 4))
        sec_b.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            sec_b,
            text="B) Importar UMA música de planilha Excel (sem reprocessar tudo):",
            font=ctk.CTkFont(size=13, weight="bold"),
        ).grid(row=0, column=0, columnspan=2, sticky="w", padx=10, pady=(8, 4))

        ctk.CTkButton(
            sec_b,
            text="Abrir Planilha Excel (.xlsx)",
            height=32,
            fg_color="#0284C7",
            hover_color="#0369A1",
            command=self._abrir_excel_individual,
        ).grid(row=1, column=0, sticky="w", padx=10, pady=(0, 8))

        self.lbl_excel_ind = ctk.CTkLabel(
            sec_b, text="Nenhuma planilha selecionada.", text_color="#94A3B8", anchor="w"
        )
        self.lbl_excel_ind.grid(row=1, column=1, sticky="ew", padx=8, pady=(0, 8))

        self.var_ind_buscar_letra = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            sec_b,
            text="Pesquisar letra automaticamente",
            variable=self.var_ind_buscar_letra,
        ).grid(row=1, column=2, padx=8, pady=(0, 8))

        self.btn_importar_uma = ctk.CTkButton(
            sec_b,
            text="Importar Música Selecionada",
            height=32,
            fg_color="#16A34A",
            hover_color="#15803D",
            command=self._importar_unica_excel,
        )
        self.btn_importar_uma.grid(row=1, column=3, padx=(4, 10), pady=(0, 8))

        tree_b_wrap = ctk.CTkFrame(frame)
        tree_b_wrap.grid(row=3, column=0, sticky="nsew", padx=10, pady=(0, 8))
        tree_b_wrap.grid_columnconfigure(0, weight=1)
        tree_b_wrap.grid_rowconfigure(0, weight=1)

        self.tree_excel_ind = ttk.Treeview(
            tree_b_wrap,
            columns=("linha", "titulo", "cantor", "tem_letra"),
            show="headings",
            height=6,
            selectmode="browse",
        )
        for col, texto, w in [
            ("linha", "Linha", 60),
            ("titulo", "Louvor na Planilha", 320),
            ("cantor", "Cantor", 240),
            ("tem_letra", "Letra na Planilha", 130),
        ]:
            self.tree_excel_ind.heading(col, text=texto)
            self.tree_excel_ind.column(col, width=w, anchor="center" if col in ("linha", "tem_letra") else "w")
        self.tree_excel_ind.grid(row=0, column=0, sticky="nsew")

        sb_b = ttk.Scrollbar(tree_b_wrap, orient="vertical", command=self.tree_excel_ind.yview)
        self.tree_excel_ind.configure(yscrollcommand=sb_b.set)
        sb_b.grid(row=0, column=1, sticky="ns")

    def _carregar_musicas_banco(self) -> None:
        termo = self.entry_ind_busca.get().strip() if hasattr(self, "entry_ind_busca") else ""
        for item in self.tree_banco.get_children():
            self.tree_banco.delete(item)
        for l in self.db.listar_louvores(busca_geral=termo):
            self.tree_banco.insert(
                "",
                "end",
                iid=str(l.id),
                values=(l.id, l.titulo, l.cantor, l.status, l.origem),
            )

    def _enviar_existente_apresentacao(self) -> None:
        sel = self.tree_banco.selection()
        if not sel:
            messagebox.showinfo(
                "Selecione uma música",
                "Selecione uma ou mais músicas da lista do banco de dados.",
                parent=self,
            )
            return
        ids = [int(i) for i in sel]
        qtd = self.db.adicionar_varios_a_apresentacao(ids)
        louvor = self.db.obter_louvor(ids[0])
        if self.on_saved and louvor:
            self.on_saved(louvor, True)
        messagebox.showinfo(
            "Adicionado à Apresentação",
            f"{qtd} música(s) adicionada(s) à lista da apresentação PowerPoint.",
            parent=self,
        )
        self.destroy()

    def _carregar_existente_no_editor(self) -> None:
        sel = self.tree_banco.selection()
        if not sel:
            messagebox.showinfo(
                "Selecione uma música",
                "Selecione uma música existente para carregar no editor.",
                parent=self,
            )
            return
        louvor = self.db.obter_louvor(int(sel[0]))
        if not louvor:
            return
        self.entry_man_titulo.delete(0, "end")
        self.entry_man_titulo.insert(0, louvor.titulo)
        self.entry_man_cantor.delete(0, "end")
        self.entry_man_cantor.insert(0, louvor.cantor)
        self.txt_man_letra.delete("1.0", "end")
        self.txt_man_letra.insert("1.0", louvor.letra)
        self._atualizar_contador(self.txt_man_letra, self.lbl_info_manual)
        self.tabview.set("2. Inserção Manual")

    def _abrir_excel_individual(self) -> None:
        caminho = filedialog.askopenfilename(
            parent=self,
            title="Selecionar Planilha Excel (.xlsx)",
            filetypes=[("Planilhas Excel", "*.xlsx")],
        )
        if not caminho:
            return
        try:
            registros = ler_planilha_excel(caminho)
            self._excel_registros = registros
            self._excel_caminho = caminho
            self.lbl_excel_ind.configure(
                text=f"{Path(caminho).name} ({len(registros)} música(s) encontradas)",
                text_color="#4ADE80",
            )
            for item in self.tree_excel_ind.get_children():
                self.tree_excel_ind.delete(item)
            for idx, reg in enumerate(registros):
                self.tree_excel_ind.insert(
                    "",
                    "end",
                    iid=str(idx),
                    values=(
                        reg["linha"],
                        reg["titulo"],
                        reg["cantor"],
                        "Sim" if reg["letra"] else "Não",
                    ),
                )
        except Exception as exc:
            messagebox.showerror("Erro ao ler Excel", str(exc), parent=self)

    def _importar_unica_excel(self) -> None:
        sel = self.tree_excel_ind.selection()
        if not sel:
            messagebox.showinfo(
                "Selecione uma música",
                "Selecione na tabela a música específica que deseja importar.",
                parent=self,
            )
            return
        reg = self._excel_registros[int(sel[0])]
        buscar = self.var_ind_buscar_letra.get()
        self.btn_importar_uma.configure(state="disabled", text="Importando...")

        def worker() -> None:
            louvor, ja_existia = importar_musica_individual_excel(
                self.db, reg, buscar_letra=buscar, scraper=self.scraper
            )
            self.after(0, lambda: self._concluir_importacao_individual(louvor, ja_existia))

        threading.Thread(target=worker, daemon=True).start()

    def _concluir_importacao_individual(self, louvor: Louvor, ja_existia: bool) -> None:
        self.btn_importar_uma.configure(state="normal", text="Importar Música Selecionada")
        if ja_existia:
            messagebox.showinfo(
                "Música já cadastrada",
                f"'{louvor.titulo}' ({louvor.cantor}) já existe na biblioteca (ID {louvor.id}).",
                parent=self,
            )
        else:
            messagebox.showinfo(
                "Importação individual concluída",
                f"'{louvor.titulo}' importada com sucesso (Origem: Excel | Status: {louvor.status}).",
                parent=self,
            )
        if self.on_saved:
            self.on_saved(louvor, False)
        self.destroy()

    # ------------------------------------------------------------------
    # Utilitários do editor de letras
    # ------------------------------------------------------------------

    def _atualizar_contador(self, textbox: ctk.CTkTextbox, label: ctk.CTkLabel) -> None:
        texto = normalizar_letra(textbox.get("1.0", "end"))
        estrofes = [b for b in texto.split("\n\n") if b.strip()] if texto else []
        label.configure(text=f"{len(estrofes)} estrofe(s)")

    def _formatar_textbox(self, textbox: ctk.CTkTextbox, label: ctk.CTkLabel) -> None:
        texto = normalizar_letra(textbox.get("1.0", "end"))
        textbox.delete("1.0", "end")
        textbox.insert("1.0", texto)
        self._atualizar_contador(textbox, label)

    def _limpar_textbox(self, textbox: ctk.CTkTextbox, label: ctk.CTkLabel) -> None:
        textbox.delete("1.0", "end")
        self._atualizar_contador(textbox, label)

    def _colar_no_textbox(self, textbox: ctk.CTkTextbox, label: ctk.CTkLabel) -> None:
        try:
            clip = self.clipboard_get()
        except tk.TclError:
            messagebox.showinfo(
                "Área de transferência vazia",
                "Não há texto copiado na área de transferência.",
                parent=self,
            )
            return
        textbox.delete("1.0", "end")
        textbox.insert("1.0", normalizar_letra(clip))
        self._atualizar_contador(textbox, label)
