"""Tela de Importação em Lote via Planilha Excel (.xlsx)."""

from __future__ import annotations

import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Callable, Optional

import customtkinter as ctk

from ..database import DatabaseManager
from ..excel_importer import criar_planilha_exemplo, importar_lote_excel, ler_planilha_excel


class ExcelBatchView(ctk.CTkFrame):
    """Tela para importação em lote via Excel, mantendo o Excel apenas como uma opção."""

    def __init__(
        self,
        master,
        db: DatabaseManager,
        pasta_raiz: Path,
        on_import_finished: Optional[Callable[[], None]] = None,
        on_status_message: Optional[Callable[[str], None]] = None,
    ) -> None:
        super().__init__(master, fg_color="transparent")
        self.db = db
        self.pasta_raiz = pasta_raiz
        self.on_import_finished = on_import_finished
        self.on_status_message = on_status_message

        self._caminho_excel: str = ""
        self._cancelar = False
        self._rodando = False

        self._construir_ui()

    def _construir_ui(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        # Cabeçalho
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", padx=20, pady=(16, 8))
        header.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            header,
            text="IMPORTAÇÃO EM LOTE VIA EXCEL (.XLSX)",
            font=ctk.CTkFont(size=22, weight="bold"),
        ).grid(row=0, column=0, sticky="w")

        ctk.CTkLabel(
            header,
            text=(
                "O Excel é uma opção prática para cadastro em lote. "
                "Todas as músicas importadas são marcadas com origem 'Excel' no SQLite."
            ),
            text_color="#94A3B8",
            font=ctk.CTkFont(size=12),
        ).grid(row=1, column=0, sticky="w", pady=(2, 0))

        ctk.CTkButton(
            header,
            text="Criar Planilha Exemplo (.xlsx)",
            height=36,
            fg_color="#334155",
            hover_color="#475569",
            command=self._gerar_planilha_exemplo,
        ).grid(row=0, column=1, rowspan=2, sticky="e")

        # Controles do arquivo e opções
        box = ctk.CTkFrame(self)
        box.grid(row=1, column=0, sticky="ew", padx=20, pady=(0, 10))
        box.grid_columnconfigure(1, weight=1)

        ctk.CTkButton(
            box,
            text="Selecionar Planilha Excel (.xlsx)",
            height=38,
            fg_color="#0284C7",
            hover_color="#0369A1",
            font=ctk.CTkFont(weight="bold"),
            command=self._selecionar_planilha,
        ).grid(row=0, column=0, padx=12, pady=12)

        self.lbl_arquivo = ctk.CTkLabel(
            box,
            text="Nenhuma planilha selecionada. Colunas aceitas: Nome (ou Louvor/Música), Cantor (ou Intérprete) e Letra (opcional).",
            text_color="#94A3B8",
            anchor="w",
        )
        self.lbl_arquivo.grid(row=0, column=1, sticky="ew", padx=8, pady=12)

        opcoes = ctk.CTkFrame(box, fg_color="transparent")
        opcoes.grid(row=1, column=0, columnspan=2, sticky="ew", padx=12, pady=(0, 12))

        self.var_buscar_letras = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            opcoes,
            text="Pesquisar letras automaticamente (Requests + BeautifulSoup4)",
            variable=self.var_buscar_letras,
        ).pack(side="left", padx=(0, 18))

        self.var_ignorar_dup = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            opcoes,
            text="Ignorar músicas já existentes na biblioteca",
            variable=self.var_ignorar_dup,
        ).pack(side="left", padx=(0, 18))

        self.var_add_apres = tk.BooleanVar(value=False)
        ctk.CTkCheckBox(
            opcoes,
            text="Adicionar importadas à apresentação",
            variable=self.var_add_apres,
        ).pack(side="left")

        # Prévia das músicas da planilha
        prev_frame = ctk.CTkFrame(self)
        prev_frame.grid(row=2, column=0, sticky="nsew", padx=20, pady=(0, 10))
        prev_frame.grid_columnconfigure(0, weight=1)
        prev_frame.grid_rowconfigure(1, weight=1)

        ctk.CTkLabel(
            prev_frame,
            text="Prévia das músicas encontradas na planilha:",
            font=ctk.CTkFont(weight="bold"),
        ).grid(row=0, column=0, sticky="w", padx=12, pady=(10, 6))

        tree_wrap = ctk.CTkFrame(prev_frame, fg_color="transparent")
        tree_wrap.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 10))
        tree_wrap.grid_columnconfigure(0, weight=1)
        tree_wrap.grid_rowconfigure(0, weight=1)

        self.tree_prev = ttk.Treeview(
            tree_wrap,
            columns=("linha", "titulo", "cantor", "letra"),
            show="headings",
            style="Dark.Treeview",
        )
        for cid, label, w, anchor in [
            ("linha", "Linha", 65, "center"),
            ("titulo", "Nome do Louvor", 300, "w"),
            ("cantor", "Cantor / Intérprete", 230, "w"),
            ("letra", "Letra na Planilha", 140, "center"),
        ]:
            self.tree_prev.heading(cid, text=label)
            self.tree_prev.column(cid, width=w, anchor=anchor)

        self.tree_prev.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree_prev.yview)
        self.tree_prev.configure(yscrollcommand=sb.set)
        sb.grid(row=0, column=1, sticky="ns")

        # Progresso e botões
        rodape = ctk.CTkFrame(self)
        rodape.grid(row=3, column=0, sticky="ew", padx=20, pady=(0, 16))
        rodape.grid_columnconfigure(0, weight=1)

        self.lbl_progresso = ctk.CTkLabel(
            rodape, text="Aguardando início da importação.", text_color="#CBD5E1", anchor="w"
        )
        self.lbl_progresso.grid(row=0, column=0, columnspan=2, sticky="ew", padx=12, pady=(10, 4))

        self.progress = ctk.CTkProgressBar(rodape)
        self.progress.set(0)
        self.progress.grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 12))

        btns = ctk.CTkFrame(rodape, fg_color="transparent")
        btns.grid(row=1, column=1, padx=(8, 12), pady=(0, 12))

        self.btn_cancelar = ctk.CTkButton(
            btns,
            text="Cancelar",
            width=100,
            fg_color="#B91C1C",
            hover_color="#991B1B",
            state="disabled",
            command=self._solicitar_cancelamento,
        )
        self.btn_cancelar.pack(side="left", padx=(0, 8))

        self.btn_importar = ctk.CTkButton(
            btns,
            text="Iniciar Importação em Lote",
            width=210,
            height=36,
            fg_color="#16A34A",
            hover_color="#15803D",
            font=ctk.CTkFont(weight="bold"),
            command=self._iniciar_importacao,
        )
        self.btn_importar.pack(side="left")

    def _gerar_planilha_exemplo(self) -> None:
        destino = filedialog.asksaveasfilename(
            title="Salvar Planilha Modelo",
            initialdir=str(self.pasta_raiz),
            initialfile="modelo_louvores.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Planilhas Excel", "*.xlsx")],
        )
        if not destino:
            return
        try:
            caminho = criar_planilha_exemplo(destino)
            self._carregar_planilha(str(caminho))
            messagebox.showinfo(
                "Planilha modelo criada",
                f"Planilha modelo salva em:\n{caminho}\n\nEla já foi carregada na prévia abaixo!",
            )
        except Exception as exc:
            messagebox.showerror("Erro", str(exc))

    def _selecionar_planilha(self) -> None:
        caminho = filedialog.askopenfilename(
            title="Selecionar Planilha Excel (.xlsx)",
            filetypes=[("Planilhas Excel", "*.xlsx")],
        )
        if caminho:
            self._carregar_planilha(caminho)

    def _carregar_planilha(self, caminho: str) -> None:
        try:
            registros = ler_planilha_excel(caminho)
            self._caminho_excel = caminho
            self.lbl_arquivo.configure(
                text=f"{Path(caminho).name} — {len(registros)} música(s) detectada(s)",
                text_color="#4ADE80",
            )
            for item in self.tree_prev.get_children():
                self.tree_prev.delete(item)
            for reg in registros:
                self.tree_prev.insert(
                    "",
                    "end",
                    values=(
                        reg["linha"],
                        reg["titulo"],
                        reg["cantor"],
                        "Sim" if reg["letra"] else "Buscar / Vazia",
                    ),
                )
        except Exception as exc:
            messagebox.showerror("Erro ao ler planilha", str(exc))

    def _solicitar_cancelamento(self) -> None:
        self._cancelar = True
        self.lbl_progresso.configure(text="Cancelando após a música atual...")

    def _iniciar_importacao(self) -> None:
        if self._rodando:
            return
        if not self._caminho_excel:
            messagebox.showwarning(
                "Nenhuma planilha selecionada",
                "Selecione primeiro uma planilha .xlsx (ou crie a planilha exemplo).",
            )
            return

        self._rodando = True
        self._cancelar = False
        self.btn_importar.configure(state="disabled", text="Importando...")
        self.btn_cancelar.configure(state="normal")
        self.progress.set(0)

        buscar = self.var_buscar_letras.get()
        ignorar_dup = self.var_ignorar_dup.get()
        add_apres = self.var_add_apres.get()

        def on_prog(atual: int, total: int, texto: str) -> None:
            frac = atual / max(1, total)
            self.after(0, lambda: self._atualizar_progresso(frac, texto))

        def worker() -> None:
            try:
                resumo = importar_lote_excel(
                    db=self.db,
                    caminho_arquivo=self._caminho_excel,
                    buscar_letras=buscar,
                    ignorar_duplicados=ignorar_dup,
                    adicionar_apresentacao=add_apres,
                    on_progresso=on_prog,
                    cancelar_flag=lambda: self._cancelar,
                )
                self.after(0, lambda: self._concluir_importacao(resumo, None))
            except Exception as exc:
                self.after(0, lambda: self._concluir_importacao(None, str(exc)))

        threading.Thread(target=worker, daemon=True).start()

    def _atualizar_progresso(self, frac: float, texto: str) -> None:
        self.progress.set(frac)
        self.lbl_progresso.configure(text=texto)

    def _concluir_importacao(self, resumo: Optional[dict], erro: Optional[str]) -> None:
        self._rodando = False
        self.btn_importar.configure(state="normal", text="Iniciar Importação em Lote")
        self.btn_cancelar.configure(state="disabled")

        if erro:
            self.lbl_progresso.configure(text=f"Erro: {erro}", text_color="#F87171")
            messagebox.showerror("Erro na importação", erro)
            return

        assert resumo is not None
        self.progress.set(1.0)
        msg = (
            f"Importação concluída: {resumo['importados']} nova(s), "
            f"{resumo['duplicados']} já existente(s), "
            f"{resumo['letras_encontradas']} letra(s) encontrada(s), "
            f"{resumo['sem_letra']} sem letra."
        )
        self.lbl_progresso.configure(text=msg, text_color="#4ADE80")
        if self.on_import_finished:
            self.on_import_finished()
        if self.on_status_message:
            self.on_status_message(msg)
        messagebox.showinfo("Importação em Lote Concluída", msg)
