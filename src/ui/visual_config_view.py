"""Tela de Configurações Visuais do PowerPoint com persistência no SQLite e prévia em tempo real."""

from __future__ import annotations

import shutil
import tkinter as tk
from pathlib import Path
from tkinter import colorchooser, filedialog, messagebox
from typing import Callable, Optional

import customtkinter as ctk

from ..database import DatabaseManager
from ..models import ConfiguracaoVisual
from ..pptx_generator import gerar_preview_slide_pil


FONTES_COMUNS = [
    "Arial",
    "Calibri",
    "Segoe UI",
    "Verdana",
    "Tahoma",
    "Trebuchet MS",
    "Georgia",
    "Montserrat",
    "Impact",
    "Times New Roman",
]


class VisualConfigView(ctk.CTkFrame):
    """Permite ajustar e salvar permanentemente todas as configurações visuais dos slides."""

    def __init__(
        self,
        master,
        db: DatabaseManager,
        pasta_backgrounds: Path,
        on_config_saved: Optional[Callable[[], None]] = None,
        on_status_message: Optional[Callable[[str], None]] = None,
    ) -> None:
        super().__init__(master, fg_color="transparent")
        self.db = db
        self.pasta_backgrounds = pasta_backgrounds
        self.pasta_backgrounds.mkdir(parents=True, exist_ok=True)
        self.on_config_saved = on_config_saved
        self.on_status_message = on_status_message

        self._config = self.db.obter_config_visual()
        self._preview_ctk_img = None

        self._construir_ui()
        self._carregar_valores_nos_controles()
        self._atualizar_preview()

    def _construir_ui(self) -> None:
        self.grid_columnconfigure(0, weight=3)
        self.grid_columnconfigure(1, weight=2)
        self.grid_rowconfigure(1, weight=1)

        # Cabeçalho
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, columnspan=2, sticky="ew", padx=20, pady=(16, 8))
        header.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            header,
            text="CONFIGURAÇÕES VISUAIS DO POWERPOINT",
            font=ctk.CTkFont(size=22, weight="bold"),
        ).grid(row=0, column=0, sticky="w")

        ctk.CTkLabel(
            header,
            text=(
                "As fontes, cores, imagem de fundo, posicionamento e formatação salvos aqui "
                "serão reutilizados automaticamente em todas as apresentações geradas."
            ),
            text_color="#94A3B8",
            font=ctk.CTkFont(size=12),
        ).grid(row=1, column=0, sticky="w", pady=(2, 0))

        # Coluna Esquerda: Formulário rolável
        form = ctk.CTkScrollableFrame(self)
        form.grid(row=1, column=0, sticky="nsew", padx=(20, 10), pady=(0, 16))
        form.grid_columnconfigure((0, 1), weight=1)

        # --- Seção Tipografia ---
        self._titulo_secao(form, "Tipografia e Formatação", 0)

        ctk.CTkLabel(form, text="Fonte").grid(row=1, column=0, sticky="w", padx=10, pady=(4, 0))
        self.cmb_fonte = ctk.CTkComboBox(
            form, values=FONTES_COMUNS, command=lambda _v: self._atualizar_preview()
        )
        self.cmb_fonte.grid(row=2, column=0, sticky="ew", padx=10, pady=(2, 8))

        ctk.CTkLabel(form, text="Proporção do Slide").grid(
            row=1, column=1, sticky="w", padx=10, pady=(4, 0)
        )
        self.opt_proporcao = ctk.CTkOptionMenu(
            form, values=["16:9", "4:3"], command=lambda _v: self._atualizar_preview()
        )
        self.opt_proporcao.grid(row=2, column=1, sticky="ew", padx=10, pady=(2, 8))

        ctk.CTkLabel(form, text="Tamanho da Letra (pt)").grid(
            row=3, column=0, sticky="w", padx=10, pady=(4, 0)
        )
        self.entry_tam_letra = ctk.CTkEntry(form)
        self.entry_tam_letra.grid(row=4, column=0, sticky="ew", padx=10, pady=(2, 8))
        self.entry_tam_letra.bind("<KeyRelease>", lambda _e: self._atualizar_preview())

        ctk.CTkLabel(form, text="Máx. Linhas por Slide").grid(
            row=3, column=1, sticky="w", padx=10, pady=(4, 0)
        )
        self.entry_max_linhas = ctk.CTkEntry(form)
        self.entry_max_linhas.grid(row=4, column=1, sticky="ew", padx=10, pady=(2, 8))
        self.entry_max_linhas.bind("<KeyRelease>", lambda _e: self._atualizar_preview())

        ctk.CTkLabel(form, text="Tamanho do Título (capa, pt)").grid(
            row=5, column=0, sticky="w", padx=10, pady=(4, 0)
        )
        self.entry_tam_titulo = ctk.CTkEntry(form)
        self.entry_tam_titulo.grid(row=6, column=0, sticky="ew", padx=10, pady=(2, 8))

        ctk.CTkLabel(form, text="Tamanho do Cantor (capa, pt)").grid(
            row=5, column=1, sticky="w", padx=10, pady=(4, 0)
        )
        self.entry_tam_cantor = ctk.CTkEntry(form)
        self.entry_tam_cantor.grid(row=6, column=1, sticky="ew", padx=10, pady=(2, 8))

        flags = ctk.CTkFrame(form, fg_color="transparent")
        flags.grid(row=7, column=0, columnspan=2, sticky="ew", padx=10, pady=(4, 10))

        self.var_negrito = tk.BooleanVar()
        self.var_italico = tk.BooleanVar()
        self.var_caixa_alta = tk.BooleanVar()
        self.var_sombra = tk.BooleanVar()
        self.var_slide_titulo = tk.BooleanVar()
        self.var_agrupar_repetidos = tk.BooleanVar()

        ctk.CTkCheckBox(
            flags, text="Negrito", variable=self.var_negrito, command=self._atualizar_preview
        ).grid(row=0, column=0, sticky="w", padx=(0, 14), pady=4)
        ctk.CTkCheckBox(
            flags, text="Itálico", variable=self.var_italico, command=self._atualizar_preview
        ).grid(row=0, column=1, sticky="w", padx=(0, 14), pady=4)
        ctk.CTkCheckBox(
            flags, text="CAIXA ALTA", variable=self.var_caixa_alta, command=self._atualizar_preview
        ).grid(row=0, column=2, sticky="w", padx=(0, 14), pady=4)
        ctk.CTkCheckBox(
            flags, text="Sombra no texto", variable=self.var_sombra, command=self._atualizar_preview
        ).grid(row=1, column=0, sticky="w", padx=(0, 14), pady=4)
        ctk.CTkCheckBox(
            flags,
            text="Incluir slide de título (nome + cantor)",
            variable=self.var_slide_titulo,
        ).grid(row=1, column=1, columnspan=2, sticky="w", pady=4)
        ctk.CTkCheckBox(
            flags,
            text="Agrupar slides repetidos em sequência (exibir 2x, 3x...)",
            variable=self.var_agrupar_repetidos,
            command=self._atualizar_preview,
        ).grid(row=2, column=0, columnspan=3, sticky="w", pady=4)

        # --- Seção Cores e Fundo ---
        self._titulo_secao(form, "Cores e Imagem de Fundo", 8)

        cores_box = ctk.CTkFrame(form, fg_color="transparent")
        cores_box.grid(row=9, column=0, columnspan=2, sticky="ew", padx=10, pady=(4, 8))
        cores_box.grid_columnconfigure((0, 1, 2), weight=1)

        self.btn_cor_texto = ctk.CTkButton(
            cores_box,
            text="Cor do Texto",
            command=lambda: self._escolher_cor("cor_texto"),
        )
        self.btn_cor_texto.grid(row=0, column=0, sticky="ew", padx=(0, 6))

        self.btn_cor_titulo = ctk.CTkButton(
            cores_box,
            text="Cor do Título",
            command=lambda: self._escolher_cor("cor_titulo"),
        )
        self.btn_cor_titulo.grid(row=0, column=1, sticky="ew", padx=6)

        self.btn_cor_fundo = ctk.CTkButton(
            cores_box,
            text="Cor de Fundo",
            command=lambda: self._escolher_cor("cor_fundo"),
        )
        self.btn_cor_fundo.grid(row=0, column=2, sticky="ew", padx=(6, 0))

        img_box = ctk.CTkFrame(form, fg_color="#0F172A", corner_radius=8)
        img_box.grid(row=10, column=0, columnspan=2, sticky="ew", padx=10, pady=(4, 8))
        img_box.grid_columnconfigure(0, weight=1)

        self.lbl_img_fundo = ctk.CTkLabel(
            img_box, text="Imagem de fundo: nenhuma (usando cor sólida)", anchor="w"
        )
        self.lbl_img_fundo.grid(row=0, column=0, columnspan=2, sticky="ew", padx=10, pady=(8, 4))

        ctk.CTkButton(
            img_box,
            text="Escolher Imagem de Fundo (.jpg / .png)",
            fg_color="#0284C7",
            hover_color="#0369A1",
            command=self._escolher_imagem_fundo,
        ).grid(row=1, column=0, sticky="w", padx=10, pady=(0, 10))

        ctk.CTkButton(
            img_box,
            text="Remover Imagem",
            width=130,
            fg_color="#7F1D1D",
            hover_color="#991B1B",
            command=self._remover_imagem_fundo,
        ).grid(row=1, column=1, sticky="e", padx=10, pady=(0, 10))

        ctk.CTkLabel(form, text="Escurecimento sobre a imagem de fundo (legibilidade)").grid(
            row=11, column=0, columnspan=2, sticky="w", padx=10, pady=(4, 0)
        )
        self.slider_overlay = ctk.CTkSlider(
            form, from_=0.0, to=0.85, number_of_steps=17, command=lambda _v: self._atualizar_preview()
        )
        self.slider_overlay.grid(row=12, column=0, columnspan=2, sticky="ew", padx=10, pady=(4, 10))

        # --- Seção Posicionamento e Margens ---
        self._titulo_secao(form, "Posicionamento e Margens (polegadas)", 13)

        ctk.CTkLabel(form, text="Alinhamento Horizontal").grid(
            row=14, column=0, sticky="w", padx=10, pady=(4, 0)
        )
        self.opt_align_h = ctk.CTkOptionMenu(
            form,
            values=["Esquerda", "Centro", "Direita"],
            command=lambda _v: self._atualizar_preview(),
        )
        self.opt_align_h.grid(row=15, column=0, sticky="ew", padx=10, pady=(2, 8))

        ctk.CTkLabel(form, text="Alinhamento Vertical").grid(
            row=14, column=1, sticky="w", padx=10, pady=(4, 0)
        )
        self.opt_align_v = ctk.CTkOptionMenu(
            form,
            values=["Topo", "Centro", "Base"],
            command=lambda _v: self._atualizar_preview(),
        )
        self.opt_align_v.grid(row=15, column=1, sticky="ew", padx=10, pady=(2, 8))

        margens = ctk.CTkFrame(form, fg_color="transparent")
        margens.grid(row=16, column=0, columnspan=2, sticky="ew", padx=10, pady=(2, 12))
        margens.grid_columnconfigure((0, 1, 2, 3), weight=1)

        self.entry_m_esq = self._campo_margem(margens, 0, "Esquerda")
        self.entry_m_dir = self._campo_margem(margens, 1, "Direita")
        self.entry_m_sup = self._campo_margem(margens, 2, "Superior")
        self.entry_m_inf = self._campo_margem(margens, 3, "Inferior")

        # Coluna Direita: Prévia Visual + Botão Salvar
        prev_panel = ctk.CTkFrame(self)
        prev_panel.grid(row=1, column=1, sticky="nsew", padx=(10, 20), pady=(0, 16))
        prev_panel.grid_columnconfigure(0, weight=1)
        prev_panel.grid_rowconfigure(1, weight=1)

        ctk.CTkLabel(
            prev_panel,
            text="Prévia do Slide PowerPoint",
            font=ctk.CTkFont(size=16, weight="bold"),
        ).grid(row=0, column=0, sticky="w", padx=14, pady=(14, 6))

        self.lbl_preview = ctk.CTkLabel(prev_panel, text="")
        self.lbl_preview.grid(row=1, column=0, padx=14, pady=10)

        ctk.CTkButton(
            prev_panel,
            text="Atualizar Prévia",
            height=34,
            fg_color="#334155",
            hover_color="#475569",
            command=self._atualizar_preview,
        ).grid(row=2, column=0, sticky="ew", padx=14, pady=(0, 8))

        ctk.CTkButton(
            prev_panel,
            text="Restaurar Padrão",
            height=34,
            fg_color="#475569",
            hover_color="#334155",
            command=self._restaurar_padrao,
        ).grid(row=3, column=0, sticky="ew", padx=14, pady=(0, 8))

        ctk.CTkButton(
            prev_panel,
            text="SALVAR CONFIGURAÇÕES VISUAIS",
            height=44,
            fg_color="#16A34A",
            hover_color="#15803D",
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self._salvar_config,
        ).grid(row=4, column=0, sticky="ew", padx=14, pady=(0, 14))

    @staticmethod
    def _titulo_secao(parent, texto: str, row: int) -> None:
        ctk.CTkLabel(
            parent,
            text=texto,
            font=ctk.CTkFont(size=14, weight="bold"),
            text_color="#38BDF8",
        ).grid(row=row, column=0, columnspan=2, sticky="w", padx=10, pady=(12, 4))

    def _campo_margem(self, parent, col: int, label: str) -> ctk.CTkEntry:
        ctk.CTkLabel(parent, text=label, font=ctk.CTkFont(size=11)).grid(
            row=0, column=col, sticky="w", padx=4
        )
        ent = ctk.CTkEntry(parent, height=30)
        ent.grid(row=1, column=col, sticky="ew", padx=4, pady=(2, 0))
        ent.bind("<KeyRelease>", lambda _e: self._atualizar_preview())
        return ent

    def _carregar_valores_nos_controles(self) -> None:
        c = self._config
        self.cmb_fonte.set(c.fonte_nome)
        self.opt_proporcao.set(c.proporcao_slide)
        self._set_entry(self.entry_tam_letra, str(c.tamanho_fonte_letra))
        self._set_entry(self.entry_tam_titulo, str(c.tamanho_fonte_titulo))
        self._set_entry(self.entry_tam_cantor, str(c.tamanho_fonte_cantor))
        self._set_entry(self.entry_max_linhas, str(c.max_linhas_por_slide))
        self.var_negrito.set(c.negrito)
        self.var_italico.set(c.italico)
        self.var_caixa_alta.set(c.caixa_alta)
        self.var_sombra.set(c.sombra_texto)
        self.var_slide_titulo.set(c.incluir_slide_titulo)
        self.var_agrupar_repetidos.set(c.agrupar_slides_repetidos)
        self.slider_overlay.set(c.opacidade_overlay)
        self.opt_align_h.set(c.alinhamento_horizontal)
        self.opt_align_v.set(c.alinhamento_vertical)
        self._set_entry(self.entry_m_esq, str(c.margem_esquerda))
        self._set_entry(self.entry_m_dir, str(c.margem_direita))
        self._set_entry(self.entry_m_sup, str(c.margem_superior))
        self._set_entry(self.entry_m_inf, str(c.margem_inferior))
        self._atualizar_rotulos_cor_e_imagem()

    @staticmethod
    def _set_entry(entry: ctk.CTkEntry, valor: str) -> None:
        entry.delete(0, "end")
        entry.insert(0, valor)

    def _atualizar_rotulos_cor_e_imagem(self) -> None:
        self.btn_cor_texto.configure(text=f"Cor Texto ({self._config.cor_texto})")
        self.btn_cor_titulo.configure(text=f"Cor Título ({self._config.cor_titulo})")
        self.btn_cor_fundo.configure(text=f"Cor Fundo ({self._config.cor_fundo})")

        if self._config.imagem_fundo and Path(self._config.imagem_fundo).exists():
            self.lbl_img_fundo.configure(
                text=f"Imagem ativa: {Path(self._config.imagem_fundo).name}",
                text_color="#4ADE80",
            )
        else:
            self.lbl_img_fundo.configure(
                text="Imagem de fundo: nenhuma (usando cor sólida)",
                text_color="#94A3B8",
            )

    def _coletar_config_atual(self) -> ConfiguracaoVisual:
        def _int(val: str, default: int, minimo: int, maximo: int) -> int:
            try:
                return max(minimo, min(maximo, int(float(val.replace(",", ".")))))
            except Exception:
                return default

        def _float(val: str, default: float, minimo: float, maximo: float) -> float:
            try:
                return max(minimo, min(maximo, float(val.replace(",", "."))))
            except Exception:
                return default

        return ConfiguracaoVisual(
            fonte_nome=self.cmb_fonte.get().strip() or "Arial",
            tamanho_fonte_letra=_int(self.entry_tam_letra.get(), 38, 12, 96),
            tamanho_fonte_titulo=_int(self.entry_tam_titulo.get(), 48, 16, 110),
            tamanho_fonte_cantor=_int(self.entry_tam_cantor.get(), 26, 12, 72),
            cor_texto=self._config.cor_texto,
            cor_titulo=self._config.cor_titulo,
            cor_fundo=self._config.cor_fundo,
            imagem_fundo=self._config.imagem_fundo,
            opacidade_overlay=round(float(self.slider_overlay.get()), 2),
            negrito=self.var_negrito.get(),
            italico=self.var_italico.get(),
            caixa_alta=self.var_caixa_alta.get(),
            sombra_texto=self.var_sombra.get(),
            alinhamento_horizontal=self.opt_align_h.get(),
            alinhamento_vertical=self.opt_align_v.get(),
            margem_esquerda=_float(self.entry_m_esq.get(), 0.8, 0.2, 4.0),
            margem_direita=_float(self.entry_m_dir.get(), 0.8, 0.2, 4.0),
            margem_superior=_float(self.entry_m_sup.get(), 0.7, 0.2, 3.0),
            margem_inferior=_float(self.entry_m_inf.get(), 0.7, 0.2, 3.0),
            max_linhas_por_slide=_int(self.entry_max_linhas.get(), 4, 1, 12),
            incluir_slide_titulo=self.var_slide_titulo.get(),
            agrupar_slides_repetidos=self.var_agrupar_repetidos.get(),
            proporcao_slide=self.opt_proporcao.get(),
            pasta_saida=self._config.pasta_saida,
        )

    def _escolher_cor(self, atributo: str) -> None:
        atual = getattr(self._config, atributo)
        _, hex_cor = colorchooser.askcolor(color=atual, title="Selecionar Cor")
        if hex_cor:
            setattr(self._config, atributo, hex_cor.upper())
            self._atualizar_rotulos_cor_e_imagem()
            self._atualizar_preview()

    def _escolher_imagem_fundo(self) -> None:
        caminho = filedialog.askopenfilename(
            title="Selecionar Imagem de Fundo para os Slides",
            filetypes=[("Imagens", "*.png *.jpg *.jpeg *.bmp *.webp")],
        )
        if not caminho:
            return
        src = Path(caminho)
        destino = self.pasta_backgrounds / src.name
        try:
            if src.resolve() != destino.resolve():
                shutil.copy2(src, destino)
            self._config.imagem_fundo = str(destino)
        except Exception:
            self._config.imagem_fundo = str(src)

        self._atualizar_rotulos_cor_e_imagem()
        self._atualizar_preview()

    def _remover_imagem_fundo(self) -> None:
        self._config.imagem_fundo = ""
        self._atualizar_rotulos_cor_e_imagem()
        self._atualizar_preview()

    def _atualizar_preview(self) -> None:
        cfg = self._coletar_config_atual()
        pil_img = gerar_preview_slide_pil(cfg, largura=440, altura=248)
        self._preview_ctk_img = ctk.CTkImage(
            light_image=pil_img, dark_image=pil_img, size=pil_img.size
        )
        self.lbl_preview.configure(image=self._preview_ctk_img, text="")

    def _restaurar_padrao(self) -> None:
        self._config = ConfiguracaoVisual(pasta_saida=self._config.pasta_saida)
        self._carregar_valores_nos_controles()
        self._atualizar_preview()

    def _salvar_config(self) -> None:
        self._config = self._coletar_config_atual()
        self.db.salvar_config_visual(self._config)
        self._atualizar_preview()
        if self.on_config_saved:
            self.on_config_saved()
        if self.on_status_message:
            self.on_status_message("Configurações visuais salvas permanentemente no SQLite.")
        messagebox.showinfo(
            "Configurações Salvas",
            "As configurações visuais foram salvas e serão reutilizadas automaticamente "
            "em todas as apresentações PowerPoint geradas.",
        )
