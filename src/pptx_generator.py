"""Gerador de apresentações PowerPoint (.pptx) reutilizando configurações visuais salvas."""

from __future__ import annotations

import io
from pathlib import Path
from typing import List, Tuple

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.util import Inches, Pt

from .models import ConfiguracaoVisual, Louvor


def _hex_para_rgb_tuple(
    cor_hex: str, fallback: Tuple[int, int, int] = (255, 255, 255)
) -> Tuple[int, int, int]:
    valor = (cor_hex or "").strip().lstrip("#")
    if len(valor) == 6:
        try:
            return (int(valor[0:2], 16), int(valor[2:4], 16), int(valor[4:6], 16))
        except ValueError:
            pass
    return fallback


def _hex_para_rgbcolor(
    cor_hex: str, fallback: Tuple[int, int, int] = (255, 255, 255)
) -> RGBColor:
    r, g, b = _hex_para_rgb_tuple(cor_hex, fallback)
    return RGBColor(r, g, b)


def dividir_letra_em_slides(letra: str, max_linhas_por_slide: int = 4) -> List[str]:
    """Divide a letra em blocos de slide respeitando estrofes e o limite de linhas."""
    if not letra or not letra.strip():
        return []

    limite = max(1, int(max_linhas_por_slide))
    texto = letra.replace("\r\n", "\n").replace("\r", "\n").strip()
    estrofes = [e.strip() for e in texto.split("\n\n") if e.strip()]

    slides: List[str] = []
    for estrofe in estrofes:
        linhas = [ln.strip() for ln in estrofe.split("\n") if ln.strip()]
        if len(linhas) <= limite:
            slides.append("\n".join(linhas))
        else:
            for i in range(0, len(linhas), limite):
                slides.append("\n".join(linhas[i : i + limite]))
    return slides


def _preparar_imagem_fundo_com_overlay(
    caminho_imagem: str,
    largura_px: int,
    altura_px: int,
    opacidade_overlay: float,
) -> io.BytesIO:
    """Redimensiona (crop/cover) a imagem de fundo e aplica película escura para legibilidade."""
    with Image.open(caminho_imagem) as img:
        img = img.convert("RGBA")
        src_w, src_h = img.size
        target_ratio = largura_px / altura_px
        src_ratio = src_w / src_h

        if src_ratio > target_ratio:
            new_w = int(src_h * target_ratio)
            left = (src_w - new_w) // 2
            img = img.crop((left, 0, left + new_w, src_h))
        else:
            new_h = int(src_w / target_ratio)
            top = (src_h - new_h) // 2
            img = img.crop((0, top, src_w, top + new_h))

        img = img.resize((largura_px, altura_px), Image.Resampling.LANCZOS)

        alpha = int(max(0.0, min(0.9, float(opacidade_overlay))) * 255)
        if alpha > 0:
            overlay = Image.new("RGBA", (largura_px, altura_px), (0, 0, 0, alpha))
            img = Image.alpha_composite(img, overlay)

        final_rgb = img.convert("RGB")
        buf = io.BytesIO()
        final_rgb.save(buf, format="JPEG", quality=92)
        buf.seek(0)
        return buf


def _aplicar_sombra_run(run) -> None:
    """Adiciona sombra externa sutil via XML ao texto no PowerPoint para maior legibilidade."""
    rPr = run._r.get_or_add_rPr()
    effect_xml = (
        '<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<a:outerShdw blurRad="50800" dist="25400" dir="2700000" algn="tl" rotWithShape="0">'
        '<a:srgbClr val="000000"><a:alpha val="75000"/></a:srgbClr>'
        "</a:outerShdw>"
        "</a:effectLst>"
    )
    rPr.append(parse_xml(effect_xml))


def _mapear_alinhamento_h(valor: str) -> PP_ALIGN:
    mapa = {
        "Esquerda": PP_ALIGN.LEFT,
        "Centro": PP_ALIGN.CENTER,
        "Direita": PP_ALIGN.RIGHT,
    }
    return mapa.get(valor, PP_ALIGN.CENTER)


def _mapear_alinhamento_v(valor: str) -> MSO_ANCHOR:
    mapa = {
        "Topo": MSO_ANCHOR.TOP,
        "Centro": MSO_ANCHOR.MIDDLE,
        "Base": MSO_ANCHOR.BOTTOM,
    }
    return mapa.get(valor, MSO_ANCHOR.MIDDLE)


def _aplicar_fundo_slide(
    slide,
    prs: Presentation,
    config: ConfiguracaoVisual,
    imagem_fundo_bytes: bytes | None,
) -> None:
    if imagem_fundo_bytes:
        slide.shapes.add_picture(
            io.BytesIO(imagem_fundo_bytes),
            Inches(0),
            Inches(0),
            width=prs.slide_width,
            height=prs.slide_height,
        )
    else:
        bg = slide.background
        fill = bg.fill
        fill.solid()
        fill.fore_color.rgb = _hex_para_rgbcolor(config.cor_fundo, (15, 23, 42))


def gerar_apresentacao_pptx(
    louvores: List[Louvor],
    config: ConfiguracaoVisual,
    caminho_saida: str | Path,
) -> Tuple[Path, int]:
    """
    Gera um arquivo .pptx contendo somente os louvores fornecidos na ordem recebida,
    reutilizando todas as configurações visuais salvas.
    Retorna (caminho_arquivo, total_slides).
    """
    if not louvores:
        raise ValueError("Selecione pelo menos um louvor para gerar a apresentação.")

    destino = Path(caminho_saida)
    destino.parent.mkdir(parents=True, exist_ok=True)

    prs = Presentation()
    if config.proporcao_slide == "4:3":
        prs.slide_width = Inches(10.0)
        prs.slide_height = Inches(7.5)
        bg_w, bg_h = 1280, 960
    else:
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        bg_w, bg_h = 1600, 900

    blank_layout = prs.slide_layouts[6]

    imagem_fundo_bytes: bytes | None = None
    if config.imagem_fundo and Path(config.imagem_fundo).exists():
        try:
            buf = _preparar_imagem_fundo_com_overlay(
                config.imagem_fundo, bg_w, bg_h, config.opacidade_overlay
            )
            imagem_fundo_bytes = buf.getvalue()
        except Exception:
            imagem_fundo_bytes = None

    slide_w_in = prs.slide_width.inches
    slide_h_in = prs.slide_height.inches

    left_in = max(0.2, min(float(config.margem_esquerda), slide_w_in / 3))
    right_in = max(0.2, min(float(config.margem_direita), slide_w_in / 3))
    top_in = max(0.2, min(float(config.margem_superior), slide_h_in / 3))
    bottom_in = max(0.2, min(float(config.margem_inferior), slide_h_in / 3))

    box_w_in = max(2.0, slide_w_in - left_in - right_in)
    box_h_in = max(1.5, slide_h_in - top_in - bottom_in)

    align_h = _mapear_alinhamento_h(config.alinhamento_horizontal)
    align_v = _mapear_alinhamento_v(config.alinhamento_vertical)
    cor_texto = _hex_para_rgbcolor(config.cor_texto, (255, 255, 255))
    cor_titulo = _hex_para_rgbcolor(config.cor_titulo, (250, 204, 21))

    total_slides = 0

    for louvor in louvores:
        # 1) Slide de título (capa do louvor)
        if config.incluir_slide_titulo:
            slide = prs.slides.add_slide(blank_layout)
            _aplicar_fundo_slide(slide, prs, config, imagem_fundo_bytes)
            tb = slide.shapes.add_textbox(
                Inches(left_in), Inches(top_in), Inches(box_w_in), Inches(box_h_in)
            )
            tf = tb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE

            p_titulo = tf.paragraphs[0]
            p_titulo.alignment = align_h
            titulo_txt = louvor.titulo.upper() if config.caixa_alta else louvor.titulo
            run_t = p_titulo.add_run()
            run_t.text = titulo_txt
            run_t.font.name = config.fonte_nome
            run_t.font.size = Pt(int(config.tamanho_fonte_titulo))
            run_t.font.bold = True
            run_t.font.color.rgb = cor_titulo
            if config.sombra_texto:
                _aplicar_sombra_run(run_t)

            if louvor.cantor.strip():
                p_cantor = tf.add_paragraph()
                p_cantor.alignment = align_h
                p_cantor.space_before = Pt(14)
                run_c = p_cantor.add_run()
                run_c.text = louvor.cantor.strip()
                run_c.font.name = config.fonte_nome
                run_c.font.size = Pt(int(config.tamanho_fonte_cantor))
                run_c.font.italic = True
                run_c.font.color.rgb = cor_texto
                if config.sombra_texto:
                    _aplicar_sombra_run(run_c)

            total_slides += 1

        # 2) Slides da letra
        blocos = dividir_letra_em_slides(louvor.letra, config.max_linhas_por_slide)
        if not blocos:
            blocos = [f"[{louvor.titulo}]\n(Letra ainda não cadastrada)"]

        for bloco in blocos:
            slide = prs.slides.add_slide(blank_layout)
            _aplicar_fundo_slide(slide, prs, config, imagem_fundo_bytes)

            tb = slide.shapes.add_textbox(
                Inches(left_in), Inches(top_in), Inches(box_w_in), Inches(box_h_in)
            )
            tf = tb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = align_v

            linhas = bloco.split("\n")
            for idx_ln, linha in enumerate(linhas):
                p = tf.paragraphs[0] if idx_ln == 0 else tf.add_paragraph()
                p.alignment = align_h
                p.space_after = Pt(6)
                txt_final = linha.upper() if config.caixa_alta else linha
                run = p.add_run()
                run.text = txt_final
                run.font.name = config.fonte_nome
                run.font.size = Pt(int(config.tamanho_fonte_letra))
                run.font.bold = bool(config.negrito)
                run.font.italic = bool(config.italico)
                run.font.color.rgb = cor_texto
                if config.sombra_texto:
                    _aplicar_sombra_run(run)

            total_slides += 1

    prs.save(str(destino))
    return destino, total_slides


def gerar_preview_slide_pil(
    config: ConfiguracaoVisual,
    trecho_letra: str = "Tu és tudo o que eu mais quero\nO meu fôlego, Tu és\nEm Teus braços, é o meu lugar\nEstou aqui, estou aqui",
    largura: int = 560,
    altura: int = 315,
) -> Image.Image:
    """Renderiza uma prévia visual rápida do slide usando Pillow."""
    if config.proporcao_slide == "4:3":
        largura = int(altura * 4 / 3)

    if config.imagem_fundo and Path(config.imagem_fundo).exists():
        try:
            buf = _preparar_imagem_fundo_com_overlay(
                config.imagem_fundo, largura, altura, config.opacidade_overlay
            )
            img = Image.open(buf).convert("RGB")
        except Exception:
            img = Image.new(
                "RGB", (largura, altura), _hex_para_rgb_tuple(config.cor_fundo, (15, 23, 42))
            )
    else:
        img = Image.new(
            "RGB", (largura, altura), _hex_para_rgb_tuple(config.cor_fundo, (15, 23, 42))
        )

    draw = ImageDraw.Draw(img)
    escala = altura / 720.0
    tam_px = max(12, int(config.tamanho_fonte_letra * escala * 1.15))

    font = None
    candidatos_fonte = [
        f"C:/Windows/Fonts/{config.fonte_nome.lower().replace(' ', '')}.ttf",
        "C:/Windows/Fonts/arialbd.ttf" if config.negrito else "C:/Windows/Fonts/arial.ttf",
        "C:/Windows/Fonts/segoeui.ttf",
    ]
    for path_f in candidatos_fonte:
        if Path(path_f).exists():
            try:
                font = ImageFont.truetype(path_f, tam_px)
                break
            except Exception:
                pass
    if font is None:
        font = ImageFont.load_default()

    linhas = trecho_letra.split("\n")[: max(1, int(config.max_linhas_por_slide))]
    if config.caixa_alta:
        linhas = [ln.upper() for ln in linhas]

    cor_rgb = _hex_para_rgb_tuple(config.cor_texto, (255, 255, 255))
    margin_x = int(largura * (config.margem_esquerda / 13.333))
    margin_r = int(largura * (config.margem_direita / 13.333))
    margin_t = int(altura * (config.margem_superior / 7.5))
    margin_b = int(altura * (config.margem_inferior / 7.5))

    line_heights = []
    line_widths = []
    for ln in linhas:
        bbox = draw.textbbox((0, 0), ln, font=font)
        line_widths.append(bbox[2] - bbox[0])
        line_heights.append((bbox[3] - bbox[1]) + 8)

    total_h = sum(line_heights)
    if config.alinhamento_vertical == "Topo":
        y = margin_t
    elif config.alinhamento_vertical == "Base":
        y = max(margin_t, altura - margin_b - total_h)
    else:
        y = max(margin_t, (altura - total_h) // 2)

    usable_w = max(40, largura - margin_x - margin_r)
    for ln, lw, lh in zip(linhas, line_widths, line_heights):
        if config.alinhamento_horizontal == "Esquerda":
            x = margin_x
        elif config.alinhamento_horizontal == "Direita":
            x = max(margin_x, largura - margin_r - lw)
        else:
            x = margin_x + (usable_w - lw) // 2

        if config.sombra_texto:
            draw.text((x + 2, y + 2), ln, fill=(0, 0, 0), font=font)
        draw.text((x, y), ln, fill=cor_rgb, font=font)
        y += lh

    return img
