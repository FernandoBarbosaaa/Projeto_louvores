"""Testes automatizados dos módulos principais do Projeto Louvores."""

from __future__ import annotations

from pathlib import Path

from PIL import Image
from pptx import Presentation

from src.database import DatabaseManager
from src.excel_importer import (
    criar_planilha_exemplo,
    importar_lote_excel,
    importar_musica_individual_excel,
    ler_planilha_excel,
)
from src.lyrics_scraper import (
    LyricsScraper,
    extrair_letra_html_genius,
    extrair_letra_html_kboing,
    extrair_letra_html_letras_com_br,
    extrair_letra_html_letras_mus_br,
    extrair_letra_html_vagalume,
    gerar_variantes_ortograficas,
    limpar_cantor_para_busca,
    limpar_titulo_para_busca,
    normalizar_letra,
    pontuar_candidato,
)
from src.models import (
    ORIGEM_EXCEL,
    ORIGEM_MANUAL,
    STATUS_APROVADO,
    STATUS_EDITADO,
    ConfiguracaoVisual,
)
from src.pptx_generator import (
    agrupar_slides_repetidos_sequencia,
    dividir_letra_em_slides,
    gerar_apresentacao_pptx,
    gerar_apresentacoes_individuais_pptx,
    gerar_preview_slide_pil,
    sanitizar_nome_arquivo,
)


def test_crud_biblioteca_e_filtros(tmp_path: Path) -> None:
    db = DatabaseManager(tmp_path / "louvores.db")

    m1 = db.adicionar_louvor(
        titulo="Lugar Secreto",
        cantor="Gabriela Rocha",
        letra="Tu és tudo o que eu mais quero\nO meu fôlego, Tu és",
        status=STATUS_APROVADO,
        origem=ORIGEM_MANUAL,
    )
    m2 = db.adicionar_louvor(
        titulo="Bondade de Deus",
        cantor="Isaías Saad",
        letra="Te amo, Deus\nTua graça nunca falha",
        origem=ORIGEM_EXCEL,
    )

    assert m1.id is not None and m2.id is not None
    assert len(db.listar_louvores()) == 2
    assert len(db.listar_louvores(busca_titulo="Secreto")) == 1
    assert len(db.listar_louvores(busca_cantor="Isaías")) == 1
    assert len(db.listar_louvores(origem=ORIGEM_EXCEL)) == 1
    assert len(db.listar_louvores(origem=ORIGEM_MANUAL)) == 1
    assert len(db.listar_louvores(status=STATUS_APROVADO)) == 1

    # Editar música e alterar letra
    atualizado = db.atualizar_louvor(
        m2.id,
        titulo="Bondade de Deus (Ao Vivo)",
        cantor="Isaías Saad",
        letra="Te amo, Deus\nTua graça nunca falha\n\nTodos os dias",
        status=STATUS_EDITADO,
    )
    assert atualizado.titulo == "Bondade de Deus (Ao Vivo)"
    assert atualizado.status == STATUS_EDITADO
    assert atualizado.origem == ORIGEM_EXCEL
    assert atualizado.contar_estrofes() == 2

    # Excluir música
    db.excluir_louvor(m1.id)
    assert len(db.listar_louvores()) == 1


def test_apresentacao_ordem_e_preservacao_biblioteca(tmp_path: Path) -> None:
    db = DatabaseManager(tmp_path / "louvores.db")

    l1 = db.adicionar_louvor("Louvor A", "Cantor 1", "Linha 1\nLinha 2", STATUS_APROVADO)
    l2 = db.adicionar_louvor("Louvor B", "Cantor 2", "Linha 3\nLinha 4", STATUS_APROVADO)
    l3 = db.adicionar_louvor("Louvor C", "Cantor 3", "Linha 5\nLinha 6", STATUS_APROVADO)
    assert l1.id and l2.id and l3.id

    # Adicionar individual e múltiplos
    db.adicionar_a_apresentacao(l1.id)
    qtd = db.adicionar_varios_a_apresentacao([l2.id, l3.id])
    assert qtd == 2

    itens = db.listar_apresentacao()
    assert [it.louvor.titulo for it in itens] == ["Louvor A", "Louvor B", "Louvor C"]

    # Alterar ordem: mover Louvor C para o topo
    db.mover_item_apresentacao(itens[2].item_id, "top")
    itens = db.listar_apresentacao()
    assert [it.louvor.titulo for it in itens] == ["Louvor C", "Louvor A", "Louvor B"]

    # Mover Louvor C para baixo
    db.mover_item_apresentacao(itens[0].item_id, "down")
    itens = db.listar_apresentacao()
    assert [it.louvor.titulo for it in itens] == ["Louvor A", "Louvor C", "Louvor B"]

    # Remover da apresentação NÃO exclui da biblioteca
    db.remover_da_apresentacao(itens[1].item_id)
    itens_pos = db.listar_apresentacao()
    assert [it.louvor.titulo for it in itens_pos] == ["Louvor A", "Louvor B"]
    assert len(db.listar_louvores()) == 3
    assert db.obter_louvor(l3.id) is not None


def test_importacao_excel_lote_e_individual(tmp_path: Path) -> None:
    db = DatabaseManager(tmp_path / "louvores.db")
    planilha = criar_planilha_exemplo(tmp_path / "modelo.xlsx")

    registros = ler_planilha_excel(planilha)
    assert len(registros) == 5

    # Importação individual de 1 única música sem processar planilha inteira
    louvor_ind, ja_existia = importar_musica_individual_excel(
        db, registros[0], buscar_letra=False
    )
    assert not ja_existia
    assert louvor_ind.titulo == "Lugar Secreto"
    assert louvor_ind.origem == ORIGEM_EXCEL
    assert len(db.listar_louvores()) == 1

    # Importação em lote ignorando duplicados
    resumo = importar_lote_excel(
        db, planilha, buscar_letras=False, ignorar_duplicados=True
    )
    assert resumo["total_planilha"] == 5
    assert resumo["duplicados"] == 1
    assert resumo["importados"] == 4
    assert len(db.listar_louvores()) == 5


def test_parsers_beautifulsoup4() -> None:
    html_lcb = """
    <html><body>
      <section class="lyrics-section">
        <p>Linha um<br/>Linha dois</p>
        <p>Linha três<br/>Linha quatro</p>
      </section>
    </body></html>
    """
    assert extrair_letra_html_letras_com_br(html_lcb) == "Linha um\nLinha dois\n\nLinha três\nLinha quatro"

    html_vag = """
    <html><body><div id="lyrics">Primeira linha<br>Segunda linha<br><br>Segunda estrofe</div></body></html>
    """
    assert extrair_letra_html_vagalume(html_vag) == "Primeira linha\nSegunda linha\n\nSegunda estrofe"

    html_lmb = """
    <html><body><div class="lyric-original"><p>Refrão A<br/>Refrão B</p></div></body></html>
    """
    assert extrair_letra_html_letras_mus_br(html_lmb) == "Refrão A\nRefrão B"

    html_kb = """
    <html><body><div class="lyric"><h1>Título</h1><p>Verso 1<br/>Verso 2</p></div></body></html>
    """
    assert extrair_letra_html_kboing(html_kb) == "Verso 1\nVerso 2"

    html_gen = """
    <html><body>
      <div data-lyrics-container="true">
        <div data-exclude-from-selection="true">Contributors</div>
        [Verso 1]<br/>Quem é como Tu<br/>Jesus<br/><br/>[Refrão]<br/>Maravilhoso
      </div>
    </body></html>
    """
    assert extrair_letra_html_genius(html_gen) == "Quem é como Tu\nJesus\n\nMaravilhoso"
    assert normalizar_letra("  A  \r\n\r\n\r\n  B  ") == "A\n\nB"
    assert limpar_cantor_para_busca("Laura Souguellis (Part. Rodolfo Abrantes)") == "Laura Souguellis"
    assert "Essência de Adoração" in gerar_variantes_ortograficas("Escência de Adoração")


def test_busca_automatica_online_real() -> None:
    scraper = LyricsScraper(timeout=12)
    res = scraper.buscar_letra("Lugar Secreto", "Gabriela Rocha")
    assert res.encontrado is True
    assert len(res.letra) > 100
    assert "lugar secreto" in res.letra.lower()


def test_config_visual_e_geracao_pptx(tmp_path: Path) -> None:
    db = DatabaseManager(tmp_path / "louvores.db")

    bg_img = tmp_path / "fundo_teste.png"
    Image.new("RGB", (640, 360), (20, 40, 80)).save(bg_img)

    cfg = ConfiguracaoVisual(
        fonte_nome="Calibri",
        tamanho_fonte_letra=40,
        tamanho_fonte_titulo=52,
        cor_texto="#FFFFFF",
        cor_titulo="#FACC15",
        cor_fundo="#111827",
        imagem_fundo=str(bg_img),
        opacidade_overlay=0.4,
        caixa_alta=True,
        alinhamento_horizontal="Centro",
        alinhamento_vertical="Centro",
        max_linhas_por_slide=2,
        incluir_slide_titulo=True,
    )
    db.salvar_config_visual(cfg)
    cfg_recarregada = db.obter_config_visual()
    assert cfg_recarregada.fonte_nome == "Calibri"
    assert cfg_recarregada.caixa_alta is True
    assert cfg_recarregada.imagem_fundo == str(bg_img)

    l1 = db.adicionar_louvor(
        "Lugar Secreto",
        "Gabriela Rocha",
        "Linha 1\nLinha 2\nLinha 3\nLinha 4\n\nEstrofe 2 Linha 1",
        STATUS_APROVADO,
    )
    assert len(dividir_letra_em_slides(l1.letra, 2)) == 3

    saida_pptx = tmp_path / "apresentacao_teste.pptx"
    destino, total_slides = gerar_apresentacao_pptx([l1], cfg_recarregada, saida_pptx)
    assert destino.exists()
    assert total_slides == 4  # 1 capa + 3 slides de letra

    prs = Presentation(str(destino))
    assert len(prs.slides) == 4
    texto_capa = "\n".join(
        sh.text for sh in prs.slides[0].shapes if sh.has_text_frame
    )
    assert "LUGAR SECRETO" in texto_capa
    assert "Gabriela Rocha" in texto_capa

    preview = gerar_preview_slide_pil(cfg_recarregada)
    assert preview.size[0] > 0 and preview.size[1] > 0


def test_excel_com_titulo_linha1_cabecalho_nome_cantor_e_secoes(tmp_path: Path) -> None:
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Louvores"])
    ws.append(["Nº", "Nome", "Cantor"])
    ws.append([1, "A Casa É Sua", "Casa Worship"])
    ws.append([2, "Bondade de Deus", "Isaías Saad"])
    ws.append(["Louvores Infantis", None, None])
    ws.append([1, "Fico Feliz", "Aline Barros"])
    ws.append(["(A) - Atualizar slide", None, None])

    arq = tmp_path / "planilha_real.xlsx"
    wb.save(arq)
    wb.close()

    registros = ler_planilha_excel(arq)
    assert len(registros) == 3
    assert registros[0]["titulo"] == "A Casa É Sua"
    assert registros[0]["cantor"] == "Casa Worship"
    assert registros[1]["titulo"] == "Bondade de Deus"
    assert registros[1]["cantor"] == "Isaías Saad"
    assert registros[2]["titulo"] == "Fico Feliz"
    assert registros[2]["cantor"] == "Aline Barros"


def test_excel_apenas_numero_e_nome_sem_coluna_cantor(tmp_path: Path) -> None:
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Louvores"])
    ws.append(["Nº", "Nome"])
    ws.append([1, "Atos 2"])
    ws.append([2, "Aclame ao Senhor"])

    arq = tmp_path / "sem_cantor.xlsx"
    wb.save(arq)
    wb.close()

    registros = ler_planilha_excel(arq)
    assert len(registros) == 2
    assert registros[0]["titulo"] == "Atos 2"
    assert registros[0]["cantor"] == ""
    assert registros[1]["titulo"] == "Aclame ao Senhor"
    assert registros[1]["cantor"] == ""


def test_limpeza_titulo_pontuacao_e_slug_numerico() -> None:
    assert limpar_titulo_para_busca("Águas Purificadoras (Ao Vivo)") == "Águas Purificadoras"
    assert limpar_titulo_para_busca("Aquieta Minh´alma") == "Aquieta Minh'alma"

    # Rejeita músicas sem relação
    assert pontuar_candidato("A Casa É Sua", "Casa Worship", "50 Reais", "Naiara Azevedo") < 0
    # Aceita e prioriza correspondência correta
    bom = pontuar_candidato("A Casa É Sua", "Casa Worship", "A Casa É Sua", "Casa Worship")
    medley = pontuar_candidato(
        "Águas Purificadoras (Ao Vivo)",
        "Diante do Trono",
        "Tu És + Águas Purificadoras / Oceanos",
        "Isaías Saad",
    )
    exato = pontuar_candidato(
        "Águas Purificadoras (Ao Vivo)",
        "Diante do Trono",
        "Águas Purificadoras",
        "Diante do Trono",
    )
    assert bom > 2.0
    assert exato > medley

    # Converte slug numérico do Solr em slug textual para Letras.com.br e Vagalume
    scraper = LyricsScraper()
    pares = scraper._gerar_pares_slug(
        "Aclame ao Senhor",
        "Diante do Trono",
        [
            {
                "titulo": "Aclame ao Senhor",
                "cantor": "Diante do Trono",
                "dns": "diante-do-trono",
                "url_slug": "45465",
            }
        ],
    )
    assert any(dns == "diante-do-trono" and slug == "aclame-ao-senhor" for dns, slug, _, _ in pares)
    assert not any(slug == "45465" for _, slug, _, _ in pares)


def test_geracao_pptx_individual_por_louvor(tmp_path: Path) -> None:
    db = DatabaseManager(tmp_path / "louvores.db")
    l1 = db.adicionar_louvor("A Casa É Sua", "Casa Worship", "Você é bem-vindo aqui\nNesta casa", STATUS_APROVADO)
    l2 = db.adicionar_louvor("A Casa É Sua", "Casa Worship", "Outra versão\nLinha 2", STATUS_APROVADO)
    l3 = db.adicionar_louvor("Santo: Rei / Senhor?", "", "Santo é o Senhor", STATUS_APROVADO)

    assert sanitizar_nome_arquivo("Santo: Rei / Senhor?") == "Santo Rei Senhor"

    cfg = ConfiguracaoVisual(incluir_slide_titulo=True, max_linhas_por_slide=4)
    pasta = tmp_path / "pptx_individuais"
    arquivos, total_slides = gerar_apresentacoes_individuais_pptx([l1, l2, l3], cfg, pasta)

    assert len(arquivos) == 3
    assert total_slides == 6  # 2 slides por louvor (capa + 1 letra)
    nomes = [p.name for p in arquivos]
    assert nomes == [
        "A Casa É Sua - Casa Worship.pptx",
        "A Casa É Sua - Casa Worship (2).pptx",
        "Santo Rei Senhor.pptx",
    ]
    for arq in arquivos:
        assert arq.exists()
        prs = Presentation(str(arq))
        assert len(prs.slides) == 2


def test_agrupar_slides_repetidos_apenas_em_sequencia(tmp_path: Path) -> None:
    blocos = [
        "Verso 1",
        "Santo, Santo\nÉ o Senhor",
        "Santo, Santo!\nÉ o Senhor",
        "Santo, Santo\nÉ o Senhor",
        "Ponte",
        "Santo, Santo\nÉ o Senhor",
    ]
    agrupados = agrupar_slides_repetidos_sequencia(blocos)
    assert agrupados == [
        ("Verso 1", 1),
        ("Santo, Santo\nÉ o Senhor", 3),
        ("Ponte", 1),
        ("Santo, Santo\nÉ o Senhor", 1),
    ]

    db = DatabaseManager(tmp_path / "louvores.db")
    letra = "\n\n".join(blocos)
    louvor = db.adicionar_louvor("Santo", "Coro", letra, STATUS_APROVADO)

    cfg = ConfiguracaoVisual(
        incluir_slide_titulo=False,
        agrupar_slides_repetidos=True,
        max_linhas_por_slide=4,
    )
    arq, total_slides = gerar_apresentacao_pptx([louvor], cfg, tmp_path / "santo.pptx")
    assert total_slides == 4  # reduziu de 6 para 4 slides

    prs = Presentation(str(arq))
    textos = [
        "\n".join(sh.text for sh in slide.shapes if sh.has_text_frame)
        for slide in prs.slides
    ]
    assert "3x" not in textos[0]
    assert "3x" in textos[1]
    assert "3x" not in textos[2]
    assert "x" not in textos[3].lower() or "3x" not in textos[3]

    # Com a opção desativada, mantém os 6 slides originais
    cfg_off = ConfiguracaoVisual(
        incluir_slide_titulo=False,
        agrupar_slides_repetidos=False,
        max_linhas_por_slide=4,
    )
    _, total_sem_agrup = gerar_apresentacao_pptx([louvor], cfg_off, tmp_path / "santo_full.pptx")
    assert total_sem_agrup == 6
