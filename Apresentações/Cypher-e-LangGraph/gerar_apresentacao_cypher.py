#!/usr/bin/env python3
"""
Gerador de apresentação PowerPoint (.pptx) sobre a linguagem de grafos Cypher.
Utiliza python-pptx para construir slides widescreen (16:9) com:
- Diagramas nativos de nós e relacionamentos (Property Graph)
- Blocos de código Cypher com syntax highlighting customizado
- Tabelas comparativas, cards conceituais e exemplos reais
"""

import math
import re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ==============================================================================
# PALETA DE CORES & TIPOGRAFIA
# ==============================================================================
C_BG_DARK = RGBColor(15, 23, 42)        # #0F172A - Slate 900 (Capa / Código)
C_BG_LIGHT = RGBColor(248, 250, 252)    # #F8FAFC - Slate 50 (Fundo padrão)
C_CARD_WHITE = RGBColor(255, 255, 255)  # #FFFFFF - Cards claros
C_CARD_DARK = RGBColor(30, 41, 59)      # #1E293B - Slate 800
C_CODE_BG = RGBColor(13, 19, 33)        # #0D1321 - Fundo do terminal/código
C_CODE_HEADER = RGBColor(30, 41, 59)    # #1E293B - Barra superior do código

C_TEXT_MAIN = RGBColor(15, 23, 42)      # #0F172A - Texto escuro principal
C_TEXT_MUTED = RGBColor(71, 85, 105)    # #475569 - Texto secundário
C_TEXT_LIGHT = RGBColor(241, 245, 249)  # #F1F5F9 - Texto claro
C_TEXT_SUB = RGBColor(148, 163, 184)    # #94A3B8 - Subtítulo em fundo escuro

C_BORDER = RGBColor(226, 232, 240)      # #E2E8F0 - Bordas suaves

# Cores de destaque (Identidade de Grafos)
C_CYAN = RGBColor(6, 182, 212)          # #06B6D4 - Nós primários / Destaque
C_BLUE = RGBColor(37, 99, 235)          # #2563EB - Azul institucional
C_PURPLE = RGBColor(124, 58, 237)       # #7C3AED - Relacionamentos / Roxo
C_EMERALD = RGBColor(16, 185, 129)      # #10B981 - Sucesso / Propriedades
C_AMBER = RGBColor(245, 158, 11)        # #F59E0B - Alertas / Destaques
C_ROSE = RGBColor(225, 29, 72)          # #E11D48 - Fraude / Delete / Atenção

# Cores para Syntax Highlighting Cypher
SYN_KEYWORD = RGBColor(56, 189, 248)    # #38BDF8 - Sky blue (MATCH, WHERE...)
SYN_LABEL = RGBColor(192, 132, 252)     # #C084FC - Purple (:Pessoa, :Filme)
SYN_REL = RGBColor(251, 191, 36)        # #FBBF24 - Amber ([:ATUOU_EM])
SYN_STRING = RGBColor(110, 231, 183)    # #6EE7B7 - Emerald ('Matrix')
SYN_NUMBER = RGBColor(251, 146, 60)     # #FB923C - Orange (1999, 42)
SYN_COMMENT = RGBColor(100, 116, 139)   # #64748B - Slate ('// comentário')
SYN_FUNC = RGBColor(244, 114, 182)      # #F472B6 - Pink (count, collect...)
SYN_DEFAULT = RGBColor(226, 232, 240)   # #E2E8F0 - Texto padrão do código

FONT_SANS = "Calibri"
FONT_MONO = "Consolas"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)


# ==============================================================================
# FUNÇÕES UTILITÁRIAS DE LAYOUT & DESENHO
# ==============================================================================
def set_slide_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_header(slide, category, title, subtitle=None, page_num=None, total_pages=12):
    """Cabeçalho padronizado para slides de conteúdo."""
    # Barra superior fina de destaque
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), SLIDE_W, Inches(0.08))
    bar.fill.solid()
    bar.fill.fore_color.rgb = C_CYAN
    bar.line.fill.background()

    # Pill de categoria
    cat_box = slide.shapes.add_textbox(Inches(0.6), Inches(0.28), Inches(6.0), Inches(0.3))
    tf_cat = cat_box.text_frame
    tf_cat.word_wrap = True
    tf_cat.margin_left = tf_cat.margin_top = tf_cat.margin_right = tf_cat.margin_bottom = 0
    p_cat = tf_cat.paragraphs[0]
    r_cat = p_cat.add_run()
    r_cat.text = category.upper()
    r_cat.font.name = FONT_SANS
    r_cat.font.size = Pt(10.5)
    r_cat.font.bold = True
    r_cat.font.color.rgb = C_BLUE

    # Título principal
    title_box = slide.shapes.add_textbox(Inches(0.6), Inches(0.52), Inches(12.13), Inches(0.55))
    tf_t = title_box.text_frame
    tf_t.word_wrap = True
    tf_t.margin_left = tf_t.margin_top = tf_t.margin_right = tf_t.margin_bottom = 0
    p_t = tf_t.paragraphs[0]
    r_t = p_t.add_run()
    r_t.text = title
    r_t.font.name = FONT_SANS
    r_t.font.size = Pt(24)
    r_t.font.bold = True
    r_t.font.color.rgb = C_TEXT_MAIN

    if subtitle:
        sub_box = slide.shapes.add_textbox(Inches(0.6), Inches(1.06), Inches(12.0), Inches(0.35))
        tf_s = sub_box.text_frame
        tf_s.word_wrap = True
        tf_s.margin_left = tf_s.margin_top = tf_s.margin_right = tf_s.margin_bottom = 0
        p_s = tf_s.paragraphs[0]
        r_s = p_s.add_run()
        r_s.text = subtitle
        r_s.font.name = FONT_SANS
        r_s.font.size = Pt(13)
        r_s.font.color.rgb = C_TEXT_MUTED

    # Rodapé discreto
    if page_num is not None:
        foot = slide.shapes.add_textbox(Inches(0.6), Inches(7.12), Inches(12.133), Inches(0.28))
        tf_f = foot.text_frame
        tf_f.margin_left = tf_f.margin_top = tf_f.margin_right = tf_f.margin_bottom = 0
        p_f = tf_f.paragraphs[0]
        p_f.alignment = PP_ALIGN.RIGHT
        r_f = p_f.add_run()
        r_f.text = f"Cypher Graph Query Language  •  Slide {page_num}/{total_pages}"
        r_f.font.name = FONT_SANS
        r_f.font.size = Pt(9.5)
        r_f.font.color.rgb = C_TEXT_SUB


def add_card(slide, x, y, w, h, fill_color=C_CARD_WHITE, border_color=C_BORDER, accent_top=None):
    """Cria um card retangular arredondado com borda opcional e faixa de destaque."""
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    card.adjustments[0] = 0.04
    card.fill.solid()
    card.fill.fore_color.rgb = fill_color
    if border_color:
        card.line.color.rgb = border_color
        card.line.width = Pt(1)
    else:
        card.line.fill.background()

    if accent_top:
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x + Inches(0.15), y, w - Inches(0.3), Inches(0.06))
        bar.fill.solid()
        bar.fill.fore_color.rgb = accent_top
        bar.line.fill.background()
    return card


def add_bullets(slide, x, y, w, h, items, font_size=13, text_color=C_TEXT_MAIN, space_after=8):
    """Adiciona uma lista de itens (tuplas (bold_prefix, regular_text) ou strings simples)."""
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0

    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = 1.18

        r_bullet = p.add_run()
        r_bullet.text = "▸ "
        r_bullet.font.name = FONT_SANS
        r_bullet.font.size = Pt(font_size)
        r_bullet.font.bold = True
        r_bullet.font.color.rgb = C_CYAN

        if isinstance(item, tuple):
            bold_part, rest_part = item
            rb = p.add_run()
            rb.text = bold_part
            rb.font.name = FONT_SANS
            rb.font.size = Pt(font_size)
            rb.font.bold = True
            rb.font.color.rgb = text_color

            rr = p.add_run()
            rr.text = rest_part
            rr.font.name = FONT_SANS
            rr.font.size = Pt(font_size)
            rr.font.color.rgb = C_TEXT_MUTED if text_color == C_TEXT_MAIN else text_color
        else:
            rr = p.add_run()
            rr.text = str(item)
            rr.font.name = FONT_SANS
            rr.font.size = Pt(font_size)
            rr.font.color.rgb = text_color
    return tb


# ==============================================================================
# TOKENIZADOR & BLOCO DE CÓDIGO CYPHER COM SYNTAX HIGHLIGHTING
# ==============================================================================
CYPHER_KEYWORDS = {
    "MATCH", "OPTIONAL", "WHERE", "RETURN", "CREATE", "MERGE", "SET", "DELETE",
    "DETACH", "REMOVE", "WITH", "UNWIND", "ORDER", "BY", "DESC", "ASC", "SKIP",
    "LIMIT", "ON", "AND", "OR", "NOT", "IN", "IS", "NULL", "AS", "DISTINCT",
    "STARTS", "ENDS", "CONTAINS", "CASE", "WHEN", "THEN", "ELSE", "END",
    "CONSTRAINT", "FOR", "REQUIRE", "UNIQUE", "INDEX", "IF", "EXISTS",
    "PROFILE", "EXPLAIN", "CALL", "YIELD", "UNION", "TRUE", "FALSE",
    "VECTOR", "FULLTEXT", "EACH", "OPTIONS", "NODE", "KEY", "TEXT", "POINT",
    "SHOW", "INDEXES", "TRANSACTIONS", "OF", "ROWS"
}

CYPHER_FUNCS = {
    "count", "collect", "avg", "sum", "min", "max", "shortestPath",
    "allShortestPaths", "date", "datetime", "coalesce", "size", "length",
    "nodes", "relationships", "id", "elementId", "toLower", "toUpper", "round"
}

TOKEN_REGEX = re.compile(
    r"(//[^\n]*)"                                  # 1: Comentário de linha
    r"|('(?:[^'\\]|\\.)*'|\"(?:[^\"\\]|\\.)*\")"   # 2: Strings
    r"|(\[[A-Za-z0-9_]*:[A-Za-z_][A-Za-z0-9_:|*..]*\]|\[[A-Za-z0-9_]*:[A-Za-z_][A-Za-z0-9_:|*..]*(?=\s*\{)|\[[A-Za-z_][A-Za-z0-9_]*\*[0-9.]*\])"  # 3: Relacionamento [r:TIPO] / [:TIPO {..}] / [r*1..2]
    r"|(:[A-Za-z_][A-Za-z0-9_]*)"                  # 4: Label (:Pessoa)
    r"|(\b\d+(?:\.\d+)?\b)"                        # 5: Números
    r"|(\b[A-Za-z_][A-Za-z0-9_]*\b)"               # 6: Identificadores / Keywords / Funções
    r"|([^\s])"                                    # 7: Pontuação / Operadores
    r"|(\s+)"                                      # 8: Espaços
)


def add_cypher_code(slide, x, y, w, h, title_label, code_text, font_size=11.5):
    """Desenha uma janela estilo editor de código escuro com destaque de sintaxe Cypher."""
    # Container externo
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    box.adjustments[0] = 0.03
    box.fill.solid()
    box.fill.fore_color.rgb = C_CODE_BG
    box.line.color.rgb = RGBColor(51, 65, 85)
    box.line.width = Pt(1)

    # Barra de título da janela de código
    header_h = Inches(0.34)
    hbar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, header_h)
    hbar.fill.solid()
    hbar.fill.fore_color.rgb = C_CODE_HEADER
    hbar.line.fill.background()

    # Bolinhas estilo macOS
    dot_colors = [RGBColor(239, 68, 68), RGBColor(245, 158, 11), RGBColor(16, 185, 129)]
    for i, dc in enumerate(dot_colors):
        dot = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            x + Inches(0.14 + i * 0.18),
            y + Inches(0.11),
            Inches(0.11),
            Inches(0.11),
        )
        dot.fill.solid()
        dot.fill.fore_color.rgb = dc
        dot.line.fill.background()

    # Nome do snippet
    lbl = slide.shapes.add_textbox(x + Inches(0.72), y + Inches(0.05), w - Inches(0.85), Inches(0.25))
    tf_lbl = lbl.text_frame
    tf_lbl.margin_left = tf_lbl.margin_top = tf_lbl.margin_right = tf_lbl.margin_bottom = 0
    p_lbl = tf_lbl.paragraphs[0]
    r_lbl = p_lbl.add_run()
    r_lbl.text = title_label
    r_lbl.font.name = FONT_MONO
    r_lbl.font.size = Pt(9.5)
    r_lbl.font.bold = True
    r_lbl.font.color.rgb = C_TEXT_SUB

    # Corpo do código
    pad_x = Inches(0.18)
    pad_y = Inches(0.12)
    tb = slide.shapes.add_textbox(
        x + pad_x,
        y + header_h + pad_y,
        w - 2 * pad_x,
        h - header_h - 2 * pad_y,
    )
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0

    lines = code_text.strip("\n").split("\n")
    for line_idx, line in enumerate(lines):
        p = tf.paragraphs[0] if line_idx == 0 else tf.add_paragraph()
        p.line_spacing = 1.15
        p.space_after = Pt(1)

        if not line:
            r = p.add_run()
            r.text = " "
            r.font.name = FONT_MONO
            r.font.size = Pt(font_size)
            continue

        for match in TOKEN_REGEX.finditer(line):
            tok = match.group(0)
            color = SYN_DEFAULT
            bold = False

            if match.group(1):      # Comentário
                color = SYN_COMMENT
            elif match.group(2):    # String
                color = SYN_STRING
            elif match.group(3):    # Relacionamento [:REL]
                color = SYN_REL
                bold = True
            elif match.group(4):    # Label :Label
                color = SYN_LABEL
                bold = True
            elif match.group(5):    # Número
                color = SYN_NUMBER
            elif match.group(6):    # Identificador / Keyword / Função
                if tok.upper() in CYPHER_KEYWORDS:
                    color = SYN_KEYWORD
                    bold = True
                elif tok in CYPHER_FUNCS or tok.lower() in CYPHER_FUNCS:
                    color = SYN_FUNC
            r = p.add_run()
            r.text = tok
            r.font.name = FONT_MONO
            r.font.size = Pt(font_size)
            r.font.bold = bold
            r.font.color.rgb = color


# ==============================================================================
# UTILITÁRIOS PARA DIAGRAMAS DE GRAFOS NATIVOS
# ==============================================================================
def draw_graph_node(slide, cx, cy, radius, label_top, main_text, fill_color, text_color=C_CARD_WHITE):
    """Desenha um nó circular centrado em (cx, cy) em polegadas."""
    left = Inches(cx - radius)
    top = Inches(cy - radius)
    diam = Inches(radius * 2)

    circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, diam, diam)
    circle.fill.solid()
    circle.fill.fore_color.rgb = fill_color
    circle.line.color.rgb = C_CARD_WHITE
    circle.line.width = Pt(2)

    tf = circle.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.margin_top = tf.margin_bottom = Inches(0.05)

    p1 = tf.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    r1 = p1.add_run()
    r1.text = label_top
    r1.font.name = FONT_MONO
    r1.font.size = Pt(7.5 if len(label_top) > 8 else 9)
    r1.font.bold = True
    r1.font.color.rgb = text_color

    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    r2 = p2.add_run()
    r2.text = main_text
    r2.font.name = FONT_SANS
    r2.font.size = Pt(9.5 if len(main_text) >= 10 else 11)
    r2.font.bold = True
    r2.font.color.rgb = text_color
    return circle


def draw_graph_edge(slide, x1, y1, x2, y2, r1, r2, rel_label=None, line_color=C_TEXT_SUB):
    """Desenha uma aresta direcionada entre centros (x1,y1) e (x2,y2) respeitando os raios."""
    dx = x2 - x1
    dy = y2 - y1
    dist = math.hypot(dx, dy)
    if dist == 0:
        return
    ux, uy = dx / dist, dy / dist

    sx = x1 + ux * (r1 + 0.04)
    sy = y1 + uy * (r1 + 0.04)
    ex = x2 - ux * (r2 + 0.08)
    ey = y2 - uy * (r2 + 0.08)

    connector = slide.shapes.add_connector(
        1, Inches(sx), Inches(sy), Inches(ex), Inches(ey)  # 1 = MSO_CONNECTOR.STRAIGHT
    )
    connector.line.color.rgb = line_color
    connector.line.width = Pt(2)

    # Pequeno indicador circular na ponta de destino (simula ponta da seta limpa em qualquer viewer)
    tip_r = 0.06
    tip = slide.shapes.add_shape(
        MSO_SHAPE.OVAL,
        Inches(ex - tip_r),
        Inches(ey - tip_r),
        Inches(tip_r * 2),
        Inches(tip_r * 2),
    )
    tip.fill.solid()
    tip.fill.fore_color.rgb = line_color
    tip.line.fill.background()

    if rel_label:
        mx = (sx + ex) / 2.0
        my = (sy + ey) / 2.0
        badge_w = max(1.15, len(rel_label) * 0.095)
        badge_h = 0.26
        badge = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(mx - badge_w / 2),
            Inches(my - badge_h / 2),
            Inches(badge_w),
            Inches(badge_h),
        )
        badge.adjustments[0] = 0.3
        badge.fill.solid()
        badge.fill.fore_color.rgb = C_CARD_DARK
        badge.line.color.rgb = line_color
        badge.line.width = Pt(1)

        tf = badge.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = rel_label
        r.font.name = FONT_MONO
        r.font.size = Pt(8.5)
        r.font.bold = True
        r.font.color.rgb = SYN_REL


# ==============================================================================
# CONSTRUÇÃO DOS SLIDES (1 A 12)
# ==============================================================================
def build_slide_01_cover(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_DARK)

    # Barra lateral decorativa
    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.14), SLIDE_H)
    accent.fill.solid()
    accent.fill.fore_color.rgb = C_CYAN
    accent.line.fill.background()

    # Tag superior
    badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.35), Inches(3.3), Inches(0.38))
    badge.adjustments[0] = 0.5
    badge.fill.solid()
    badge.fill.fore_color.rgb = C_CARD_DARK
    badge.line.color.rgb = C_CYAN
    badge.line.width = Pt(1)
    tf_b = badge.text_frame
    tf_b.vertical_anchor = MSO_ANCHOR.MIDDLE
    p_b = tf_b.paragraphs[0]
    p_b.alignment = PP_ALIGN.CENTER
    r_b = p_b.add_run()
    r_b.text = "BANCOS DE DADOS EM GRAFO  •  NEO4J & GQL"
    r_b.font.name = FONT_SANS
    r_b.font.size = Pt(9.5)
    r_b.font.bold = True
    r_b.font.color.rgb = C_CYAN

    # Título
    t_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.95), Inches(6.8), Inches(1.8))
    tf_t = t_box.text_frame
    tf_t.word_wrap = True
    p_t = tf_t.paragraphs[0]
    r_t1 = p_t.add_run()
    r_t1.text = "Dominando "
    r_t1.font.name = FONT_SANS
    r_t1.font.size = Pt(46)
    r_t1.font.bold = True
    r_t1.font.color.rgb = C_TEXT_LIGHT

    r_t2 = p_t.add_run()
    r_t2.text = "Cypher"
    r_t2.font.name = FONT_SANS
    r_t2.font.size = Pt(46)
    r_t2.font.bold = True
    r_t2.font.color.rgb = C_CYAN

    p_t2 = tf_t.add_paragraph()
    r_t3 = p_t2.add_run()
    r_t3.text = "Consultas Declarativas em Grafos na Prática"
    r_t3.font.name = FONT_SANS
    r_t3.font.size = Pt(22)
    r_t3.font.bold = True
    r_t3.font.color.rgb = C_TEXT_LIGHT

    # Subtítulo descritivo
    s_box = slide.shapes.add_textbox(Inches(0.8), Inches(3.85), Inches(6.5), Inches(1.2))
    tf_s = s_box.text_frame
    tf_s.word_wrap = True
    p_s = tf_s.paragraphs[0]
    p_s.line_spacing = 1.3
    r_s = p_s.add_run()
    r_s.text = (
        "Da sintaxe visual ASCII-art até caminhos mínimos, agregações, "
        "recomendações em tempo real, detecção de fraudes e otimização de performance."
    )
    r_s.font.name = FONT_SANS
    r_s.font.size = Pt(14.5)
    r_s.font.color.rgb = C_TEXT_SUB

    # Mini snippet de boas-vindas na capa
    add_cypher_code(
        slide,
        Inches(0.8),
        Inches(5.2),
        Inches(6.5),
        Inches(1.55),
        "hello_graph.cypher",
        "// Encontre conexões de forma intuitiva\n"
        "MATCH (dev:Pessoa)-[:USA]->(tec:Tecnologia {nome: 'Cypher'})\n"
        "RETURN dev.nome, tec.categoria;",
        font_size=11,
    )

    # Grafo ilustrativo no lado direito da capa
    nodes = [
        (9.3, 2.0, 0.55, ":Pessoa", "Ana", C_CYAN),
        (11.8, 2.3, 0.58, ":Empresa", "TechCorp", C_PURPLE),
        (10.4, 4.0, 0.60, ":Projeto", "GrafoIA", C_EMERALD),
        (8.6, 5.4, 0.52, ":Pessoa", "Bruno", C_CYAN),
        (11.9, 5.5, 0.55, ":Cidade", "São Paulo", C_AMBER),
    ]
    edges = [
        (0, 1, ":TRABALHA_EM"),
        (0, 2, ":LIDERA"),
        (3, 2, ":CONTRIBUI"),
        (3, 0, ":CONHECE"),
        (1, 4, ":SEDE_EM"),
        (2, 1, ":FINANCIADO"),
    ]
    for i, j, lbl in edges:
        n1, n2 = nodes[i], nodes[j]
        draw_graph_edge(slide, n1[0], n1[1], n2[0], n2[1], n1[2], n2[2], lbl, RGBColor(100, 116, 139))
    for cx, cy, r, ltop, mtxt, col in nodes:
        draw_graph_node(slide, cx, cy, r, ltop, mtxt, col)


def build_slide_02_property_graph(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_LIGHT)
    add_header(
        slide,
        "Fundamentos",
        "O que é Cypher e o Modelo Property Graph?",
        "Criada originalmente para o Neo4j, Cypher inspirou o padrão internacional ISO GQL (Graph Query Language).",
        page_num=2,
    )

    # Coluna esquerda: 4 pilares do Labeled Property Graph
    pillars = [
        ("Nós (Nodes)", "Representam entidades do domínio (ex.: Pessoas, Contas, Produtos). Podem possuir zero ou mais Labels.", C_CYAN),
        ("Rótulos (Labels)", "Agrupam nós por papel ou categoria (:Cliente, :VIP), permitindo indexação e restrições específicas.", C_BLUE),
        ("Relacionamentos", "Conexões direcionadas e tipadas entre dois nós (ex.: -[:COMPROU]->). Sempre têm direção, tipo, início e fim.", C_PURPLE),
        ("Propriedades (Key-Value)", "Pares chave-valor armazenados tanto em nós quanto em relacionamentos (ex.: {desde: 2023, nota: 5}).", C_EMERALD),
    ]

    for idx, (ptitle, pdesc, pcol) in enumerate(pillars):
        cy = Inches(1.62 + idx * 1.32)
        add_card(slide, Inches(0.6), cy, Inches(6.2), Inches(1.18), accent_top=pcol)
        tb = slide.shapes.add_textbox(Inches(0.8), cy + Inches(0.14), Inches(5.8), Inches(0.95))
        tf = tb.text_frame
        tf.word_wrap = True
        p1 = tf.paragraphs[0]
        r1 = p1.add_run()
        r1.text = ptitle
        r1.font.name = FONT_SANS
        r1.font.size = Pt(14)
        r1.font.bold = True
        r1.font.color.rgb = C_TEXT_MAIN

        p2 = tf.add_paragraph()
        p2.space_before = Pt(3)
        r2 = p2.add_run()
        r2.text = pdesc
        r2.font.name = FONT_SANS
        r2.font.size = Pt(11.5)
        r2.font.color.rgb = C_TEXT_MUTED

    # Coluna direita: Diagrama visual de um Property Graph + Por que usar
    add_card(slide, Inches(7.1), Inches(1.62), Inches(5.63), Inches(3.35), fill_color=C_BG_DARK, border_color=None)
    lbl_d = slide.shapes.add_textbox(Inches(7.35), Inches(1.78), Inches(5.1), Inches(0.35))
    p_d = lbl_d.text_frame.paragraphs[0]
    r_d = p_d.add_run()
    r_d.text = "EXEMPLO VISUAL DE LABELED PROPERTY GRAPH"
    r_d.font.name = FONT_SANS
    r_d.font.size = Pt(10)
    r_d.font.bold = True
    r_d.font.color.rgb = C_CYAN

    draw_graph_edge(slide, 8.25, 3.10, 11.55, 3.10, 0.62, 0.62, ":ATUOU_EM", C_AMBER)
    draw_graph_node(slide, 8.25, 3.10, 0.62, ":Pessoa:Ator", "Keanu", C_CYAN)
    draw_graph_node(slide, 11.55, 3.10, 0.62, ":Filme", "Matrix", C_PURPLE)

    # Propriedades abaixo dos nós/aresta
    props_info = [
        (7.28, 3.95, 1.72, "nasc: 1964\nnacionalidade: 'CA'"),
        (9.12, 3.65, 1.60, "papel: 'Neo'\ncache: 10000000"),
        (10.84, 3.95, 1.72, "ano: 1999\ngenero: 'Sci-Fi'"),
    ]
    for px, py, pw, ptxt in props_info:
        pb = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(px), Inches(py), Inches(pw), Inches(0.75))
        pb.adjustments[0] = 0.15
        pb.fill.solid()
        pb.fill.fore_color.rgb = C_CARD_DARK
        pb.line.color.rgb = RGBColor(71, 85, 105)
        tf_p = pb.text_frame
        tf_p.word_wrap = True
        tf_p.vertical_anchor = MSO_ANCHOR.MIDDLE
        for li, line in enumerate(ptxt.split("\n")):
            pl = tf_p.paragraphs[0] if li == 0 else tf_p.add_paragraph()
            pl.alignment = PP_ALIGN.CENTER
            rl = pl.add_run()
            rl.text = line
            rl.font.name = FONT_MONO
            rl.font.size = Pt(8.5)
            rl.font.color.rgb = SYN_STRING

    # Card resumo SQL vs Grafo
    add_card(slide, Inches(7.1), Inches(5.15), Inches(5.63), Inches(1.65), accent_top=C_AMBER)
    add_bullets(
        slide,
        Inches(7.32),
        Inches(5.35),
        Inches(5.2),
        Inches(1.35),
        [
            ("Declarativa (O quê, não Como): ", "Você descreve o padrão do grafo; o motor otimiza a travessia."),
            ("Index-Free Adjacency: ", "Travessias entre nós conectados custam O(1), sem JOINs pesados em tabelas gigantes."),
        ],
        font_size=11.5,
    )


def build_slide_03_ascii_syntax(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_LIGHT)
    add_header(
        slide,
        "Sintaxe Visual",
        "A Anatomia 'ASCII-Art' do Cypher",
        "A sintaxe do Cypher foi desenhada para parecer um diagrama desenhado no quadro branco.",
        page_num=3,
    )

    cards_spec = [
        (
            "1. Nós usam Parênteses ( )",
            C_CYAN,
            "Parênteses lembram o círculo de um nó no grafo.",
            "()                  // Nó anônimo\n"
            "(p)                 // Variável 'p'\n"
            "(:Pessoa)           // Com Label\n"
            "(p:Pessoa:Autor)    // Múltiplos Labels",
        ),
        (
            "2. Relacionamentos usam Setas -[ ]->",
            C_PURPLE,
            "Hífens, colchetes e sinais < ou > indicam tipo e direção.",
            "--                  // Qualquer direção\n"
            "-->  ou  <--        // Direcionado\n"
            "-[r:SEGUE]->        // Variável + Tipo\n"
            "-[:SEGUE|AMIGO]-    // Múltiplos tipos",
        ),
        (
            "3. Propriedades usam Chaves { }",
            C_EMERALD,
            "Estrutura estilo JSON para filtrar ou definir atributos em nós/arestas.",
            "(u:Usuario {nome: 'Ana', ativo: true})\n"
            "-[:AVALIOU {nota: 5, data: '2026-03-10'}]->",
        ),
        (
            "4. Padrões Completos (Caminhos)",
            C_AMBER,
            "Conectamos nós e relacionamentos em cadeia para formar caminhos legíveis.",
            "caminho = (a:Pessoa)-[:TRABALHA_EM]->\n"
            "          (e:Empresa)<-[:INVESTE]-(f:Fundo)",
        ),
    ]

    positions = [
        (Inches(0.6), Inches(1.62)),
        (Inches(6.8), Inches(1.62)),
        (Inches(0.6), Inches(4.32)),
        (Inches(6.8), Inches(4.32)),
    ]

    for (ctitle, ccol, cdesc, ccode), (cx, cy) in zip(cards_spec, positions):
        add_card(slide, cx, cy, Inches(5.93), Inches(2.48), accent_top=ccol)
        tb = slide.shapes.add_textbox(cx + Inches(0.22), cy + Inches(0.16), Inches(5.5), Inches(0.72))
        tf = tb.text_frame
        tf.word_wrap = True
        p1 = tf.paragraphs[0]
        r1 = p1.add_run()
        r1.text = ctitle
        r1.font.name = FONT_SANS
        r1.font.size = Pt(14.5)
        r1.font.bold = True
        r1.font.color.rgb = C_TEXT_MAIN

        p2 = tf.add_paragraph()
        p2.space_before = Pt(2)
        r2 = p2.add_run()
        r2.text = cdesc
        r2.font.name = FONT_SANS
        r2.font.size = Pt(11)
        r2.font.color.rgb = C_TEXT_MUTED

        add_cypher_code(
            slide,
            cx + Inches(0.2),
            cy + Inches(0.92),
            Inches(5.53),
            Inches(1.38),
            "padrao.cypher",
            ccode,
            font_size=10.5,
        )


def build_slide_04_create_merge(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_LIGHT)
    add_header(
        slide,
        "Escrita de Dados",
        "Criando Nós e Relacionamentos: CREATE vs MERGE",
        "Use CREATE para inserir novos elementos sempre, e MERGE (get-or-create) para garantir idempotência.",
        page_num=4,
    )

    # Esquerda: CREATE
    add_cypher_code(
        slide,
        Inches(0.6),
        Inches(1.60),
        Inches(5.95),
        Inches(3.65),
        "01_create_grafo.cypher",
        "// Cria dois nós e o relacionamento de uma só vez\n"
        "CREATE (ana:Pessoa:Dev {\n"
        "  nome: 'Ana Silva',\n"
        "  senioridade: 'Sênior',\n"
        "  linguagens: ['Python', 'Cypher']\n"
        "})\n"
        "CREATE (neo:Tecnologia {nome: 'Neo4j', versao: 5})\n"
        "CREATE (ana)-[:DOMINA {desde: 2021, nivel: 9}]->(neo)\n"
        "RETURN ana, neo;",
        font_size=10.8,
    )

    add_card(slide, Inches(0.6), Inches(5.40), Inches(5.95), Inches(1.48), accent_top=C_CYAN)
    add_bullets(
        slide,
        Inches(0.8),
        Inches(5.56),
        Inches(5.55),
        Inches(1.2),
        [
            ("CREATE sempre insere: ", "Se executado duas vezes, duplicará os nós (exceto se houver constraint UNIQUE)."),
            ("Tipos nativos: ", "Suporta Strings, Números, Booleans, Datas (date()), Pontos Espaciais e Listas."),
        ],
        font_size=11.2,
    )

    # Direita: MERGE
    add_cypher_code(
        slide,
        Inches(6.78),
        Inches(1.60),
        Inches(5.95),
        Inches(3.65),
        "02_merge_idempotente.cypher",
        "// Busca pela chave única; cria apenas se não existir\n"
        "MERGE (u:Usuario {email: 'ana@empresa.com'})\n"
        "ON CREATE SET\n"
        "  u.nome = 'Ana Silva',\n"
        "  u.criadoEm = datetime()\n"
        "ON MATCH SET\n"
        "  u.ultimoAcesso = datetime()\n\n"
        "// Boa prática: faça MERGE nos nós antes da aresta!\n"
        "MERGE (p:Projeto {codigo: 'PRJ-42'})\n"
        "MERGE (u)-[:ALOCADO_EM]->(p);",
        font_size=10.8,
    )

    add_card(slide, Inches(6.78), Inches(5.40), Inches(5.95), Inches(1.48), accent_top=C_EMERALD)
    add_bullets(
        slide,
        Inches(6.98),
        Inches(5.56),
        Inches(5.55),
        Inches(1.2),
        [
            ("Armadilha comum no MERGE: ", "Evite MERGE em um caminho inteiro (a)-[:REL]->(b); faça MERGE dos nós separadamente."),
            ("Constraint UNIQUE: ", "Em produção, crie CONSTRAINT UNIQUE antes do MERGE para evitar duplicatas sob concorrência."),
        ],
        font_size=10.8,
    )


def build_slide_05_match_where(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_LIGHT)
    add_header(
        slide,
        "Leitura e Filtragem",
        "Consultando Padrões com MATCH, WHERE e OPTIONAL MATCH",
        "MATCH encontra subgrafos correspondentes ao padrão; OPTIONAL MATCH preserva linhas mesmo sem correspondência.",
        page_num=5,
    )

    add_cypher_code(
        slide,
        Inches(0.6),
        Inches(1.60),
        Inches(6.05),
        Inches(5.28),
        "03_match_e_filtros.cypher",
        "// 1. Filtro direto por propriedade (atalho de igualdade)\n"
        "MATCH (f:Filme {genero: 'Sci-Fi'})\n"
        "RETURN f.titulo, f.ano;\n\n"
        "// 2. Filtros ricos com cláusula WHERE\n"
        "MATCH (a:Ator)-[r:ATUOU_EM]->(f:Filme)\n"
        "WHERE f.ano >= 1999\n"
        "  AND f.titulo STARTS WITH 'Matrix'\n"
        "  AND a.nacionalidade IN ['CA', 'US']\n"
        "  AND r.papel IS NOT NULL\n"
        "RETURN a.nome AS ator, r.papel AS personagem, f.titulo;\n\n"
        "// 3. Filtrando pela existência de padrão no WHERE\n"
        "MATCH (u:Usuario)\n"
        "WHERE NOT (u)-[:COMPROU]->(:PlanoPremium)\n"
        "RETURN u.email AS leadPotencial;",
        font_size=10.3,
    )

    add_cypher_code(
        slide,
        Inches(6.88),
        Inches(1.60),
        Inches(5.85),
        Inches(3.25),
        "04_optional_match.cypher",
        "// Equivalente ao LEFT OUTER JOIN do SQL:\n"
        "// Lista TODOS os clientes, mesmo sem pedidos.\n"
        "MATCH (c:Cliente {ativo: true})\n"
        "OPTIONAL MATCH (c)-[:FEZ_PEDIDO]->(p:Pedido)\n"
        "RETURN c.nome,\n"
        "       coalesce(p.codigo, 'Sem pedidos') AS pedido,\n"
        "       coalesce(p.valor, 0.0) AS valor;",
        font_size=10.5,
    )

    add_card(slide, Inches(6.88), Inches(5.02), Inches(5.85), Inches(1.86), accent_top=C_PURPLE)
    add_bullets(
        slide,
        Inches(7.08),
        Inches(5.18),
        Inches(5.45),
        Inches(1.6),
        [
            ("Operadores de String: ", "STARTS WITH, ENDS WITH, CONTAINS e expressões regulares (=~ '(?i).*neo.*')."),
            ("Predicados de Padrão: ", "WHERE NOT (a)-[:BLOQUEOU]->(b) filtra caminhos sem expandir linhas extras."),
            ("coalesce(): ", "Retorna o primeiro valor não-nulo — essencial junto com OPTIONAL MATCH."),
        ],
        font_size=11,
    )


def build_slide_06_set_delete(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_LIGHT)
    add_header(
        slide,
        "Mutação e Limpeza",
        "Atualizando e Removendo Dados: SET, REMOVE e DELETE",
        "Em grafos, nenhum relacionamento pode ficar 'pendurado' sem nó de origem ou destino.",
        page_num=6,
    )

    add_cypher_code(
        slide,
        Inches(0.6),
        Inches(1.60),
        Inches(5.95),
        Inches(5.25),
        "05_set_e_remove.cypher",
        "// Atualiza propriedades e adiciona um novo Label\n"
        "MATCH (u:Usuario {email: 'ana@empresa.com'})\n"
        "SET u.cargo = 'Staff Engineer',\n"
        "    u.atualizadoEm = datetime(),\n"
        "    u:Mentora\n"
        "RETURN u;\n\n"
        "// Operador += mescla mapa sem apagar chaves atuais!\n"
        "// (Usar '=' sozinho substituiria todas as propriedades)\n"
        "MATCH (u:Usuario {email: 'ana@empresa.com'})\n"
        "SET u += {cidade: 'Curitiba', remoto: true};\n\n"
        "// Removendo propriedade e Label com REMOVE\n"
        "MATCH (u:Usuario {email: 'ana@empresa.com'})\n"
        "REMOVE u.temporario, u:Visitante;",
        font_size=10.5,
    )

    add_cypher_code(
        slide,
        Inches(6.78),
        Inches(1.60),
        Inches(5.95),
        Inches(3.35),
        "06_delete_vs_detach.cypher",
        "// 1. Deletar apenas um relacionamento específico\n"
        "MATCH (:Usuario {id: 10})-[r:SEGUE]->(:Usuario {id: 99})\n"
        "DELETE r;\n\n"
        "// 2. Deletar um nó E todos os seus relacionamentos\n"
        "// Sem DETACH, o banco lança erro se houver arestas!\n"
        "MATCH (u:Usuario {status: 'CONTA_TESTE'})\n"
        "DETACH DELETE u;",
        font_size=10.5,
    )

    add_card(slide, Inches(6.78), Inches(5.12), Inches(5.95), Inches(1.73), accent_top=C_ROSE)
    add_bullets(
        slide,
        Inches(6.98),
        Inches(5.28),
        Inches(5.55),
        Inches(1.45),
        [
            ("Proteção de Integridade: ", "DELETE simples falha se o nó ainda possuir arestas conectadas."),
            ("DETACH DELETE: ", "Remove automaticamente todas as arestas incidentes antes de apagar o nó."),
            ("Grandes volumes: ", "Para milhões de nós, apague em lotes com CALL { ... } IN TRANSACTIONS."),
        ],
        font_size=10,
    )


def build_slide_07_aggregations(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_LIGHT)
    add_header(
        slide,
        "Análise de Dados",
        "Agregações Implícitas, Ordenação e Paginação",
        "No Cypher não existe cláusula GROUP BY: o agrupamento é inferido automaticamente pelas colunas não-agregadas!",
        page_num=7,
    )

    add_cypher_code(
        slide,
        Inches(0.6),
        Inches(1.60),
        Inches(6.95),
        Inches(5.25),
        "07_agregacoes_e_paginacao.cypher",
        "// Top 5 diretores por nota média e lista de seus filmes\n"
        "MATCH (d:Pessoa)-[:DIRIGIU]->(f:Filme)\n"
        "OPTIONAL MATCH (f)<-[a:AVALIOU]-(:Usuario)\n"
        "WITH d, f, avg(a.nota) AS mediaFilme\n"
        "RETURN d.nome AS diretor,\n"
        "       count(f) AS totalFilmes,\n"
        "       round(avg(mediaFilme), 2) AS mediaNotas,\n"
        "       sum(f.bilheteria) AS bilheteriaTotal,\n"
        "       collect(f.titulo)[0..3] AS amostraFilmes\n"
        "ORDER BY mediaNotas DESC, totalFilmes DESC\n"
        "SKIP 0\n"
        "LIMIT 5;",
        font_size=10.8,
    )

    # Cards explicativos à direita
    specs = [
        ("Sem GROUP BY explícito", "Qualquer expressão fora de funções agregadoras no RETURN ou WITH vira chave de agrupamento (aqui: d.nome).", C_CYAN),
        ("collect() cria Listas Nativas", "Agrupa valores em um array JSON pronto para APIs sem precisar de N+1 queries na aplicação.", C_PURPLE),
        ("Fatiamento de Listas [0..3]", "Listas em Cypher suportam slicing estilo Python: lista[0], lista[-1], lista[0..3].", C_EMERALD),
        ("Paginação (SKIP + LIMIT)", "Sempre combine SKIP e LIMIT com ORDER BY determinístico para APIs paginadas.", C_AMBER),
    ]
    for i, (st, sd, sc) in enumerate(specs):
        cy = Inches(1.60 + i * 1.33)
        add_card(slide, Inches(7.78), cy, Inches(4.95), Inches(1.18), accent_top=sc)
        tb = slide.shapes.add_textbox(Inches(7.98), cy + Inches(0.13), Inches(4.55), Inches(0.95))
        tf = tb.text_frame
        tf.word_wrap = True
        p1 = tf.paragraphs[0]
        r1 = p1.add_run()
        r1.text = st
        r1.font.name = FONT_SANS
        r1.font.size = Pt(13)
        r1.font.bold = True
        r1.font.color.rgb = C_TEXT_MAIN

        p2 = tf.add_paragraph()
        p2.space_before = Pt(2)
        r2 = p2.add_run()
        r2.text = sd
        r2.font.name = FONT_SANS
        r2.font.size = Pt(10.8)
        r2.font.color.rgb = C_TEXT_MUTED


def build_slide_08_with_unwind(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_LIGHT)
    add_header(
        slide,
        "Pipelines de Consulta",
        "Encadeando Etapas com WITH e Expandindo Listas com UNWIND",
        "WITH funciona como o pipe (|) do Unix entre etapas da query; UNWIND faz o inverso do collect().",
        page_num=8,
    )

    add_cypher_code(
        slide,
        Inches(0.6),
        Inches(1.60),
        Inches(5.95),
        Inches(5.25),
        "08_pipeline_with.cypher",
        "// Etapa 1: Calcula total gasto por cliente\n"
        "MATCH (c:Cliente)-[:COMPROU]->(p:Produto)\n"
        "WITH c, count(p) AS qtdItens, sum(p.preco) AS totalGasto\n\n"
        "// Etapa 2: Filtra agregados (equivalente ao HAVING do SQL)\n"
        "WHERE totalGasto > 5000 AND qtdItens >= 3\n\n"
        "// Etapa 3: Usa apenas clientes filtrados na próxima busca!\n"
        "MATCH (c)-[:MORA_EM]->(cid:Cidade)\n"
        "RETURN c.nome AS clienteVip,\n"
        "       cid.nome AS cidade,\n"
        "       totalGasto\n"
        "ORDER BY totalGasto DESC;",
        font_size=10.5,
    )

    add_cypher_code(
        slide,
        Inches(6.78),
        Inches(1.60),
        Inches(5.95),
        Inches(3.55),
        "09_batch_unwind.cypher",
        "// UNWIND transforma uma lista em linhas individuais.\n"
        "// Padrão ouro para ingestão em lote (Batch Upsert)!\n"
        "UNWIND $loteUsuarios AS item\n"
        "MERGE (u:Usuario {id: item.id})\n"
        "SET u.nome = item.nome,\n"
        "    u.plano = item.plano\n"
        "WITH u, item\n"
        "UNWIND item.interesses AS tagNome\n"
        "MERGE (t:Tag {nome: tagNome})\n"
        "MERGE (u)-[:INTERESSA_SE_POR]->(t);",
        font_size=10.5,
    )

    add_card(slide, Inches(6.78), Inches(5.32), Inches(5.95), Inches(1.53), accent_top=C_CYAN)
    add_bullets(
        slide,
        Inches(6.98),
        Inches(5.48),
        Inches(5.55),
        Inches(1.25),
        [
            ("Escopo do WITH: ", "Apenas variáveis listadas no WITH seguem vivas para a etapa seguinte."),
            ("Ingestão 100x mais rápida: ", "Enviar 1.000 registros via parâmetro $lote com UNWIND supera 1.000 transações individuais."),
        ],
        font_size=11,
    )


def build_slide_09_paths(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_LIGHT)
    add_header(
        slide,
        "Superpoderes dos Grafos",
        "Caminhos de Comprimento Variável & shortestPath()",
        "Consultas de múltiplos saltos (multi-hop) que exigiriam dezenas de JOINs recursivos em SQL cabem em 3 linhas.",
        page_num=9,
    )

    # Diagrama de caminho no topo esquerdo
    add_card(slide, Inches(0.6), Inches(1.60), Inches(12.13), Inches(1.65), fill_color=C_BG_DARK, border_color=None)
    chain_nodes = [
        (1.6, 2.42, 0.46, ":Pessoa", "Você", C_CYAN),
        (4.3, 2.42, 0.46, ":Pessoa", "Carla", C_BLUE),
        (7.0, 2.42, 0.46, ":Pessoa", "Diego", C_PURPLE),
        (9.7, 2.42, 0.46, ":Pessoa", "Elena", C_EMERALD),
    ]
    for idx in range(3):
        n1, n2 = chain_nodes[idx], chain_nodes[idx + 1]
        draw_graph_edge(slide, n1[0], n1[1], n2[0], n2[1], n1[2], n2[2], f":CONHECE ({idx+1}º)", C_AMBER)
    for cx, cy, r, lt, mt, col in chain_nodes:
        draw_graph_node(slide, cx, cy, r, lt, mt, col)

    note_tb = slide.shapes.add_textbox(Inches(10.45), Inches(1.88), Inches(2.15), Inches(1.1))
    tf_n = note_tb.text_frame
    tf_n.word_wrap = True
    p_n = tf_n.paragraphs[0]
    r_n = p_n.add_run()
    r_n.text = "[:CONHECE*1..3]\nExplora de 1 até 3 graus de separação em uma única expressão!"
    r_n.font.name = FONT_SANS
    r_n.font.size = Pt(10.5)
    r_n.font.bold = True
    r_n.font.color.rgb = C_TEXT_LIGHT

    # Dois blocos de código abaixo
    add_cypher_code(
        slide,
        Inches(0.6),
        Inches(3.45),
        Inches(5.95),
        Inches(3.42),
        "10_saltos_variaveis.cypher",
        "// Conexões de 2º e 3º grau que ainda não conheço\n"
        "MATCH (eu:Pessoa {id: $meuId})\n"
        "      -[:CONHECE*2..3]->(sugestao:Pessoa)\n"
        "WHERE eu <> sugestao\n"
        "  AND NOT (eu)-[:CONHECE]-(sugestao)\n"
        "RETURN sugestao.nome,\n"
        "       count(*) AS caminhosEmComum\n"
        "ORDER BY caminhosEmComum DESC\n"
        "LIMIT 10;",
        font_size=10.5,
    )

    add_cypher_code(
        slide,
        Inches(6.78),
        Inches(3.45),
        Inches(5.95),
        Inches(3.42),
        "11_shortest_path.cypher",
        "// Menor caminho entre duas pessoas (Ex.: Grau de Kevin Bacon)\n"
        "MATCH (origem:Pessoa {nome: 'Ana'}),\n"
        "      (destino:Pessoa {nome: 'Elena'}),\n"
        "      p = shortestPath((origem)-[:CONHECE*..6]-(destino))\n"
        "RETURN length(p) AS saltos,\n"
        "       [n IN nodes(p) | n.nome] AS rotaCompleta;\n"
        "// Dica: Sempre defina limite superior (*..6 ou *..10)!",
        font_size=10.5,
    )


def build_slide_10_real_world(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_LIGHT)
    add_header(
        slide,
        "Casos de Uso Reais",
        "Aplicações Clássicas: Recomendação & Detecção de Fraude",
        "Onde bancos em grafo entregam valor imediato em milissegundos sobre dados altamente conectados.",
        page_num=10,
    )

    # Coluna 1: Recomendação Colaborativa
    add_card(slide, Inches(0.6), Inches(1.58), Inches(5.95), Inches(5.30), accent_top=C_EMERALD)
    tb1 = slide.shapes.add_textbox(Inches(0.82), Inches(1.74), Inches(5.5), Inches(0.85))
    tf1 = tb1.text_frame
    tf1.word_wrap = True
    p1 = tf1.paragraphs[0]
    r1 = p1.add_run()
    r1.text = "1. Recomendação Colaborativa em Tempo Real"
    r1.font.name = FONT_SANS
    r1.font.size = Pt(15)
    r1.font.bold = True
    r1.font.color.rgb = C_TEXT_MAIN
    p1s = tf1.add_paragraph()
    r1s = p1s.add_run()
    r1s.text = "“Usuários com gosto parecido com o seu também compraram...”"
    r1s.font.name = FONT_SANS
    r1s.font.size = Pt(11)
    r1s.font.color.rgb = C_TEXT_MUTED

    add_cypher_code(
        slide,
        Inches(0.80),
        Inches(2.58),
        Inches(5.55),
        Inches(4.10),
        "recomendacao_ecommerce.cypher",
        "MATCH (u:Cliente {id: $clienteId})\n"
        "      -[:COMPROU]->(item:Produto)\n"
        "      <-[:COMPROU]-(par:Cliente)-[:COMPROU]->(rec:Produto)\n"
        "WHERE u <> par\n"
        "  AND NOT (u)-[:COMPROU]->(rec)\n"
        "  AND rec.estoque > 0\n"
        "RETURN rec.nome AS produtoRecomendado,\n"
        "       rec.categoria AS categoria,\n"
        "       count(DISTINCT par) AS scoreAfinidade\n"
        "ORDER BY scoreAfinidade DESC\n"
        "LIMIT 5;",
        font_size=10.0,
    )

    # Coluna 2: Anéis de Fraude Financeira
    add_card(slide, Inches(6.78), Inches(1.58), Inches(5.95), Inches(5.30), accent_top=C_ROSE)
    tb2 = slide.shapes.add_textbox(Inches(7.00), Inches(1.74), Inches(5.55), Inches(0.85))
    tf2 = tb2.text_frame
    tf2.word_wrap = True
    p2 = tf2.paragraphs[0]
    r2 = p2.add_run()
    r2.text = "2. Detecção de Anéis de Fraude Financeira"
    r2.font.name = FONT_SANS
    r2.font.size = Pt(14.5)
    r2.font.bold = True
    r2.font.color.rgb = C_TEXT_MAIN
    p2s = tf2.add_paragraph()
    r2s = p2s.add_run()
    r2s.text = "Contas distintas compartilhando o mesmo dispositivo, telefone ou IP."
    r2s.font.name = FONT_SANS
    r2s.font.size = Pt(11)
    r2s.font.color.rgb = C_TEXT_MUTED

    add_cypher_code(
        slide,
        Inches(6.98),
        Inches(2.58),
        Inches(5.55),
        Inches(4.10),
        "deteccao_fraude.cypher",
        "// Detecta clusters de contas compartilhando credenciais/PII\n"
        "MATCH (c:Conta)-[:USA_DEVICE|USA_CPF|USA_TEL]->(pii)\n"
        "WITH pii, collect(DISTINCT c.numero) AS contasSuspeitas\n"
        "WHERE size(contasSuspeitas) >= 3\n"
        "RETURN labels(pii) AS recursoCompartilhado,\n"
        "       contasSuspeitas,\n"
        "       size(contasSuspeitas) AS tamanhoAnel\n"
        "ORDER BY tamanhoAnel DESC;",
        font_size=10.1,
    )


def build_slide_11_performance(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_LIGHT)
    add_header(
        slide,
        "Produção & Performance",
        "Constraints, Índices, Parâmetros e PROFILE",
        "Índices aceleram o ponto de entrada (ancoragem inicial) da travessia no grafo.",
        page_num=11,
    )

    add_cypher_code(
        slide,
        Inches(0.6),
        Inches(1.60),
        Inches(6.25),
        Inches(5.25),
        "12_indices_e_profile.cypher",
        "// 1. Constraints (UNIQUE, NOT NULL, NODE KEY)\n"
        "CREATE CONSTRAINT usuario_email_unique IF NOT EXISTS\n"
        "FOR (u:Usuario) REQUIRE u.email IS UNIQUE;\n"
        "CREATE CONSTRAINT pedido_key IF NOT EXISTS\n"
        "FOR (p:Pedido) REQUIRE (p.loja, p.codigo) IS NODE KEY;\n\n"
        "// 2. Índices Range e Full-Text\n"
        "CREATE INDEX filme_ano_idx IF NOT EXISTS FOR (f:Filme) ON (f.ano);\n"
        "CREATE FULLTEXT INDEX artigo_ft IF NOT EXISTS\n"
        "FOR (a:Artigo) ON EACH [a.titulo, a.resumo];\n\n"
        "// 3. Índice Vetorial (GraphRAG / busca semântica)\n"
        "CREATE VECTOR INDEX doc_vec IF NOT EXISTS\n"
        "FOR (d:Doc) ON (d.embedding)\n"
        "OPTIONS {indexConfig: {`vector.dimensions`: 1536,\n"
        "                       `vector.similarity_function`: 'cosine'}};\n\n"
        "// 4. Consulta vetorial + PROFILE\n"
        "PROFILE CALL db.index.vector.queryNodes('doc_vec', 5, $vetor)\n"
        "YIELD node AS doc, score RETURN doc.titulo, score;",
        font_size=9.2,
    )

    add_card(slide, Inches(7.08), Inches(1.60), Inches(5.65), Inches(5.25), accent_top=C_BLUE)
    tb = slide.shapes.add_textbox(Inches(7.32), Inches(1.80), Inches(5.2), Inches(0.45))
    p = tb.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = "Checklist de Boas Práticas em Produção"
    r.font.name = FONT_SANS
    r.font.size = Pt(16)
    r.font.bold = True
    r.font.color.rgb = C_TEXT_MAIN

    add_bullets(
        slide,
        Inches(7.32),
        Inches(2.35),
        Inches(5.15),
        Inches(4.35),
        [
            ("Constraints além de UNIQUE: ", "Use IS NOT NULL e NODE KEY (chaves compostas) para garantir integridade do esquema."),
            ("Sempre use Parâmetros ($email): ", "Permite cache do plano de execução no servidor e evita injeção de Cypher."),
            ("Especifique Labels nos Nós: ", "MATCH (u:Usuario {id: 1}) usa índice; MATCH (u {id: 1}) varre o grafo inteiro (AllNodesScan)!"),
            ("Cuidado com Produtos Cartesianos: ", "Padrões desconectados MATCH (a), (b) multiplicam linhas exponencialmente."),
            ("Limite Saltos Variáveis: ", "Nunca use [*] aberto em produção; imponha teto como [*1..5]."),
            ("EXPLAIN vs PROFILE: ", "EXPLAIN estima o plano sem rodar; PROFILE executa e mede DB Hits (prefira NodeIndexSeek)."),
        ],
        font_size=10.8,
        space_after=9,
    )


def build_slide_12_cheatsheet(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_LIGHT)
    add_header(
        slide,
        "Resumo & Referência Rápida",
        "De SQL para Cypher: Mapa Mental Rápido",
        "Comparativo direto das operações mais comuns para acelerar a adoção pelo time.",
        page_num=12,
    )

    # Tabela comparativa SQL vs Cypher
    rows_data = [
        ("Objetivo", "Em SQL Relacional", "Em Cypher (Grafos)"),
        ("Selecionar registros", "SELECT u.nome FROM usuarios u", "MATCH (u:Usuario) RETURN u.nome"),
        ("Cruzar entidades (JOIN)", "JOIN compras c ON c.user_id = u.id ...", "MATCH (u:Usuario)-[:COMPROU]->(p:Produto)"),
        ("Junção opcional", "LEFT OUTER JOIN pedidos p ON ...", "OPTIONAL MATCH (u)-[:FEZ]->(p:Pedido)"),
        ("Agrupar resultados", "SELECT d, COUNT(*) ... GROUP BY d", "RETURN d, count(*)  // Agrupamento implícito"),
        ("Filtrar pós-agregação", "HAVING COUNT(*) > 5", "WITH d, count(*) AS total WHERE total > 5"),
        ("Upsert (Criar ou Atualizar)", "INSERT ... ON CONFLICT DO UPDATE", "MERGE (u:Usuario {id: $id}) ON CREATE SET ..."),
        ("Árvore / Grafo recursivo", "WITH RECURSIVE cte AS (UNION ALL...)", "MATCH (a)-[:GERENCIA*1..5]->(subordinado)"),
    ]

    table_shape = slide.shapes.add_table(
        len(rows_data), 3, Inches(0.6), Inches(1.58), Inches(12.13), Inches(4.55)
    )
    table = table_shape.table
    table.columns[0].width = Inches(2.75)
    table.columns[1].width = Inches(4.55)
    table.columns[2].width = Inches(4.83)

    for r_idx, row_tuple in enumerate(rows_data):
        is_header = r_idx == 0
        for c_idx, val in enumerate(row_tuple):
            cell = table.cell(r_idx, c_idx)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            if is_header:
                cell.fill.fore_color.rgb = C_BG_DARK
            else:
                cell.fill.fore_color.rgb = C_CARD_WHITE if r_idx % 2 == 1 else RGBColor(241, 245, 249)

            p = cell.text_frame.paragraphs[0]
            p.margin_left = Inches(0.08)
            r = p.add_run()
            r.text = val
            if is_header:
                r.font.name = FONT_SANS
                r.font.size = Pt(11.5)
                r.font.bold = True
                r.font.color.rgb = C_CYAN if c_idx == 2 else C_TEXT_LIGHT
            else:
                r.font.name = FONT_SANS if c_idx == 0 else FONT_MONO
                r.font.size = Pt(10.5 if c_idx == 0 else 9.8)
                r.font.bold = c_idx == 0
                if c_idx == 0:
                    r.font.color.rgb = C_TEXT_MAIN
                elif c_idx == 1:
                    r.font.color.rgb = C_TEXT_MUTED
                else:
                    r.font.color.rgb = C_BLUE

    # Banner final de fechamento
    banner = add_card(slide, Inches(0.6), Inches(6.28), Inches(12.13), Inches(0.68), fill_color=C_BG_DARK, border_color=None)
    tb_end = slide.shapes.add_textbox(Inches(0.75), Inches(6.38), Inches(11.83), Inches(0.48))
    p_end = tb_end.text_frame.paragraphs[0]
    p_end.alignment = PP_ALIGN.CENTER
    r_end1 = p_end.add_run()
    r_end1.text = "Pronto para experimentar?  "
    r_end1.font.name = FONT_SANS
    r_end1.font.size = Pt(11.5)
    r_end1.font.bold = True
    r_end1.font.color.rgb = C_CYAN

    r_end2 = p_end.add_run()
    r_end2.text = "Teste gratuitamente no Neo4j Sandbox ou AuraDB Free executando  :play movie-graph  no navegador!"
    r_end2.font.name = FONT_SANS
    r_end2.font.size = Pt(11)
    r_end2.font.color.rgb = C_TEXT_LIGHT


def main():
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    build_slide_01_cover(prs)
    build_slide_02_property_graph(prs)
    build_slide_03_ascii_syntax(prs)
    build_slide_04_create_merge(prs)
    build_slide_05_match_where(prs)
    build_slide_06_set_delete(prs)
    build_slide_07_aggregations(prs)
    build_slide_08_with_unwind(prs)
    build_slide_09_paths(prs)
    build_slide_10_real_world(prs)
    build_slide_11_performance(prs)
    build_slide_12_cheatsheet(prs)

    output_path = "/home/ricardo/slide/apresentacao_cypher.pptx"
    prs.save(output_path)
    print(f"Apresentação gerada com sucesso em: {output_path} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    main()
