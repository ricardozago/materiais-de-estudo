#!/usr/bin/env python3
"""
Apresentação COMPLETA sobre Cypher (44 slides).
Reaproveita os 12 slides base de gerar_apresentacao_cypher.py e adiciona
seções, diagramas, exemplos extras, casos de uso, GDS, driver Python etc.
"""
import math
import os
import re

import exportar_pdf
import gerar_apresentacao_cypher as g
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

OUTPUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "apresentacao_cypher.pptx")
OUTPUT_PDF = os.path.join(os.path.dirname(os.path.abspath(__file__)), "apresentacao_cypher.pdf")

# ------------------------------------------------------------------ lexers
KW_CYPHER = set(g.CYPHER_KEYWORDS) | {
    "LOAD", "CSV", "HEADERS", "FROM", "TRANSACTIONS", "OF", "ROWS", "GRANT",
    "DENY", "ROLE", "USER", "TO", "GRAPH", "NODES", "READ", "PASSWORD", "SET",
    "CHANGE", "REQUIRED", "ALL", "SHOW", "INDEXES", "FULLTEXT", "EACH",
    "VECTOR", "OPTIONS", "NODE", "KEY", "TEXT", "POINT",
}
FN_CYPHER = set(g.CYPHER_FUNCS) | {
    "any", "all", "none", "single", "head", "last", "tail", "range", "reduce",
    "keys", "properties", "labels", "type", "split", "substring", "trim",
    "replace", "toString", "toInteger", "toFloat", "rand", "duration", "point",
    "distance", "timestamp", "abs", "ceil", "floor", "sqrt", "reverse",
    "left", "right", "relationships", "toLower", "toUpper",
}
KW_SQL = {"SELECT", "DISTINCT", "FROM", "JOIN", "ON", "WHERE", "AND", "OR", "AS",
          "GROUP", "BY", "ORDER", "HAVING", "LEFT", "INNER", "WITH", "RECURSIVE"}
KW_PY = {
    "from", "import", "def", "return", "with", "as", "for", "in", "if",
    "elif", "else", "None", "True", "False", "class", "not", "and", "or",
    "async", "await", "try", "except", "finally", "raise", "assert",
    "yield", "lambda", "pass", "break", "continue", "is",
}
FN_PY = {
    "print", "len", "max", "min", "list", "dict", "set", "tuple", "iter",
    "str", "int", "float", "bool", "range", "enumerate", "isinstance", "super",
}

LANGS = {
    "cypher": ("//", KW_CYPHER, FN_CYPHER, "cypher"),
    "sql": ("--", KW_SQL, {"COUNT"}, None),
    "python": ("#", KW_PY, FN_PY, "python"),
    "plain": ("#", set(), set(), None),
}


def build_regex(comment, mode):
    never = r"(\b\B)"
    if mode == "cypher":
        mid = (
            r"|(\[[A-Za-z0-9_]*:[A-Za-z_][A-Za-z0-9_:|*..]*\]"
            r"|\[[A-Za-z0-9_]*:[A-Za-z_][A-Za-z0-9_:|*..]*(?=\s*\{)"
            r"|\[[A-Za-z_][A-Za-z0-9_]*\*[0-9.]*\])"
            r"|(:[A-Za-z_][A-Za-z0-9_]*)"
        )
    elif mode == "python":
        mid = r"|" + never + r"|(@[A-Za-z_][A-Za-z0-9_.]*)"
    else:
        mid = r"|" + never + r"|" + never
    return re.compile(
        r"(" + re.escape(comment) + r"[^\n]*)"
        r"|('(?:[^'\\]|\\.)*'|\"(?:[^\"\\]|\\.)*\")"
        + mid +
        r"|(\b\d+(?:\.\d+)?\b)"
        r"|(\b[A-Za-z_][A-Za-z0-9_]*\b)"
        r"|([^\s])|(\s+)"
    )


REGEX = {k: build_regex(v[0], v[3]) for k, v in LANGS.items()}


def fit_font(code, w_in, h_in, maxf=11.5, minf=None, header=True):
    if minf is None:
        minf = 8.0 if header else 7.2
    lines = code.strip("\n").split("\n")
    n = len(lines)
    avail_h = (h_in - (0.58 if header else 0.2)) * 72
    avail_w = (w_in - 0.36) * 72
    longest = max(len(l) for l in lines)
    f_h = avail_h / (n * 1.48)
    f_w = avail_w / (longest * 0.62)
    return max(minf, min(maxf, f_h, f_w))


def code_box(slide, x, y, w, h, label, code, lang="cypher", maxf=11.5, header=True):
    comment, kws, fns, _ = LANGS[lang]
    rx = REGEX[lang]
    X, Y, W, H = Inches(x), Inches(y), Inches(w), Inches(h)
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, X, Y, W, H)
    box.adjustments[0] = 0.03
    box.fill.solid()
    box.fill.fore_color.rgb = g.C_CODE_BG
    box.line.color.rgb = RGBColor(51, 65, 85)
    box.line.width = Pt(1)
    hh = 0.34 if header else 0.0
    if header:
        hb = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, X, Y, W, Inches(hh))
        hb.fill.solid()
        hb.fill.fore_color.rgb = g.C_CODE_HEADER
        hb.line.fill.background()
        for i, dc in enumerate([RGBColor(239, 68, 68), RGBColor(245, 158, 11), RGBColor(16, 185, 129)]):
            d = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x + 0.14 + i * 0.18), Inches(y + 0.11),
                                       Inches(0.11), Inches(0.11))
            d.fill.solid()
            d.fill.fore_color.rgb = dc
            d.line.fill.background()
        lb = slide.shapes.add_textbox(Inches(x + 0.72), Inches(y + 0.05), Inches(w - 0.85), Inches(0.25))
        tf = lb.text_frame
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        r = tf.paragraphs[0].add_run()
        r.text = label
        r.font.name = g.FONT_MONO
        r.font.size = Pt(9.5)
        r.font.bold = True
        r.font.color.rgb = g.C_TEXT_SUB
    size = fit_font(code, w, h, maxf, header=header)
    pad = 0.18
    tb = slide.shapes.add_textbox(Inches(x + pad), Inches(y + hh + (0.12 if header else 0.08)),
                                  Inches(w - 2 * pad), Inches(h - hh - 0.2))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    if not header:
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for li, line in enumerate(code.strip("\n").split("\n")):
        p = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
        p.line_spacing = 1.15
        p.space_after = Pt(1)
        if not line:
            r = p.add_run()
            r.text = " "
            r.font.name = g.FONT_MONO
            r.font.size = Pt(size)
            continue
        for m in rx.finditer(line):
            tok = m.group(0)
            color, bold = g.SYN_DEFAULT, False
            if m.group(1):
                color = g.SYN_COMMENT
            elif m.group(2):
                color = g.SYN_STRING
            elif m.group(3):
                color, bold = g.SYN_REL, True
            elif m.group(4):
                color, bold = g.SYN_LABEL, True
            elif m.group(5):
                color = g.SYN_NUMBER
            elif m.group(6):
                if lang == "python":
                    if tok in kws:
                        color, bold = g.SYN_KEYWORD, True
                    elif tok in fns:
                        color = g.SYN_FUNC
                else:
                    if tok.upper() in kws and not (lang == "cypher" and tok in fns):
                        color, bold = g.SYN_KEYWORD, True
                    elif tok in fns or tok.lower() in {f.lower() for f in fns}:
                        color = g.SYN_FUNC
            r = p.add_run()
            r.text = tok
            r.font.name = g.FONT_MONO
            r.font.size = Pt(size)
            r.font.bold = bold
            r.font.color.rgb = color


# ------------------------------------------------------------------ helpers
def new_slide(prs, bg=None):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    g.set_slide_bg(s, bg or g.C_BG_LIGHT)
    return s


def fit_bullets_font(bullets, w_in, h_in, maxf=12.5, minf=9.0, gap=8):
    w_pt = w_in * 72
    h_pt = h_in * 72
    f = maxf
    while f >= minf:
        cpl = max(10, int(w_pt / (f * 0.5)))
        total = 0
        for b in bullets:
            text = (b[0] + b[1]) if isinstance(b, tuple) else b
            lines = math.ceil((len(text) + 2) / cpl)
            total += lines * f * 1.22 * 1.18 + gap
        if total <= h_pt:
            return f
        f -= 0.5
    return minf


def info_card(slide, x, y, w, h, bullets, color=g.C_CYAN, title=None, maxf=12.5):
    g.add_card(slide, Inches(x), Inches(y), Inches(w), Inches(h), accent_top=color)
    top = 0.2
    if title:
        tb = slide.shapes.add_textbox(Inches(x + 0.22), Inches(y + 0.2), Inches(w - 0.44), Inches(0.4))
        r = tb.text_frame.paragraphs[0].add_run()
        r.text = title
        r.font.name = g.FONT_SANS
        r.font.size = Pt(15)
        r.font.bold = True
        r.font.color.rgb = g.C_TEXT_MAIN
        top = 0.72
    bw, bh = w - 0.44, h - top - 0.12
    f = fit_bullets_font(bullets, bw, bh, maxf)
    g.add_bullets(slide, Inches(x + 0.22), Inches(y + top), Inches(bw), Inches(bh), bullets,
                  font_size=f, space_after=7)


def code_slide(prs, cat, title, sub, codes, bullets, bullets_title="Pontos-chave", color=g.C_CYAN):
    s = new_slide(prs)
    g.add_header(s, cat, title, sub)
    if len(codes) == 1:
        c = codes[0]
        code_box(s, 0.6, 1.6, 7.3, 5.25, c[0], c[1], c[2] if len(c) > 2 else "cypher")
        info_card(s, 8.12, 1.6, 4.61, 5.25, bullets, color, bullets_title)
    else:
        for i, c in enumerate(codes):
            code_box(s, 0.6 + i * 6.18, 1.6, 5.95, 3.5, c[0], c[1], c[2] if len(c) > 2 else "cypher")
        info_card(s, 0.6, 5.25, 12.13, 1.62, bullets, color)
    return s


def graph_slide(prs, cat, title, sub, nodes, edges, code, bullets, caption, color=g.C_CYAN):
    s = new_slide(prs)
    g.add_header(s, cat, title, sub)
    g.add_card(s, Inches(0.6), Inches(1.6), Inches(5.9), Inches(5.25), fill_color=g.C_BG_DARK, border_color=None)
    cap = s.shapes.add_textbox(Inches(0.85), Inches(1.74), Inches(5.4), Inches(0.3))
    r = cap.text_frame.paragraphs[0].add_run()
    r.text = caption.upper()
    r.font.name = g.FONT_SANS
    r.font.size = Pt(10)
    r.font.bold = True
    r.font.color.rgb = g.C_CYAN
    for edge in edges:
        i, j, lbl = edge[0], edge[1], edge[2]
        ecol = edge[3] if len(edge) > 3 else (g.C_AMBER if lbl else g.C_TEXT_SUB)
        a, b = nodes[i], nodes[j]
        g.draw_graph_edge(s, a[0], a[1], b[0], b[1], a[2], b[2], lbl, ecol)
    for cx, cy, rr, lt, mt, col in nodes:
        g.draw_graph_node(s, cx, cy, rr, lt, mt, col)
    code_box(s, 6.7, 1.6, 6.03, 3.5, code[0], code[1], code[2] if len(code) > 2 else "cypher")
    info_card(s, 6.7, 5.25, 6.03, 1.6, bullets, color)
    return s


def cards_slide(prs, cat, title, sub, cards, cols=3, code_lang="cypher"):
    s = new_slide(prs)
    g.add_header(s, cat, title, sub)
    n = len(cards)
    rows = math.ceil(n / cols)
    gap = 0.215
    cw = (12.13 - gap * (cols - 1)) / cols
    total_h = 5.25
    ch = (total_h - gap * (rows - 1)) / rows
    for i, card in enumerate(cards):
        ct, cd, col, ex = card[0], card[1], card[2], card[3]
        clang = card[4] if len(card) > 4 else code_lang
        x = 0.6 + (i % cols) * (cw + gap)
        y = 1.62 + (i // cols) * (ch + gap)
        g.add_card(s, Inches(x), Inches(y), Inches(cw), Inches(ch), accent_top=col)
        tb = s.shapes.add_textbox(Inches(x + 0.2), Inches(y + 0.18), Inches(cw - 0.4), Inches(0.4))
        tb.text_frame.word_wrap = True
        r = tb.text_frame.paragraphs[0].add_run()
        r.text = ct
        r.font.name = g.FONT_SANS
        r.font.size = Pt(13.5)
        r.font.bold = True
        r.font.color.rgb = g.C_TEXT_MAIN
        ex_h = 0.88 if ex else 0.0
        desc_h = ch - 0.62 - ex_h - 0.1
        fs = 12.0
        while fs > 9:
            cpl = (cw - 0.4) * 72 / (fs * 0.5)
            if math.ceil(len(cd) / cpl) * fs * 1.25 <= desc_h * 72:
                break
            fs -= 0.5
        db = s.shapes.add_textbox(Inches(x + 0.2), Inches(y + 0.62), Inches(cw - 0.4), Inches(desc_h))
        db.text_frame.word_wrap = True
        db.text_frame.margin_left = db.text_frame.margin_right = 0
        db.text_frame.margin_top = db.text_frame.margin_bottom = 0
        r = db.text_frame.paragraphs[0].add_run()
        r.text = cd
        r.font.name = g.FONT_SANS
        r.font.size = Pt(fs)
        r.font.color.rgb = g.C_TEXT_MUTED
        if ex:
            code_box(s, x + 0.15, y + ch - ex_h - 0.14, cw - 0.3, ex_h, "", ex, clang, maxf=10.5, header=False)
    return s


def table_slide(prs, cat, title, sub, rows, widths, mono_cols=(), footnote=None, fs=10.5):
    s = new_slide(prs)
    g.add_header(s, cat, title, sub)
    foot_h = 0.8 if footnote else 0.0
    total_h = 5.2 - foot_h
    ts = s.shapes.add_table(len(rows), len(rows[0]), Inches(0.6), Inches(1.6), Inches(12.13), Inches(total_h))
    t = ts.table
    for i, wd in enumerate(widths):
        t.columns[i].width = Inches(wd)
    for ri in range(len(rows)):
        t.rows[ri].height = Inches(total_h / len(rows))
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            c = t.cell(ri, ci)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            c.margin_left = c.margin_right = Inches(0.1)
            c.fill.solid()
            if ri == 0:
                c.fill.fore_color.rgb = g.C_BG_DARK
            else:
                c.fill.fore_color.rgb = g.C_CARD_WHITE if ri % 2 else RGBColor(241, 245, 249)
            r = c.text_frame.paragraphs[0].add_run()
            r.text = val
            if ri == 0:
                r.font.name = g.FONT_SANS
                r.font.size = Pt(fs + 1)
                r.font.bold = True
                r.font.color.rgb = g.C_CYAN if ci == 1 else g.C_TEXT_LIGHT
            else:
                mono = ci in mono_cols
                r.font.name = g.FONT_MONO if mono else g.FONT_SANS
                r.font.size = Pt(fs - 0.7 if mono else fs)
                r.font.bold = ci == 0
                r.font.color.rgb = g.C_BLUE if mono else (g.C_TEXT_MAIN if ci == 0 else g.C_TEXT_MUTED)
    if footnote:
        info_card(s, 0.6, 6.55 - foot_h + 0.35, 12.13, foot_h - 0.05 + 0.0, footnote, g.C_AMBER, maxf=11.5)
    return s


def section_slide(prs, num, title, sub, topics):
    s = new_slide(prs, g.C_BG_DARK)
    bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.14), g.SLIDE_H)
    bar.fill.solid()
    bar.fill.fore_color.rgb = g.C_CYAN
    bar.line.fill.background()
    tb = s.shapes.add_textbox(Inches(0.9), Inches(1.5), Inches(6.2), Inches(1.7))
    r = tb.text_frame.paragraphs[0].add_run()
    r.text = f"{num:02d}"
    r.font.name = g.FONT_SANS
    r.font.size = Pt(110)
    r.font.bold = True
    r.font.color.rgb = g.C_CYAN
    tt = s.shapes.add_textbox(Inches(0.9), Inches(3.45), Inches(6.2), Inches(1.5))
    tt.text_frame.word_wrap = True
    r = tt.text_frame.paragraphs[0].add_run()
    r.text = title
    r.font.name = g.FONT_SANS
    r.font.size = Pt(38)
    r.font.bold = True
    r.font.color.rgb = g.C_TEXT_LIGHT
    st = s.shapes.add_textbox(Inches(0.9), Inches(5.0), Inches(6.0), Inches(1.2))
    st.text_frame.word_wrap = True
    r = st.text_frame.paragraphs[0].add_run()
    r.text = sub
    r.font.name = g.FONT_SANS
    r.font.size = Pt(16)
    r.font.color.rgb = g.C_TEXT_SUB
    g.add_card(s, Inches(7.6), Inches(1.5), Inches(5.13), Inches(4.7), fill_color=g.C_CARD_DARK, border_color=None,
               accent_top=g.C_CYAN)
    hd = s.shapes.add_textbox(Inches(7.9), Inches(1.78), Inches(4.5), Inches(0.4))
    r = hd.text_frame.paragraphs[0].add_run()
    r.text = "NESTA SEÇÃO"
    r.font.name = g.FONT_SANS
    r.font.size = Pt(11)
    r.font.bold = True
    r.font.color.rgb = g.C_CYAN
    g.add_bullets(s, Inches(7.9), Inches(2.35), Inches(4.55), Inches(3.7), topics, font_size=14,
                  text_color=g.C_TEXT_LIGHT, space_after=12)
    return s


def closing_slide(prs):
    s = new_slide(prs, g.C_BG_DARK)
    bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.14), g.SLIDE_H)
    bar.fill.solid()
    bar.fill.fore_color.rgb = g.C_CYAN
    bar.line.fill.background()
    tb = s.shapes.add_textbox(Inches(0.9), Inches(1.2), Inches(7.0), Inches(2.4))
    tb.text_frame.word_wrap = True
    p = tb.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = "Obrigado! "
    r.font.name = g.FONT_SANS
    r.font.size = Pt(54)
    r.font.bold = True
    r.font.color.rgb = g.C_TEXT_LIGHT
    p = tb.text_frame.add_paragraph()
    r = p.add_run()
    r.text = "MATCH (você)-[:APRENDEU]->(Cypher)"
    r.font.name = g.FONT_MONO
    r.font.size = Pt(18)
    r.font.bold = True
    r.font.color.rgb = g.C_CYAN
    code_box(s, 0.9, 3.7, 6.6, 2.2, "proximo_passo.cypher",
             "// Próximo passo: coloque a mão na massa!\n"
             ":play movie-graph\n\n"
             "MATCH (voce:Pessoa {nome: 'Você'})\n"
             "MERGE (voce)-[:DOMINA]->(:Tecnologia {nome: 'Cypher'})\n"
             "RETURN voce;", maxf=11.5)
    g.add_card(s, Inches(8.0), Inches(1.2), Inches(4.73), Inches(5.3), fill_color=g.C_CARD_DARK, border_color=None,
               accent_top=g.C_CYAN)
    hd = s.shapes.add_textbox(Inches(8.3), Inches(1.5), Inches(4.2), Inches(0.4))
    r = hd.text_frame.paragraphs[0].add_run()
    r.text = "REFERÊNCIAS E PRÁTICA"
    r.font.name = g.FONT_SANS
    r.font.size = Pt(11)
    r.font.bold = True
    r.font.color.rgb = g.C_CYAN
    g.add_bullets(s, Inches(8.3), Inches(2.0), Inches(4.2), Inches(4.4), [
        ("Cypher Manual: ", "neo4j.com/docs/cypher-manual"),
        ("GraphAcademy (gratuito): ", "graphacademy.neo4j.com"),
        ("openCypher: ", "opencypher.org"),
        ("ISO GQL (ISO/IEC 39075): ", "iso.org — padrão de 2024"),
        ("Neo4j Sandbox / AuraDB Free: ", "sandbox.neo4j.com · neo4j.com/cloud"),
        ("Cheatsheet oficial: ", "neo4j.com/docs/cypher-cheat-sheet"),
    ], font_size=12.5, text_color=g.C_TEXT_LIGHT, space_after=10)
    return s


# ------------------------------------------------------------------ conteúdo
C = g
def build_new_slides_and_order(prs):
    skip = set()   # slides sem rodapé
    mark = lambda: skip.add(len(prs.slides))

    g.build_slide_01_cover(prs); mark()

    cards_slide(prs, "Roteiro", "Agenda da Apresentação",
                "44 slides, mais de 60 exemplos de código — do primeiro MATCH à produção.", [
        ("01 · Fundamentos", "Por que grafos, Property Graph, ambiente de execução, sintaxe ASCII-art e dataset de exemplo.", C.C_CYAN, None),
        ("02 · Escrita e Leitura", "CREATE, MERGE, tipos de dados, MATCH, filtros, expressões, funções, SET, REMOVE e DELETE.", C.C_BLUE, None),
        ("03 · Análise e Pipelines", "Agregações, WITH, UNWIND, subqueries, UNION, parâmetros e importação via LOAD CSV.", C.C_PURPLE, None),
        ("04 · Caminhos e Casos Reais", "Caminhos variáveis, hierarquias, redes sociais, recomendação, fraude, supply chain, GraphRAG e GDS.", C.C_EMERALD, None),
        ("05 · Produção", "Índices, PROFILE, anti-padrões, transações, segurança, driver Python e modelagem.", C.C_AMBER, None),
        ("06 · Fechamento", "Cypher vs GQL/Gremlin/SPARQL, cheatsheet SQL → Cypher, exercícios e referências.", C.C_ROSE, None),
    ])

    section_slide(prs, 1, "Fundamentos", "Entenda o modelo de grafos e leia a sintaxe do Cypher como um desenho.",
                  [("Por que grafos?", ""), ("Modelo Property Graph", ""), ("Preparando o ambiente", ""),
                   ("Sintaxe ASCII-art", ""), ("Dataset de exemplo", "")]); mark()

    # 4 — Por que grafos
    code_slide(prs, "Fundamentos", "Por que grafos? Amigos de amigos: SQL vs Cypher",
               "Quanto mais conexões a pergunta exige, maior a vantagem de um modelo nativo em grafo.", [
        ("amigos_sql.sql", "SELECT DISTINCT p3.nome\nFROM pessoa p1\n"
         "JOIN amizade a1 ON a1.de_id = p1.id\nJOIN pessoa p2 ON p2.id = a1.para_id\n"
         "JOIN amizade a2 ON a2.de_id = p2.id\nJOIN pessoa p3 ON p3.id = a2.para_id\n"
         "WHERE p1.nome = 'Ana'\n  AND p3.id <> p1.id;", "sql"),
        ("amigos_cypher.cypher", "// Mesma pergunta: 1 linha de padrão\n"
         "MATCH (:Pessoa {nome: 'Ana'})-[:AMIGO_DE*2]->(p:Pessoa)\nRETURN DISTINCT p.nome;\n\n"
         "// Até 4 graus? Troque *2 por *2..4\n"
         "MATCH (:Pessoa {nome: 'Ana'})-[:AMIGO_DE*2..4]->(p:Pessoa)\nRETURN DISTINCT p.nome;"),
    ], [("Cada salto extra = um JOIN a mais em SQL; ", "em Cypher é só ajustar o intervalo *2..4."),
        ("Index-free adjacency: ", "cada nó guarda ponteiros diretos para seus vizinhos — o custo depende do subgrafo visitado, não do tamanho total do banco."),
        ("Legibilidade: ", "o padrão da consulta tem o mesmo formato do desenho do problema.")])

    g.build_slide_02_property_graph(prs)

    # 6 — Ambiente
    code_slide(prs, "Fundamentos", "Preparando o Ambiente para Praticar",
               "Em menos de 5 minutos você roda Cypher localmente ou na nuvem.", [
        ("terminal.sh", "# 1. Subir o Neo4j localmente com Docker\ndocker run -d --name neo4j \\\n"
         "  -p 7474:7474 -p 7687:7687 \\\n  -e NEO4J_AUTH=neo4j/senha12345 \\\n  neo4j:5\n\n"
         "# 2. Neo4j Browser: http://localhost:7474\n# 3. Ou o terminal interativo:\n"
         "docker exec -it neo4j cypher-shell -u neo4j -p senha12345", "plain"),
        ("sanidade.cypher", "// Teste de sanidade\nRETURN 'Olá, Cypher!' AS mensagem, 1 + 1 AS soma;\n\n"
         "// Quantos nós existem?\nMATCH (n) RETURN count(n) AS totalNos;\n\n"
         "// Explorando o esquema\nCALL db.labels();\nCALL db.relationshipTypes();\nSHOW INDEXES;"),
    ], [("Opções gratuitas: ", "Neo4j Aura Free (nuvem), Sandbox (datasets prontos), Desktop e Docker."),
        ("Compatíveis com openCypher: ", "Memgraph, FalkorDB, Amazon Neptune e Apache AGE aceitam grande parte da sintaxe."),
        ("Tutorial interativo: ", "rode :play movie-graph no Browser para carregar o dataset clássico de filmes.")])

    g.build_slide_03_ascii_syntax(prs)

    # 8 — Dataset
    graph_slide(prs, "Fundamentos", "Nosso Dataset de Exemplo: o Grafo de Filmes",
                "Um mini-grafo usado como base para muitos dos exemplos seguintes.",
                [(3.55, 4.45, 0.60, ":Filme", "Matrix", C.C_PURPLE),
                 (1.35, 2.72, 0.53, ":Ator", "Keanu", C.C_CYAN),
                 (5.75, 2.72, 0.53, ":Ator", "Carrie", C.C_CYAN),
                 (1.35, 6.10, 0.53, ":Diretora", "Lana", C.C_BLUE),
                 (5.75, 6.10, 0.53, ":Genero", "Sci-Fi", C.C_EMERALD)],
                [(1, 0, ":ATUOU_EM"), (2, 0, ":ATUOU_EM"), (3, 0, ":DIRIGIU"), (0, 4, ":TEM_GENERO")],
                ("carga_dataset.cypher",
                 "CREATE (m:Filme {titulo: 'The Matrix', ano: 1999})\n"
                 "CREATE (k:Pessoa:Ator {nome: 'Keanu Reeves'})\n"
                 "CREATE (c:Pessoa:Ator {nome: 'Carrie-Anne Moss'})\n"
                 "CREATE (l:Pessoa:Diretora {nome: 'Lana Wachowski'})\n"
                 "CREATE (g:Genero {nome: 'Sci-Fi'})\n"
                 "CREATE (u:Usuario {id: 1, nome: 'Ana'})\n"
                 "CREATE (k)-[:ATUOU_EM {papel: 'Neo'}]->(m),\n"
                 "       (c)-[:ATUOU_EM {papel: 'Trinity'}]->(m),\n"
                 "       (l)-[:DIRIGIU]->(m),\n"
                 "       (m)-[:TEM_GENERO]->(g),\n"
                 "       (u)-[:AVALIOU {nota: 5}]->(m);"),
                [("Um único CREATE ", "pode criar nós e relacionamentos de uma vez, separados por vírgula."),
                 ("Labels múltiplos: ", ":Pessoa:Ator permite consultar por papel genérico ou específico."),
                 ("Propriedades na aresta: ", "o papel (Neo, Trinity) pertence ao relacionamento ATUOU_EM.")],
                "Grafo de filmes")

    section_slide(prs, 2, "Escrita e Leitura", "Crie, consulte, filtre, transforme e remova dados do grafo.",
                  [("CREATE e MERGE", ""), ("Tipos de dados", ""), ("MATCH, WHERE e padrões", ""),
                   ("Expressões e funções", ""), ("SET, REMOVE e DELETE", "")]); mark()

    g.build_slide_04_create_merge(prs)

    # 11 — Tipos de dados
    table_slide(prs, "Escrita de Dados", "Tipos de Dados Nativos do Cypher",
                "Valores podem ser usados em propriedades, parâmetros, variáveis e resultados.", [
        ("Tipo", "Exemplo", "Observação"),
        ("Integer / Float", "42   ·   3.14", "64 bits; 7 / 2 = 3 (divisão inteira), 7 / 2.0 = 3.5"),
        ("String", "'Olá'   ·   \"Cypher\"", "Aspas simples ou duplas; UTF-8; escape com \\"),
        ("Boolean", "true   ·   false", "Lógica ternária: true, false e null"),
        ("List", "[1, 'a', true]   ·   lista[0..2]", "Heterogênea em expressões; propriedades armazenam listas homogêneas"),
        ("Map", "{nome: 'Ana', idade: 30}", "Estilo JSON; acesso m.nome ou m['nome']; não pode ser propriedade"),
        ("Date / DateTime", "date('2026-03-10')   ·   datetime()", "Suporta fuso horário e aritmética com duration"),
        ("Duration", "duration('P1DT2H')", "Somada ou subtraída de datas; duration.between(a, b)"),
        ("Point", "point({latitude: -23.55, longitude: -46.63})", "Tipo espacial 2D/3D; point.distance(a, b)"),
        ("null", "null", "Ausência de valor; comparações com null resultam em null"),
    ], [2.1, 4.4, 5.63], mono_cols=(1,), fs=10.5)

    g.build_slide_05_match_where(prs)

    # 13 — Direções e padrões
    code_slide(prs, "Leitura de Dados", "Direção, Tipos Múltiplos e Padrões Encadeados",
               "Um mesmo MATCH pode combinar vários caminhos e controlar a direção das arestas.", [
        ("direcoes.cypher",
         "// Direção explícita\nMATCH (a:Pessoa)-[:DIRIGIU]->(f:Filme) RETURN a, f;\n\n"
         "// Ignora a direção (ambos os sentidos)\nMATCH (a:Pessoa)-[:CONHECE]-(b:Pessoa) RETURN a, b;\n\n"
         "// Direção inversa\nMATCH (f:Filme)<-[:ATUOU_EM]-(a:Ator) RETURN f, a;\n\n"
         "// Vários tipos de relacionamento\nMATCH (p)-[:ATUOU_EM|DIRIGIU]->(f:Filme) RETURN p, f;"),
        ("encadeados.cypher",
         "// Co-atores de Keanu\nMATCH (a:Ator {nome: 'Keanu Reeves'})\n      -[:ATUOU_EM]->(f:Filme)\n"
         "      <-[:ATUOU_EM]-(coator:Ator)\nRETURN DISTINCT coator.nome, f.titulo;\n\n"
         "// Vários padrões separados por vírgula\nMATCH (d:Diretora)-[:DIRIGIU]->(f:Filme),\n"
         "      (f)-[:TEM_GENERO]->(g:Genero)\nRETURN d.nome, f.titulo, g.nome;"),
    ], [("Unicidade de relacionamento: ", "dentro de um único MATCH, a mesma aresta nunca é percorrida duas vezes."),
        ("Sem seta = qualquer direção; ", "use setas sempre que o modelo tiver direção semântica."),
        ("Reutilize variáveis ", "(como f) para amarrar padrões separados por vírgula ao mesmo nó.")])

    # 14 — Filtros
    code_slide(prs, "Leitura de Dados", "Filtros: Strings, Regex, Listas e Null",
               "O WHERE aceita predicados ricos, inclusive sobre listas e padrões.", [
        ("filtros_texto.cypher",
         "MATCH (p:Pessoa)\nWHERE p.nome CONTAINS 'Reeves'\n   OR p.nome =~ '(?i)^lana.*'\nRETURN p.nome;\n\n"
         "MATCH (f:Filme)\nWHERE f.ano IN [1999, 2003, 2021]\n  AND f.titulo ENDS WITH 'Matrix'\nRETURN f.titulo;"),
        ("filtros_listas.cypher",
         "// Intervalo + predicado de lista\nMATCH (f:Filme)\nWHERE f.ano >= 1990 AND f.ano < 2000\n"
         "  AND any(g IN f.generos WHERE g = 'Sci-Fi')\nRETURN f.titulo\nORDER BY f.ano;\n\n"
         "// null nunca é igual a nada: use IS NULL\nMATCH (p:Pessoa) WHERE p.nascimento IS NULL\nRETURN count(p);"),
    ], [("Predicados de lista: ", "any(), all(), none() e single() avaliam condições sobre cada elemento."),
        ("Regex Java: ", "o operador =~ exige correspondência da string inteira; use (?i) para ignorar maiúsculas."),
        ("null = null ", "resulta em null (falso no WHERE); sempre use IS NULL / IS NOT NULL.")])

    # 15 — Expressões
    code_slide(prs, "Leitura de Dados", "Expressões: CASE, List Comprehension e Map Projection",
               "Transforme dados no próprio banco e devolva estruturas prontas para a API.", [
        ("case_comprehension.cypher",
         "MATCH (f:Filme)\nRETURN f.titulo,\n  CASE\n    WHEN f.ano < 2000 THEN 'Clássico'\n"
         "    WHEN f.ano < 2015 THEN 'Moderno'\n    ELSE 'Recente'\n  END AS era;\n\n"
         "// List comprehension\nRETURN [x IN range(1, 10) WHERE x % 2 = 0 | x * x] AS quadrados;\n"
         "// -> [4, 16, 36, 64, 100]"),
        ("map_projection.cypher",
         "// Map projection + pattern comprehension\nMATCH (f:Filme {titulo: 'The Matrix'})\n"
         "RETURN f {.titulo, .ano,\n"
         "          elenco: [(a:Ator)-[:ATUOU_EM]->(f) | a.nome]\n         } AS filme;\n\n"
         "// -> {titulo: 'The Matrix', ano: 1999,\n//     elenco: ['Keanu Reeves', 'Carrie-Anne Moss']}"),
    ], [("CASE ", "funciona em RETURN, WHERE, SET e ORDER BY, em formato simples ou com condições."),
        ("List comprehension ", "[x IN lista WHERE cond | expr] é o equivalente funcional a map/filter."),
        ("Map projection ", "devolve um documento JSON por nó, evitando múltiplas consultas na aplicação.")])

    # 16 — Funções
    cards_slide(prs, "Leitura de Dados", "Funções Essenciais por Categoria",
                "Um catálogo rápido das funções que você mais usará no dia a dia.", [
        ("Strings", "toLower, toUpper, trim, split, replace, substring, left, right, toString.", C.C_CYAN,
         "split('a,b,c', ',')  // ['a','b','c']"),
        ("Numéricas", "abs, ceil, floor, round, sqrt, rand, toInteger, toFloat.", C.C_BLUE,
         "round(3.14159, 2)  // 3.14"),
        ("Listas", "size, head, last, tail, range, reverse, reduce, keys.", C.C_PURPLE,
         "reduce(s = 0, x IN [1,2,3] | s + x)"),
        ("Datas e Durações", "date, datetime, time, duration, duration.between, truncate.", C.C_EMERALD,
         "duration.between(date('2020-01-01'), date()).years"),
        ("Espaciais", "point, point.distance e índices POINT para buscas por proximidade.", C.C_AMBER,
         "point.distance(a.local, b.local)  // metros"),
        ("Introspecção do Grafo", "labels, type, keys, properties, elementId, nodes, relationships.", C.C_ROSE,
         "RETURN labels(n), type(r), properties(n)"),
    ])

    g.build_slide_06_set_delete(prs)

    section_slide(prs, 3, "Análise e Pipelines", "Agregue, encadeie etapas, use subqueries e importe dados em escala.",
                  [("Agregações e ordenação", ""), ("WITH e UNWIND", ""), ("Subqueries: EXISTS, COUNT, CALL", ""),
                   ("UNION e parâmetros", ""), ("Importação com LOAD CSV", "")]); mark()

    g.build_slide_07_aggregations(prs)
    g.build_slide_08_with_unwind(prs)

    # 21 — Subqueries
    code_slide(prs, "Análise de Dados", "Subqueries: EXISTS, COUNT, COLLECT e CALL { }",
               "Isole lógica complexa sem multiplicar linhas do resultado principal.", [
        ("exists_count_collect.cypher",
         "// EXISTS: filtra por um subpadrão complexo\nMATCH (p:Pessoa)\nWHERE EXISTS {\n"
         "  MATCH (p)-[:ATUOU_EM]->(f:Filme) WHERE f.ano > 2000\n}\nRETURN p.nome;\n\n"
         "// COUNT e COLLECT: agregam sem criar linhas extras\nMATCH (p:Pessoa)\n"
         "RETURN p.nome,\n"
         "  COUNT { (p)-[:ATUOU_EM]->() } AS qtd,\n"
         "  COLLECT { (p)-[:ATUOU_EM]->(f) | f.titulo } AS filmes;"),
        ("call_subquery.cypher",
         "// Top 3 filmes mais recentes de cada pessoa\nMATCH (p:Pessoa)\nCALL {\n  WITH p   // Neo4j 5.21+ / GQL: CALL (p) {\n"
         "  MATCH (p)-[:ATUOU_EM]->(f:Filme)\n  RETURN f\n  ORDER BY f.ano DESC\n  LIMIT 3\n}\n"
         "RETURN p.nome, collect(f.titulo) AS top3;"),
    ], [("EXISTS { }, COUNT { } e COLLECT { } ", "aceitam MATCH + WHERE completos sem multiplicar linhas (Neo4j 5+)."),
        ("CALL { WITH p ... } ", "executa a subquery uma vez por linha — ideal para LIMIT por grupo (top-N por categoria)."),
        ("Escopo explícito: ", "importe variáveis externas com CALL (p) { ... } (Neo4j 5.21+/GQL) ou WITH p.")])

    # 22 — UNION e parâmetros
    code_slide(prs, "Análise de Dados", "UNION e Parâmetros de Consulta",
               "Combine resultados de consultas distintas e reutilize planos de execução.", [
        ("union.cypher",
         "// UNION remove duplicados; UNION ALL preserva todos\nMATCH (p:Ator)\nRETURN p.nome AS nome, 'Ator' AS papel\n"
         "UNION\nMATCH (p:Diretora)\nRETURN p.nome AS nome, 'Diretora' AS papel\nORDER BY nome;"),
        ("parametros.cypher",
         "// Cypher Shell / Browser\n:param nome => 'Keanu Reeves'\n:param anoMin => 1995\n\n"
         "MATCH (a:Ator {nome: $nome})-[:ATUOU_EM]->(f:Filme)\nWHERE f.ano >= $anoMin\nRETURN f.titulo;"),
    ], [("Colunas idênticas: ", "todas as partes do UNION precisam ter os mesmos nomes e a mesma quantidade de colunas."),
        ("Parâmetros ($nome) ", "evitam injeção de Cypher e permitem reaproveitar o plano em cache."),
        ("Drivers ", "enviam parâmetros como mapa separado da string da consulta.")])

    # 23 — LOAD CSV
    code_slide(prs, "Análise de Dados", "Importando Dados com LOAD CSV",
               "Cargas em lote de arquivos locais ou URLs, com controle de transações.", [
        ("load_csv_basico.cypher",
         "// filmes.csv -> id,titulo,ano,genero\nLOAD CSV WITH HEADERS FROM 'file:///filmes.csv' AS row\n"
         "MERGE (f:Filme {id: toInteger(row.id)})\nSET f.titulo = row.titulo,\n    f.ano = toInteger(row.ano)\n"
         "MERGE (g:Genero {nome: row.genero})\nMERGE (f)-[:TEM_GENERO]->(g);"),
        ("load_csv_lotes.cypher",
         "// Arquivos grandes: commit a cada 5.000 linhas\nLOAD CSV WITH HEADERS FROM 'https://exemplo.com/notas.csv' AS row\n"
         "CALL {\n  WITH row   // ou CALL (row) { no Neo4j 5.21+\n  MATCH (u:Usuario {id: toInteger(row.usuario)})\n  MATCH (f:Filme {id: toInteger(row.filme)})\n"
         "  MERGE (u)-[r:AVALIOU]->(f)\n  SET r.nota = toFloat(row.nota)\n} IN TRANSACTIONS OF 5000 ROWS;"),
    ], [("Tudo vem como String: ", "converta com toInteger(), toFloat(), date() e booleans explícitos."),
        ("Crie constraints antes ", "da carga para que o MERGE use índices e não varra o banco."),
        ("IN TRANSACTIONS ", "evita estouro de memória; para volumes massivos considere neo4j-admin import.")])

    section_slide(prs, 4, "Caminhos e Casos Reais", "Explore multi-hop, hierarquias, redes e algoritmos de grafos.",
                  [("Caminhos de tamanho variável", ""), ("Hierarquias e redes sociais", ""),
                   ("Recomendação e fraude", ""), ("Supply chain e GraphRAG", ""), ("Graph Data Science", "")]); mark()

    g.build_slide_09_paths(prs)

    # 26 — Funções de caminho
    code_slide(prs, "Caminhos", "Trabalhando com Caminhos: nodes, relationships e QPP",
               "Capture o caminho inteiro em uma variável e extraia o que precisar.", [
        ("funcoes_de_caminho.cypher",
         "MATCH p = (a:Ator {nome: 'Keanu Reeves'})\n          -[:ATUOU_EM]->(f:Filme)\nRETURN p,\n"
         "       length(p) AS saltos,\n       nodes(p) AS nos,\n       relationships(p) AS arestas,\n"
         "       [n IN nodes(p) | coalesce(n.nome, n.titulo)]\n         AS rotulos;"),
        ("allshortest_qpp.cypher",
         "// Todos os caminhos mínimos empatados\nMATCH (a:Pessoa {nome: 'Ana'}),\n      (b:Pessoa {nome: 'Elena'}),\n"
         "      p = allShortestPaths((a)-[:CONHECE*..6]-(b))\nRETURN p;\n\n"
         "// Quantified path pattern (Neo4j 5.9+)\nMATCH p = (a:Pessoa {nome: 'Ana'})\n"
         "          ((:Pessoa)-[:CONHECE]->(:Pessoa)){1,4}\n          (b:Pessoa {nome: 'Elena'})\nRETURN p;"),
    ], [("length(p) ", "conta relacionamentos; nodes(p) e relationships(p) devolvem listas ordenadas."),
        ("allShortestPaths ", "devolve todos os caminhos de mesmo tamanho mínimo, não apenas um."),
        ("QPP { m, n } ", "é a sintaxe moderna para repetir sub-padrões inteiros, com filtros por salto.")])

    # 27 — Organograma
    graph_slide(prs, "Caso de Uso", "Hierarquias: Organograma e Cadeia de Comando",
                "Árvores de qualquer profundidade viram uma consulta de uma linha.",
                [(3.55, 2.45, 0.55, ":Pessoa", "Helena", C.C_PURPLE),
                 (1.95, 4.1, 0.55, ":Pessoa", "Marta", C.C_BLUE),
                 (5.15, 4.1, 0.55, ":Pessoa", "Paulo", C.C_BLUE),
                 (1.05, 5.95, 0.5, ":Pessoa", "Leo", C.C_CYAN),
                 (2.85, 5.95, 0.5, ":Pessoa", "Rita", C.C_CYAN),
                 (5.15, 5.95, 0.5, ":Pessoa", "Caio", C.C_CYAN)],
                [(0, 1, ":GERENCIA"), (0, 2, ":GERENCIA"),
                 (1, 3, None, C.C_AMBER), (1, 4, None, C.C_AMBER), (2, 5, ":GERENCIA")],
                ("hierarquia.cypher",
                 "// Toda a equipe abaixo de Marta, qualquer profundidade\n"
                 "MATCH p = (:Pessoa {nome: 'Marta'})\n          -[:GERENCIA*1..]->(sub:Pessoa)\n"
                 "RETURN sub.nome, length(p) AS nivel\nORDER BY nivel;\n\n"
                 "// Cadeia de comando de baixo para cima\n"
                 "MATCH p = (:Pessoa {nome: 'Leo'})\n          <-[:GERENCIA*]-(chefe:Pessoa)\n"
                 "RETURN [n IN nodes(p) | n.nome] AS cadeia;\n// -> ['Leo', 'Marta', 'Helena']"),
                [("Profundidade livre: ", "*1.. percorre toda a árvore; em SQL exigiria CTE recursiva."),
                 ("Direção invertida ", "(<-) sobe na hierarquia para achar chefes e aprovadores."),
                 ("Mesmo padrão ", "serve para BOMs, categorias, pastas e dependências de pacotes.")],
                "Organograma", g.C_PURPLE)

    # 28 — Social
    graph_slide(prs, "Caso de Uso", "Redes Sociais: Sugestão de Amizade por Amigos em Comum",
                "Triângulos abertos no grafo são a base de 'Pessoas que você talvez conheça'.",
                [(1.4, 4.3, 0.55, ":Pessoa", "Ana", C.C_CYAN),
                 (3.55, 2.65, 0.52, ":Pessoa", "Bia", C.C_BLUE),
                 (3.55, 5.95, 0.52, ":Pessoa", "Caio", C.C_BLUE),
                 (5.7, 4.3, 0.55, ":Pessoa", "Dani", C.C_EMERALD)],
                [(0, 1, ":CONHECE"), (0, 2, ":CONHECE"), (1, 3, ":CONHECE"), (2, 3, ":CONHECE")],
                ("sugestao_amizade.cypher",
                 "MATCH (eu:Pessoa {nome: 'Ana'})-[:CONHECE]->(amigo)\n"
                 "      -[:CONHECE]->(sugestao:Pessoa)\nWHERE NOT (eu)-[:CONHECE]-(sugestao)\n"
                 "  AND eu <> sugestao\nRETURN sugestao.nome,\n       count(amigo) AS amigosEmComum,\n"
                 "       collect(amigo.nome) AS via\nORDER BY amigosEmComum DESC\nLIMIT 5;\n"
                 "// -> Dani | 2 | ['Bia', 'Caio']"),
                [("Fechamento triádico: ", "quem tem muitos amigos em comum tende a se conhecer."),
                 ("count(amigo) ", "vira o score de afinidade, e collect() explica o 'porquê' da sugestão."),
                 ("Filtro NOT (eu)-[:CONHECE]-() ", "remove quem já é amigo direto em qualquer direção.")],
                "Triângulo aberto", g.C_EMERALD)

    g.build_slide_10_real_world(prs)

    # 30 — Supply chain + GraphRAG
    code_slide(prs, "Caso de Uso", "Supply Chain e Knowledge Graph para IA (GraphRAG)",
               "Análise de impacto e expansão de contexto para LLMs com poucas linhas.", [
        ("supply_chain.cypher",
         "// Se o fornecedor falhar, quais pedidos abertos sofrem?\n"
         "MATCH (f:Fornecedor {nome: 'ACME'})\n      -[:FORNECE*1..4]->(p:Produto)\n"
         "      <-[:CONTEM]-(pd:Pedido {status: 'ABERTO'})\n"
         "RETURN p.sku,\n       count(DISTINCT pd) AS pedidosEmRisco,\n       sum(pd.valor) AS valorEmRisco\n"
         "ORDER BY valorEmRisco DESC;"),
        ("graphrag.cypher",
         "// GraphRAG: expande o contexto de uma entidade\nMATCH (e:Entidade {nome: $entidade})-[r*1..2]-(v:Entidade)\n"
         "RETURN e.nome AS origem,\n       [rel IN r | type(rel)] AS relacoes,\n       v.nome AS destino,\n"
         "       v.descricao AS contexto\nLIMIT 25;"),
    ], [("Análise de impacto: ", "seguir dependências em múltiplos níveis revela riscos invisíveis em tabelas isoladas."),
        ("GraphRAG: ", "a vizinhança do grafo fornece contexto estruturado e rastreável ao LLM, reduzindo alucinações."),
        ("Combine com índices vetoriais ", "para achar a entidade inicial e use Cypher para expandir ao redor dela.")])

    # 31 — GDS cards
    cards_slide(prs, "Graph Data Science", "Algoritmos de Grafos com a Biblioteca GDS",
                "Mais de 60 algoritmos otimizados, chamados diretamente via Cypher.", [
        ("PageRank", "Mede a importância de nós pela qualidade das conexões recebidas. Usos: influenciadores, páginas, contas-chave.", C.C_CYAN,
         "CALL gds.pageRank.stream('g')"),
        ("Louvain (Comunidades)", "Detecta comunidades densamente conectadas. Usos: segmentação de clientes e anéis de fraude.", C.C_PURPLE,
         "CALL gds.louvain.stream('g')"),
        ("Betweenness Centrality", "Encontra pontes que conectam grupos distintos. Usos: gargalos logísticos e pontos únicos de falha.", C.C_AMBER,
         "CALL gds.betweenness.stream('g')"),
        ("Node Similarity", "Compara vizinhanças de nós (Jaccard). Usos: recomendação e deduplicação de entidades.", C.C_EMERALD,
         "CALL gds.nodeSimilarity.stream('g')"),
        ("Dijkstra / A*", "Caminho de menor custo ponderado por propriedade da aresta (distância, tempo, preço).", C.C_BLUE,
         "gds.shortestPath.dijkstra.stream('g', cfg)"),
        ("Embeddings (FastRP, node2vec)", "Vetores numéricos que representam a estrutura do grafo para modelos de ML.", C.C_ROSE,
         "gds.fastRP.stream('g', {embeddingDimension: 128})"),
    ])

    # 32 — GDS code
    code_slide(prs, "Graph Data Science", "GDS na Prática: Projetar, Executar e Gravar",
               "O fluxo padrão: projetar o grafo em memória, rodar o algoritmo e consumir o resultado.", [
        ("gds_pagerank.cypher",
         "// 1. Projeta o subgrafo em memória\nCALL gds.graph.project('social', 'Pessoa', 'CONHECE');\n\n"
         "// 2. Executa o algoritmo em modo stream\nCALL gds.pageRank.stream('social')\nYIELD nodeId, score\n"
         "RETURN gds.util.asNode(nodeId).nome AS pessoa, score\nORDER BY score DESC\nLIMIT 10;"),
        ("gds_louvain.cypher",
         "// 3. Modo write: grava a comunidade em cada nó\nCALL gds.louvain.write('social', {writeProperty: 'comunidade'})\n"
         "YIELD communityCount, modularity;\n\n// 4. Analisa o resultado com Cypher puro\nMATCH (p:Pessoa)\n"
         "RETURN p.comunidade AS comunidade,\n       count(*) AS tamanho,\n       collect(p.nome)[0..3] AS exemplos\nORDER BY tamanho DESC;"),
    ], [("Modos de execução: ", "stream (devolve linhas), write (grava propriedades), mutate (altera a projeção) e stats."),
        ("Projeção em memória ", "garante algoritmos rápidos sem impactar as consultas transacionais."),
        ("Libere memória ", "com gds.graph.drop('social') quando terminar.")])

    section_slide(prs, 5, "Produção", "Performance, segurança, integração com aplicações e boas práticas de modelagem.",
                  [("Índices e PROFILE", ""), ("Anti-padrões de performance", ""), ("Transações e segurança", ""),
                   ("Driver Python", ""), ("Modelagem de grafos", "")]); mark()

    g.build_slide_11_performance(prs)

    # 35 — Anti-padrões
    code_slide(prs, "Performance", "Anti-padrões vs Boas Práticas",
               "Pequenas mudanças na escrita da consulta reduzem drasticamente os DB hits.", [
        ("ruim.cypher",
         "// RUIM: sem label varre todos os nós\nMATCH (n {email: $email}) RETURN n;\n\n"
         "// RUIM: produto cartesiano\nMATCH (a:Pessoa), (b:Filme)\nWHERE a.nome = 'Ana' AND b.ano = 1999\nRETURN a, b;\n\n"
         "// RUIM: saltos ilimitados\nMATCH (a)-[*]-(b) RETURN count(*);"),
        ("bom.cypher",
         "// BOM: label + índice -> NodeIndexSeek\nMATCH (n:Usuario {email: $email}) RETURN n;\n\n"
         "// BOM: âncoras ligadas por um padrão\nMATCH (a:Pessoa {nome: 'Ana'})-[:AVALIOU]->(b:Filme {ano: 1999})\nRETURN a, b;\n\n"
         "// BOM: teto de saltos\nMATCH (a:Pessoa {id: $id})-[:CONHECE*..4]-(b)\nRETURN count(DISTINCT b);"),
    ], [("Leia o plano: ", "procure AllNodesScan, CartesianProduct e Eager no PROFILE — são sinais de alerta."),
        ("Filtre cedo: ", "aplique WHERE e LIMIT o mais próximo possível do MATCH para reduzir linhas intermediárias."),
        ("Evite supernós ", "(nós com milhões de arestas): filtre por tipo/propriedade da aresta ou remodele o grafo.")], color=g.C_ROSE)

    # 36 — Transações e segurança
    code_slide(prs, "Produção", "Transações em Lote e Controle de Acesso (RBAC)",
               "Operações massivas seguras e permissões granulares por label e propriedade.", [
        ("lotes.cypher",
         "// Apagar milhões de nós em lotes de 10.000\nMATCH (n:LogTemporario)\nCALL {\n  WITH n\n  DETACH DELETE n\n}\n"
         "IN TRANSACTIONS OF 10000 ROWS;\n\n// Transações são ACID: todas as alterações de uma\n"
         "// query são confirmadas ou revertidas juntas."),
        ("rbac.cypher",
         "// Controle de acesso (Enterprise / Aura)\nCREATE ROLE analista;\nGRANT MATCH {*} ON GRAPH neo4j NODES Cliente TO analista;\n"
         "DENY READ {cpf} ON GRAPH neo4j NODES Cliente TO analista;\nCREATE USER ana SET PASSWORD $senha CHANGE NOT REQUIRED;\n"
         "GRANT ROLE analista TO ana;"),
    ], [("ACID completo: ", "Neo4j garante atomicidade e durabilidade por transação, inclusive para escritas em grafos."),
        ("Segurança em nível de propriedade: ", "DENY READ {cpf} protege dados sensíveis sem remodelar o grafo."),
        ("Princípio do menor privilégio: ", "crie papéis por função e conceda permissões mínimas a cada usuário.")])

    # 37 — Driver Python
    code_slide(prs, "Integração", "Usando Cypher em Aplicações Python (neo4j driver)",
               "Instale com: pip install neo4j — use execute_query (v5+) ou sessões transacionais.", [
        ("app.py",
         "from neo4j import GraphDatabase, RoutingControl\n\n"
         "URI = \"neo4j://localhost:7687\"\nAUTH = (\"neo4j\", \"senha12345\")\n\n"
         "with GraphDatabase.driver(URI, auth=AUTH) as driver:\n"
         "    # 1) Forma concisa (Neo4j driver 5+)\n"
         "    records, _, _ = driver.execute_query(\n"
         "        \"MATCH (a:Ator {nome: $nome})-[:ATUOU_EM]->(f:Filme) \"\n"
         "        \"RETURN f.titulo AS titulo, f.ano AS ano ORDER BY ano\",\n"
         "        nome=\"Keanu Reeves\",\n"
         "        database_=\"neo4j\",\n"
         "        routing_=RoutingControl.READ,\n"
         "    )\n"
         "    for r in records:\n"
         "        print(r[\"titulo\"], r[\"ano\"])", "python"),
    ], [("execute_query / execute_read: ", "gerenciam transações com retry automático em falhas transitórias."),
        ("Um driver por aplicação: ", "mantém pool de conexões; use AsyncGraphDatabase em FastAPI/agentes."),
        ("Nunca concatene strings ", "com entrada do usuário; passe parâmetros ($nome)."),
        ("Alternativas: ", "drivers oficiais para Java, JavaScript, Go e .NET; OGMs como neomodel.")])

    # 38 — Modelagem
    cards_slide(prs, "Modelagem", "Boas Práticas de Modelagem de Grafos",
                "Um bom modelo é aquele que responde às suas perguntas com padrões curtos.", [
        ("Substantivos viram Labels", "Entidades do domínio (Cliente, Produto, Filme) são nós com labels descritivos.", C.C_CYAN,
         "(:Cliente)  (:Produto)"),
        ("Verbos viram Relacionamentos", "Ações e associações são arestas com tipo em MAIÚSCULAS e semântica clara.", C.C_PURPLE,
         "-[:COMPROU]->  -[:SEGUE]->"),
        ("Promova valores a nós", "Se um valor conecta várias entidades (cidade, tag, categoria), transforme-o em nó.", C.C_EMERALD,
         "(:Pessoa)-[:MORA_EM]->(:Cidade)"),
        ("Propriedades na Aresta", "Dados do vínculo (data, nota, papel) ficam no relacionamento, não nos nós.", C.C_AMBER,
         "-[:AVALIOU {nota: 5}]->"),
        ("Evite Supernós", "Nós com milhões de arestas viram gargalo. Subdivida por data, região ou tipo.", C.C_ROSE,
         "(:Dia {data: '2026-03-10'})"),
        ("Modele para as Perguntas", "Liste as consultas antes de desenhar o grafo e valide cada uma com um padrão MATCH.", C.C_BLUE,
         "MATCH (:Cliente)-[:COMPROU]->()"),
    ])

    section_slide(prs, 6, "Fechamento",
                  "Compare o Cypher com o ecossistema de grafos, revise o mapa SQL → Cypher e pratique.",
                  [("Cypher, GQL, Gremlin, SPARQL e SQL/PGQ", ""), ("Mapa rápido: de SQL para Cypher", ""),
                   ("Exercícios práticos propostos", ""), ("Soluções de referência comentadas", "")]); mark()

    # 40 — Comparativo
    table_slide(prs, "Ecossistema", "Cypher, GQL, Gremlin, SPARQL e SQL/PGQ",
                "Cypher foi a principal base do ISO GQL, o primeiro padrão novo de linguagem de banco desde o SQL.", [
        ("Aspecto", "Cypher / GQL", "Gremlin", "SPARQL", "SQL/PGQ (SQL:2023)"),
        ("Paradigma", "Declarativo (pattern matching)", "Imperativo (travessia)", "Declarativo (triplas)", "Declarativo dentro do SQL"),
        ("Modelo de dados", "Property Graph", "Property Graph", "RDF (sujeito-predicado-objeto)", "Relacional + visão de grafo"),
        ("Exemplo de padrão", "(a)-[:AMIGO]->(b)", "g.V().out('AMIGO')", "?a :amigo ?b", "GRAPH_TABLE (rede\n  MATCH (a)-[:amigo]->(b)\n)"),
        ("Padronização", "openCypher e ISO/IEC 39075 (2024)", "Apache TinkerPop", "W3C", "ISO/IEC 9075-16"),
        ("Bancos / Motores", "Neo4j, Memgraph, FalkorDB, Neptune", "JanusGraph, Neptune, CosmosDB", "Jena, GraphDB, Neptune", "Oracle 23ai, DuckDB (extensão)"),
    ], [2.0, 2.9, 2.4, 2.4, 2.43], mono_cols=(), fs=10.5)

    g.build_slide_12_cheatsheet(prs)

    # 42 — Exercícios
    cards_slide(prs, "Prática", "Exercícios Propostos (Esquema de Filmes)",
                "Use o esquema do Slide 8 (:Filme, :Ator, :Genero, :AVALIOU) — ou adapte :Movie / :Person do :play movie-graph.", [
        ("1 · Filmes por década", "Liste quantos filmes foram lançados em cada década, ordenando da mais recente para a mais antiga. Dica: ano / 10 * 10.", C.C_CYAN, None),
        ("2 · Atores sem diretor em comum", "Encontre pares únicos de atores que contracenaram, mas nunca trabalharam com o mesmo diretor. Use NOT EXISTS { }.", C.C_BLUE, None),
        ("3 · Grau de separação", "Calcule o menor caminho entre dois atores quaisquer via filmes em comum com shortestPath().", C.C_PURPLE, None),
        ("4 · Upsert em lote", "Use UNWIND com uma lista de mapas para criar 100 usuários e suas avaliações (:AVALIOU {nota}) com MERGE.", C.C_EMERALD, None),
        ("5 · Top-N por grupo", "Retorne os 3 filmes com maior nota média (:AVALIOU) de cada gênero usando CALL (g) { } com LIMIT interno.", C.C_AMBER, None),
        ("6 · Otimize com PROFILE", "Pegue uma consulta lenta, identifique AllNodesScan, crie o índice adequado e compare os DB hits.", C.C_ROSE, None),
    ])

    # 43 — Gabarito dos Exercícios
    cards_slide(prs, "Prática · Gabarito", "Soluções de Referência dos Exercícios",
                "Compare suas consultas com as soluções idiomáticas em Cypher.", [
        ("1 · Filmes por década", "Divisão inteira de ano por 10 agrupa automaticamente por década.", C.C_CYAN,
         "MATCH (f:Filme)\nRETURN f.ano/10*10 AS dec, count(f) AS qtd\nORDER BY dec DESC"),
        ("2 · Sem diretor em comum", "elementId(a) < elementId(b) evita pares espelhados; NOT EXISTS exclui diretor comum.", C.C_BLUE,
         "MATCH (a:Ator)-[:ATUOU_EM]->(f)<-[:ATUOU_EM]-(b)\nWHERE elementId(a) < elementId(b) AND NOT EXISTS {\n  (a)-[:ATUOU_EM]->()<-[:DIRIGIU]-()\n     -[:DIRIGIU]->()<-[:ATUOU_EM]-(b) }"),
        ("3 · Grau de separação", "Cada salto ator-filme-ator conta 2 arestas; divida length(p) por 2.", C.C_PURPLE,
         "MATCH (a:Ator {nome: $n1}),\n      (b:Ator {nome: $n2}),\n  p = shortestPath((a)-[:ATUOU_EM*..8]-(b))\nRETURN length(p) / 2 AS graus"),
        ("4 · Upsert em lote", "UNWIND + MERGE garante carga idempotente em uma única transação.", C.C_EMERALD,
         "UNWIND $lote AS r\nMERGE (u:Usuario {id: r.id})\nMERGE (f:Filme {titulo: r.filme})\nMERGE (u)-[a:AVALIOU]->(f) SET a.nota = r.nota"),
        ("5 · Top-N por grupo", "CALL (g) { ... LIMIT 3 } calcula avg(a.nota) e aplica o limite em cada gênero.", C.C_AMBER,
         "MATCH (g:Genero) CALL (g) {\n  MATCH (g)<-[:TEM_GENERO]-(f)<-[a:AVALIOU]-()\n  RETURN f, avg(a.nota) AS m ORDER BY m DESC LIMIT 3\n} RETURN g.nome, collect(f.titulo)"),
        ("6 · Otimize com PROFILE", "Crie o índice Range e verifique NodeIndexSeek no plano.", C.C_ROSE,
         "CREATE INDEX filme_ano IF NOT EXISTS\nFOR (f:Filme) ON (f.ano);\nPROFILE MATCH (f:Filme {ano: 1999}) RETURN f"),
    ])

    closing_slide(prs); mark()
    return skip


def add_footers(prs, skip):
    total = len(prs.slides)
    for idx, slide in enumerate(prs.slides, 1):
        for sh in list(slide.shapes):
            if sh.has_text_frame and sh.text_frame.text.startswith("Cypher Graph Query Language"):
                sh._element.getparent().remove(sh._element)
        if idx in skip:
            continue
        foot = slide.shapes.add_textbox(Inches(0.6), Inches(7.12), Inches(12.133), Inches(0.28))
        tf = foot.text_frame
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT
        r = p.add_run()
        r.text = f"Cypher Graph Query Language  •  Slide {idx}/{total}"
        r.font.name = g.FONT_SANS
        r.font.size = Pt(9.5)
        r.font.color.rgb = g.C_TEXT_SUB


def main():
    prs = Presentation()
    prs.slide_width = g.SLIDE_W
    prs.slide_height = g.SLIDE_H
    skip = build_new_slides_and_order(prs)
    add_footers(prs, skip)
    prs.save(OUTPUT)
    exportar_pdf.export_pdf(prs, OUTPUT_PDF)
    print(f"OK: {OUTPUT} e {OUTPUT_PDF} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    main()
