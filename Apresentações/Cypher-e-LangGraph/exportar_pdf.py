#!/usr/bin/env python3
"""
Exportador direto e determinístico de objetos Presentation (python-pptx) para PDF vetorial 16:9.
Converte as primitivas usadas nos slides (retângulos, cards arredondados, círculos, linhas,
tabelas e caixas de texto com syntax highlighting) para HTML5/CSS/SVG e imprime via Chrome headless.
"""
import html
import os
import subprocess
import tempfile
from pptx.enum.dml import MSO_FILL
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

CHROME_BIN = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
EMU_PER_INCH = 914400.0


def _in(emu) -> float:
    return float(emu) / EMU_PER_INCH if emu is not None else 0.0


def _rgb_hex(color_format, fallback=None):
    try:
        if color_format is not None and color_format.rgb is not None:
            return f"#{color_format.rgb}"
    except Exception:
        pass
    return fallback


def _fill_hex(fill, fallback=None):
    try:
        if fill is not None and fill.type == MSO_FILL.SOLID:
            return _rgb_hex(fill.fore_color, fallback)
    except Exception:
        pass
    return fallback


def _line_style(line):
    try:
        if line is None or line.fill.type == MSO_FILL.BACKGROUND:
            return None, 0.0
        col = _rgb_hex(line.color, None)
        if not col:
            return None, 0.0
        w_pt = line.width.pt if line.width else 1.0
        return col, w_pt
    except Exception:
        return None, 0.0


def _font_family(name: str) -> str:
    if name and ("Consolas" in name or "Mono" in name or "Courier" in name):
        return "'Consolas', 'Menlo', 'SF Mono', 'Monaco', monospace"
    return "'Calibri', 'Carlito', -apple-system, BlinkMacSystemFont, 'Helvetica Neue', Arial, sans-serif"


def _render_text_frame(tf, default_pad=(0.03, 0.05, 0.03, 0.05)) -> str:
    has_content = any(
        (r.text or "") != ""
        for p in tf.paragraphs
        for r in p.runs
    )
    if not has_content and not (tf.text or "").strip():
        return ""

    pt_top = _in(tf.margin_top) if tf.margin_top is not None else default_pad[0]
    pt_right = _in(tf.margin_right) if tf.margin_right is not None else default_pad[1]
    pt_bottom = _in(tf.margin_bottom) if tf.margin_bottom is not None else default_pad[2]
    pt_left = _in(tf.margin_left) if tf.margin_left is not None else default_pad[3]

    justify = "flex-start"
    if tf.vertical_anchor == MSO_ANCHOR.MIDDLE:
        justify = "center"
    elif tf.vertical_anchor == MSO_ANCHOR.BOTTOM:
        justify = "flex-end"

    wrap_css = "pre-wrap" if tf.word_wrap is not False else "pre"

    paras_html = []
    for p in tf.paragraphs:
        align = "left"
        if p.alignment == PP_ALIGN.CENTER:
            align = "center"
        elif p.alignment == PP_ALIGN.RIGHT:
            align = "right"

        mb_pt = p.space_after.pt if p.space_after is not None else 0.0
        ml_in = _in(p.margin_left) if getattr(p, "margin_left", None) is not None else 0.0
        ls = p.line_spacing if isinstance(p.line_spacing, (int, float)) else 1.16
        css_lh = round(ls, 3)

        runs_html = []
        for r in p.runs:
            txt = html.escape(r.text or "")
            if not txt:
                continue
            fname = r.font.name or ""
            is_mono = any(k in fname for k in ("Consolas", "Mono", "Courier"))
            ff = _font_family(fname)
            raw_pt = r.font.size.pt if r.font.size is not None else 12.0
            # Calibra métrica das fontes fallback do macOS (Menlo / Helvetica) para igualar Consolas / Calibri
            fs_pt = raw_pt * (0.93 if is_mono else 0.965)
            fw = "700" if r.font.bold else "400"
            col = _rgb_hex(r.font.color, "#0F172A")
            runs_html.append(
                f'<span style="font-family:{ff};font-size:{fs_pt:.2f}pt;font-weight:{fw};color:{col};">{txt}</span>'
            )

        inner = "".join(runs_html) if runs_html else "&nbsp;"
        paras_html.append(
            f'<p style="margin:0 0 {mb_pt:.2f}pt {ml_in:.4f}in;padding:0;text-align:{align};'
            f'line-height:{css_lh};white-space:{wrap_css};overflow-wrap:break-word;">{inner}</p>'
        )

    return (
        f'<div style="width:100%;height:100%;box-sizing:border-box;'
        f'padding:{pt_top:.4f}in {pt_right:.4f}in {pt_bottom:.4f}in {pt_left:.4f}in;'
        f'display:flex;flex-direction:column;justify-content:{justify};">'
        + "".join(paras_html)
        + "</div>"
    )


def _render_table(sh, w_in: float, h_in: float, x_in: float, y_in: float) -> str:
    tbl = sh.table
    cols_html = "".join(f'<col style="width:{_in(c.width):.4f}in;">' for c in tbl.columns)
    rows_html = []
    for ri, row in enumerate(tbl.rows):
        rh = _in(row.height)
        cells_html = []
        for cell in row.cells:
            bg = _fill_hex(cell.fill, "#FFFFFF")
            va = "middle"
            if cell.vertical_anchor == MSO_ANCHOR.TOP:
                va = "top"
            elif cell.vertical_anchor == MSO_ANCHOR.BOTTOM:
                va = "bottom"
            pl = _in(cell.margin_left) if cell.margin_left is not None else 0.08
            pr = _in(cell.margin_right) if cell.margin_right is not None else 0.08
            bdr = "1px solid #334155" if ri == 0 else "1px solid #E2E8F0"
            tf_html = _render_text_frame(cell.text_frame, default_pad=(0.02, pr, 0.02, pl))
            cells_html.append(
                f'<td style="background:{bg};vertical-align:{va};padding:0;border:{bdr};overflow:hidden;">'
                f"{tf_html}</td>"
            )
        rows_html.append(f'<tr style="height:{rh:.4f}in;">' + "".join(cells_html) + "</tr>")

    return (
        f'<table style="position:absolute;left:{x_in:.4f}in;top:{y_in:.4f}in;'
        f'width:{w_in:.4f}in;height:{h_in:.4f}in;border-collapse:collapse;table-layout:fixed;">'
        f"<colgroup>{cols_html}</colgroup>"
        + "".join(rows_html)
        + "</table>"
    )


def export_pdf(prs, pdf_path: str) -> None:
    sw = _in(prs.slide_width)
    sh_total = _in(prs.slide_height)

    slides_html = []
    for slide in prs.slides:
        bg = _fill_hex(slide.background.fill, "#F8FAFC")
        elems = []
        for sh in slide.shapes:
            st = sh.shape_type
            if st == MSO_SHAPE_TYPE.LINE:
                bx, by = _in(sh.begin_x), _in(sh.begin_y)
                ex, ey = _in(sh.end_x), _in(sh.end_y)
                col, lw = _line_style(sh.line)
                col = col or "#94A3B8"
                lw = lw or 2.0
                elems.append(
                    f'<svg style="position:absolute;left:0;top:0;width:{sw:.4f}in;height:{sh_total:.4f}in;'
                    f'pointer-events:none;overflow:visible;">'
                    f'<line x1="{bx:.4f}in" y1="{by:.4f}in" x2="{ex:.4f}in" y2="{ey:.4f}in" '
                    f'stroke="{col}" stroke-width="{lw:.2f}pt" stroke-linecap="round"/></svg>'
                )
                continue

            x, y, w, h = _in(sh.left), _in(sh.top), _in(sh.width), _in(sh.height)

            if st == MSO_SHAPE_TYPE.TABLE:
                elems.append(_render_table(sh, w, h, x, y))
                continue

            bg_shape = "transparent"
            bdr_css = "none"
            radius_css = "0"

            if st == MSO_SHAPE_TYPE.AUTO_SHAPE:
                bg_shape = _fill_hex(sh.fill, "transparent")
                lcol, lw = _line_style(sh.line)
                if lcol and lw > 0:
                    bdr_css = f"{lw:.2f}pt solid {lcol}"
                ast = sh.auto_shape_type
                if ast == MSO_AUTO_SHAPE_TYPE.OVAL:
                    radius_css = "50%"
                elif ast == MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE:
                    adj = sh.adjustments[0] if len(sh.adjustments) > 0 else 0.04
                    r_in = adj * min(w, h)
                    radius_css = f"{r_in:.4f}in"

            inner_html = _render_text_frame(sh.text_frame) if sh.has_text_frame else ""
            ovf = "visible" if st == MSO_SHAPE_TYPE.TEXT_BOX else "hidden"
            elems.append(
                f'<div style="position:absolute;left:{x:.4f}in;top:{y:.4f}in;'
                f'width:{w:.4f}in;height:{h:.4f}in;box-sizing:border-box;'
                f'background:{bg_shape};border:{bdr_css};border-radius:{radius_css};overflow:{ovf};">'
                f"{inner_html}</div>"
            )

        slides_html.append(
            f'<div class="slide" style="background:{bg};">' + "".join(elems) + "</div>"
        )

    doc_html = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<style>
@page {{
  size: {sw:.4f}in {sh_total:.4f}in;
  margin: 0;
}}
* {{
  -webkit-print-color-adjust: exact !important;
  print-color-adjust: exact !important;
}}
html, body {{
  margin: 0;
  padding: 0;
  width: {sw:.4f}in;
  background: #0F172A;
}}
div.slide {{
  position: relative;
  width: {sw:.4f}in;
  height: {sh_total:.4f}in;
  overflow: hidden;
  page-break-after: always;
  break-after: page;
}}
div.slide:last-child {{
  page-break-after: auto;
  break-after: auto;
}}
</style>
</head>
<body>
{''.join(slides_html)}
</body>
</html>
"""

    with tempfile.TemporaryDirectory() as tmpdir:
        html_path = os.path.join(tmpdir, "deck.html")
        with open(html_path, "w", encoding="utf-8") as f:
            f.write(doc_html)
        cmd = [
            CHROME_BIN,
            "--headless",
            "--disable-gpu",
            "--no-pdf-header-footer",
            f"--print-to-pdf={os.path.abspath(pdf_path)}",
            f"file://{html_path}",
        ]
        subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
