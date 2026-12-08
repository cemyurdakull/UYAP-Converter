"""Yüksek Sadakatli HTML Yazıcı (PDF Motoru & Tarayıcı Önizleme için).

CSS @page kuralları, gerçek sistem fontları, tam tablo birleştirmeleri,
satır aralıkları, girintiler ve gömülü Base64 görsellerle birebir çıktı üretir.
"""

from __future__ import annotations

import base64
from html import escape as html_escape
from pathlib import Path
from typing import Dict, List

from .model import (
    Alignment,
    BlockElement,
    BorderStyle,
    Document,
    InlineImage,
    ListType,
    PageBreak,
    Paragraph,
    Table,
    TextRun,
    VerticalAlign,
)


def _render_run_html(run: TextRun, default_font: str, default_size: float) -> str:
    if run.is_tab:
        return '<span style="display:inline-block;width:36pt;">&nbsp;</span>'
    if run.is_line_break:
        return "<br/>"
    if run.is_page_number:
        return ""

    rs = run.style.resolved(default_font=default_font, default_size=default_size)
    styles: List[str] = []
    if rs.font_family:
        styles.append(f"font-family:'{html_escape(rs.font_family)}', 'Times New Roman', serif")
    if rs.font_size_pt:
        styles.append(f"font-size:{rs.font_size_pt:g}pt")
    if rs.bold:
        styles.append("font-weight:700")
    if rs.italic:
        styles.append("font-style:italic")

    decos: List[str] = []
    if rs.underline:
        decos.append("underline")
    if rs.strikethrough:
        decos.append("line-through")
    if decos:
        styles.append(f"text-decoration:{' '.join(decos)}")

    if rs.color_hex:
        styles.append(f"color:{rs.color_hex}")
    if rs.highlight_hex:
        styles.append(f"background-color:{rs.highlight_hex}")

    content = html_escape(run.text).replace("  ", " &nbsp;")
    if rs.superscript:
        content = f"<sup>{content}</sup>"
    elif rs.subscript:
        content = f"<sub>{content}</sub>"

    return f'<span style="{";".join(styles)}">{content}</span>'


def _render_paragraph_html(
    para: Paragraph,
    default_font: str,
    default_size: float,
    list_counters: Dict[tuple[int, int], int],
) -> str:
    para.coalesce_runs()
    styles: List[str] = [
        f"text-align:{para.alignment.value}",
        f"line-height:{para.line_spacing:g}",
        f"margin-top:{para.space_before_pt:g}pt",
        f"margin-bottom:{para.space_after_pt:g}pt",
    ]
    left_pt = para.left_indent_pt
    if para.list_info and para.list_info.list_type != ListType.NONE:
        left_pt = max(left_pt, (para.list_info.level + 1) * 18.0)
    if left_pt:
        styles.append(f"margin-left:{left_pt:g}pt")
    if para.right_indent_pt:
        styles.append(f"margin-right:{para.right_indent_pt:g}pt")
    if para.first_line_indent_pt:
        styles.append(f"text-indent:{para.first_line_indent_pt:g}pt")
    if para.background_hex:
        styles.append(f"background-color:{para.background_hex}")
    if para.page_break_before:
        styles.append("page-break-before:always")

    inner_parts: List[str] = []
    if para.list_info and para.list_info.list_type != ListType.NONE:
        li = para.list_info
        if li.list_type == ListType.BULLET:
            marker = "• "
        else:
            key = (li.list_id, li.level)
            list_counters[key] = list_counters.get(key, li.start_value - 1) + 1
            marker = f"{list_counters[key]}. "
        inner_parts.append(f'<span style="font-weight:normal;">{marker}</span>')

    for el in para.runs:
        if isinstance(el, TextRun):
            inner_parts.append(_render_run_html(el, default_font, default_size))
        elif isinstance(el, InlineImage):
            b64 = base64.b64encode(el.data).decode("ascii")
            dim = []
            if el.width_pt:
                dim.append(f"width:{el.width_pt:g}pt")
            if el.height_pt:
                dim.append(f"height:{el.height_pt:g}pt")
            dim.append("max-width:100%")
            inner_parts.append(
                f'<img src="data:{el.mime_type};base64,{b64}" style="{";".join(dim)}" alt="{html_escape(el.alt_text)}" />'
            )

    body = "".join(inner_parts)
    if not body:
        body = "&nbsp;"
    return f'<p style="{";".join(styles)}">{body}</p>'


def _render_table_html(
    table: Table,
    default_font: str,
    default_size: float,
    list_counters: Dict[tuple[int, int], int],
) -> str:
    b_css = "none"
    if table.border_style != BorderStyle.NONE:
        b_css = f"{max(0.5, table.border_width_pt):g}pt {table.border_style.value} {table.border_color_hex}"

    rows_html: List[str] = []
    for row in table.rows:
        cells_html: List[str] = []
        for cell in row.cells:
            if cell.is_merged_continuation:
                continue
            attrs = []
            if cell.col_span > 1:
                attrs.append(f'colspan="{cell.col_span}"')
            if cell.row_span > 1:
                attrs.append(f'rowspan="{cell.row_span}"')

            c_styles = [
                f"border:{b_css}",
                "padding:3pt 5pt",
                f"vertical-align:{cell.vertical_align.value}",
            ]
            if cell.background_hex:
                c_styles.append(f"background-color:{cell.background_hex}")
            if cell.width_pt:
                c_styles.append(f"width:{cell.width_pt:g}pt")

            inner = _render_blocks_html(cell.blocks or [Paragraph()], default_font, default_size, list_counters)
            cells_html.append(f'<td {" ".join(attrs)} style="{";".join(c_styles)}">{inner}</td>')
        rows_html.append("<tr>" + "".join(cells_html) + "</tr>")

    colgroup = ""
    if table.column_widths_pt:
        total = sum(table.column_widths_pt) or 1.0
        cols = "".join(f'<col style="width:{(w / total) * 100:.2f}%;" />' for w in table.column_widths_pt)
        colgroup = f"<colgroup>{cols}</colgroup>"

    return (
        f'<table style="width:100%;border-collapse:collapse;border:{b_css};margin:4pt 0;">'
        f"{colgroup}<tbody>{''.join(rows_html)}</tbody></table>"
    )


def _render_blocks_html(
    blocks: List[BlockElement],
    default_font: str,
    default_size: float,
    list_counters: Dict[tuple[int, int], int],
) -> str:
    parts: List[str] = []
    for b in blocks:
        if isinstance(b, Paragraph):
            parts.append(_render_paragraph_html(b, default_font, default_size, list_counters))
        elif isinstance(b, Table):
            parts.append(_render_table_html(b, default_font, default_size, list_counters))
        elif isinstance(b, PageBreak):
            parts.append('<div style="page-break-after:always;height:0;"></div>')
    return "\n".join(parts)


def build_html(doc: Document) -> str:
    pf = doc.page_format
    default_font = doc.default_style.font_family or "Times New Roman"
    default_size = doc.default_style.font_size_pt or 12.0
    size_decl = f"{pf.height_pt:g}pt {pf.width_pt:g}pt" if pf.landscape else f"{pf.width_pt:g}pt {pf.height_pt:g}pt"

    counters: Dict[tuple[int, int], int] = {}
    header_html = ""
    if doc.header_blocks:
        header_html = f'<div class="doc-header">{_render_blocks_html(doc.header_blocks, default_font, default_size, counters)}</div>'

    body_html = _render_blocks_html(doc.blocks, default_font, default_size, counters)

    footer_html = ""
    if doc.footer_blocks:
        footer_html = f'<div class="doc-footer">{_render_blocks_html(doc.footer_blocks, default_font, default_size, counters)}</div>'

    return f"""<!DOCTYPE html>
<html lang="tr">
<head>
<meta charset="UTF-8" />
<style>
  @page {{
    size: {size_decl};
    margin: {pf.margin_top_pt:g}pt {pf.margin_right_pt:g}pt {pf.margin_bottom_pt:g}pt {pf.margin_left_pt:g}pt;
  }}
  * {{
    box-sizing: border-box;
  }}
  html, body {{
    margin: 0;
    padding: 0;
    font-family: '{html_escape(default_font)}', 'Times New Roman', serif;
    font-size: {default_size:g}pt;
    color: #000000;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }}
  p {{
    margin: 0;
    white-space: pre-wrap;
    word-wrap: break-word;
  }}
  .doc-header {{
    margin-bottom: 10pt;
    border-bottom: 0.5pt solid #dddddd;
    padding-bottom: 4pt;
  }}
  .doc-footer {{
    margin-top: 14pt;
    border-top: 0.5pt solid #dddddd;
    padding-top: 4pt;
  }}
</style>
</head>
<body>
{header_html}
{body_html}
{footer_html}
</body>
</html>
"""


def write_html(doc: Document, output_path: str | Path) -> Path:
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(build_html(doc), encoding="utf-8")
    return output_path
