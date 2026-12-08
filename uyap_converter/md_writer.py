"""Markdown (.md) Yazıcı (Ortak Belge Modeli -> Temiz GFM Markdown)."""

from __future__ import annotations

from pathlib import Path
from typing import Dict, List

from .model import (
    Alignment,
    BlockElement,
    Document,
    InlineImage,
    ListType,
    PageBreak,
    Paragraph,
    Table,
    TextRun,
)


def _format_run_md(run: TextRun) -> str:
    if run.is_tab:
        return "    "
    if run.is_line_break:
        return "  \n"
    if run.is_page_number:
        return ""

    text = run.text
    if not text:
        return ""

    # Başındaki ve sonundaki boşlukları işaretleyicilerin dışına al ki geçerli Markdown olsun
    lead_len = len(text) - len(text.lstrip(" "))
    trail_len = len(text) - len(text.rstrip(" "))
    core = text.strip(" ")
    if not core:
        return text

    lead = text[:lead_len]
    trail = text[len(text) - trail_len :] if trail_len > 0 else ""

    rs = run.style
    out = core
    if rs.bold and rs.italic:
        out = f"***{out}***"
    elif rs.bold:
        out = f"**{out}**"
    elif rs.italic:
        out = f"*{out}*"

    if rs.strikethrough:
        out = f"~~{out}~~"
    if rs.underline:
        out = f"<u>{out}</u>"
    if rs.superscript:
        out = f"<sup>{out}</sup>"
    if rs.subscript:
        out = f"<sub>{out}</sub>"

    return f"{lead}{out}{trail}"


def _render_paragraph_inline(para: Paragraph, image_counter: List[int]) -> str:
    para.coalesce_runs()
    parts: List[str] = []
    for el in para.runs:
        if isinstance(el, TextRun):
            parts.append(_format_run_md(el))
        elif isinstance(el, InlineImage):
            image_counter[0] += 1
            alt = el.alt_text or f"Görsel {image_counter[0]}"
            parts.append(f"[{alt}]")
    return "".join(parts).strip()


def _detect_heading_level(para: Paragraph, default_size: float) -> int:
    """Açık başlık seviyesi veya ortalanmış büyük kalın başlık tespiti."""
    if para.heading_level and 1 <= para.heading_level <= 6:
        return para.heading_level
    plain = para.plain_text().strip()
    if not plain or len(plain) > 140 or para.list_info:
        return 0
    text_runs = [r for r in para.runs if isinstance(r, TextRun) and r.text.strip()]
    if not text_runs:
        return 0
    all_bold = all(bool(r.style.bold) for r in text_runs)
    max_size = max((r.style.font_size_pt or default_size) for r in text_runs)
    if all_bold and max_size >= default_size + 3:
        return 1
    if all_bold and max_size >= default_size + 1.5:
        return 2
    if all_bold and para.alignment == Alignment.CENTER and plain.isupper() and len(plain) >= 6:
        return 2
    return 0


def _render_table_md(table: Table, image_counter: List[int]) -> str:
    if not table.rows:
        return ""

    grid: List[List[str]] = []
    max_cols = max(1, table.column_count)
    for row in table.rows:
        cells_text: List[str] = []
        for cell in row.cells:
            if cell.is_merged_continuation:
                continue
            parts: List[str] = []
            for b in cell.blocks:
                if isinstance(b, Paragraph):
                    t = _render_paragraph_inline(b, image_counter)
                    if t:
                        parts.append(t)
            cell_str = "<br>".join(parts).replace("|", "\\|")
            cells_text.append(cell_str)
            for _ in range(max(0, cell.col_span - 1)):
                cells_text.append("")
        while len(cells_text) < max_cols:
            cells_text.append("")
        grid.append(cells_text[:max_cols])

    if not grid:
        return ""

    lines: List[str] = []
    lines.append("| " + " | ".join(grid[0]) + " |")
    lines.append("| " + " | ".join(["---"] * max_cols) + " |")
    for row_vals in grid[1:]:
        lines.append("| " + " | ".join(row_vals) + " |")
    return "\n".join(lines)


def build_markdown(doc: Document) -> str:
    """Document nesnesinden temiz Markdown metni üretir."""
    default_size = doc.default_style.font_size_pt or 12.0
    out_blocks: List[str] = []
    image_counter = [0]
    list_counters: Dict[tuple[int, int], int] = {}
    prev_list_type: ListType = ListType.NONE

    def _emit_blocks(blocks: List[BlockElement]) -> None:
        nonlocal prev_list_type
        for b in blocks:
            if isinstance(b, PageBreak):
                out_blocks.append("\n---\n")
                prev_list_type = ListType.NONE
            elif isinstance(b, Table):
                md_tbl = _render_table_md(b, image_counter)
                if md_tbl:
                    out_blocks.append(md_tbl)
                prev_list_type = ListType.NONE
            elif isinstance(b, Paragraph):
                text = _render_paragraph_inline(b, image_counter)
                if not text:
                    prev_list_type = ListType.NONE
                    continue

                if b.list_info and b.list_info.list_type != ListType.NONE:
                    li = b.list_info
                    indent = "  " * li.level
                    if li.list_type == ListType.BULLET:
                        line = f"{indent}- {text}"
                    else:
                        key = (li.list_id, li.level)
                        list_counters[key] = list_counters.get(key, li.start_value - 1) + 1
                        line = f"{indent}{list_counters[key]}. {text}"
                    if prev_list_type == li.list_type and out_blocks:
                        out_blocks[-1] = out_blocks[-1] + "\n" + line
                    else:
                        out_blocks.append(line)
                    prev_list_type = li.list_type
                    continue

                prev_list_type = ListType.NONE
                hlvl = _detect_heading_level(b, default_size)
                if hlvl > 0:
                    # Başlık zaten bold olduğundan dış ** sarmasını sadeleştir
                    plain_h = b.plain_text().strip()
                    out_blocks.append(f"{'#' * hlvl} {plain_h}")
                else:
                    out_blocks.append(text)

    _emit_blocks(doc.blocks)

    if doc.has_signature:
        out_blocks.append("> *Not: Orijinal UDF belgesi elektronik imzalıdır.*")

    return "\n\n".join(out_blocks).strip() + "\n"


def write_markdown(doc: Document, output_path: str | Path) -> Path:
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    md_text = build_markdown(doc)
    output_path.write_text(md_text, encoding="utf-8")
    return output_path
