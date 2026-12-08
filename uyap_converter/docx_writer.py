"""Word .docx Yazıcı (Ortak Belge Modeli -> Yüksek Sadakatli .docx).

UDF'den (veya herhangi bir Document modelinden) Word dosyası üretirken:
- Tüm karakter biçimleri (kalın, italik, altı çizili, üstü çizili, alt/üst simge,
  font ailesi [ascii/hAnsi/cs/eastAsia], punto, yazı rengi, vurgu/arka plan)
- Paragraf hizalama, girinti, satır aralığı, paragraf öncesi/sonrası boşluk
- Madde işaretli ve numaralı listeler
- Tablolar (sütun genişlikleri, hücre birleştirme, kenarlık, arka plan, dikey hizalama)
- Üstbilgi, altbilgi, sayfa numarası alanı (PAGE), sayfa sonları ve gömülü görseller
eksiksiz şekilde OpenXML olarak yazılır.
"""

from __future__ import annotations

import io
from pathlib import Path
from typing import List, Optional

import docx
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, RGBColor

from .model import (
    Alignment,
    BlockElement,
    BorderStyle,
    Document,
    InlineImage,
    ListType,
    PageBreak,
    Paragraph,
    RunStyle,
    Table,
    TableCell,
    TextRun,
    VerticalAlign,
)


def _set_run_font(run, font_name: str) -> None:
    """Türkçe karakterler (ğ, ş, ı, İ, ö, ü, ç) dahil tüm scriptlerde aynı fontu garanti eder."""
    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)


def _set_shading(xml_parent, hex_color: str) -> None:
    color = hex_color.lstrip("#").upper()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{color}"/>')
    for existing in xml_parent.findall(qn("w:shd")):
        xml_parent.remove(existing)
    xml_parent.append(shd)


def _add_page_number_field(paragraph, style: RunStyle, default_font: str, default_size: float) -> None:
    rs = style.resolved(default_font=default_font, default_size=default_size)
    run = paragraph.add_run()
    _apply_run_style(run, rs)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_sep)
    run._r.append(fld_end)


def _apply_run_style(run, rs: RunStyle) -> None:
    if rs.font_family:
        _set_run_font(run, rs.font_family)
    if rs.font_size_pt is not None:
        run.font.size = Pt(rs.font_size_pt)
    run.bold = bool(rs.bold)
    run.italic = bool(rs.italic)
    run.underline = bool(rs.underline)
    if rs.strikethrough:
        run.font.strike = True
    if rs.subscript:
        run.font.subscript = True
    if rs.superscript:
        run.font.superscript = True
    if rs.color_hex:
        hx = rs.color_hex.lstrip("#")
        if len(hx) == 6:
            run.font.color.rgb = RGBColor.from_string(hx)
    if rs.highlight_hex:
        rPr = run._r.get_or_add_rPr()
        _set_shading(rPr, rs.highlight_hex)


def _map_alignment(align: Alignment) -> WD_ALIGN_PARAGRAPH:
    return {
        Alignment.LEFT: WD_ALIGN_PARAGRAPH.LEFT,
        Alignment.CENTER: WD_ALIGN_PARAGRAPH.CENTER,
        Alignment.RIGHT: WD_ALIGN_PARAGRAPH.RIGHT,
        Alignment.JUSTIFY: WD_ALIGN_PARAGRAPH.JUSTIFY,
    }.get(align, WD_ALIGN_PARAGRAPH.LEFT)


def _set_table_borders(w_table, border_style: BorderStyle, color_hex: str, width_pt: float) -> None:
    tblPr = w_table._tbl.tblPr
    for old in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(old)

    if border_style == BorderStyle.NONE:
        val = "none"
        sz = "0"
    else:
        val = {
            BorderStyle.SOLID: "single",
            BorderStyle.DASHED: "dashed",
            BorderStyle.DOTTED: "dotted",
            BorderStyle.DOUBLE: "double",
        }.get(border_style, "single")
        # OpenXML kenarlık kalınlığı 1/8 pt birimindedir
        sz = str(max(4, int(round(width_pt * 8))))

    color = color_hex.lstrip("#").upper() or "000000"
    borders_xml = (
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(parse_xml(borders_xml))


def _set_cell_width(w_cell, width_pt: float) -> None:
    tcPr = w_cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcW")):
        tcPr.remove(old)
    dxa = int(round(width_pt * 20))
    tcW = parse_xml(f'<w:tcW {nsdecls("w")} w:w="{dxa}" w:type="dxa"/>')
    tcPr.append(tcW)


def _write_paragraph(
    container,
    para: Paragraph,
    default_font: str,
    default_size: float,
    reuse_first_empty: bool = False,
) -> None:
    if reuse_first_empty and len(container.paragraphs) == 1 and not container.paragraphs[0].text:
        wp = container.paragraphs[0]
    else:
        wp = container.add_paragraph()

    # Liste stili varsa uygula
    if para.list_info and para.list_info.list_type != ListType.NONE:
        style_base = "List Number" if para.list_info.list_type == ListType.NUMBERED else "List Bullet"
        lvl = para.list_info.level
        style_candidate = style_base if lvl == 0 else f"{style_base} {min(lvl + 1, 3)}"
        try:
            wp.style = style_candidate
        except KeyError:
            try:
                wp.style = style_base
            except KeyError:
                pass
    elif para.heading_level and 1 <= para.heading_level <= 6:
        try:
            wp.style = f"Heading {para.heading_level}"
        except KeyError:
            pass

    pf = wp.paragraph_format
    pf.alignment = _map_alignment(para.alignment)
    if para.left_indent_pt:
        pf.left_indent = Pt(para.left_indent_pt)
    if para.right_indent_pt:
        pf.right_indent = Pt(para.right_indent_pt)
    if para.first_line_indent_pt:
        pf.first_line_indent = Pt(para.first_line_indent_pt)
    if para.line_spacing:
        pf.line_spacing = para.line_spacing
    pf.space_before = Pt(para.space_before_pt)
    pf.space_after = Pt(para.space_after_pt)
    if para.page_break_before:
        pf.page_break_before = True
    if para.keep_with_next:
        pf.keep_with_next = True

    if para.tab_stops_pt:
        for stop in para.tab_stops_pt:
            pf.tab_stops.add_tab_stop(Pt(stop))

    if para.background_hex:
        pPr = wp._p.get_or_add_pPr()
        _set_shading(pPr, para.background_hex)

    para.coalesce_runs()
    for el in para.runs:
        if isinstance(el, InlineImage):
            run = wp.add_run()
            bio = io.BytesIO(el.data)
            kwargs = {}
            if el.width_pt and el.width_pt > 0:
                kwargs["width"] = Pt(el.width_pt)
            if el.height_pt and el.height_pt > 0:
                kwargs["height"] = Pt(el.height_pt)
            try:
                run.add_picture(bio, **kwargs)
            except Exception:
                pass
        elif isinstance(el, TextRun):
            rs = el.style.resolved(default_font=default_font, default_size=default_size)
            if el.is_page_number:
                _add_page_number_field(wp, rs, default_font, default_size)
            elif el.is_tab:
                run = wp.add_run()
                _apply_run_style(run, rs)
                run.add_tab()
            elif el.is_line_break:
                run = wp.add_run()
                _apply_run_style(run, rs)
                run.add_break()
            else:
                run = wp.add_run(el.text)
                _apply_run_style(run, rs)


def _write_table(
    container,
    table: Table,
    default_font: str,
    default_size: float,
    content_width_pt: float,
) -> None:
    if not table.rows:
        return
    num_rows = len(table.rows)
    num_cols = max(1, table.column_count)
    w_table = container.add_table(rows=num_rows, cols=num_cols)
    w_table.autofit = False

    if table.alignment == Alignment.CENTER:
        w_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    elif table.alignment == Alignment.RIGHT:
        w_table.alignment = WD_TABLE_ALIGNMENT.RIGHT
    else:
        w_table.alignment = WD_TABLE_ALIGNMENT.LEFT

    _set_table_borders(w_table, table.border_style, table.border_color_hex, table.border_width_pt)

    # Sütun genişlikleri
    if table.column_widths_pt and len(table.column_widths_pt) == num_cols:
        col_widths = table.column_widths_pt
    else:
        col_widths = [round(content_width_pt / num_cols, 2)] * num_cols

    # Doluluk matrisi (rowspan/colspan çakışmalarını takip için)
    occupied = [[False] * num_cols for _ in range(num_rows)]

    for r_idx, row in enumerate(table.rows):
        if row.height_pt:
            w_table.rows[r_idx].height = Pt(row.height_pt)

        c_cursor = 0
        for cell in row.cells:
            if cell.is_merged_continuation:
                continue
            while c_cursor < num_cols and occupied[r_idx][c_cursor]:
                c_cursor += 1
            if c_cursor >= num_cols:
                break

            end_c = min(num_cols - 1, c_cursor + max(1, cell.col_span) - 1)
            end_r = min(num_rows - 1, r_idx + max(1, cell.row_span) - 1)

            for rr in range(r_idx, end_r + 1):
                for cc in range(c_cursor, end_c + 1):
                    occupied[rr][cc] = True

            w_cell = w_table.cell(r_idx, c_cursor)
            if end_r > r_idx or end_c > c_cursor:
                w_cell.merge(w_table.cell(end_r, end_c))

            span_width = sum(col_widths[c_cursor : end_c + 1])
            _set_cell_width(w_cell, cell.width_pt or span_width)

            if cell.background_hex:
                _set_shading(w_cell._tc.get_or_add_tcPr(), cell.background_hex)

            w_cell.vertical_alignment = {
                VerticalAlign.TOP: WD_ALIGN_VERTICAL.TOP,
                VerticalAlign.CENTER: WD_ALIGN_VERTICAL.CENTER,
                VerticalAlign.BOTTOM: WD_ALIGN_VERTICAL.BOTTOM,
            }.get(cell.vertical_align, WD_ALIGN_VERTICAL.TOP)

            _write_blocks(
                w_cell,
                cell.blocks or [Paragraph()],
                default_font=default_font,
                default_size=default_size,
                content_width_pt=span_width,
                is_cell=True,
            )
            c_cursor = end_c + 1


def _write_blocks(
    container,
    blocks: List[BlockElement],
    default_font: str,
    default_size: float,
    content_width_pt: float,
    is_cell: bool = False,
) -> None:
    first = True
    for block in blocks:
        if isinstance(block, Paragraph):
            _write_paragraph(
                container,
                block,
                default_font=default_font,
                default_size=default_size,
                reuse_first_empty=(is_cell and first),
            )
            first = False
        elif isinstance(block, Table):
            _write_table(container, block, default_font, default_size, content_width_pt)
            first = False
        elif isinstance(block, PageBreak):
            if hasattr(container, "add_page_break"):
                container.add_page_break()
            else:
                p = container.add_paragraph()
                p.add_run().add_break(docx.enum.text.WD_BREAK.PAGE)
            first = False


def write_docx(doc: Document, output_path: str | Path) -> Path:
    """Ortak Belge Modelini `.docx` dosyası olarak kaydeder."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    wdoc = docx.Document()
    default_font = doc.default_style.font_family or "Times New Roman"
    default_size = doc.default_style.font_size_pt or 12.0

    # Normal stilini belge varsayılanıyla eşitle
    normal_style = wdoc.styles["Normal"]
    normal_style.font.name = default_font
    normal_style.font.size = Pt(default_size)
    rPr = normal_style.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), default_font)

    # Sayfa yapısı
    section = wdoc.sections[0]
    pf = doc.page_format
    if pf.landscape:
        section.orientation = docx.enum.section.WD_ORIENT.LANDSCAPE
        section.page_width = Pt(max(pf.width_pt, pf.height_pt))
        section.page_height = Pt(min(pf.width_pt, pf.height_pt))
    else:
        section.orientation = docx.enum.section.WD_ORIENT.PORTRAIT
        section.page_width = Pt(pf.width_pt)
        section.page_height = Pt(pf.height_pt)

    section.left_margin = Pt(pf.margin_left_pt)
    section.right_margin = Pt(pf.margin_right_pt)
    section.top_margin = Pt(pf.margin_top_pt)
    section.bottom_margin = Pt(pf.margin_bottom_pt)
    section.header_distance = Pt(pf.header_offset_pt)
    section.footer_distance = Pt(pf.footer_offset_pt)

    # Üstbilgi / Altbilgi
    if doc.header_blocks:
        section.header.is_linked_to_previous = False
        _write_blocks(
            section.header,
            doc.header_blocks,
            default_font=default_font,
            default_size=default_size,
            content_width_pt=pf.content_width_pt,
            is_cell=True,
        )
    if doc.footer_blocks:
        section.footer.is_linked_to_previous = False
        _write_blocks(
            section.footer,
            doc.footer_blocks,
            default_font=default_font,
            default_size=default_size,
            content_width_pt=pf.content_width_pt,
            is_cell=True,
        )

    # Ana gövde
    _write_blocks(
        wdoc,
        doc.blocks,
        default_font=default_font,
        default_size=default_size,
        content_width_pt=pf.content_width_pt,
    )

    wdoc.save(str(output_path))
    return output_path
