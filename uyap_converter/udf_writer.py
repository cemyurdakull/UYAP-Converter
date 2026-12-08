"""UYAP .udf Yazıcı (Ortak Belge Modeli -> UYAP Kelime İşlemci uyumlu .udf).

UYAP format_id="1.8" kurallarına %100 uygun ZIP + content.xml üretir:
- Tüm metin tek bir CDATA bloğunda ardışık toplanır.
- Her paragraf, tablo hücresi, başlık ve altbilgi tam startOffset / length ile bağlanır.
- Kalın, italik, altı çizili, üstü çizili, alt/üst simge, font ailesi, punto, renk,
  vurgu rengi, hizalama, girinti, satır aralığı, madde/numaralı listeler, tablolar
  ve gömülü görseller birebir yazılır.
"""

from __future__ import annotations

import base64
import io
import zipfile
from pathlib import Path
from typing import List, Optional
from xml.sax.saxutils import escape as xml_escape

from .model import (
    Alignment,
    BlockElement,
    BorderStyle,
    Document,
    InlineImage,
    ListType,
    PageBreak,
    PageFormat,
    Paragraph,
    RunStyle,
    Table,
    TextRun,
    VerticalAlign,
    hex_to_java_color,
)


class _UdfTextBuffer:
    """Global CDATA metnini ve karakter ofsetlerini takip eder."""

    def __init__(self) -> None:
        self._parts: List[str] = []
        self._offset: int = 0

    def append(self, text: str) -> tuple[int, int]:
        # CDATA içinde ']]>' dizisi geçerse güvenli şekilde ayır
        safe = text.replace("\r\n", "\n").replace("\r", "\n")
        start = self._offset
        self._parts.append(safe)
        self._offset += len(safe)
        return start, len(safe)

    def build_cdata(self) -> str:
        raw = "".join(self._parts)
        if not raw:
            raw = "\n"
        # CDATA kırıcı güvenliği
        return raw.replace("]]>", "]]]]><![CDATA[>")


def _attr(name: str, value: Optional[str]) -> str:
    if value is None:
        return ""
    escaped = xml_escape(str(value), {'"': "&quot;"})
    return f' {name}="{escaped}"'


def _alignment_to_udf(align: Alignment) -> str:
    return {
        Alignment.LEFT: "0",
        Alignment.CENTER: "1",
        Alignment.RIGHT: "2",
        Alignment.JUSTIFY: "3",
    }.get(align, "0")


def _line_spacing_to_udf(multiplier: float) -> str:
    """Standart satır çarpanını (1.0, 1.15, 1.5, 2.0) UYAP ek-boşluk formatına çevirir."""
    if multiplier <= 1.02:
        return "0.0"
    extra = round(max(0.0, multiplier - 1.0), 2)
    return f"{extra:.2f}".rstrip("0").rstrip(".") or "0.0"


def _fmt_num(val: float) -> str:
    if abs(val) < 1e-6:
        return "0.0"
    return f"{val:.2f}".rstrip("0").rstrip(".") if "." in f"{val:.2f}" else f"{val:.1f}"


def _build_content_attrs(
    style: RunStyle,
    default_font: str,
    default_size: float,
    start: int,
    length: int,
) -> str:
    rs = style.resolved(default_font=default_font, default_size=default_size)
    parts = [
        _attr("resolver", "hvl-default"),
        _attr("startOffset", str(start)),
        _attr("length", str(length)),
        _attr("family", rs.font_family),
        _attr("size", str(int(rs.font_size_pt) if float(rs.font_size_pt).is_integer() else round(rs.font_size_pt, 1))),
    ]
    if rs.bold:
        parts.append(_attr("bold", "true"))
    if rs.italic:
        parts.append(_attr("italic", "true"))
    if rs.underline:
        parts.append(_attr("underline", "true"))
    if rs.strikethrough:
        parts.append(_attr("strikethrough", "true"))
    if rs.subscript:
        parts.append(_attr("subscript", "true"))
    if rs.superscript:
        parts.append(_attr("superscript", "true"))
    if rs.color_hex and rs.color_hex.upper() not in ("#000000", "#000"):
        jcol = hex_to_java_color(rs.color_hex)
        if jcol:
            parts.append(_attr("foreground", jcol))
    if rs.highlight_hex:
        jbg = hex_to_java_color(rs.highlight_hex)
        if jbg:
            parts.append(_attr("background", jbg))
    return "".join(parts)


def _render_paragraph(
    para: Paragraph,
    buf: _UdfTextBuffer,
    default_font: str,
    default_size: float,
    indent_prefix: str = "  ",
) -> str:
    para.coalesce_runs()

    p_attrs = [
        _attr("Alignment", _alignment_to_udf(para.alignment)),
        _attr("LeftIndent", _fmt_num(para.left_indent_pt)),
        _attr("RightIndent", _fmt_num(para.right_indent_pt)),
        _attr("FirstLineIndent", _fmt_num(para.first_line_indent_pt)),
        _attr("LineSpacing", _line_spacing_to_udf(para.line_spacing)),
        _attr("SpaceAbove", _fmt_num(para.space_before_pt)),
        _attr("SpaceBelow", _fmt_num(para.space_after_pt)),
        _attr("resolver", "hvl-default"),
    ]

    if para.tab_stops_pt:
        tab_str = ",".join(f"{t:.2f}:0:0" for t in para.tab_stops_pt)
        p_attrs.append(_attr("TabSet", tab_str))

    if para.background_hex:
        jbg = hex_to_java_color(para.background_hex)
        if jbg:
            p_attrs.append(_attr("background", jbg))

    if para.list_info and para.list_info.list_type != ListType.NONE:
        li = para.list_info
        if li.list_type == ListType.BULLET:
            p_attrs.append(_attr("Bulleted", "true"))
            p_attrs.append(_attr("BulletType", li.bullet_type))
        else:
            p_attrs.append(_attr("Numbered", "true"))
            p_attrs.append(_attr("NumberType", li.number_type))
        p_attrs.append(_attr("ListLevel", str(li.level + 1)))
        p_attrs.append(_attr("ListId", str(li.list_id)))

    child_lines: List[str] = []

    if not para.runs:
        # Boş paragraf için en azından \n içeren bir content düğümü
        start, length = buf.append("\n")
        attrs = _build_content_attrs(RunStyle(), default_font, default_size, start, length)
        child_lines.append(f"{indent_prefix}  <content{attrs} />")
    else:
        for idx, el in enumerate(para.runs):
            is_last = idx == len(para.runs) - 1
            if isinstance(el, InlineImage):
                start, length = buf.append(" ")
                b64 = base64.b64encode(el.data).decode("ascii")
                img_attrs = [
                    _attr("startOffset", str(start)),
                    _attr("length", str(length)),
                    _attr("imageData", b64),
                ]
                if el.width_pt:
                    img_attrs.append(_attr("width", _fmt_num(el.width_pt)))
                if el.height_pt:
                    img_attrs.append(_attr("height", _fmt_num(el.height_pt)))
                if el.alt_text:
                    img_attrs.append(_attr("description", el.alt_text))
                child_lines.append(f"{indent_prefix}  <image{''.join(img_attrs)} />")
                if is_last:
                    nl_start, nl_len = buf.append("\n")
                    nl_attrs = _build_content_attrs(RunStyle(), default_font, default_size, nl_start, nl_len)
                    child_lines.append(f"{indent_prefix}  <content{nl_attrs} />")
            elif isinstance(el, TextRun):
                if el.is_tab:
                    start, length = buf.append("\t")
                    t_attrs = _build_content_attrs(el.style, default_font, default_size, start, length)
                    child_lines.append(f"{indent_prefix}  <tab{t_attrs} />")
                    if is_last:
                        nl_start, nl_len = buf.append("\n")
                        nl_attrs = _build_content_attrs(el.style, default_font, default_size, nl_start, nl_len)
                        child_lines.append(f"{indent_prefix}  <content{nl_attrs} />")
                elif el.is_page_number:
                    start, length = buf.append(" ")
                    pn_attrs = _build_content_attrs(el.style, default_font, default_size, start, length)
                    child_lines.append(f"{indent_prefix}  <page-number{pn_attrs} />")
                    if is_last:
                        nl_start, nl_len = buf.append("\n")
                        nl_attrs = _build_content_attrs(el.style, default_font, default_size, nl_start, nl_len)
                        child_lines.append(f"{indent_prefix}  <content{nl_attrs} />")
                else:
                    text = "\n" if el.is_line_break else el.text
                    if is_last:
                        text = text + "\n"
                    if not text:
                        continue
                    start, length = buf.append(text)
                    c_attrs = _build_content_attrs(el.style, default_font, default_size, start, length)
                    child_lines.append(f"{indent_prefix}  <content{c_attrs} />")

    inner = "\n".join(child_lines)
    return f"{indent_prefix}<paragraph{''.join(p_attrs)}>\n{inner}\n{indent_prefix}</paragraph>"


def _render_table(
    table: Table,
    buf: _UdfTextBuffer,
    default_font: str,
    default_size: float,
    page_format: PageFormat,
    indent_prefix: str = "  ",
) -> str:
    col_count = max(1, table.column_count)
    if table.column_widths_pt and len(table.column_widths_pt) == col_count:
        widths = table.column_widths_pt
    else:
        w = round(page_format.content_width_pt / col_count, 2)
        widths = [w] * col_count

    border_name = "borderNone" if table.border_style == BorderStyle.NONE else "borderCell"
    t_attrs = [
        _attr("tableName", table.table_name or "Sabit"),
        _attr("columnCount", str(col_count)),
        _attr("columnSpans", ",".join(str(int(round(w))) for w in widths)),
        _attr("border", border_name),
        _attr("borderStyle", f"borderStyle-{table.border_style.value}"),
        _attr("borderColor", hex_to_java_color(table.border_color_hex) or "-16777216"),
        _attr("borderWidth", _fmt_num(table.border_width_pt)),
    ]

    row_xmls: List[str] = []
    for r_idx, row in enumerate(table.rows):
        r_attrs = [_attr("rowName", f"row{r_idx}"), _attr("rowType", "dataRow")]
        cell_xmls: List[str] = []
        for cell in row.cells:
            if cell.is_merged_continuation:
                continue
            c_attrs: List[str] = []
            if cell.col_span > 1:
                c_attrs.append(_attr("colSpan", str(cell.col_span)))
            if cell.row_span > 1:
                c_attrs.append(_attr("rowSpan", str(cell.row_span)))
            if cell.background_hex:
                jbg = hex_to_java_color(cell.background_hex)
                if jbg:
                    c_attrs.append(_attr("background", jbg))
            if cell.vertical_align != VerticalAlign.TOP:
                c_attrs.append(_attr("verticalAlignment", cell.vertical_align.value))

            cell_blocks = cell.blocks if cell.blocks else [Paragraph()]
            inner_blocks = _render_blocks(
                cell_blocks,
                buf=buf,
                default_font=default_font,
                default_size=default_size,
                page_format=page_format,
                indent_prefix=indent_prefix + "      ",
            )
            cell_xmls.append(f"{indent_prefix}    <cell{''.join(c_attrs)}>\n{inner_blocks}\n{indent_prefix}    </cell>")
        row_xmls.append(
            f"{indent_prefix}  <row{''.join(r_attrs)}>\n" + "\n".join(cell_xmls) + f"\n{indent_prefix}  </row>"
        )

    return f"{indent_prefix}<table{''.join(t_attrs)}>\n" + "\n".join(row_xmls) + f"\n{indent_prefix}</table>"


def _render_blocks(
    blocks: List[BlockElement],
    buf: _UdfTextBuffer,
    default_font: str,
    default_size: float,
    page_format: PageFormat,
    indent_prefix: str = "  ",
) -> str:
    rendered: List[str] = []
    for b in blocks:
        if isinstance(b, Paragraph):
            if b.page_break_before and rendered:
                rendered.append(f"{indent_prefix}<page-break />")
            rendered.append(_render_paragraph(b, buf, default_font, default_size, indent_prefix))
        elif isinstance(b, Table):
            rendered.append(_render_table(b, buf, default_font, default_size, page_format, indent_prefix))
        elif isinstance(b, PageBreak):
            rendered.append(f"{indent_prefix}<page-break />")
    if not rendered:
        rendered.append(_render_paragraph(Paragraph(), buf, default_font, default_size, indent_prefix))
    return "\n".join(rendered)


def build_udf_content_xml(doc: Document) -> str:
    """Document nesnesinden tam UYAP `content.xml` metni üretir."""
    buf = _UdfTextBuffer()
    default_font = doc.default_style.font_family or "Times New Roman"
    default_size = doc.default_style.font_size_pt or 12.0

    elements_body = _render_blocks(
        doc.blocks,
        buf=buf,
        default_font=default_font,
        default_size=default_size,
        page_format=doc.page_format,
        indent_prefix="  ",
    )

    extra_sections: List[str] = []
    if doc.header_blocks:
        hdr_xml = _render_blocks(
            doc.header_blocks,
            buf=buf,
            default_font=default_font,
            default_size=default_size,
            page_format=doc.page_format,
            indent_prefix="    ",
        )
        extra_sections.append(f"  <header>\n{hdr_xml}\n  </header>")
    if doc.footer_blocks:
        ftr_xml = _render_blocks(
            doc.footer_blocks,
            buf=buf,
            default_font=default_font,
            default_size=default_size,
            page_format=doc.page_format,
            indent_prefix="    ",
        )
        extra_sections.append(f"  <footer>\n{ftr_xml}\n  </footer>")

    pf = doc.page_format
    orientation = "0" if pf.landscape else "1"
    pf_xml = (
        f'<pageFormat mediaSizeName="{xml_escape(pf.media_size_name)}" '
        f'leftMargin="{pf.margin_left_pt:.4f}" '
        f'rightMargin="{pf.margin_right_pt:.4f}" '
        f'topMargin="{pf.margin_top_pt:.4f}" '
        f'bottomMargin="{pf.margin_bottom_pt:.4f}" '
        f'paperOrientation="{orientation}" '
        f'headerFOffset="{pf.header_offset_pt:.2f}" '
        f'footerFOffset="{pf.footer_offset_pt:.2f}" />'
    )

    size_int = int(default_size) if float(default_size).is_integer() else round(default_size, 1)
    styles_xml = (
        '  <style name="default" description="Geçerli" family="Dialog" size="12" '
        'bold="false" italic="false" '
        'FONT_ATTRIBUTE_KEY="javax.swing.plaf.FontUIResource[family=Dialog,name=Dialog,style=plain,size=12]" '
        'foreground="-16777216" />\n'
        f'  <style name="hvl-default" description="Gövde" '
        f'family="{xml_escape(default_font)}" size="{size_int}" '
        f'bold="false" italic="false" />'
    )

    cdata_text = buf.build_cdata()
    elements_all = elements_body
    if extra_sections:
        elements_all = elements_body + "\n" + "\n".join(extra_sections)

    return (
        '<?xml version="1.0" encoding="UTF-8" ?>\n'
        '<template format_id="1.8">\n'
        f"<content><![CDATA[{cdata_text}]]></content>\n"
        "<properties>\n"
        f"  {pf_xml}\n"
        "</properties>\n"
        '<elements resolver="hvl-default">\n'
        f"{elements_all}\n"
        "</elements>\n"
        "<styles>\n"
        f"{styles_xml}\n"
        "</styles>\n"
        "</template>\n"
    )


def write_udf(doc: Document, output_path: str | Path) -> Path:
    """Ortak Belge Modelini `.udf` (ZIP + content.xml) dosyası olarak yazar."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    xml_str = build_udf_content_xml(doc)
    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("content.xml", xml_str.encode("utf-8"))
    return output_path


def write_udf_bytes(doc: Document) -> bytes:
    """Ortak Belge Modelini bellekte `.udf` baytları olarak döndürür."""
    xml_str = build_udf_content_xml(doc)
    bio = io.BytesIO()
    with zipfile.ZipFile(bio, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("content.xml", xml_str.encode("utf-8"))
    return bio.getvalue()
