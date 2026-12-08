"""UYAP .udf Okuyucu (UDF -> Ortak Belge Modeli).

Hem resmi UYAP Kelime İşlemci format_id 1.7/1.8 (ZIP + content.xml)
hem de doğrudan XML olarak kaydedilmiş UDF dosyalarını eksiksiz ayrıştırır.
Tüm stil mirasını (styles -> resolver -> paragraph -> content) çözer.
"""

from __future__ import annotations

import base64
import io
import zipfile
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from xml.etree import ElementTree as ET

from .model import (
    Alignment,
    BlockElement,
    BorderStyle,
    Document,
    InlineImage,
    ListInfo,
    ListType,
    PageBreak,
    PageFormat,
    Paragraph,
    RunStyle,
    Table,
    TableCell,
    TableRow,
    TextRun,
    VerticalAlign,
    java_color_to_hex,
)


def _attr_ci(elem: ET.Element, *names: str, default: Optional[str] = None) -> Optional[str]:
    """Büyük/küçük harf duyarsız XML öznitelik okuma."""
    if not elem.attrib:
        return default
    lower_map = {k.lower(): v for k, v in elem.attrib.items()}
    for name in names:
        v = lower_map.get(name.lower())
        if v is not None:
            return v
    return default


def _parse_bool(val: Optional[str]) -> Optional[bool]:
    if val is None:
        return None
    v = val.strip().lower()
    if v in ("true", "1", "yes"):
        return True
    if v in ("false", "0", "no"):
        return False
    return None


def _parse_float(val: Optional[str], default: Optional[float] = None) -> Optional[float]:
    if val is None or not val.strip():
        return default
    try:
        return float(val.strip().replace(",", "."))
    except ValueError:
        return default


def _parse_int(val: Optional[str], default: Optional[int] = None) -> Optional[int]:
    if val is None or not val.strip():
        return default
    try:
        return int(float(val.strip().replace(",", ".")))
    except ValueError:
        return default


def _parse_alignment(val: Optional[str]) -> Alignment:
    if val is None:
        return Alignment.LEFT
    s = val.strip().lower()
    mapping = {
        "0": Alignment.LEFT,
        "left": Alignment.LEFT,
        "1": Alignment.CENTER,
        "center": Alignment.CENTER,
        "2": Alignment.RIGHT,
        "right": Alignment.RIGHT,
        "3": Alignment.JUSTIFY,
        "justify": Alignment.JUSTIFY,
        "both": Alignment.JUSTIFY,
    }
    return mapping.get(s, Alignment.LEFT)


def _parse_line_spacing(val: Optional[str]) -> float:
    """UYAP LineSpacing değerini standart satır çarpanına çevirir.

    Java Swing / UYAP Editör'de LineSpacing 'ek boşluk' olarak saklanır:
      0.0  -> 1.0x (tek satır)
      0.15 -> 1.15x
      0.5  -> 1.5x
      1.0  -> 2.0x (çift satır)
    Bazı harici araçlar doğrudan çarpan (1.15, 1.5) yazar; her ikisini de
    tutarlı şekilde yorumlarız.
    """
    v = _parse_float(val)
    if v is None:
        return 1.15
    if v <= 0.0:
        return 1.0
    if v < 1.0:
        return round(1.0 + v, 2)
    if v == 1.0:
        # UYAP'ta 1.0 genelde çift satır ya da harici araçlarda tek satır olabilir;
        # standart UYAP şablonları tek satır için 0.0 veya hiç yazmama kullanır.
        return 1.5
    return min(round(v, 2), 3.0)


def _extract_run_style(elem: ET.Element) -> RunStyle:
    """Herhangi bir XML öğesinden (style, paragraph, content, field) karakter biçimi çıkarır."""
    color = java_color_to_hex(_attr_ci(elem, "foreground", "color", "fontColor"))
    bg = java_color_to_hex(_attr_ci(elem, "background", "highlight"))
    size = _parse_float(_attr_ci(elem, "size", "fontSize"))
    family = _attr_ci(elem, "family", "fontFamily", "font")

    # Java FontUIResource içinden fallback font/boyut çıkarma
    if not family:
        f_key = _attr_ci(elem, "FONT_ATTRIBUTE_KEY")
        if f_key and "family=" in f_key:
            try:
                part = f_key.split("family=", 1)[1]
                family = part.split(",", 1)[0].strip()
            except Exception:
                pass

    return RunStyle(
        font_family=family if family else None,
        font_size_pt=size,
        bold=_parse_bool(_attr_ci(elem, "bold")),
        italic=_parse_bool(_attr_ci(elem, "italic")),
        underline=_parse_bool(_attr_ci(elem, "underline")),
        strikethrough=_parse_bool(_attr_ci(elem, "strikethrough", "strike")),
        subscript=_parse_bool(_attr_ci(elem, "subscript")),
        superscript=_parse_bool(_attr_ci(elem, "superscript")),
        color_hex=color,
        highlight_hex=bg,
    )


def _detect_image_mime(data: bytes) -> str:
    if data.startswith(b"\x89PNG\r\n\x1a\n"):
        return "image/png"
    if data.startswith(b"\xff\xd8\xff"):
        return "image/jpeg"
    if data.startswith(b"GIF87a") or data.startswith(b"GIF89a"):
        return "image/gif"
    if data.startswith(b"BM"):
        return "image/bmp"
    return "image/png"


def _parse_tab_stops(val: Optional[str]) -> List[float]:
    if not val:
        return []
    stops: List[float] = []
    # Örn: "28.35:0:0,56.7:0:0" veya "28.35,56.7"
    for item in val.split(","):
        item = item.strip()
        if not item:
            continue
        first = item.split(":", 1)[0].strip()
        num = _parse_float(first)
        if num is not None and num > 0:
            stops.append(num)
    return stops


def read_udf(path: str | Path) -> Document:
    """Bir `.udf` dosyasını okuyup Ortak Belge Modeli (`Document`) döndürür."""
    path = Path(path)
    raw_bytes = path.read_bytes()
    return read_udf_bytes(raw_bytes, source_name=path.name)


def read_udf_bytes(raw_bytes: bytes, source_name: str = "") -> Document:
    """Bayt dizisinden UDF belgesi ayrıştırır."""
    has_signature = False
    metadata: Dict[str, str] = {}
    if source_name:
        metadata["source_file"] = source_name

    xml_bytes: Optional[bytes] = None
    if zipfile.is_zipfile(io.BytesIO(raw_bytes)):
        with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
            names = zf.namelist()
            for name in names:
                lname = name.lower()
                if lname == "content.xml" or lname.endswith("/content.xml"):
                    xml_bytes = zf.read(name)
                elif lname == "sign.sgn" or lname.endswith(".sgn") or "meta-inf" in lname:
                    has_signature = True
                elif lname == "documentproperties.xml":
                    try:
                        prop_root = ET.fromstring(zf.read(name))
                        for entry in prop_root.iter():
                            k = _attr_ci(entry, "key", "name")
                            v = _attr_ci(entry, "value") or (entry.text.strip() if entry.text else "")
                            if k and v:
                                metadata[k] = v
                    except Exception:
                        pass
            if xml_bytes is None:
                # Bazı UDF'lerde ilk xml dosyasını dene
                for name in names:
                    if name.lower().endswith(".xml"):
                        xml_bytes = zf.read(name)
                        break
    else:
        # ZIP değilse doğrudan XML olabilir
        xml_bytes = raw_bytes

    if not xml_bytes:
        raise ValueError("UDF dosyası içinde geçerli content.xml bulunamadı.")

    # UTF-8 BOM temizliği
    if xml_bytes.startswith(b"\xef\xbb\xbf"):
        xml_bytes = xml_bytes[3:]

    root = ET.fromstring(xml_bytes)
    return _parse_template_root(root, has_signature=has_signature, metadata=metadata)


def _parse_template_root(
    root: ET.Element,
    has_signature: bool = False,
    metadata: Optional[Dict[str, str]] = None,
) -> Document:
    doc = Document(has_signature=has_signature, metadata=metadata or {})

    fmt_id = _attr_ci(root, "format_id")
    if fmt_id:
        doc.metadata["udf_format_id"] = fmt_id

    # 1. Ham metin (CDATA)
    content_elem = root.find("content")
    full_text = content_elem.text if (content_elem is not None and content_elem.text is not None) else ""

    # 2. Sayfa ayarları (<properties><pageFormat .../>)
    props_elem = root.find("properties")
    if props_elem is not None:
        pf_elem = props_elem.find("pageFormat")
        if pf_elem is not None:
            doc.page_format = _parse_page_format(pf_elem)

    # 3. Stil tablosu (<styles>)
    styles_map: Dict[str, RunStyle] = {}
    styles_elem = root.find("styles")
    if styles_elem is not None:
        for st in styles_elem.findall("style"):
            name = _attr_ci(st, "name")
            if name:
                styles_map[name] = _extract_run_style(st)

    # Varsayılan belge stili (hvl-default > default > Times New Roman 12)
    base_default = RunStyle(
        font_family="Times New Roman",
        font_size_pt=12.0,
        bold=False,
        italic=False,
        underline=False,
        strikethrough=False,
    )
    if "default" in styles_map:
        st_def = styles_map["default"]
        # Java 'Dialog' fontunu genel belge fontu yapmayalım eğer hvl-default varsa
        if st_def.font_family == "Dialog" and "hvl-default" in styles_map:
            st_def = RunStyle(
                font_family=None,
                font_size_pt=st_def.font_size_pt,
                bold=st_def.bold,
                italic=st_def.italic,
                underline=st_def.underline,
                strikethrough=st_def.strikethrough,
                color_hex=st_def.color_hex,
            )
        base_default = st_def.merged_over(base_default)
    if "hvl-default" in styles_map:
        base_default = styles_map["hvl-default"].merged_over(base_default)

    doc.default_style = base_default

    # 4. Elementler (<elements>)
    elements_elem = root.find("elements")
    if elements_elem is not None:
        elements_resolver = _attr_ci(elements_elem, "resolver")
        root_style = _resolve_style(elements_resolver, styles_map, base_default)
        doc.blocks = _parse_block_children(
            elements_elem,
            full_text=full_text,
            styles_map=styles_map,
            inherited_style=root_style,
            doc=doc,
        )
    elif full_text:
        # <elements> yoksa düz metinden paragraflar oluştur
        for line in full_text.split("\n"):
            p = Paragraph(runs=[TextRun(text=line, style=base_default.resolved())])
            doc.blocks.append(p)

    return doc


def _resolve_style(
    resolver_name: Optional[str],
    styles_map: Dict[str, RunStyle],
    fallback: RunStyle,
) -> RunStyle:
    if resolver_name and resolver_name in styles_map:
        return styles_map[resolver_name].merged_over(fallback)
    return fallback


def _parse_page_format(pf_elem: ET.Element) -> PageFormat:
    pf = PageFormat()
    pf.margin_left_pt = _parse_float(_attr_ci(pf_elem, "leftMargin"), pf.margin_left_pt) or pf.margin_left_pt
    pf.margin_right_pt = _parse_float(_attr_ci(pf_elem, "rightMargin"), pf.margin_right_pt) or pf.margin_right_pt
    pf.margin_top_pt = _parse_float(_attr_ci(pf_elem, "topMargin"), pf.margin_top_pt) or pf.margin_top_pt
    pf.margin_bottom_pt = _parse_float(_attr_ci(pf_elem, "bottomMargin"), pf.margin_bottom_pt) or pf.margin_bottom_pt
    pf.header_offset_pt = _parse_float(_attr_ci(pf_elem, "headerFOffset"), pf.header_offset_pt) or pf.header_offset_pt
    pf.footer_offset_pt = _parse_float(_attr_ci(pf_elem, "footerFOffset"), pf.footer_offset_pt) or pf.footer_offset_pt
    orientation = _attr_ci(pf_elem, "paperOrientation", default="1")
    pf.landscape = orientation in ("0", "2", "landscape")
    media = _attr_ci(pf_elem, "mediaSizeName", default="1")
    pf.media_size_name = media or "1"
    # Standart UYAP mediaSizeName: 1 = A4, 2 = A5, 3 = Letter
    if pf.media_size_name == "2":
        pf.width_pt, pf.height_pt = 419.53, 595.28
    elif pf.media_size_name == "3":
        pf.width_pt, pf.height_pt = 612.0, 792.0
    return pf


def _parse_block_children(
    container: ET.Element,
    full_text: str,
    styles_map: Dict[str, RunStyle],
    inherited_style: RunStyle,
    doc: Document,
    allow_header_footer: bool = True,
) -> List[BlockElement]:
    blocks: List[BlockElement] = []
    for child in container:
        tag = child.tag.lower().split("}")[-1]
        if tag == "paragraph":
            blocks.append(_parse_paragraph(child, full_text, styles_map, inherited_style))
        elif tag == "table":
            blocks.append(_parse_table(child, full_text, styles_map, inherited_style, doc))
        elif tag in ("page-break", "pagebreak"):
            blocks.append(PageBreak())
        elif tag == "header" and allow_header_footer:
            doc.header_blocks.extend(
                _parse_block_children(child, full_text, styles_map, inherited_style, doc, allow_header_footer=False)
            )
        elif tag == "footer" and allow_header_footer:
            doc.footer_blocks.extend(
                _parse_block_children(child, full_text, styles_map, inherited_style, doc, allow_header_footer=False)
            )
    return blocks


def _parse_paragraph(
    p_elem: ET.Element,
    full_text: str,
    styles_map: Dict[str, RunStyle],
    inherited_style: RunStyle,
) -> Paragraph:
    resolver = _attr_ci(p_elem, "resolver")
    p_base_style = _resolve_style(resolver, styles_map, inherited_style)
    p_own_style = _extract_run_style(p_elem).merged_over(p_base_style)

    para = Paragraph(
        alignment=_parse_alignment(_attr_ci(p_elem, "Alignment", "alignment")),
        left_indent_pt=_parse_float(_attr_ci(p_elem, "LeftIndent"), 0.0) or 0.0,
        right_indent_pt=_parse_float(_attr_ci(p_elem, "RightIndent"), 0.0) or 0.0,
        first_line_indent_pt=_parse_float(_attr_ci(p_elem, "FirstLineIndent"), 0.0) or 0.0,
        line_spacing=_parse_line_spacing(_attr_ci(p_elem, "LineSpacing")),
        space_before_pt=_parse_float(_attr_ci(p_elem, "SpaceAbove"), 0.0) or 0.0,
        space_after_pt=_parse_float(_attr_ci(p_elem, "SpaceBelow"), 0.0) or 0.0,
        tab_stops_pt=_parse_tab_stops(_attr_ci(p_elem, "TabSet", "tabSet")),
        background_hex=java_color_to_hex(_attr_ci(p_elem, "background")),
        style_name=resolver,
    )

    # Liste tespiti (Bulleted / Numbered)
    is_bulleted = _parse_bool(_attr_ci(p_elem, "Bulleted"))
    is_numbered = _parse_bool(_attr_ci(p_elem, "Numbered"))
    if is_bulleted or is_numbered:
        level = _parse_int(_attr_ci(p_elem, "ListLevel"), 1) or 1
        para.list_info = ListInfo(
            list_type=ListType.NUMBERED if is_numbered else ListType.BULLET,
            level=max(0, level - 1),
            list_id=_parse_int(_attr_ci(p_elem, "ListId"), 1) or 1,
            bullet_type=_attr_ci(p_elem, "BulletType", default="BULLET_TYPE_ELLIPSE") or "BULLET_TYPE_ELLIPSE",
            number_type=_attr_ci(p_elem, "NumberType", default="NUMBER_TYPE_NUMBER_TRE") or "NUMBER_TYPE_NUMBER_TRE",
        )

    for child in p_elem:
        tag = child.tag.lower().split("}")[-1]
        c_resolver = _attr_ci(child, "resolver")
        c_base = _resolve_style(c_resolver, styles_map, p_own_style)
        c_style = _extract_run_style(child).merged_over(c_base).resolved(
            default_font=p_own_style.font_family or "Times New Roman",
            default_size=p_own_style.font_size_pt or 12.0,
        )

        if tag in ("content", "field"):
            text = _slice_element_text(child, full_text)
            # Paragraf sonu '\n' karakterini run sonundan temizle (paragraf kendisi zaten satır sonu)
            if text.endswith("\n"):
                text = text[:-1]
            if text:
                # Metin içinde \t veya \n varsa böl
                _append_text_with_controls(para, text, c_style)
        elif tag == "space":
            length = _parse_int(_attr_ci(child, "length"), 1) or 1
            text = _slice_element_text(child, full_text)
            if not text:
                text = " " * length
            if text.endswith("\n"):
                text = text[:-1]
            if text:
                para.runs.append(TextRun(text=text, style=c_style))
        elif tag == "tab":
            para.runs.append(TextRun(text="\t", style=c_style, is_tab=True))
        elif tag in ("page-number", "pagenumber"):
            para.runs.append(TextRun(text="1", style=c_style, is_page_number=True))
        elif tag == "image":
            img = _parse_image(child)
            if img is not None:
                para.runs.append(img)

    para.coalesce_runs()
    return para


def _slice_element_text(elem: ET.Element, full_text: str) -> str:
    start = _parse_int(_attr_ci(elem, "startOffset"))
    length = _parse_int(_attr_ci(elem, "length"))
    if start is not None and length is not None and full_text:
        end = start + length
        if 0 <= start <= len(full_text):
            return full_text[start:end]
    # Alternatif format: metin doğrudan etiketin içinde olabilir
    if elem.text:
        return elem.text
    return ""


def _append_text_with_controls(para: Paragraph, text: str, style: RunStyle) -> None:
    """Metin içindeki sekme (\t) ve yumuşak satır sonu (\n) karakterlerini ayrı run yapar."""
    buf: List[str] = []
    for ch in text:
        if ch == "\t":
            if buf:
                para.runs.append(TextRun(text="".join(buf), style=style))
                buf.clear()
            para.runs.append(TextRun(text="\t", style=style, is_tab=True))
        elif ch == "\n":
            if buf:
                para.runs.append(TextRun(text="".join(buf), style=style))
                buf.clear()
            para.runs.append(TextRun(text="\n", style=style, is_line_break=True))
        elif ch == "\r":
            continue
        else:
            buf.append(ch)
    if buf:
        para.runs.append(TextRun(text="".join(buf), style=style))


def _parse_image(img_elem: ET.Element) -> Optional[InlineImage]:
    b64 = _attr_ci(img_elem, "imageData", "data", "src")
    if not b64:
        return None
    try:
        data = base64.b64decode(b64)
    except Exception:
        return None
    w = _parse_float(_attr_ci(img_elem, "width"))
    h = _parse_float(_attr_ci(img_elem, "height"))
    return InlineImage(
        data=data,
        mime_type=_detect_image_mime(data),
        width_pt=w,
        height_pt=h,
        alt_text=_attr_ci(img_elem, "description", "alt", default="") or "",
    )


def _parse_table(
    t_elem: ET.Element,
    full_text: str,
    styles_map: Dict[str, RunStyle],
    inherited_style: RunStyle,
    doc: Document,
) -> Table:
    table = Table(
        table_name=_attr_ci(t_elem, "tableName", default="Sabit") or "Sabit",
    )

    # Kenarlık bilgisi
    border_attr = (_attr_ci(t_elem, "border", default="borderCell") or "borderCell").lower()
    if "none" in border_attr or border_attr == "0":
        table.border_style = BorderStyle.NONE
    else:
        bstyle = (_attr_ci(t_elem, "borderStyle", default="solid") or "solid").lower()
        if "dash" in bstyle:
            table.border_style = BorderStyle.DASHED
        elif "dot" in bstyle:
            table.border_style = BorderStyle.DOTTED
        elif "double" in bstyle:
            table.border_style = BorderStyle.DOUBLE
        else:
            table.border_style = BorderStyle.SOLID

    bcolor = java_color_to_hex(_attr_ci(t_elem, "borderColor"))
    if bcolor:
        table.border_color_hex = bcolor
    bw = _parse_float(_attr_ci(t_elem, "borderWidth"))
    if bw is not None and bw > 0:
        table.border_width_pt = bw

    # Sütun genişlikleri (columnSpans="220,220")
    col_spans_str = _attr_ci(t_elem, "columnSpans")
    if col_spans_str:
        widths = []
        for token in col_spans_str.split(","):
            val = _parse_float(token)
            if val is not None and val > 0:
                widths.append(val)
        table.column_widths_pt = widths

    # Satırlar ve hücreler
    for r_elem in t_elem:
        if r_elem.tag.lower().split("}")[-1] != "row":
            continue
        row = TableRow()
        row.height_pt = _parse_float(_attr_ci(r_elem, "height", "minHeight"))
        for c_elem in r_elem:
            if c_elem.tag.lower().split("}")[-1] != "cell":
                continue
            cell = TableCell(
                col_span=max(1, _parse_int(_attr_ci(c_elem, "colSpan", "colspan"), 1) or 1),
                row_span=max(1, _parse_int(_attr_ci(c_elem, "rowSpan", "rowspan"), 1) or 1),
                width_pt=_parse_float(_attr_ci(c_elem, "width")),
                background_hex=java_color_to_hex(_attr_ci(c_elem, "background", "backgroundColor")),
            )
            va = (_attr_ci(c_elem, "verticalAlignment", "vAlign", default="top") or "top").lower()
            if va in ("center", "middle", "1"):
                cell.vertical_align = VerticalAlign.CENTER
            elif va in ("bottom", "2"):
                cell.vertical_align = VerticalAlign.BOTTOM
            else:
                cell.vertical_align = VerticalAlign.TOP

            cell.blocks = _parse_block_children(
                c_elem,
                full_text=full_text,
                styles_map=styles_map,
                inherited_style=inherited_style,
                doc=doc,
                allow_header_footer=False,
            )
            if not cell.blocks:
                cell.blocks.append(Paragraph())
            row.cells.append(cell)
        if row.cells:
            table.rows.append(row)

    # Sütun genişlikleri belirtilmemişse sayfa genişliğine eşit böl
    col_count = table.column_count
    if not table.column_widths_pt and col_count > 0:
        w = round(doc.page_format.content_width_pt / col_count, 2)
        table.column_widths_pt = [w] * col_count

    return table
