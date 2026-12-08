"""Word .docx Okuyucu (DOCX -> Ortak Belge Modeli).

OpenXML stil kalıtım zincirini (theme1.xml -> docDefaults -> Normal ->
ParagraphStyle -> RunStyle -> direct formatting) eksiksiz çözer.
Böylece Word'de yazılıp UDF'ye çevrilen belgelerde kalın, italik, altı çizili,
font ailesi, punto, renk, liste ve tablo yapısı kaybolmaz.
"""

from __future__ import annotations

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
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
V_NS = "urn:schemas-microsoft-com:vml"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

W = f"{{{W_NS}}}"
R = f"{{{R_NS}}}"
A = f"{{{A_NS}}}"
WP = f"{{{WP_NS}}}"
V = f"{{{V_NS}}}"

HIGHLIGHT_MAP: Dict[str, str] = {
    "yellow": "#FFFF00",
    "green": "#00FF00",
    "cyan": "#00FFFF",
    "magenta": "#FF00FF",
    "blue": "#0000FF",
    "red": "#FF0000",
    "darkblue": "#00008B",
    "darkcyan": "#008B8B",
    "darkgreen": "#006400",
    "darkmagenta": "#8B008B",
    "darkred": "#8B0000",
    "darkyellow": "#808000",
    "darkgray": "#A9A9A9",
    "lightgray": "#D3D3D3",
    "black": "#000000",
    "white": "#FFFFFF",
}


def _twips_to_pt(val: Optional[str], default: float = 0.0) -> float:
    if not val:
        return default
    try:
        return round(float(val) / 20.0, 2)
    except ValueError:
        return default


def _half_pt_to_pt(val: Optional[str]) -> Optional[float]:
    if not val:
        return None
    try:
        return round(float(val) / 2.0, 1)
    except ValueError:
        return None


def _emu_to_pt(val: Optional[str]) -> Optional[float]:
    if not val:
        return None
    try:
        return round(float(val) / 12700.0, 2)
    except ValueError:
        return None


def _toggle_val(elem: Optional[ET.Element]) -> Optional[bool]:
    """OpenXML toggle öğesi: <w:b/> -> True, <w:b w:val="0"/> -> False, yok -> None."""
    if elem is None:
        return None
    val = elem.attrib.get(f"{W}val")
    if val is None:
        return True
    v = val.strip().lower()
    if v in ("0", "false", "off", "none"):
        return False
    return True


def _normalize_hex(val: Optional[str]) -> Optional[str]:
    if not val:
        return None
    s = val.strip().lstrip("#").upper()
    if s in ("AUTO", "NONE", ""):
        return None
    if len(s) == 6:
        try:
            int(s, 16)
            return f"#{s}"
        except ValueError:
            return None
    return None


def _parse_theme_fonts(zf: zipfile.ZipFile) -> Tuple[str, str]:
    """theme1.xml içinden (major_font, minor_font) okur."""
    major, minor = "Calibri", "Calibri"
    for name in zf.namelist():
        if name.lower() == "word/theme/theme1.xml":
            try:
                root = ET.fromstring(zf.read(name))
                maj_el = root.find(f".//{A}majorFont/{A}latin")
                min_el = root.find(f".//{A}minorFont/{A}latin")
                if maj_el is not None and maj_el.attrib.get("typeface"):
                    major = maj_el.attrib["typeface"]
                if min_el is not None and min_el.attrib.get("typeface"):
                    minor = min_el.attrib["typeface"]
            except Exception:
                pass
            break
    return major, minor


def _extract_rpr_style(
    rpr: Optional[ET.Element],
    major_font: str,
    minor_font: str,
) -> RunStyle:
    if rpr is None:
        return RunStyle()

    font_family: Optional[str] = None
    rfonts = rpr.find(f"{W}rFonts")
    if rfonts is not None:
        font_family = (
            rfonts.attrib.get(f"{W}ascii")
            or rfonts.attrib.get(f"{W}hAnsi")
            or rfonts.attrib.get(f"{W}cs")
            or rfonts.attrib.get(f"{W}eastAsia")
        )
        if not font_family:
            theme = (
                rfonts.attrib.get(f"{W}asciiTheme")
                or rfonts.attrib.get(f"{W}hAnsiTheme")
            )
            if theme:
                font_family = major_font if "major" in theme.lower() else minor_font

    sz_el = rpr.find(f"{W}sz")
    sz_cs_el = rpr.find(f"{W}szCs")
    size_pt = _half_pt_to_pt(sz_el.attrib.get(f"{W}val")) if sz_el is not None else None
    if size_pt is None and sz_cs_el is not None:
        size_pt = _half_pt_to_pt(sz_cs_el.attrib.get(f"{W}val"))

    bold = _toggle_val(rpr.find(f"{W}b"))
    italic = _toggle_val(rpr.find(f"{W}i"))

    u_el = rpr.find(f"{W}u")
    underline: Optional[bool] = None
    if u_el is not None:
        u_val = (u_el.attrib.get(f"{W}val") or "single").lower()
        underline = u_val not in ("none", "0", "false")

    strike = _toggle_val(rpr.find(f"{W}strike"))
    if strike is None:
        strike = _toggle_val(rpr.find(f"{W}dstrike"))

    sub: Optional[bool] = None
    sup: Optional[bool] = None
    va_el = rpr.find(f"{W}vertAlign")
    if va_el is not None:
        va_val = (va_el.attrib.get(f"{W}val") or "").lower()
        if va_val == "subscript":
            sub, sup = True, False
        elif va_val == "superscript":
            sub, sup = False, True
        elif va_val == "baseline":
            sub, sup = False, False

    color_el = rpr.find(f"{W}color")
    color_hex = _normalize_hex(color_el.attrib.get(f"{W}val")) if color_el is not None else None

    highlight_hex: Optional[str] = None
    hl_el = rpr.find(f"{W}highlight")
    if hl_el is not None:
        hl_name = (hl_el.attrib.get(f"{W}val") or "").lower()
        highlight_hex = HIGHLIGHT_MAP.get(hl_name)
    if highlight_hex is None:
        shd_el = rpr.find(f"{W}shd")
        if shd_el is not None:
            highlight_hex = _normalize_hex(shd_el.attrib.get(f"{W}fill"))

    return RunStyle(
        font_family=font_family,
        font_size_pt=size_pt,
        bold=bold,
        italic=italic,
        underline=underline,
        strikethrough=strike,
        subscript=sub,
        superscript=sup,
        color_hex=color_hex,
        highlight_hex=highlight_hex,
    )


class _StyleRegistry:
    """Word styles.xml miras zinciri çözücü."""

    def __init__(self, zf: zipfile.ZipFile, major_font: str, minor_font: str) -> None:
        self.major_font = major_font
        self.minor_font = minor_font
        self.doc_default_run = RunStyle(font_family=minor_font, font_size_pt=11.0)
        self.doc_default_ppr: Optional[ET.Element] = None
        self.styles_raw: Dict[str, ET.Element] = {}
        self.default_para_style_id: Optional[str] = None
        self._run_cache: Dict[str, RunStyle] = {}

        if "word/styles.xml" in zf.namelist():
            try:
                root = ET.fromstring(zf.read("word/styles.xml"))
                rpr_def = root.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr")
                if rpr_def is not None:
                    self.doc_default_run = _extract_rpr_style(
                        rpr_def, major_font, minor_font
                    ).merged_over(self.doc_default_run)
                self.doc_default_ppr = root.find(f"{W}docDefaults/{W}pPrDefault/{W}pPr")

                for st in root.findall(f"{W}style"):
                    sid = st.attrib.get(f"{W}styleId")
                    if not sid:
                        continue
                    self.styles_raw[sid] = st
                    if st.attrib.get(f"{W}type") == "paragraph" and st.attrib.get(f"{W}default") in ("1", "true"):
                        self.default_para_style_id = sid
            except Exception:
                pass

    def resolve_run_style(self, style_id: Optional[str], visited: Optional[set] = None) -> RunStyle:
        if not style_id or style_id not in self.styles_raw:
            return self.doc_default_run
        if style_id in self._run_cache:
            return self._run_cache[style_id]
        visited = visited or set()
        if style_id in visited:
            return self.doc_default_run
        visited.add(style_id)

        st = self.styles_raw[style_id]
        based_el = st.find(f"{W}basedOn")
        base_id = based_el.attrib.get(f"{W}val") if based_el is not None else None
        base_style = self.resolve_run_style(base_id, visited) if base_id else self.doc_default_run
        own = _extract_rpr_style(st.find(f"{W}rPr"), self.major_font, self.minor_font)
        merged = own.merged_over(base_style)
        self._run_cache[style_id] = merged
        return merged

    def resolve_ppr_chain(self, style_id: Optional[str]) -> List[ET.Element]:
        """En temelden en özele doğru <w:pPr> zincirini döndürür."""
        chain: List[ET.Element] = []
        if self.doc_default_ppr is not None:
            chain.append(self.doc_default_ppr)

        order: List[str] = []
        cur = style_id or self.default_para_style_id
        seen = set()
        while cur and cur in self.styles_raw and cur not in seen:
            seen.add(cur)
            order.append(cur)
            based = self.styles_raw[cur].find(f"{W}basedOn")
            cur = based.attrib.get(f"{W}val") if based is not None else None

        for sid in reversed(order):
            ppr = self.styles_raw[sid].find(f"{W}pPr")
            if ppr is not None:
                chain.append(ppr)
        return chain

    def heading_level(self, style_id: Optional[str]) -> Optional[int]:
        if not style_id:
            return None
        cur = style_id
        seen = set()
        while cur and cur in self.styles_raw and cur not in seen:
            seen.add(cur)
            st = self.styles_raw[cur]
            name_el = st.find(f"{W}name")
            name = (name_el.attrib.get(f"{W}val") if name_el is not None else cur).lower()
            for lvl in range(1, 7):
                if name in (f"heading {lvl}", f"heading{lvl}", f"başlık {lvl}", f"baslik {lvl}"):
                    return lvl
            # outlineLvl kontrolü
            ol = st.find(f"{W}pPr/{W}outlineLvl")
            if ol is not None:
                try:
                    val = int(ol.attrib.get(f"{W}val", "9"))
                    if 0 <= val <= 5:
                        return val + 1
                except ValueError:
                    pass
            based = st.find(f"{W}basedOn")
            cur = based.attrib.get(f"{W}val") if based is not None else None
        return None


class _NumberingRegistry:
    """word/numbering.xml liste türlerini çözer."""

    def __init__(self, zf: zipfile.ZipFile) -> None:
        self.num_to_abstract: Dict[str, str] = {}
        self.abstract_levels: Dict[Tuple[str, int], Tuple[ListType, int]] = {}
        if "word/numbering.xml" not in zf.namelist():
            return
        try:
            root = ET.fromstring(zf.read("word/numbering.xml"))
            for abs_num in root.findall(f"{W}abstractNum"):
                aid = abs_num.attrib.get(f"{W}abstractNumId")
                if not aid:
                    continue
                for lvl in abs_num.findall(f"{W}lvl"):
                    try:
                        ilvl = int(lvl.attrib.get(f"{W}ilvl", "0"))
                    except ValueError:
                        ilvl = 0
                    fmt_el = lvl.find(f"{W}numFmt")
                    fmt = (fmt_el.attrib.get(f"{W}val") if fmt_el is not None else "bullet").lower()
                    start_el = lvl.find(f"{W}start")
                    try:
                        start_val = int(start_el.attrib.get(f"{W}val", "1")) if start_el is not None else 1
                    except ValueError:
                        start_val = 1
                    if fmt == "none":
                        lt = ListType.NONE
                    elif fmt == "bullet":
                        lt = ListType.BULLET
                    else:
                        lt = ListType.NUMBERED
                    self.abstract_levels[(aid, ilvl)] = (lt, start_val)

            for num in root.findall(f"{W}num"):
                nid = num.attrib.get(f"{W}numId")
                aid_el = num.find(f"{W}abstractNumId")
                if nid and aid_el is not None:
                    aid = aid_el.attrib.get(f"{W}val")
                    if aid:
                        self.num_to_abstract[nid] = aid
        except Exception:
            pass

    def resolve(self, num_id: str, ilvl: int) -> Optional[ListInfo]:
        aid = self.num_to_abstract.get(num_id)
        if not aid:
            return None
        lt, start_val = self.abstract_levels.get((aid, ilvl), (ListType.BULLET, 1))
        if lt == ListType.NONE:
            return None
        try:
            lid = int(num_id)
        except ValueError:
            lid = 1
        return ListInfo(
            list_type=lt,
            level=max(0, ilvl),
            list_id=lid,
            start_value=start_val,
        )


def _read_rels(zf: zipfile.ZipFile, rels_path: str) -> Dict[str, str]:
    rels: Dict[str, str] = {}
    if rels_path not in zf.namelist():
        return rels
    try:
        root = ET.fromstring(zf.read(rels_path))
        for rel in root.findall(f"{{{REL_NS}}}Relationship"):
            rid = rel.attrib.get("Id")
            target = rel.attrib.get("Target")
            if rid and target:
                rels[rid] = target
    except Exception:
        pass
    return rels


def _detect_mime(target: str, data: bytes) -> str:
    low = target.lower()
    if low.endswith(".jpg") or low.endswith(".jpeg") or data.startswith(b"\xff\xd8\xff"):
        return "image/jpeg"
    if low.endswith(".gif") or data.startswith(b"GIF"):
        return "image/gif"
    if low.endswith(".bmp") or data.startswith(b"BM"):
        return "image/bmp"
    return "image/png"


def read_docx(path: str | Path) -> Document:
    """Bir `.docx` dosyasını okuyup Ortak Belge Modeli (`Document`) döndürür."""
    path = Path(path)
    return read_docx_bytes(path.read_bytes(), source_name=path.name)


def read_docx_bytes(raw_bytes: bytes, source_name: str = "") -> Document:
    with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
        if "word/document.xml" not in zf.namelist():
            raise ValueError("Geçerli bir .docx dosyası değil (word/document.xml bulunamadı).")

        major_font, minor_font = _parse_theme_fonts(zf)
        styles = _StyleRegistry(zf, major_font, minor_font)
        numbering = _NumberingRegistry(zf)
        doc_rels = _read_rels(zf, "word/_rels/document.xml.rels")

        doc = Document(metadata={"source_file": source_name} if source_name else {})

        # Normal stilinden belge varsayılan stilini belirle
        normal_id = styles.default_para_style_id or ("Normal" if "Normal" in styles.styles_raw else None)
        doc.default_style = styles.resolve_run_style(normal_id).resolved(
            default_font=minor_font or "Times New Roman",
            default_size=12.0,
        )

        root = ET.fromstring(zf.read("word/document.xml"))
        body = root.find(f"{W}body")
        if body is None:
            return doc

        # Sayfa yapısı ve header/footer ilişkileri
        sect_pr = body.find(f"{W}sectPr")
        if sect_pr is not None:
            doc.page_format = _parse_sect_pr(sect_pr)
            _load_headers_footers(zf, sect_pr, doc_rels, styles, numbering, doc)

        doc.blocks = _parse_container(body, zf, doc_rels, styles, numbering, doc)
        return doc


def _parse_sect_pr(sect_pr: ET.Element) -> PageFormat:
    pf = PageFormat()
    pg_sz = sect_pr.find(f"{W}pgSz")
    if pg_sz is not None:
        w = _twips_to_pt(pg_sz.attrib.get(f"{W}w"), pf.width_pt)
        h = _twips_to_pt(pg_sz.attrib.get(f"{W}h"), pf.height_pt)
        orient = (pg_sz.attrib.get(f"{W}orient") or "").lower()
        if orient == "landscape" or w > h:
            pf.landscape = True
            pf.width_pt = min(w, h)
            pf.height_pt = max(w, h)
        else:
            pf.width_pt = w
            pf.height_pt = h

    pg_mar = sect_pr.find(f"{W}pgMar")
    if pg_mar is not None:
        pf.margin_left_pt = _twips_to_pt(pg_mar.attrib.get(f"{W}left"), pf.margin_left_pt)
        pf.margin_right_pt = _twips_to_pt(pg_mar.attrib.get(f"{W}right"), pf.margin_right_pt)
        pf.margin_top_pt = _twips_to_pt(pg_mar.attrib.get(f"{W}top"), pf.margin_top_pt)
        pf.margin_bottom_pt = _twips_to_pt(pg_mar.attrib.get(f"{W}bottom"), pf.margin_bottom_pt)
        hdr = _twips_to_pt(pg_mar.attrib.get(f"{W}header"), pf.header_offset_pt)
        ftr = _twips_to_pt(pg_mar.attrib.get(f"{W}footer"), pf.footer_offset_pt)
        if hdr > 0:
            pf.header_offset_pt = hdr
        if ftr > 0:
            pf.footer_offset_pt = ftr

    return pf


def _load_headers_footers(
    zf: zipfile.ZipFile,
    sect_pr: ET.Element,
    doc_rels: Dict[str, str],
    styles: _StyleRegistry,
    numbering: _NumberingRegistry,
    doc: Document,
) -> None:
    for ref_tag, target_list in ((f"{W}headerReference", doc.header_blocks), (f"{W}footerReference", doc.footer_blocks)):
        chosen_rid: Optional[str] = None
        for ref in sect_pr.findall(ref_tag):
            rtype = (ref.attrib.get(f"{W}type") or "default").lower()
            rid = ref.attrib.get(f"{R}id")
            if rtype == "default" and rid:
                chosen_rid = rid
                break
            if chosen_rid is None and rid:
                chosen_rid = rid
        if not chosen_rid or chosen_rid not in doc_rels:
            continue
        target = doc_rels[chosen_rid].lstrip("/")
        if not target.startswith("word/"):
            target = f"word/{target}"
        if target not in zf.namelist():
            continue
        part_name = Path(target).name
        part_rels = _read_rels(zf, f"word/_rels/{part_name}.rels")
        try:
            hf_root = ET.fromstring(zf.read(target))
            blocks = _parse_container(hf_root, zf, part_rels, styles, numbering, doc)
            # Tamamen boş tek paragraflık header/footer'ı atla
            if any(
                (isinstance(b, Paragraph) and (b.plain_text().strip() or any(isinstance(r, InlineImage) or getattr(r, "is_page_number", False) for r in b.runs)))
                or isinstance(b, Table)
                for b in blocks
            ):
                target_list.extend(blocks)
        except Exception:
            pass


def _parse_container(
    container: ET.Element,
    zf: zipfile.ZipFile,
    rels: Dict[str, str],
    styles: _StyleRegistry,
    numbering: _NumberingRegistry,
    doc: Document,
) -> List[BlockElement]:
    blocks: List[BlockElement] = []
    for child in container:
        if child.tag == f"{W}p":
            para, has_trailing_page_break = _parse_paragraph(child, zf, rels, styles, numbering, doc)
            blocks.append(para)
            if has_trailing_page_break:
                blocks.append(PageBreak())
        elif child.tag == f"{W}tbl":
            blocks.append(_parse_table(child, zf, rels, styles, numbering, doc))
        elif child.tag == f"{W}sdt":
            sdt_content = child.find(f"{W}sdtContent")
            if sdt_content is not None:
                blocks.extend(_parse_container(sdt_content, zf, rels, styles, numbering, doc))
    return blocks


def _apply_ppr(ppr: ET.Element, para: Paragraph, numbering: _NumberingRegistry) -> None:
    jc = ppr.find(f"{W}jc")
    if jc is not None:
        val = (jc.attrib.get(f"{W}val") or "").lower()
        if val in ("center",):
            para.alignment = Alignment.CENTER
        elif val in ("right", "end"):
            para.alignment = Alignment.RIGHT
        elif val in ("both", "distribute", "justify"):
            para.alignment = Alignment.JUSTIFY
        elif val in ("left", "start"):
            para.alignment = Alignment.LEFT

    ind = ppr.find(f"{W}ind")
    if ind is not None:
        left_val = ind.attrib.get(f"{W}left") or ind.attrib.get(f"{W}start")
        right_val = ind.attrib.get(f"{W}right") or ind.attrib.get(f"{W}end")
        first_val = ind.attrib.get(f"{W}firstLine")
        hanging_val = ind.attrib.get(f"{W}hanging")
        if left_val is not None:
            para.left_indent_pt = _twips_to_pt(left_val, para.left_indent_pt)
        if right_val is not None:
            para.right_indent_pt = _twips_to_pt(right_val, para.right_indent_pt)
        if first_val is not None:
            para.first_line_indent_pt = _twips_to_pt(first_val, 0.0)
        elif hanging_val is not None:
            para.first_line_indent_pt = -_twips_to_pt(hanging_val, 0.0)

    spacing = ppr.find(f"{W}spacing")
    if spacing is not None:
        before = spacing.attrib.get(f"{W}before")
        after = spacing.attrib.get(f"{W}after")
        line = spacing.attrib.get(f"{W}line")
        line_rule = (spacing.attrib.get(f"{W}lineRule") or "auto").lower()
        if before is not None:
            para.space_before_pt = _twips_to_pt(before, para.space_before_pt)
        if after is not None:
            para.space_after_pt = _twips_to_pt(after, para.space_after_pt)
        if line is not None:
            try:
                line_num = float(line)
                if line_rule == "auto":
                    # OpenXML'de 240 = 1.0 satır
                    para.line_spacing = max(0.8, min(round(line_num / 240.0, 2), 3.0))
                else:
                    # Exact veya AtLeast (twips -> 12pt baz alınarak oran)
                    pt_val = line_num / 20.0
                    para.line_spacing = max(1.0, min(round(pt_val / 12.0, 2), 3.0))
            except ValueError:
                pass

    if ppr.find(f"{W}pageBreakBefore") is not None:
        if _toggle_val(ppr.find(f"{W}pageBreakBefore")) is not False:
            para.page_break_before = True

    if ppr.find(f"{W}keepNext") is not None:
        if _toggle_val(ppr.find(f"{W}keepNext")) is not False:
            para.keep_with_next = True

    shd = ppr.find(f"{W}shd")
    if shd is not None:
        bg = _normalize_hex(shd.attrib.get(f"{W}fill"))
        if bg:
            para.background_hex = bg

    tabs = ppr.find(f"{W}tabs")
    if tabs is not None:
        stops = []
        for t in tabs.findall(f"{W}tab"):
            if (t.attrib.get(f"{W}val") or "").lower() != "clear":
                pos = _twips_to_pt(t.attrib.get(f"{W}pos"), 0.0)
                if pos > 0:
                    stops.append(pos)
        if stops:
            para.tab_stops_pt = stops

    num_pr = ppr.find(f"{W}numPr")
    if num_pr is not None:
        num_id_el = num_pr.find(f"{W}numId")
        ilvl_el = num_pr.find(f"{W}ilvl")
        if num_id_el is not None:
            nid = num_id_el.attrib.get(f"{W}val", "0")
            if nid == "0":
                para.list_info = None
            else:
                try:
                    ilvl = int(ilvl_el.attrib.get(f"{W}val", "0")) if ilvl_el is not None else 0
                except ValueError:
                    ilvl = 0
                resolved_list = numbering.resolve(nid, ilvl)
                if resolved_list:
                    para.list_info = resolved_list


def _parse_paragraph(
    p_elem: ET.Element,
    zf: zipfile.ZipFile,
    rels: Dict[str, str],
    styles: _StyleRegistry,
    numbering: _NumberingRegistry,
    doc: Document,
) -> Tuple[Paragraph, bool]:
    ppr = p_elem.find(f"{W}pPr")
    style_id: Optional[str] = None
    if ppr is not None:
        ps = ppr.find(f"{W}pStyle")
        if ps is not None:
            style_id = ps.attrib.get(f"{W}val")

    para = Paragraph(
        style_name=style_id,
        heading_level=styles.heading_level(style_id),
    )

    # Stil zincirindeki tüm pPr ayarlarını sırayla uygula
    for inherited_ppr in styles.resolve_ppr_chain(style_id):
        _apply_ppr(inherited_ppr, para, numbering)
    if ppr is not None:
        _apply_ppr(ppr, para, numbering)

    # Paragraf düzeyinde baz run stili (Normal/Style -> pPr/rPr)
    para_run_base = styles.resolve_run_style(style_id or styles.default_para_style_id)
    if ppr is not None and ppr.find(f"{W}rPr") is not None:
        para_run_base = _extract_rpr_style(
            ppr.find(f"{W}rPr"), styles.major_font, styles.minor_font
        ).merged_over(para_run_base)

    has_trailing_page_break = False

    def _process_run(r_elem: ET.Element, in_hyperlink: bool = False) -> None:
        nonlocal has_trailing_page_break
        rpr = r_elem.find(f"{W}rPr")
        r_style_base = para_run_base
        if rpr is not None:
            rs_el = rpr.find(f"{W}rStyle")
            if rs_el is not None:
                rs_id = rs_el.attrib.get(f"{W}val")
                r_style_base = styles.resolve_run_style(rs_id).merged_over(para_run_base)
        eff_style = _extract_rpr_style(
            rpr, styles.major_font, styles.minor_font
        ).merged_over(r_style_base).resolved(
            default_font=doc.default_style.font_family or "Times New Roman",
            default_size=doc.default_style.font_size_pt or 12.0,
        )
        if in_hyperlink and eff_style.underline is False:
            eff_style.underline = True

        for sub in r_elem:
            if sub.tag == f"{W}t":
                if sub.text:
                    para.runs.append(TextRun(text=sub.text, style=eff_style))
            elif sub.tag == f"{W}tab":
                para.runs.append(TextRun(text="\t", style=eff_style, is_tab=True))
            elif sub.tag == f"{W}br":
                btype = (sub.attrib.get(f"{W}type") or "").lower()
                if btype == "page":
                    has_trailing_page_break = True
                else:
                    para.runs.append(TextRun(text="\n", style=eff_style, is_line_break=True))
            elif sub.tag == f"{W}cr":
                para.runs.append(TextRun(text="\n", style=eff_style, is_line_break=True))
            elif sub.tag == f"{W}instrText":
                if sub.text and "PAGE" in sub.text.upper() and "NUMPAGES" not in sub.text.upper():
                    para.runs.append(TextRun(text="1", style=eff_style, is_page_number=True))
            elif sub.tag == f"{W}drawing" or sub.tag == f"{W}pict":
                img = _extract_inline_image(sub, zf, rels)
                if img is not None:
                    para.runs.append(img)

    for child in p_elem:
        if child.tag == f"{W}r":
            _process_run(child)
        elif child.tag == f"{W}hyperlink":
            for r_child in child.findall(f"{W}r"):
                _process_run(r_child, in_hyperlink=True)
        elif child.tag == f"{W}fldSimple":
            instr = (child.attrib.get(f"{W}instr") or "").upper()
            if "PAGE" in instr and "NUMPAGES" not in instr:
                para.runs.append(TextRun(text="1", style=para_run_base.resolved(), is_page_number=True))
            else:
                for r_child in child.findall(f"{W}r"):
                    _process_run(r_child)
        elif child.tag == f"{W}ins":
            for r_child in child.findall(f"{W}r"):
                _process_run(r_child)

    para.coalesce_runs()
    return para, has_trailing_page_break


def _extract_inline_image(
    elem: ET.Element,
    zf: zipfile.ZipFile,
    rels: Dict[str, str],
) -> Optional[InlineImage]:
    rid: Optional[str] = None
    blip = elem.find(f".//{A}blip")
    if blip is not None:
        rid = blip.attrib.get(f"{R}embed")
    if not rid:
        imagedata = elem.find(f".//{V}imagedata")
        if imagedata is not None:
            rid = imagedata.attrib.get(f"{R}id")
    if not rid or rid not in rels:
        return None

    target = rels[rid].lstrip("/")
    if not target.startswith("word/"):
        target = f"word/{target}"
    if target not in zf.namelist():
        return None

    data = zf.read(target)
    width_pt: Optional[float] = None
    height_pt: Optional[float] = None
    extent = elem.find(f".//{WP}extent")
    if extent is not None:
        width_pt = _emu_to_pt(extent.attrib.get("cx"))
        height_pt = _emu_to_pt(extent.attrib.get("cy"))

    return InlineImage(
        data=data,
        mime_type=_detect_mime(target, data),
        width_pt=width_pt,
        height_pt=height_pt,
    )


def _parse_table(
    tbl_elem: ET.Element,
    zf: zipfile.ZipFile,
    rels: Dict[str, str],
    styles: _StyleRegistry,
    numbering: _NumberingRegistry,
    doc: Document,
) -> Table:
    table = Table()

    # Sütun genişlikleri (tblGrid)
    tbl_grid = tbl_elem.find(f"{W}tblGrid")
    if tbl_grid is not None:
        for gc in tbl_grid.findall(f"{W}gridCol"):
            w = _twips_to_pt(gc.attrib.get(f"{W}w"), 0.0)
            if w > 0:
                table.column_widths_pt.append(w)

    # Tablo kenarlıkları
    tbl_pr = tbl_elem.find(f"{W}tblPr")
    if tbl_pr is not None:
        borders = tbl_pr.find(f"{W}tblBorders")
        if borders is not None:
            vals = []
            for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
                s_el = borders.find(f"{W}{side}")
                if s_el is not None:
                    v = (s_el.attrib.get(f"{W}val") or "").lower()
                    vals.append(v)
                    c = _normalize_hex(s_el.attrib.get(f"{W}color"))
                    if c:
                        table.border_color_hex = c
            if vals and all(v in ("none", "nil") for v in vals):
                table.border_style = BorderStyle.NONE
            elif any("dash" in v for v in vals):
                table.border_style = BorderStyle.DASHED
            elif any("dot" in v for v in vals):
                table.border_style = BorderStyle.DOTTED
            elif any("double" in v for v in vals):
                table.border_style = BorderStyle.DOUBLE

    # Satırlar & hücreler + vMerge (row_span) takibi
    # active_vmerge[grid_col_idx] = TableCell (başlangıç hücresi)
    active_vmerge: Dict[int, TableCell] = {}

    for tr in tbl_elem.findall(f"{W}tr"):
        row = TableRow()
        tr_pr = tr.find(f"{W}trPr")
        if tr_pr is not None:
            if tr_pr.find(f"{W}tblHeader") is not None:
                row.is_header = True
            tr_h = tr_pr.find(f"{W}trHeight")
            if tr_h is not None:
                row.height_pt = _twips_to_pt(tr_h.attrib.get(f"{W}val"), 0.0) or None

        grid_col = 0
        for tc in tr.findall(f"{W}tc"):
            tc_pr = tc.find(f"{W}tcPr")
            col_span = 1
            width_pt: Optional[float] = None
            bg_hex: Optional[str] = None
            v_align = VerticalAlign.TOP
            vmerge_state: Optional[str] = None  # "restart" | "continue"

            if tc_pr is not None:
                gs = tc_pr.find(f"{W}gridSpan")
                if gs is not None:
                    try:
                        col_span = max(1, int(gs.attrib.get(f"{W}val", "1")))
                    except ValueError:
                        col_span = 1

                tc_w = tc_pr.find(f"{W}tcW")
                if tc_w is not None and (tc_w.attrib.get(f"{W}type") or "dxa").lower() == "dxa":
                    width_pt = _twips_to_pt(tc_w.attrib.get(f"{W}w"), 0.0) or None

                shd = tc_pr.find(f"{W}shd")
                if shd is not None:
                    bg_hex = _normalize_hex(shd.attrib.get(f"{W}fill"))

                va = tc_pr.find(f"{W}vAlign")
                if va is not None:
                    v_str = (va.attrib.get(f"{W}val") or "top").lower()
                    if v_str == "center":
                        v_align = VerticalAlign.CENTER
                    elif v_str == "bottom":
                        v_align = VerticalAlign.BOTTOM

                vm = tc_pr.find(f"{W}vMerge")
                if vm is not None:
                    vm_val = (vm.attrib.get(f"{W}val") or "continue").lower()
                    vmerge_state = "restart" if vm_val == "restart" else "continue"

            if vmerge_state == "continue" and grid_col in active_vmerge:
                active_vmerge[grid_col].row_span += 1
                cont_cell = TableCell(
                    col_span=col_span,
                    is_merged_continuation=True,
                )
                row.cells.append(cont_cell)
            else:
                cell_blocks = _parse_container(tc, zf, rels, styles, numbering, doc)
                if not cell_blocks:
                    cell_blocks = [Paragraph()]
                cell = TableCell(
                    blocks=cell_blocks,
                    col_span=col_span,
                    row_span=1,
                    width_pt=width_pt,
                    background_hex=bg_hex,
                    vertical_align=v_align,
                )
                row.cells.append(cell)
                if vmerge_state == "restart":
                    for k in range(grid_col, grid_col + col_span):
                        active_vmerge[k] = cell
                else:
                    for k in range(grid_col, grid_col + col_span):
                        active_vmerge.pop(k, None)

            grid_col += col_span

        if row.cells:
            table.rows.append(row)

    if not table.column_widths_pt and table.column_count > 0:
        w = round(doc.page_format.content_width_pt / table.column_count, 2)
        table.column_widths_pt = [w] * table.column_count

    return table
