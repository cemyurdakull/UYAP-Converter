"""PDF (.pdf) Okuyucu (PDF -> Ortak Belge Modeli).

PyMuPDF (fitz) kullanarak PDF belgelerinden yüksek sadakatli yapı ve biçim çıkarır:
- Sayfa boyutları, yönelim ve kenar boşlukları
- Her karakter aralığının (span) font ailesi, punto boyutu, kalın, italik,
  üst simge ve yazı rengi
- Vektör çizim geometrisinden (page.get_drawings) altı çizili ve üstü çizili tespiti
- Koordinat tabanlı hizalama (sol, orta, sağ, iki yana yaslı) ve girinti tespiti
- Madde işaretli ve numaralı liste tespiti
- PyMuPDF tablo motoru (page.find_tables) ile biçimli tablo çıkarımı
- Gömülü görseller ve taranmış (metinsiz) PDF'ler için güvenli fallback
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Dict, List, Optional, Tuple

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

BULLET_PREFIX_RE = re.compile(r"^([•●▪◦‣⁃\-–—\*])\s+(.*)$")
NUMBER_PREFIX_RE = re.compile(r"^(\d+)[.)]\s+(.*)$")


def _normalize_pdf_font(raw_font: str) -> Tuple[str, bool, bool]:
    """PDF gömülü font adını temiz font ailesine çevirir; (family, is_bold, is_italic)."""
    name = (raw_font or "").strip()
    # Alt küme öneki temizliği: "ABCDEF+TimesNewRomanPS-BoldMT" -> "TimesNewRomanPS-BoldMT"
    if "+" in name and len(name.split("+", 1)[0]) == 6:
        name = name.split("+", 1)[1]

    low = name.lower()
    is_bold = any(k in low for k in ("bold", "black", "heavy", "demi", "semibold", "medi", "bd"))
    is_italic = any(k in low for k in ("italic", "oblique", "slant", "ital"))

    if "times" in low:
        family = "Times New Roman"
    elif "arial" in low or "helvetica" in low:
        family = "Arial"
    elif "calibri" in low:
        family = "Calibri"
    elif "cambria" in low:
        family = "Cambria"
    elif "georgia" in low:
        family = "Georgia"
    elif "verdana" in low:
        family = "Verdana"
    elif "tahoma" in low:
        family = "Tahoma"
    elif "segoe" in low:
        family = "Segoe UI"
    elif "courier" in low or "consolas" in low or "mono" in low:
        family = "Courier New"
    elif "garamond" in low:
        family = "Garamond"
    else:
        # Son ekleri temizle (-BoldMT, -Italic, ,Bold vb.)
        cleaned = re.split(r"[-,_]", name)[0].strip()
        family = cleaned or "Times New Roman"

    return family, is_bold, is_italic


def _int_color_to_hex(color_val: Optional[int]) -> Optional[str]:
    if color_val is None:
        return None
    r = (color_val >> 16) & 0xFF
    g = (color_val >> 8) & 0xFF
    b = color_val & 0xFF
    if r == 0 and g == 0 and b == 0:
        return None
    return f"#{r:02X}{g:02X}{b:02X}"


def _extract_horizontal_lines(page) -> List[Tuple[float, float, float]]:
    """Sayfadaki yatay ince çizgileri [(x0, x1, y_mid), ...] olarak çıkarır (altı/üstü çizili için)."""
    h_lines: List[Tuple[float, float, float]] = []
    try:
        drawings = page.get_drawings()
    except Exception:
        return h_lines

    for d in drawings:
        rect = d.get("rect")
        if rect is not None:
            w = rect.x1 - rect.x0
            h = rect.y1 - rect.y0
            if w >= 8.0 and h <= 2.5:
                h_lines.append((rect.x0, rect.x1, (rect.y0 + rect.y1) / 2.0))
        for item in d.get("items", []):
            if item and item[0] == "l":
                p1, p2 = item[1], item[2]
                if abs(p1.y - p2.y) <= 2.0 and abs(p2.x - p1.x) >= 8.0:
                    h_lines.append((min(p1.x, p2.x), max(p1.x, p2.x), (p1.y + p2.y) / 2.0))
            elif item and item[0] == "re":
                r = item[1]
                if (r.x1 - r.x0) >= 8.0 and (r.y1 - r.y0) <= 2.5:
                    h_lines.append((r.x0, r.x1, (r.y0 + r.y1) / 2.0))
    return h_lines


def _check_decorations(
    bbox: Tuple[float, float, float, float],
    h_lines: List[Tuple[float, float, float]],
) -> Tuple[bool, bool]:
    """Span bbox'ı ile yatay vektör çizgilerini karşılaştırıp (underline, strikethrough) döndürür."""
    sx0, sy0, sx1, sy1 = bbox
    sw = max(1.0, sx1 - sx0)
    sh = max(1.0, sy1 - sy0)
    underline = False
    strike = False

    for lx0, lx1, ly in h_lines:
        overlap = min(sx1, lx1) - max(sx0, lx0)
        if overlap < min(sw * 0.6, 6.0):
            continue
        # Altı çizili: span taban çizgisi civarında
        if (sy1 - sh * 0.28) <= ly <= (sy1 + 3.0):
            underline = True
        # Üstü çizili: span dikey orta bandında
        elif (sy0 + sh * 0.30) <= ly <= (sy0 + sh * 0.68):
            strike = True

    return underline, strike


def _bbox_inside(inner: Tuple[float, float, float, float], outer: Tuple[float, float, float, float], tol: float = 3.0) -> bool:
    cx = (inner[0] + inner[2]) / 2.0
    cy = (inner[1] + inner[3]) / 2.0
    return (outer[0] - tol) <= cx <= (outer[2] + tol) and (outer[1] - tol) <= cy <= (outer[3] + tol)


def _span_to_run(
    span: dict,
    h_lines: List[Tuple[float, float, float]],
) -> Optional[TextRun]:
    text = span.get("text", "")
    if not text:
        return None

    flags = int(span.get("flags", 0))
    family, font_bold, font_italic = _normalize_pdf_font(span.get("font", ""))
    is_bold = bool(flags & 16) or font_bold
    is_italic = bool(flags & 2) or font_italic
    is_super = bool(flags & 1)

    raw_size = float(span.get("size", 12.0))
    size_pt = round(raw_size * 2.0) / 2.0
    color_hex = _int_color_to_hex(span.get("color"))

    underline = False
    strike = False
    if text.strip() and "bbox" in span:
        underline, strike = _check_decorations(tuple(span["bbox"]), h_lines)

    style = RunStyle(
        font_family=family,
        font_size_pt=size_pt,
        bold=is_bold,
        italic=is_italic,
        underline=underline,
        strikethrough=strike,
        superscript=is_super,
        color_hex=color_hex,
    )
    return TextRun(text=text, style=style)


def _detect_alignment(
    lines_bboxes: List[Tuple[float, float, float, float]],
    content_left: float,
    content_right: float,
) -> Alignment:
    if not lines_bboxes:
        return Alignment.LEFT
    content_w = max(72.0, content_right - content_left)
    content_mid = (content_left + content_right) / 2.0

    # Çok satırlı blokta ilk satırlar sağ kenara yakınsa JUSTIFY
    if len(lines_bboxes) >= 2:
        non_last = lines_bboxes[:-1]
        full_count = sum(
            1
            for b in non_last
            if (b[2] - b[0]) >= content_w * 0.78 and abs(b[2] - content_right) <= 18.0
        )
        if full_count >= max(1, len(non_last) - 1):
            return Alignment.JUSTIFY

    # Tek satır veya kısa satırlar: ortalama merkez/sağ kontrolü
    avg_left = sum(b[0] for b in lines_bboxes) / len(lines_bboxes)
    avg_right = sum(b[2] for b in lines_bboxes) / len(lines_bboxes)
    avg_w = avg_right - avg_left
    line_mid = (avg_left + avg_right) / 2.0

    if avg_w < content_w * 0.85:
        left_gap = avg_left - content_left
        right_gap = content_right - avg_right
        if left_gap > 20.0 and right_gap <= 18.0:
            return Alignment.RIGHT
        if abs(line_mid - content_mid) <= 18.0 and left_gap > 14.0 and right_gap > 14.0:
            return Alignment.CENTER

    return Alignment.LEFT


def _apply_list_detection(para: Paragraph, list_state: Dict[str, int]) -> None:
    """Paragraf metni madde işareti veya sayı ile başlıyorsa ListInfo atar ve öneki temizler."""
    if not para.runs or not isinstance(para.runs[0], TextRun):
        return
    first_text = para.runs[0].text
    stripped = first_text.lstrip()
    if not stripped:
        return

    m_bul = BULLET_PREFIX_RE.match(stripped)
    if m_bul:
        para.runs[0].text = m_bul.group(2)
        if list_state.get("last_type") != 1:
            list_state["id"] = list_state.get("id", 0) + 1
            list_state["last_type"] = 1
        para.list_info = ListInfo(list_type=ListType.BULLET, level=0, list_id=list_state["id"])
        return

    m_num = NUMBER_PREFIX_RE.match(stripped)
    if m_num:
        para.runs[0].text = m_num.group(2)
        if list_state.get("last_type") != 2:
            list_state["id"] = list_state.get("id", 0) + 1
            list_state["last_type"] = 2
        para.list_info = ListInfo(
            list_type=ListType.NUMBERED,
            level=0,
            list_id=list_state["id"],
            start_value=int(m_num.group(1)),
        )
        return

    list_state["last_type"] = 0


def _build_paragraphs_from_block(
    block: dict,
    h_lines: List[Tuple[float, float, float]],
    content_left: float,
    content_right: float,
    list_state: Dict[str, int],
) -> List[Paragraph]:
    """Bir PyMuPDF metin bloğunu bir veya daha fazla biçimli Paragraph nesnesine dönüştürür."""
    lines = block.get("lines", [])
    if not lines:
        return []

    # Blok içindeki satırları paragraf gruplarına ayır (y boşluğu veya girinti artışı varsa böl)
    groups: List[List[dict]] = []
    current_group: List[dict] = []

    for ln in lines:
        spans = [s for s in ln.get("spans", []) if s.get("text")]
        if not spans:
            continue
        if not current_group:
            current_group.append(ln)
            continue

        prev_ln = current_group[-1]
        prev_bbox = prev_ln["bbox"]
        cur_bbox = ln["bbox"]
        prev_h = max(8.0, prev_bbox[3] - prev_bbox[1])
        v_gap = cur_bbox[1] - prev_bbox[3]

        first_span_txt = spans[0].get("text", "").lstrip()
        starts_list = bool(BULLET_PREFIX_RE.match(first_span_txt) or NUMBER_PREFIX_RE.match(first_span_txt))
        prev_short = (prev_bbox[2] - prev_bbox[0]) < (content_right - content_left) * 0.65
        new_indent = (cur_bbox[0] - prev_bbox[0]) > 14.0

        if v_gap > prev_h * 0.75 or starts_list or (prev_short and new_indent):
            groups.append(current_group)
            current_group = [ln]
        else:
            current_group.append(ln)

    if current_group:
        groups.append(current_group)

    paragraphs: List[Paragraph] = []
    for grp in groups:
        bboxes = [tuple(l["bbox"]) for l in grp]
        align = _detect_alignment(bboxes, content_left, content_right)

        first_x = bboxes[0][0]
        body_x = min(b[0] for b in bboxes[1:]) if len(bboxes) > 1 else first_x
        left_indent = max(0.0, round(body_x - content_left, 1)) if align in (Alignment.LEFT, Alignment.JUSTIFY) else 0.0
        first_line_indent = (
            round(first_x - body_x, 1)
            if (len(bboxes) > 1 and align in (Alignment.LEFT, Alignment.JUSTIFY) and abs(first_x - body_x) >= 8.0)
            else 0.0
        )

        # Satır aralığı tahmini
        line_spacing = 1.15
        if len(grp) >= 2:
            heights = [max(8.0, l["bbox"][3] - l["bbox"][1]) for l in grp]
            avg_h = sum(heights) / len(heights)
            steps = [grp[k + 1]["bbox"][1] - grp[k]["bbox"][1] for k in range(len(grp) - 1)]
            avg_step = sum(steps) / len(steps)
            if avg_h > 0 and avg_step > 0:
                ratio = round(avg_step / avg_h, 2)
                if 1.0 <= ratio <= 2.5:
                    line_spacing = ratio

        runs: List[TextRun] = []
        for idx_l, ln in enumerate(grp):
            for sp in ln.get("spans", []):
                tr = _span_to_run(sp, h_lines)
                if tr is not None:
                    runs.append(tr)
            if idx_l < len(grp) - 1 and runs:
                last_txt = runs[-1].text
                if last_txt.endswith("-") and len(last_txt) >= 2 and last_txt[-2].isalpha():
                    runs[-1].text = last_txt[:-1]
                elif not last_txt.endswith(" "):
                    runs[-1].text = last_txt + " "

        if not runs or not "".join(r.text for r in runs).strip():
            continue

        para = Paragraph(
            runs=runs,
            alignment=align,
            left_indent_pt=left_indent if left_indent >= 6.0 else 0.0,
            first_line_indent_pt=first_line_indent,
            line_spacing=line_spacing,
            space_after_pt=4.0,
        )
        para.coalesce_runs()
        _apply_list_detection(para, list_state)
        paragraphs.append(para)

    return paragraphs


def _extract_table_from_fitz(
    ftable,
    all_spans_with_bbox: List[Tuple[Tuple[float, float, float, float], dict]],
    h_lines: List[Tuple[float, float, float]],
) -> Optional[Table]:
    """PyMuPDF Table nesnesini biçimli Table modeline çevirir."""
    raw_rows = ftable.rows
    if not raw_rows:
        return None

    # Sütun sınırlarını hesapla
    col_count = max((len(r.cells) for r in raw_rows), default=0)
    if col_count == 0:
        return None

    col_widths: List[float] = [0.0] * col_count
    for r in raw_rows:
        for ci, cell_bbox in enumerate(r.cells):
            if cell_bbox is not None and ci < col_count:
                w = cell_bbox[2] - cell_bbox[0]
                if w > col_widths[ci]:
                    col_widths[ci] = round(w, 2)

    table = Table(
        column_widths_pt=[w if w > 10 else 100.0 for w in col_widths],
        border_style=BorderStyle.SOLID,
        border_color_hex="#000000",
    )

    extracted_texts = ftable.extract() or []

    for r_idx, r in enumerate(raw_rows):
        trow = TableRow(is_header=(r_idx == 0))
        row_texts = extracted_texts[r_idx] if r_idx < len(extracted_texts) else []
        ci = 0
        while ci < len(r.cells):
            cell_bbox = r.cells[ci]
            if cell_bbox is None:
                # Birleştirilmiş devam hücresi (yatay veya dikey)
                trow.cells.append(TableCell(is_merged_continuation=True))
                ci += 1
                continue

            # Yatay colspan: sağdaki None hücreleri say (eğer bbox genişliği kaplıyorsa)
            col_span = 1
            while ci + col_span < len(r.cells) and r.cells[ci + col_span] is None:
                # Yalnızca aynı satırda yatay birleşme varsa
                if r_idx == 0 or (
                    r_idx > 0
                    and ci + col_span < len(raw_rows[r_idx - 1].cells)
                    and raw_rows[r_idx - 1].cells[ci + col_span] is not None
                ):
                    col_span += 1
                else:
                    break

            # Hücre bbox'ı içindeki biçimli span'ları topla
            cell_spans = [
                (sb, sp)
                for sb, sp in all_spans_with_bbox
                if _bbox_inside(sb, cell_bbox, tol=2.0)
            ]
            # Yukarıdan aşağı, soldan sağa sırala
            cell_spans.sort(key=lambda item: (round(item[0][1] / 4.0), item[0][0]))

            cell_blocks: List[BlockElement] = []
            if cell_spans:
                # Y koordinatına göre satırlara böl
                line_groups: List[List[dict]] = []
                last_y: Optional[float] = None
                for sb, sp in cell_spans:
                    if last_y is None or abs(sb[1] - last_y) > max(6.0, (sb[3] - sb[1]) * 0.7):
                        line_groups.append([sp])
                    else:
                        line_groups[-1].append(sp)
                    last_y = sb[1]

                for lg in line_groups:
                    c_runs = []
                    for sp in lg:
                        tr = _span_to_run(sp, h_lines)
                        if tr is not None:
                            c_runs.append(tr)
                    if c_runs:
                        cp = Paragraph(runs=c_runs, alignment=Alignment.LEFT)
                        cp.coalesce_runs()
                        cell_blocks.append(cp)
            elif ci < len(row_texts) and row_texts[ci]:
                fallback_txt = str(row_texts[ci]).strip()
                if fallback_txt:
                    cell_blocks.append(
                        Paragraph(runs=[TextRun(text=fallback_txt, style=RunStyle(font_family="Times New Roman", font_size_pt=11.0))])
                    )

            if not cell_blocks:
                cell_blocks.append(Paragraph())

            trow.cells.append(
                TableCell(
                    blocks=cell_blocks,
                    col_span=col_span,
                    width_pt=round(cell_bbox[2] - cell_bbox[0], 2),
                    vertical_align=VerticalAlign.TOP,
                )
            )
            ci += col_span

        if any(not c.is_merged_continuation for c in trow.cells):
            table.rows.append(trow)

    return table if table.rows else None


def read_pdf(path: str | Path) -> Document:
    """Bir `.pdf` dosyasını okuyup Ortak Belge Modeli (`Document`) döndürür."""
    import pymupdf as fitz

    path = Path(path)
    pdf = fitz.open(str(path))
    try:
        doc = Document(metadata={"source_file": path.name, "page_count": str(len(pdf))})
        if len(pdf) == 0:
            return doc

        # Sayfa boyutları (ilk sayfadan)
        first_rect = pdf[0].rect
        pf = PageFormat(
            width_pt=round(min(first_rect.width, first_rect.height), 2),
            height_pt=round(max(first_rect.width, first_rect.height), 2),
            landscape=(first_rect.width > first_rect.height),
        )
        doc.page_format = pf

        list_state: Dict[str, int] = {"id": 0, "last_type": 0}
        font_counts: Dict[Tuple[str, float], int] = {}
        total_text_chars = 0

        for page_idx, page in enumerate(pdf):
            if page_idx > 0:
                doc.blocks.append(PageBreak())

            page_rect = page.rect
            h_lines = _extract_horizontal_lines(page)
            text_dict = page.get_text("dict")
            raw_blocks = text_dict.get("blocks", [])

            # Sayfa kenar boşluklarını ve tüm span'ları topla
            all_spans: List[Tuple[Tuple[float, float, float, float], dict]] = []
            min_x, max_x = page_rect.width, 0.0
            min_y, max_y = page_rect.height, 0.0

            for blk in raw_blocks:
                if blk.get("type") == 0:
                    for ln in blk.get("lines", []):
                        for sp in ln.get("spans", []):
                            txt = sp.get("text", "")
                            if txt.strip():
                                total_text_chars += len(txt.strip())
                                sb = tuple(sp["bbox"])
                                all_spans.append((sb, sp))
                                min_x = min(min_x, sb[0])
                                max_x = max(max_x, sb[2])
                                min_y = min(min_y, sb[1])
                                max_y = max(max_y, sb[3])
                                fam, _, _ = _normalize_pdf_font(sp.get("font", ""))
                                sz = round(float(sp.get("size", 12.0)) * 2.0) / 2.0
                                font_counts[(fam, sz)] = font_counts.get((fam, sz), 0) + len(txt.strip())

            # İlk sayfadan gerçekçi kenar boşluklarını tahmin et
            if page_idx == 0 and all_spans:
                pf.margin_left_pt = max(36.0, min(90.0, round(min_x, 2)))
                pf.margin_right_pt = max(36.0, min(90.0, round(page_rect.width - max_x, 2)))
                pf.margin_top_pt = max(36.0, min(90.0, round(min_y, 2)))
                pf.margin_bottom_pt = max(36.0, min(90.0, round(page_rect.height - max_y, 2)))

            content_left = min_x if all_spans else pf.margin_left_pt
            content_right = max_x if all_spans else (page_rect.width - pf.margin_right_pt)

            # Tablo tespiti
            table_items: List[Tuple[float, Table]] = []
            table_bboxes: List[Tuple[float, float, float, float]] = []
            try:
                finder = page.find_tables()
                for ft in finder.tables:
                    tbbox = tuple(ft.bbox)
                    tbl_obj = _extract_table_from_fitz(ft, all_spans, h_lines)
                    if tbl_obj is not None and len(tbl_obj.rows) >= 1 and tbl_obj.column_count >= 2:
                        table_bboxes.append(tbbox)
                        table_items.append((tbbox[1], tbl_obj))
            except Exception:
                pass

            # Sayfa elemanlarını (y_pos, BlockElement) olarak topla
            page_elements: List[Tuple[float, List[BlockElement]]] = []
            for ty, tbl_obj in table_items:
                page_elements.append((ty, [tbl_obj]))

            for blk in raw_blocks:
                bb = tuple(blk["bbox"])
                # Tablo içinde kalan blokları tekrar ekleme
                if any(_bbox_inside(bb, tb, tol=4.0) for tb in table_bboxes):
                    continue

                btype = blk.get("type")
                if btype == 0:
                    paras = _build_paragraphs_from_block(blk, h_lines, content_left, content_right, list_state)
                    if paras:
                        page_elements.append((bb[1], paras))
                elif btype == 1:
                    img_bytes = blk.get("image")
                    if img_bytes:
                        ext = (blk.get("ext") or "png").lower()
                        mime = "image/jpeg" if ext in ("jpg", "jpeg") else f"image/{ext}"
                        img_w = min(pf.content_width_pt, round(bb[2] - bb[0], 2))
                        img_h = round(bb[3] - bb[1], 2)
                        img_para = Paragraph(
                            alignment=Alignment.CENTER,
                            runs=[InlineImage(data=img_bytes, mime_type=mime, width_pt=img_w, height_pt=img_h)],
                        )
                        page_elements.append((bb[1], [img_para]))

            # Eğer sayfa tamamen taranmış (metinsiz) ve görsel de çıkmadıysa sayfanın görüntüsünü göm
            if not page_elements:
                pix = page.get_pixmap(dpi=150)
                img_para = Paragraph(
                    alignment=Alignment.CENTER,
                    runs=[
                        InlineImage(
                            data=pix.tobytes("png"),
                            mime_type="image/png",
                            width_pt=pf.content_width_pt,
                            alt_text=f"Sayfa {page_idx + 1}",
                        )
                    ],
                )
                page_elements.append((0.0, [img_para]))

            page_elements.sort(key=lambda item: item[0])
            for _, blks in page_elements:
                doc.blocks.extend(blks)

        # Belgede en sık kullanılan font/puntoyu varsayılan stil yap
        if font_counts:
            top_fam, top_sz = max(font_counts.items(), key=lambda kv: kv[1])[0]
            doc.default_style = RunStyle(font_family=top_fam, font_size_pt=top_sz)

        if total_text_chars == 0:
            doc.metadata["scanned_pdf"] = "true"

        return doc
    finally:
        pdf.close()
