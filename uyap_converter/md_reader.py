"""Markdown (.md) Okuyucu (Markdown -> Ortak Belge Modeli).

Desteklenen GFM + satır içi HTML biçimleri:
- Başlıklar (# .. ######)
- Kalın (** / __), İtalik (* / _), Kalın+İtalik (*** / ___), Üstü çizili (~~)
- Satır içi HTML: <u>, <b>, <strong>, <i>, <em>, <del>, <s>, <sup>, <sub>, <br>
- Satır içi kod (`...`), bağlantılar ([metin](url)), yerel görseller (![alt](yol))
- Madde işaretli (-, *, +) ve numaralı (1., 2.) iç içe listeler
- GFM Tablolar (sütun hizalamaları ve hücre içi biçimler dahil)
- Alıntı blokları (> ...) ve kod blokları (``` ... ```)
- Sayfa sonu (<!-- pagebreak -->) ve yatay çizgiler (---)
"""

from __future__ import annotations

import mimetypes
import re
from pathlib import Path
from typing import List, Optional, Tuple

from .model import (
    Alignment,
    BlockElement,
    BorderStyle,
    Document,
    InlineElement,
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

HEADING_RE = re.compile(r"^(#{1,6})\s+(.*?)\s*#*$")
HR_RE = re.compile(r"^\s*(?:[-*_]\s*){3,}$")
FENCE_RE = re.compile(r"^\s*(```+|~~~+)(.*)$")
BULLET_RE = re.compile(r"^(\s*)[-*+]\s+(.*)$")
ORDERED_RE = re.compile(r"^(\s*)(\d+)[.)]\s+(.*)$")
QUOTE_RE = re.compile(r"^\s*>\s?(.*)$")
TABLE_SEP_RE = re.compile(r"^\s*\|?\s*:?-{3,}:?\s*(?:\|\s*:?-{3,}:?\s*)*\|?\s*$")
PAGEBREAK_RE = re.compile(r"^\s*(?:<!--\s*pagebreak\s*-->|\\pagebreak|\\newpage)\s*$", re.IGNORECASE)

HEADING_SIZES = {1: 16.0, 2: 14.0, 3: 13.0, 4: 12.0, 5: 11.5, 6: 11.0}


def _split_table_row(line: str) -> List[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith("\\|"):
        s = s[:-1]

    cells: List[str] = []
    buf: List[str] = []
    i = 0
    while i < len(s):
        if s[i] == "\\" and i + 1 < len(s) and s[i + 1] == "|":
            buf.append("|")
            i += 2
        elif s[i] == "|":
            cells.append("".join(buf).strip())
            buf.clear()
            i += 1
        else:
            buf.append(s[i])
            i += 1
    cells.append("".join(buf).strip())
    return cells


def _parse_table_alignments(sep_line: str) -> List[Alignment]:
    cols = _split_table_row(sep_line)
    aligns: List[Alignment] = []
    for c in cols:
        c = c.strip()
        left = c.startswith(":")
        right = c.endswith(":")
        if left and right:
            aligns.append(Alignment.CENTER)
        elif right:
            aligns.append(Alignment.RIGHT)
        else:
            aligns.append(Alignment.LEFT)
    return aligns


# Satır içi belirteçleri sırayla arayan birleşik regex
_INLINE_PATTERNS: List[Tuple[str, re.Pattern]] = [
    ("br", re.compile(r"<br\s*/?>", re.IGNORECASE)),
    ("html_u", re.compile(r"<u>(.*?)</u>", re.IGNORECASE | re.DOTALL)),
    ("html_b", re.compile(r"<(?:b|strong)>(.*?)</(?:b|strong)>", re.IGNORECASE | re.DOTALL)),
    ("html_i", re.compile(r"<(?:i|em)>(.*?)</(?:i|em)>", re.IGNORECASE | re.DOTALL)),
    ("html_s", re.compile(r"<(?:del|s|strike)>(.*?)</(?:del|s|strike)>", re.IGNORECASE | re.DOTALL)),
    ("html_sup", re.compile(r"<sup>(.*?)</sup>", re.IGNORECASE | re.DOTALL)),
    ("html_sub", re.compile(r"<sub>(.*?)</sub>", re.IGNORECASE | re.DOTALL)),
    ("image", re.compile(r"!\[([^\]]*)\]\(([^)\s]+)(?:\s+\"[^\"]*\")?\)")),
    ("link", re.compile(r"\[([^\]]+)\]\(([^)\s]+)(?:\s+\"[^\"]*\")?\)")),
    ("code", re.compile(r"`([^`]+)`")),
    ("bold_italic_star", re.compile(r"\*\*\*(.+?)\*\*\*")),
    ("bold_italic_under", re.compile(r"___(.+?)___")),
    ("bold_star", re.compile(r"\*\*(.+?)\*\*")),
    ("bold_under", re.compile(r"__(.+?)__")),
    ("strike", re.compile(r"~~(.+?)~~")),
    ("italic_star", re.compile(r"(?<!\*)\*([^*]+?)\*(?!\*)")),
    ("italic_under", re.compile(r"(?<!\w)_([^_]+?)_(?!\w)")),
]


def _parse_inline(
    text: str,
    base_style: RunStyle,
    base_dir: Optional[Path] = None,
) -> List[InlineElement]:
    """İç içe biçimlendirmeleri koruyarak satır içi Markdown + HTML ögelerini ayrıştırır."""
    if not text:
        return []

    runs: List[InlineElement] = []
    pos = 0
    n = len(text)

    while pos < n:
        earliest_match = None
        earliest_kind = ""
        earliest_start = n

        for kind, pat in _INLINE_PATTERNS:
            m = pat.search(text, pos)
            if m and m.start() < earliest_start:
                earliest_start = m.start()
                earliest_match = m
                earliest_kind = kind
                if earliest_start == pos:
                    break

        if earliest_match is None:
            rem = text[pos:]
            if rem:
                runs.append(TextRun(text=rem, style=base_style))
            break

        if earliest_start > pos:
            runs.append(TextRun(text=text[pos:earliest_start], style=base_style))

        m = earliest_match
        k = earliest_kind

        if k == "br":
            runs.append(TextRun(text="\n", style=base_style, is_line_break=True))
        elif k == "html_u":
            st = RunStyle(underline=True).merged_over(base_style)
            runs.extend(_parse_inline(m.group(1), st, base_dir))
        elif k in ("html_b", "bold_star", "bold_under"):
            st = RunStyle(bold=True).merged_over(base_style)
            runs.extend(_parse_inline(m.group(1), st, base_dir))
        elif k in ("html_i", "italic_star", "italic_under"):
            st = RunStyle(italic=True).merged_over(base_style)
            runs.extend(_parse_inline(m.group(1), st, base_dir))
        elif k in ("bold_italic_star", "bold_italic_under"):
            st = RunStyle(bold=True, italic=True).merged_over(base_style)
            runs.extend(_parse_inline(m.group(1), st, base_dir))
        elif k in ("html_s", "strike"):
            st = RunStyle(strikethrough=True).merged_over(base_style)
            runs.extend(_parse_inline(m.group(1), st, base_dir))
        elif k == "html_sup":
            st = RunStyle(superscript=True).merged_over(base_style)
            runs.extend(_parse_inline(m.group(1), st, base_dir))
        elif k == "html_sub":
            st = RunStyle(subscript=True).merged_over(base_style)
            runs.extend(_parse_inline(m.group(1), st, base_dir))
        elif k == "code":
            st = RunStyle(
                font_family="Courier New",
                font_size_pt=max(9.0, (base_style.font_size_pt or 12.0) - 1.0),
                highlight_hex="#F1F5F9",
            ).merged_over(base_style)
            runs.append(TextRun(text=m.group(1), style=st))
        elif k == "link":
            link_text = m.group(1)
            st = RunStyle(color_hex="#1D4ED8", underline=True).merged_over(base_style)
            runs.extend(_parse_inline(link_text, st, base_dir))
        elif k == "image":
            alt = m.group(1).strip()
            src = m.group(2).strip()
            img_elem = _try_load_image(src, alt, base_dir)
            if img_elem is not None:
                runs.append(img_elem)
            elif alt:
                runs.append(TextRun(text=f"[{alt}]", style=base_style))

        pos = m.end()

    return runs


def _try_load_image(src: str, alt: str, base_dir: Optional[Path]) -> Optional[InlineImage]:
    if src.startswith(("http://", "https://", "data:")):
        return None
    p = Path(src)
    if not p.is_absolute() and base_dir is not None:
        p = base_dir / p
    if not p.is_file():
        return None
    try:
        data = p.read_bytes()
        mime, _ = mimetypes.guess_type(str(p))
        return InlineImage(data=data, mime_type=mime or "image/png", alt_text=alt)
    except Exception:
        return None


def read_markdown(path: str | Path) -> Document:
    """Bir `.md` / `.markdown` dosyasını okuyup Ortak Belge Modeli (`Document`) döndürür."""
    path = Path(path)
    text = path.read_text(encoding="utf-8-sig")
    return read_markdown_text(text, base_dir=path.parent, source_name=path.name)


def read_markdown_text(
    text: str,
    base_dir: Optional[Path] = None,
    source_name: str = "",
) -> Document:
    default_style = RunStyle(
        font_family="Times New Roman",
        font_size_pt=12.0,
        bold=False,
        italic=False,
        underline=False,
        strikethrough=False,
    )
    doc = Document(
        page_format=PageFormat(),
        default_style=default_style,
        metadata={"source_file": source_name} if source_name else {},
    )

    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    n = len(lines)
    i = 0
    list_id_counter = 0
    active_list_type: Optional[ListType] = None

    while i < n:
        line = lines[i]
        stripped = line.strip()

        # Boş satır
        if not stripped:
            active_list_type = None
            i += 1
            continue

        # Açık sayfa sonu
        if PAGEBREAK_RE.match(line):
            doc.blocks.append(PageBreak())
            active_list_type = None
            i += 1
            continue

        # Kod bloğu (``` ... ```)
        m_fence = FENCE_RE.match(line)
        if m_fence:
            fence_marker = m_fence.group(1)[0] * len(m_fence.group(1))
            i += 1
            code_lines: List[str] = []
            while i < n and not lines[i].strip().startswith(fence_marker):
                code_lines.append(lines[i])
                i += 1
            if i < n:
                i += 1  # Kapanış fence'ini atla
            code_style = RunStyle(
                font_family="Courier New",
                font_size_pt=10.0,
            ).merged_over(default_style)
            for idx_cl, cl in enumerate(code_lines):
                p = Paragraph(
                    alignment=Alignment.LEFT,
                    left_indent_pt=18.0,
                    line_spacing=1.0,
                    space_before_pt=4.0 if idx_cl == 0 else 0.0,
                    space_after_pt=4.0 if idx_cl == len(code_lines) - 1 else 0.0,
                    background_hex="#F1F5F9",
                    runs=[TextRun(text=cl if cl else " ", style=code_style)],
                )
                doc.blocks.append(p)
            active_list_type = None
            continue

        # Başlık (# .. ######)
        m_head = HEADING_RE.match(stripped)
        if m_head:
            lvl = len(m_head.group(1))
            content = m_head.group(2).strip()
            h_style = RunStyle(
                font_family="Times New Roman",
                font_size_pt=HEADING_SIZES.get(lvl, 12.0),
                bold=True,
            ).merged_over(default_style)
            p = Paragraph(
                alignment=Alignment.LEFT,
                heading_level=lvl,
                space_before_pt=10.0 if lvl <= 2 else 6.0,
                space_after_pt=6.0 if lvl <= 2 else 4.0,
                keep_with_next=True,
                runs=_parse_inline(content, h_style, base_dir),
            )
            p.coalesce_runs()
            doc.blocks.append(p)
            active_list_type = None
            i += 1
            continue

        # Yatay çizgi (---)
        if HR_RE.match(line):
            p = Paragraph(
                alignment=Alignment.CENTER,
                space_before_pt=6.0,
                space_after_pt=6.0,
                runs=[
                    TextRun(
                        text="────────────────────────────────────────",
                        style=RunStyle(color_hex="#94A3B8", font_size_pt=10.0).merged_over(default_style),
                    )
                ],
            )
            doc.blocks.append(p)
            active_list_type = None
            i += 1
            continue

        # GFM Tablo (mevcut satırda '|' ve bir sonraki satır ayırıcı ise)
        if "|" in line and i + 1 < n and TABLE_SEP_RE.match(lines[i + 1]):
            header_cells = _split_table_row(line)
            aligns = _parse_table_alignments(lines[i + 1])
            num_cols = max(len(header_cells), len(aligns))
            while len(aligns) < num_cols:
                aligns.append(Alignment.LEFT)

            table = Table(
                border_style=BorderStyle.SOLID,
                border_color_hex="#000000",
                border_width_pt=0.5,
            )

            # Başlık satırı
            hdr_row = TableRow(is_header=True)
            hdr_base = RunStyle(font_size_pt=11.0, bold=True).merged_over(default_style)
            for c_idx in range(num_cols):
                raw_c = header_cells[c_idx] if c_idx < len(header_cells) else ""
                p = Paragraph(
                    alignment=aligns[c_idx],
                    runs=_parse_inline(raw_c, hdr_base, base_dir),
                )
                p.coalesce_runs()
                hdr_row.cells.append(
                    TableCell(
                        blocks=[p],
                        background_hex="#F1F5F9",
                        vertical_align=VerticalAlign.CENTER,
                    )
                )
            table.rows.append(hdr_row)

            i += 2
            body_base = RunStyle(font_size_pt=11.0).merged_over(default_style)
            while i < n and lines[i].strip() and "|" in lines[i]:
                row_vals = _split_table_row(lines[i])
                trow = TableRow()
                for c_idx in range(num_cols):
                    raw_c = row_vals[c_idx] if c_idx < len(row_vals) else ""
                    p = Paragraph(
                        alignment=aligns[c_idx],
                        runs=_parse_inline(raw_c, body_base, base_dir),
                    )
                    p.coalesce_runs()
                    trow.cells.append(TableCell(blocks=[p], vertical_align=VerticalAlign.TOP))
                table.rows.append(trow)
                i += 1

            col_w = round(doc.page_format.content_width_pt / max(1, num_cols), 2)
            table.column_widths_pt = [col_w] * num_cols
            doc.blocks.append(table)
            active_list_type = None
            continue

        # Alıntı bloğu (> ...)
        m_quote = QUOTE_RE.match(line)
        if m_quote:
            quote_lines: List[str] = []
            while i < n:
                mq = QUOTE_RE.match(lines[i])
                if not mq:
                    break
                quote_lines.append(mq.group(1))
                i += 1
            q_text = " ".join(ql.strip() for ql in quote_lines if ql.strip())
            q_style = RunStyle(italic=True, color_hex="#334155").merged_over(default_style)
            p = Paragraph(
                alignment=Alignment.LEFT,
                left_indent_pt=24.0,
                space_before_pt=4.0,
                space_after_pt=6.0,
                background_hex="#F8FAFC",
                runs=_parse_inline(q_text, q_style, base_dir),
            )
            p.coalesce_runs()
            doc.blocks.append(p)
            active_list_type = None
            continue

        # Madde işaretli liste (-, *, +)
        m_bul = BULLET_RE.match(line)
        if m_bul:
            indent_spaces = len(m_bul.group(1).replace("\t", "  "))
            level = min(4, indent_spaces // 2)
            if active_list_type != ListType.BULLET:
                list_id_counter += 1
                active_list_type = ListType.BULLET
            p = Paragraph(
                alignment=Alignment.LEFT,
                left_indent_pt=24.0 + level * 18.0,
                space_after_pt=2.0,
                list_info=ListInfo(list_type=ListType.BULLET, level=level, list_id=list_id_counter),
                runs=_parse_inline(m_bul.group(2).strip(), default_style, base_dir),
            )
            p.coalesce_runs()
            doc.blocks.append(p)
            i += 1
            continue

        # Numaralı liste (1. / 1))
        m_ord = ORDERED_RE.match(line)
        if m_ord:
            indent_spaces = len(m_ord.group(1).replace("\t", "  "))
            level = min(4, indent_spaces // 2)
            start_num = int(m_ord.group(2))
            if active_list_type != ListType.NUMBERED:
                list_id_counter += 1
                active_list_type = ListType.NUMBERED
            p = Paragraph(
                alignment=Alignment.LEFT,
                left_indent_pt=24.0 + level * 18.0,
                space_after_pt=2.0,
                list_info=ListInfo(
                    list_type=ListType.NUMBERED,
                    level=level,
                    list_id=list_id_counter,
                    start_value=start_num,
                ),
                runs=_parse_inline(m_ord.group(3).strip(), default_style, base_dir),
            )
            p.coalesce_runs()
            doc.blocks.append(p)
            i += 1
            continue

        # Normal paragraf (ardışık düz metin satırlarını birleştir)
        para_lines: List[str] = []
        while i < n:
            cur = lines[i]
            cur_s = cur.strip()
            if (
                not cur_s
                or HEADING_RE.match(cur_s)
                or HR_RE.match(cur)
                or FENCE_RE.match(cur)
                or QUOTE_RE.match(cur)
                or BULLET_RE.match(cur)
                or ORDERED_RE.match(cur)
                or PAGEBREAK_RE.match(cur)
                or ("|" in cur and i + 1 < n and TABLE_SEP_RE.match(lines[i + 1]))
            ):
                break
            para_lines.append(cur)
            i += 1

        joined_parts: List[str] = []
        for idx_pl, pl in enumerate(para_lines):
            if idx_pl < len(para_lines) - 1 and (pl.endswith("  ") or pl.endswith("\\")):
                joined_parts.append(pl.rstrip("\\").rstrip() + "<br/>")
            elif idx_pl < len(para_lines) - 1:
                joined_parts.append(pl.strip() + " ")
            else:
                joined_parts.append(pl.strip())

        para_text = "".join(joined_parts)
        p = Paragraph(
            alignment=Alignment.LEFT,
            line_spacing=1.15,
            space_after_pt=6.0,
            runs=_parse_inline(para_text, default_style, base_dir),
        )
        p.coalesce_runs()
        doc.blocks.append(p)
        active_list_type = None

    return doc
