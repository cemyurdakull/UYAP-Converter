"""PDF Yazıcı (Ortak Belge Modeli -> Yüksek Sadakatli PDF).

Üç katmanlı sağlam motor:
1. Birincil: Microsoft Edge / Chrome Headless (--print-to-pdf) — sistemdeki gerçek
   Times New Roman / Arial / Calibri fontlarını, Türkçe karakterleri, tabloları,
   hücre birleştirmelerini ve @page kenar boşluklarını birebir basar.
2. İkincil (opsiyonel / Edge yoksa): ReportLab + Windows sistem TTF fontları
   (Times New Roman / Arial / Calibri / Segoe UI).
"""

from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import List, Optional

from .html_writer import build_html
from .model import (
    Alignment,
    BorderStyle,
    Document,
    ListType,
    PageBreak,
    Paragraph,
    Table,
    TextRun,
)

BROWSER_CANDIDATES = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
]


def _find_headless_browser() -> Optional[str]:
    for cand in BROWSER_CANDIDATES:
        if os.path.isfile(cand):
            return cand
    for name in ("msedge", "chrome", "chromium"):
        found = shutil.which(name)
        if found:
            return found
    return None


def _write_pdf_via_browser(doc: Document, output_path: Path, browser_exe: str) -> bool:
    html_str = build_html(doc)
    with tempfile.TemporaryDirectory(prefix="uyap_pdf_") as tmpdir:
        html_file = Path(tmpdir) / "document.html"
        html_file.write_text(html_str, encoding="utf-8")
        out_abs = output_path.resolve()
        file_url = html_file.resolve().as_uri()

        cmd = [
            browser_exe,
            "--headless=new",
            "--disable-gpu",
            "--no-first-run",
            "--disable-extensions",
            "--no-pdf-header-footer",
            f"--print-to-pdf={out_abs}",
            file_url,
        ]
        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        try:
            res = subprocess.run(
                cmd,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=30,
                creationflags=creationflags,
            )
            if res.returncode == 0 and out_abs.is_file() and out_abs.stat().st_size > 200:
                return True
        except Exception:
            pass
    return False


def _register_windows_fonts() -> tuple[str, str, str, str]:
    """ReportLab için Windows TTF fontlarını kaydeder (Türkçe UTF-8 destekli)."""
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.pdfbase.pdfmetrics import registerFontFamily

    fonts_dir = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    candidates = [
        ("UyapSerif", "times.ttf", "timesbd.ttf", "timesi.ttf", "timesbi.ttf"),
        ("UyapSans", "arial.ttf", "arialbd.ttf", "ariali.ttf", "arialbi.ttf"),
        ("UyapCalibri", "calibri.ttf", "calibrib.ttf", "calibrii.ttf", "calibriz.ttf"),
    ]
    for fam, reg, bold, ital, bi in candidates:
        p_reg = fonts_dir / reg
        if p_reg.is_file():
            if fam not in pdfmetrics.getRegisteredFontNames():
                pdfmetrics.registerFont(TTFont(fam, str(p_reg)))
                p_b = fonts_dir / bold
                p_i = fonts_dir / ital
                p_bi = fonts_dir / bi
                b_name = f"{fam}-Bold" if p_b.is_file() else fam
                i_name = f"{fam}-Italic" if p_i.is_file() else fam
                bi_name = f"{fam}-BoldItalic" if p_bi.is_file() else fam
                if p_b.is_file():
                    pdfmetrics.registerFont(TTFont(b_name, str(p_b)))
                if p_i.is_file():
                    pdfmetrics.registerFont(TTFont(i_name, str(p_i)))
                if p_bi.is_file():
                    pdfmetrics.registerFont(TTFont(bi_name, str(p_bi)))
                registerFontFamily(fam, normal=fam, bold=b_name, italic=i_name, boldItalic=bi_name)
            return fam, f"{fam}-Bold", f"{fam}-Italic", f"{fam}-BoldItalic"
    return "Helvetica", "Helvetica-Bold", "Helvetica-Oblique", "Helvetica-BoldOblique"


def _write_pdf_via_reportlab(doc: Document, output_path: Path) -> None:
    from html import escape as xml_esc
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT, TA_RIGHT
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import (
        PageBreak as RLPageBreak,
        Paragraph as RLParagraph,
        SimpleDocTemplate,
        Spacer,
        Table as RLTable,
        TableStyle,
    )

    base_font, _, _, _ = _register_windows_fonts()
    pf = doc.page_format
    pagesize = (pf.height_pt, pf.width_pt) if pf.landscape else (pf.width_pt, pf.height_pt)

    pdf_doc = SimpleDocTemplate(
        str(output_path),
        pagesize=pagesize,
        leftMargin=pf.margin_left_pt,
        rightMargin=pf.margin_right_pt,
        topMargin=pf.margin_top_pt,
        bottomMargin=pf.margin_bottom_pt,
    )

    default_size = doc.default_style.font_size_pt or 12.0
    align_map = {
        Alignment.LEFT: TA_LEFT,
        Alignment.CENTER: TA_CENTER,
        Alignment.RIGHT: TA_RIGHT,
        Alignment.JUSTIFY: TA_JUSTIFY,
    }

    def _para_to_rl(p: Paragraph) -> RLParagraph:
        style = ParagraphStyle(
            name="p",
            fontName=base_font,
            fontSize=default_size,
            leading=default_size * max(1.0, p.line_spacing),
            alignment=align_map.get(p.alignment, TA_LEFT),
            leftIndent=p.left_indent_pt,
            rightIndent=p.right_indent_pt,
            firstLineIndent=p.first_line_indent_pt,
            spaceBefore=p.space_before_pt,
            spaceAfter=p.space_after_pt,
        )
        chunks: List[str] = []
        if p.list_info and p.list_info.list_type != ListType.NONE:
            chunks.append("• " if p.list_info.list_type == ListType.BULLET else "- ")
        for el in p.runs:
            if isinstance(el, TextRun):
                if el.is_line_break:
                    chunks.append("<br/>")
                    continue
                t = xml_esc(el.text)
                rs = el.style
                if rs.bold:
                    t = f"<b>{t}</b>"
                if rs.italic:
                    t = f"<i>{t}</i>"
                if rs.underline:
                    t = f"<u>{t}</u>"
                if rs.strikethrough:
                    t = f"<strike>{t}</strike>"
                if rs.color_hex:
                    t = f'<font color="{rs.color_hex}">{t}</font>'
                chunks.append(t)
        return RLParagraph("".join(chunks) or "&nbsp;", style)

    story = []
    for b in doc.blocks:
        if isinstance(b, Paragraph):
            if b.page_break_before:
                story.append(RLPageBreak())
            story.append(_para_to_rl(b))
        elif isinstance(b, PageBreak):
            story.append(RLPageBreak())
        elif isinstance(b, Table) and b.rows:
            data = []
            for row in b.rows:
                r_cells = []
                for cell in row.cells:
                    if cell.is_merged_continuation:
                        continue
                    cell_paras = [_para_to_rl(cb) for cb in cell.blocks if isinstance(cb, Paragraph)]
                    r_cells.append(cell_paras[0] if len(cell_paras) == 1 else cell_paras)
                data.append(r_cells)
            tbl = RLTable(data)
            if b.border_style != BorderStyle.NONE:
                tbl.setStyle(
                    TableStyle(
                        [
                            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor(b.border_color_hex)),
                            ("VALIGN", (0, 0), (-1, -1), "TOP"),
                        ]
                    )
                )
            story.append(Spacer(1, 4))
            story.append(tbl)
            story.append(Spacer(1, 4))

    pdf_doc.build(story)


def write_pdf(doc: Document, output_path: str | Path) -> Path:
    """Ortak Belge Modelini `.pdf` dosyası olarak üretir."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    browser = _find_headless_browser()
    if browser and _write_pdf_via_browser(doc, output_path, browser):
        return output_path

    _write_pdf_via_reportlab(doc, output_path)
    return output_path
