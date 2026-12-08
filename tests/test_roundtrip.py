"""Kapsamlı Çift Yönlü Dönüşüm ve Biçim Bütünlüğü Testleri.

Test edilen senaryolar:
1. UDF -> DOCX -> UDF çift yönlü dönüşümünde kalın, italik, altı çizili, üstü çizili,
   font ailesi (Times New Roman / Arial / Calibri), punto, yazı rengi, vurgu rengi,
   hizalama (sol/orta/sağ/iki yana yaslı), girintiler, listeler, tablolar (colspan/rowspan),
   üstbilgi/altbilgi, gömülü görsel ve Türkçe karakterlerin eksiksiz korunması.
2. Word stil kalıtımı (Normal + Başlık 1 + tema fontu) olan gerçekçi DOCX -> UDF -> DOCX dönüşümü.
3. UDF -> PDF (Edge headless / ReportLab) geçerli PDF çıktısı (%PDF- header).
4. UDF -> Markdown (.md) temiz başlık, kalın/italik, liste ve tablo çıktısı.
5. Çakışan dosya adlarında güvenli otomatik numaralandırma (`dosya (2).docx`).
"""

from __future__ import annotations

import base64
import io
import zipfile
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor

from uyap_converter.converter import convert_file
from uyap_converter.docx_reader import read_docx
from uyap_converter.docx_writer import write_docx
from uyap_converter.md_writer import build_markdown
from uyap_converter.model import (
    Alignment,
    BorderStyle,
    Document,
    InlineImage,
    ListInfo,
    ListType,
    PageFormat,
    Paragraph,
    RunStyle,
    Table,
    TableCell,
    TableRow,
    TextRun,
    VerticalAlign,
)
from uyap_converter.pdf_writer import write_pdf
from uyap_converter.udf_reader import read_udf
from uyap_converter.udf_writer import write_udf

# 1x1 geçerli PNG görseli (gömülü resim testi için)
SAMPLE_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="
)


def build_rich_legal_document() -> Document:
    """Türk hukuk dilekçesinin tüm biçim özelliklerini içeren örnek belge."""
    doc = Document(
        page_format=PageFormat(
            margin_left_pt=70.87,
            margin_right_pt=70.87,
            margin_top_pt=70.87,
            margin_bottom_pt=70.87,
        ),
        default_style=RunStyle(font_family="Times New Roman", font_size_pt=12.0),
    )

    # Üstbilgi & Altbilgi
    doc.header_blocks.append(
        Paragraph(
            alignment=Alignment.RIGHT,
            runs=[
                TextRun(
                    text="T.C. İSTANBUL ASLİYE HUKUK MAHKEMESİ — DİLEKÇE TASLAĞI",
                    style=RunStyle(font_family="Arial", font_size_pt=9.0, italic=True, color_hex="#555555"),
                )
            ],
        )
    )
    doc.footer_blocks.append(
        Paragraph(
            alignment=Alignment.CENTER,
            runs=[
                TextRun(
                    text="Av. Örnek Hukuk Bürosu — Sayfa ",
                    style=RunStyle(font_family="Times New Roman", font_size_pt=9.0),
                ),
                TextRun(text="1", style=RunStyle(font_family="Times New Roman", font_size_pt=9.0), is_page_number=True),
            ],
        )
    )

    # 1. Ortalanmış Kalın Altı Çizili Mahkeme Başlığı
    doc.blocks.append(
        Paragraph(
            alignment=Alignment.CENTER,
            space_after_pt=12.0,
            runs=[
                TextRun(
                    text="İSTANBUL NÖBETÇİ ASLİYE HUKUK MAHKEMESİ SAYIN HÂKİMLİĞİ'NE",
                    style=RunStyle(
                        font_family="Times New Roman",
                        font_size_pt=13.0,
                        bold=True,
                        underline=True,
                    ),
                )
            ],
        )
    )

    # 2. Karışık biçimli paragraf (kalın + normal + italik + renkli + altı çizili + üstü çizili + farklı font)
    doc.blocks.append(
        Paragraph(
            alignment=Alignment.JUSTIFY,
            first_line_indent_pt=28.35,
            line_spacing=1.5,
            space_after_pt=6.0,
            runs=[
                TextRun(
                    text="AÇIKLAMALAR: ",
                    style=RunStyle(font_family="Times New Roman", font_size_pt=12.0, bold=True, underline=True),
                ),
                TextRun(
                    text="Müvekkilimiz hakkında düzenlenen ",
                    style=RunStyle(font_family="Times New Roman", font_size_pt=12.0),
                ),
                TextRun(
                    text="26.11.2026 tarihli ihtarname",
                    style=RunStyle(font_family="Times New Roman", font_size_pt=12.0, bold=True, color_hex="#B91C1C"),
                ),
                TextRun(
                    text=" tamamen hukuka aykırı olup, ",
                    style=RunStyle(font_family="Times New Roman", font_size_pt=12.0),
                ),
                TextRun(
                    text="Türk Borçlar Kanunu'nun ilgili hükümleri",
                    style=RunStyle(font_family="Arial", font_size_pt=11.0, italic=True, underline=True),
                ),
                TextRun(
                    text=" gereğince ",
                    style=RunStyle(font_family="Times New Roman", font_size_pt=12.0),
                ),
                TextRun(
                    text="geçersiz sayılan",
                    style=RunStyle(font_family="Times New Roman", font_size_pt=12.0, strikethrough=True),
                ),
                TextRun(
                    text=" taleplerin reddi gerekmektedir. Türkçe karakter testi: ğĞşŞıİöÖüÜçÇ.",
                    style=RunStyle(font_family="Times New Roman", font_size_pt=12.0, highlight_hex="#FFFF00"),
                ),
            ],
        )
    )

    # 3. Numaralı liste
    for i, txt in enumerate(
        [
            "Sözleşme hükümlerinin açık ihlali",
            "Bilirkişi raporu ile tespit edilen maddi zarar",
        ],
        start=1,
    ):
        doc.blocks.append(
            Paragraph(
                alignment=Alignment.LEFT,
                left_indent_pt=24.0,
                list_info=ListInfo(list_type=ListType.NUMBERED, level=0, list_id=1),
                runs=[TextRun(text=txt, style=RunStyle(font_family="Times New Roman", font_size_pt=12.0, bold=(i == 1)))],
            )
        )

    # 4. Madde işaretli liste
    doc.blocks.append(
        Paragraph(
            alignment=Alignment.LEFT,
            left_indent_pt=24.0,
            list_info=ListInfo(list_type=ListType.BULLET, level=0, list_id=2),
            runs=[TextRun(text="Ek-1: Noter tasdikli vekâletname örneği", style=RunStyle(font_family="Calibri", font_size_pt=11.0, italic=True))],
        )
    )

    # 5. Hücre birleştirmeli tablo
    tbl = Table(
        column_widths_pt=[180.0, 270.0],
        border_style=BorderStyle.SOLID,
        border_color_hex="#000000",
        rows=[
            TableRow(
                is_header=True,
                cells=[
                    TableCell(
                        col_span=2,
                        background_hex="#E2E8F0",
                        vertical_align=VerticalAlign.CENTER,
                        blocks=[
                            Paragraph(
                                alignment=Alignment.CENTER,
                                runs=[
                                    TextRun(
                                        text="TARAF VE DAVA BİLGİLERİ",
                                        style=RunStyle(font_family="Arial", font_size_pt=11.0, bold=True),
                                    )
                                ],
                            )
                        ],
                    )
                ],
            ),
            TableRow(
                cells=[
                    TableCell(
                        blocks=[
                            Paragraph(
                                runs=[TextRun(text="DAVACI", style=RunStyle(font_family="Times New Roman", font_size_pt=11.0, bold=True))]
                            )
                        ]
                    ),
                    TableCell(
                        blocks=[
                            Paragraph(
                                runs=[TextRun(text="Ahmet Yılmaz (TCKN: 12345678901)", style=RunStyle(font_family="Times New Roman", font_size_pt=11.0))]
                            )
                        ]
                    ),
                ]
            ),
            TableRow(
                cells=[
                    TableCell(
                        blocks=[
                            Paragraph(
                                runs=[TextRun(text="KONU", style=RunStyle(font_family="Times New Roman", font_size_pt=11.0, bold=True))]
                            )
                        ]
                    ),
                    TableCell(
                        blocks=[
                            Paragraph(
                                runs=[
                                    TextRun(
                                        text="Alacak ve Tazminat Talebi",
                                        style=RunStyle(font_family="Times New Roman", font_size_pt=11.0, underline=True),
                                    )
                                ]
                            )
                        ]
                    ),
                ]
            ),
        ],
    )
    doc.blocks.append(tbl)

    # 6. Gömülü görsel + Sağa yaslı imza bloğu
    doc.blocks.append(
        Paragraph(
            alignment=Alignment.RIGHT,
            space_before_pt=12.0,
            runs=[
                InlineImage(data=SAMPLE_PNG, mime_type="image/png", width_pt=24.0, height_pt=24.0, alt_text="Kaşe"),
                TextRun(text="  Davacı Vekili — Av. Örnek", style=RunStyle(font_family="Times New Roman", font_size_pt=12.0, bold=True)),
            ],
        )
    )

    return doc


def test_udf_docx_udf_roundtrip(tmp_path: Path) -> None:
    original = build_rich_legal_document()
    udf1 = tmp_path / "dilekce.udf"
    docx1 = tmp_path / "dilekce.docx"
    udf2 = tmp_path / "dilekce_geri.udf"

    write_udf(original, udf1)
    assert zipfile.is_zipfile(udf1)

    # UDF -> DOCX
    parsed_udf1 = read_udf(udf1)
    write_docx(parsed_udf1, docx1)

    # DOCX -> UDF
    parsed_docx = read_docx(docx1)
    write_udf(parsed_docx, udf2)
    final_doc = read_udf(udf2)

    # Başlık paragrafı biçim koruması
    p0 = final_doc.blocks[0]
    assert isinstance(p0, Paragraph)
    assert p0.alignment == Alignment.CENTER
    assert "HÂKİMLİĞİ'NE" in p0.plain_text()
    r0 = p0.runs[0]
    assert isinstance(r0, TextRun)
    assert r0.style.bold is True
    assert r0.style.underline is True
    assert r0.style.font_family == "Times New Roman"
    assert r0.style.font_size_pt == 13.0

    # Karışık biçimli paragraf: kalın, renk, italik, altı çizili, üstü çizili, Arial 11pt, Türkçe karakterler
    p1 = final_doc.blocks[1]
    assert isinstance(p1, Paragraph)
    assert p1.alignment == Alignment.JUSTIFY
    assert "ğĞşŞıİöÖüÜçÇ" in p1.plain_text()

    runs_by_sub = {r.text: r.style for r in p1.runs if isinstance(r, TextRun)}
    assert any("AÇIKLAMALAR" in k and st.bold and st.underline for k, st in runs_by_sub.items())
    assert any("ihtarname" in k and st.bold and st.color_hex == "#B91C1C" for k, st in runs_by_sub.items())
    assert any("Türk Borçlar Kanunu" in k and st.font_family == "Arial" and st.italic and st.underline for k, st in runs_by_sub.items())
    assert any("geçersiz sayılan" in k and st.strikethrough for k, st in runs_by_sub.items())
    assert any("ğĞşŞıİöÖüÜçÇ" in k and st.highlight_hex == "#FFFF00" for k, st in runs_by_sub.items())

    # Listeler korunuyor mu?
    p_num = final_doc.blocks[2]
    assert isinstance(p_num, Paragraph) and p_num.list_info is not None
    assert p_num.list_info.list_type == ListType.NUMBERED

    p_bul = final_doc.blocks[4]
    assert isinstance(p_bul, Paragraph) and p_bul.list_info is not None
    assert p_bul.list_info.list_type == ListType.BULLET
    assert any(isinstance(r, TextRun) and r.style.font_family == "Calibri" and r.style.italic for r in p_bul.runs)

    # Tablo ve colspan korunuyor mu?
    tbl = next(b for b in final_doc.blocks if isinstance(b, Table))
    assert len(tbl.rows) == 3
    assert tbl.rows[0].cells[0].col_span == 2
    assert tbl.rows[0].cells[0].background_hex == "#E2E8F0"
    assert "Ahmet Yılmaz" in tbl.rows[1].cells[1].plain_text()
    # Tablo içindeki altı çizili metin korunuyor mu?
    konu_para = tbl.rows[2].cells[1].blocks[0]
    assert isinstance(konu_para, Paragraph)
    assert any(isinstance(r, TextRun) and r.style.underline for r in konu_para.runs)

    # Gömülü görsel korunuyor mu?
    last_p = final_doc.blocks[-1]
    assert isinstance(last_p, Paragraph)
    assert any(isinstance(el, InlineImage) and el.data == SAMPLE_PNG for el in last_p.runs)

    # Üstbilgi / Altbilgi korunuyor mu?
    assert len(final_doc.header_blocks) >= 1
    assert "DİLEKÇE TASLAĞI" in final_doc.header_blocks[0].plain_text()
    assert len(final_doc.footer_blocks) >= 1


def test_word_style_inheritance_to_udf(tmp_path: Path) -> None:
    """Word'de Normal stiline verilen font/punto ve doğrudan kalın/altı çizili biçimi UDF'ye eksiksiz geçmeli."""
    src_docx = tmp_path / "word_belgesi.docx"
    wdoc = docx.Document()
    wdoc.styles["Normal"].font.name = "Georgia"
    wdoc.styles["Normal"].font.size = Pt(11)

    p = wdoc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r1 = p.add_run("Miras alınan Georgia 11pt metin. ")
    r2 = p.add_run("Kalın ve Altı Çizili Vurgu")
    r2.bold = True
    r2.underline = True
    r2.font.color.rgb = RGBColor(0x1D, 0x4E, 0xD8)
    wdoc.save(str(src_docx))

    res = convert_file(src_docx, "udf")
    assert res.success and res.target is not None and res.target.is_file()

    udf_doc = read_udf(res.target)
    para = udf_doc.blocks[0]
    assert isinstance(para, Paragraph)
    assert para.alignment == Alignment.JUSTIFY
    assert any(isinstance(r, TextRun) and "Georgia 11pt" in r.text and r.style.font_family == "Georgia" and r.style.font_size_pt == 11.0 for r in para.runs)
    assert any(isinstance(r, TextRun) and "Kalın ve Altı Çizili" in r.text and r.style.bold and r.style.underline and r.style.color_hex == "#1D4ED8" for r in para.runs)


def test_markdown_and_pdf_outputs(tmp_path: Path) -> None:
    doc = build_rich_legal_document()
    udf_path = tmp_path / "ornek.udf"
    write_udf(doc, udf_path)

    # Markdown testi
    md_res = convert_file(udf_path, "md")
    assert md_res.success and md_res.target is not None
    md_text = md_res.target.read_text(encoding="utf-8")
    assert "## İSTANBUL NÖBETÇİ ASLİYE HUKUK MAHKEMESİ SAYIN HÂKİMLİĞİ'NE" in md_text
    assert "**26.11.2026 tarihli ihtarname**" in md_text
    assert "<u>" in md_text
    assert "~~geçersiz sayılan~~" in md_text
    assert "| **DAVACI** | Ahmet Yılmaz (TCKN: 12345678901) |" in md_text

    # PDF testi
    pdf_res = convert_file(udf_path, "pdf")
    assert pdf_res.success and pdf_res.target is not None
    pdf_bytes = pdf_res.target.read_bytes()
    assert pdf_bytes.startswith(b"%PDF-")
    assert len(pdf_bytes) > 1500

    # Çakışma koruması: overwrite=False iken ikinci çeviri "ornek (2).md" olmalı
    md_res2 = convert_file(udf_path, "md", overwrite=False)
    assert md_res2.success and md_res2.target is not None
    assert md_res2.target.name == "ornek (2).md"


def test_markdown_to_udf_and_docx_roundtrip(tmp_path: Path) -> None:
    """Markdown -> UDF -> Markdown ve Markdown -> DOCX biçim koruması."""
    md_src = tmp_path / "dilekce.md"
    md_src.write_text(
        "# ANKARA ASLİYE TİCARET MAHKEMESİ'NE\n\n"
        "<u>**KONU:**</u> Müvekkilin **alacak talebi** ile *gecikme faizi* ve ~~reddedilen~~ kalemler.\n\n"
        "1. **Birinci bent:** Sözleşme ektedir.\n"
        "2. İkinci bent: Fatura dökümü sunulmuştur.\n\n"
        "- *Ek-1:* Vekâletname\n"
        "- Ek-2: `TBK m. 117` ihtarnamesi\n\n"
        "| Kalem | Tutar |\n"
        "| :--- | ---: |\n"
        "| **Asıl Alacak** | 150.000 TL |\n"
        "| <u>Faiz</u> | 18.500 TL |\n\n"
        "> *Bu belge Markdown kaynağından otomatik üretilmiştir.*\n",
        encoding="utf-8",
    )

    # MD -> UDF
    udf_res = convert_file(md_src, "udf")
    assert udf_res.success and udf_res.target is not None
    udf_doc = read_udf(udf_res.target)

    # Başlık kalın ve büyük punto
    p0 = udf_doc.blocks[0]
    assert isinstance(p0, Paragraph)
    assert "ANKARA ASLİYE TİCARET" in p0.plain_text()
    assert any(isinstance(r, TextRun) and r.style.bold and (r.style.font_size_pt or 0) >= 15.0 for r in p0.runs)

    # İç içe <u>**KONU:**</u>, **alacak talebi**, *gecikme faizi*, ~~reddedilen~~
    p1 = udf_doc.blocks[1]
    assert isinstance(p1, Paragraph)
    runs_p1 = [r for r in p1.runs if isinstance(r, TextRun)]
    assert any("KONU:" in r.text and r.style.bold and r.style.underline for r in runs_p1)
    assert any("alacak talebi" in r.text and r.style.bold for r in runs_p1)
    assert any("gecikme faizi" in r.text and r.style.italic for r in runs_p1)
    assert any("reddedilen" in r.text and r.style.strikethrough for r in runs_p1)

    # Numaralı ve madde işaretli listeler
    assert isinstance(udf_doc.blocks[2], Paragraph) and udf_doc.blocks[2].list_info.list_type == ListType.NUMBERED
    assert isinstance(udf_doc.blocks[4], Paragraph) and udf_doc.blocks[4].list_info.list_type == ListType.BULLET

    # Tablo ve hücre biçimleri
    tbl = next(b for b in udf_doc.blocks if isinstance(b, Table))
    assert len(tbl.rows) == 3
    assert "Asıl Alacak" in tbl.rows[1].cells[0].plain_text()
    faiz_p = tbl.rows[2].cells[0].blocks[0]
    assert isinstance(faiz_p, Paragraph)
    assert any(isinstance(r, TextRun) and r.style.underline for r in faiz_p.runs)

    # MD -> DOCX
    docx_res = convert_file(md_src, "docx")
    assert docx_res.success and docx_res.target is not None
    docx_doc = read_docx(docx_res.target)
    assert "ANKARA ASLİYE TİCARET" in docx_doc.plain_text()


def test_pdf_to_udf_docx_md_bidirectional(tmp_path: Path) -> None:
    """UDF -> PDF -> UDF / DOCX / MD tam çift yönlü doğrulama (kalın, renk, tablo, Türkçe karakter)."""
    original = build_rich_legal_document()
    udf_orig = tmp_path / "kaynak.udf"
    write_udf(original, udf_orig)

    # 1. UDF -> PDF
    pdf_res = convert_file(udf_orig, "pdf")
    assert pdf_res.success and pdf_res.target is not None
    pdf_path = pdf_res.target

    # 2. PDF -> UDF
    udf_from_pdf = convert_file(pdf_path, "udf", output_dir=tmp_path, overwrite=False)
    assert udf_from_pdf.success and udf_from_pdf.target is not None
    parsed_udf = read_udf(udf_from_pdf.target)

    full_plain = parsed_udf.plain_text()
    assert "HÂKİMLİĞİ'NE" in full_plain
    assert "26.11.2026 tarihli ihtarname" in full_plain
    assert "ğĞşŞıİöÖüÜçÇ" in full_plain
    assert "Ahmet Yılmaz" in full_plain

    # PDF'ten gelen kalın, italik, renk ve altı çizili/üstü çizili koruması
    all_runs = []
    for blk in parsed_udf.blocks:
        if isinstance(blk, Paragraph):
            all_runs.extend(r for r in blk.runs if isinstance(r, TextRun))
        elif isinstance(blk, Table):
            for rw in blk.rows:
                for cl in rw.cells:
                    for cb in cl.blocks:
                        if isinstance(cb, Paragraph):
                            all_runs.extend(r for r in cb.runs if isinstance(r, TextRun))

    assert any("ihtarname" in r.text and r.style.bold and r.style.color_hex == "#B91C1C" for r in all_runs)
    assert any("Borçlar Kanunu" in r.text and r.style.italic for r in all_runs)
    assert any("HÂKİMLİĞİ" in r.text and r.style.bold for r in all_runs)

    # 3. PDF -> DOCX ve PDF -> MD
    docx_from_pdf = convert_file(pdf_path, "docx")
    md_from_pdf = convert_file(pdf_path, "md")
    assert docx_from_pdf.success and docx_from_pdf.target is not None
    assert md_from_pdf.success and md_from_pdf.target is not None
    assert "Ahmet Yılmaz" in md_from_pdf.target.read_text(encoding="utf-8")


def test_full_bidirectional_matrix(tmp_path: Path) -> None:
    """Her formatın (udf, docx, pdf, md) diğer her formata sorunsuz dönüşüm matrisi."""
    doc = build_rich_legal_document()
    base_udf = tmp_path / "matris.udf"
    write_udf(doc, base_udf)

    # Tüm kaynak formatları üret
    sources = {"udf": base_udf}
    for fmt in ("docx", "pdf", "md"):
        r = convert_file(base_udf, fmt, output_dir=tmp_path / "seed", overwrite=True)
        assert r.success and r.target is not None
        sources[fmt] = r.target

    # Her kaynaktan diğer tüm hedeflere çevir (4 x 4 = 16 kombinasyon)
    for src_fmt, src_path in sources.items():
        for dst_fmt in ("udf", "docx", "pdf", "md", "html"):
            if src_fmt == dst_fmt:
                continue
            out_dir = tmp_path / f"{src_fmt}_to_{dst_fmt}"
            res = convert_file(src_path, dst_fmt, output_dir=out_dir, overwrite=True)
            assert res.success, f"{src_fmt} -> {dst_fmt} başarısız: {res.error}"
            assert res.target is not None and res.target.is_file() and res.target.stat().st_size > 100

