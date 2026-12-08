"""Masaüstündeki `ornekler/` klasörüne test edilebilir gerçekçi UDF, DOCX, PDF ve MD örnekleri üretir."""

from __future__ import annotations

import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from tests.test_roundtrip import build_rich_legal_document
from uyap_converter.converter import convert_file
from uyap_converter.udf_writer import write_udf


def main() -> None:
    out_dir = PROJECT_ROOT / "ornekler"
    out_dir.mkdir(parents=True, exist_ok=True)

    doc = build_rich_legal_document()
    sample_udf = out_dir / "Ornek_Dava_Dilekcesi.udf"
    write_udf(doc, sample_udf)

    for fmt in ("docx", "pdf", "md", "html"):
        res = convert_file(sample_udf, fmt, overwrite=True)
        status = "TAMAM" if res.success else f"HATA: {res.error}"
        print(f"UDF -> {fmt.upper():4s}: {status} ({res.target})")

    # Word, PDF ve Markdown kaynaklarından tekrar UDF'ye çevir (çift yönlü doğrulama örnekleri)
    for src_name, dst_name in (
        ("Ornek_Dava_Dilekcesi.docx", "Wordden_Gelen.udf"),
        ("Ornek_Dava_Dilekcesi.pdf", "PDFden_Gelen.udf"),
        ("Ornek_Dava_Dilekcesi.md", "Markdowndan_Gelen.udf"),
    ):
        res_back = convert_file(
            out_dir / src_name,
            "udf",
            output_file=out_dir / dst_name,
            overwrite=True,
        )
        print(f"{src_name} -> {dst_name}: {'TAMAM' if res_back.success else res_back.error}")


if __name__ == "__main__":
    main()
