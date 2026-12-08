"""Üst Düzey Dönüştürme Orkestratörü (Tam Çift Yönlü Matris).

Desteklenen kaynak formatlar : .udf, .docx, .pdf, .md, .markdown
Desteklenen hedef formatlar  : udf, docx, pdf, md, html
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, List, Optional

from .docx_reader import read_docx
from .docx_writer import write_docx
from .html_writer import write_html
from .md_reader import read_markdown
from .md_writer import write_markdown
from .model import Document
from .pdf_reader import read_pdf
from .pdf_writer import write_pdf
from .udf_reader import read_udf
from .udf_writer import write_udf

SUPPORTED_INPUT_EXTS = {".udf", ".docx", ".pdf", ".md", ".markdown"}
SUPPORTED_OUTPUT_FORMATS = {"docx", "udf", "pdf", "md", "html"}


@dataclass
class ConversionResult:
    source: Path
    target: Optional[Path]
    target_format: str
    success: bool
    error: Optional[str] = None
    had_signature: bool = False


def load_document(source_path: str | Path) -> Document:
    src = Path(source_path)
    ext = src.suffix.lower()
    if ext == ".udf":
        return read_udf(src)
    if ext == ".docx":
        return read_docx(src)
    if ext == ".pdf":
        return read_pdf(src)
    if ext in (".md", ".markdown"):
        return read_markdown(src)
    raise ValueError(
        f"Desteklenmeyen kaynak dosya uzantısı: {ext} "
        "(Beklenen: .udf, .docx, .pdf, .md)"
    )


def save_document(doc: Document, output_path: str | Path, target_format: str) -> Path:
    fmt = target_format.lower().lstrip(".")
    out = Path(output_path)
    if fmt == "docx":
        return write_docx(doc, out)
    if fmt == "udf":
        return write_udf(doc, out)
    if fmt == "pdf":
        return write_pdf(doc, out)
    if fmt in ("md", "markdown"):
        return write_markdown(doc, out)
    if fmt in ("html", "htm"):
        return write_html(doc, out)
    raise ValueError(f"Desteklenmeyen hedef format: {target_format}")


def _resolve_output_path(
    source: Path,
    target_format: str,
    output_dir: Optional[Path] = None,
    output_file: Optional[Path] = None,
    overwrite: bool = False,
) -> Path:
    ext = ".md" if target_format in ("md", "markdown") else f".{target_format.lstrip('.')}"
    if output_file is not None:
        return output_file

    base_dir = output_dir if output_dir is not None else source.parent
    candidate = base_dir / f"{source.stem}{ext}"
    if overwrite or not candidate.exists():
        return candidate

    counter = 2
    while True:
        alt = base_dir / f"{source.stem} ({counter}){ext}"
        if not alt.exists():
            return alt
        counter += 1


def convert_file(
    source_path: str | Path,
    target_format: str,
    output_dir: Optional[str | Path] = None,
    output_file: Optional[str | Path] = None,
    overwrite: bool = False,
) -> ConversionResult:
    src = Path(source_path)
    fmt = target_format.lower().lstrip(".")
    if fmt == "markdown":
        fmt = "md"

    if not src.is_file():
        return ConversionResult(
            source=src,
            target=None,
            target_format=fmt,
            success=False,
            error=f"Dosya bulunamadı: {src}",
        )

    if fmt not in SUPPORTED_OUTPUT_FORMATS:
        return ConversionResult(
            source=src,
            target=None,
            target_format=fmt,
            success=False,
            error=f"Desteklenmeyen hedef format: {fmt}",
        )

    try:
        doc = load_document(src)
        out_path = _resolve_output_path(
            source=src,
            target_format=fmt,
            output_dir=Path(output_dir) if output_dir else None,
            output_file=Path(output_file) if output_file else None,
            overwrite=overwrite,
        )
        saved = save_document(doc, out_path, fmt)
        return ConversionResult(
            source=src,
            target=saved,
            target_format=fmt,
            success=True,
            had_signature=doc.has_signature,
        )
    except Exception as exc:
        return ConversionResult(
            source=src,
            target=None,
            target_format=fmt,
            success=False,
            error=str(exc),
        )


def convert_batch(
    sources: Iterable[str | Path],
    target_format: str,
    output_dir: Optional[str | Path] = None,
    overwrite: bool = False,
) -> List[ConversionResult]:
    results: List[ConversionResult] = []
    for src in sources:
        results.append(
            convert_file(
                source_path=src,
                target_format=target_format,
                output_dir=output_dir,
                overwrite=overwrite,
            )
        )
    return results
