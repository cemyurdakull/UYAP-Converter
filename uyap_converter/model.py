"""Ortak Belge Modeli (Intermediate Representation - IR).

UDF (.udf), Word (.docx), Markdown (.md), HTML ve PDF arasındaki tüm
dönüşümler bu kayıpsız orta katman üzerinden gerçekleşir.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from typing import Dict, List, Optional, Tuple, Union


class Alignment(str, Enum):
    LEFT = "left"
    CENTER = "center"
    RIGHT = "right"
    JUSTIFY = "justify"


class ListType(str, Enum):
    NONE = "none"
    BULLET = "bullet"
    NUMBERED = "numbered"


class BorderStyle(str, Enum):
    NONE = "none"
    SOLID = "solid"
    DASHED = "dashed"
    DOTTED = "dotted"
    DOUBLE = "double"


class VerticalAlign(str, Enum):
    TOP = "top"
    CENTER = "center"
    BOTTOM = "bottom"


@dataclass
class PageFormat:
    """Sayfa boyutu ve kenar boşlukları (point cinsinden, 1 cm = 28.3465 pt)."""

    width_pt: float = 595.28       # A4 genişlik (210 mm)
    height_pt: float = 841.89      # A4 yükseklik (297 mm)
    margin_left_pt: float = 70.87  # ~2.5 cm (UYAP standart: ~1.5-2.5 cm)
    margin_right_pt: float = 70.87
    margin_top_pt: float = 70.87
    margin_bottom_pt: float = 70.87
    landscape: bool = False
    header_offset_pt: float = 20.0
    footer_offset_pt: float = 20.0
    media_size_name: str = "1"     # 1 = A4

    @property
    def content_width_pt(self) -> float:
        w = self.height_pt if self.landscape else self.width_pt
        return max(72.0, w - self.margin_left_pt - self.margin_right_pt)


@dataclass
class RunStyle:
    """Karakter düzeyinde biçimlendirme özellikleri (efektif, çözümlenmiş)."""

    font_family: Optional[str] = None
    font_size_pt: Optional[float] = None
    bold: Optional[bool] = None
    italic: Optional[bool] = None
    underline: Optional[bool] = None
    strikethrough: Optional[bool] = None
    subscript: Optional[bool] = None
    superscript: Optional[bool] = None
    color_hex: Optional[str] = None       # "#RRGGBB"
    highlight_hex: Optional[str] = None   # "#RRGGBB"

    def merged_over(self, base: "RunStyle") -> "RunStyle":
        """Bu stilin tanımlı alanlarını `base` stilinin üzerine yazar."""
        return RunStyle(
            font_family=self.font_family if self.font_family is not None else base.font_family,
            font_size_pt=self.font_size_pt if self.font_size_pt is not None else base.font_size_pt,
            bold=self.bold if self.bold is not None else base.bold,
            italic=self.italic if self.italic is not None else base.italic,
            underline=self.underline if self.underline is not None else base.underline,
            strikethrough=self.strikethrough if self.strikethrough is not None else base.strikethrough,
            subscript=self.subscript if self.subscript is not None else base.subscript,
            superscript=self.superscript if self.superscript is not None else base.superscript,
            color_hex=self.color_hex if self.color_hex is not None else base.color_hex,
            highlight_hex=self.highlight_hex if self.highlight_hex is not None else base.highlight_hex,
        )

    def resolved(
        self,
        default_font: str = "Times New Roman",
        default_size: float = 12.0,
    ) -> "RunStyle":
        return RunStyle(
            font_family=self.font_family or default_font,
            font_size_pt=self.font_size_pt if self.font_size_pt is not None else default_size,
            bold=bool(self.bold),
            italic=bool(self.italic),
            underline=bool(self.underline),
            strikethrough=bool(self.strikethrough),
            subscript=bool(self.subscript),
            superscript=bool(self.superscript),
            color_hex=self.color_hex,
            highlight_hex=self.highlight_hex,
        )

    def is_same_visual(self, other: "RunStyle") -> bool:
        return (
            self.font_family == other.font_family
            and self.font_size_pt == other.font_size_pt
            and bool(self.bold) == bool(other.bold)
            and bool(self.italic) == bool(other.italic)
            and bool(self.underline) == bool(other.underline)
            and bool(self.strikethrough) == bool(other.strikethrough)
            and bool(self.subscript) == bool(other.subscript)
            and bool(self.superscript) == bool(other.superscript)
            and (self.color_hex or "").upper() == (other.color_hex or "").upper()
            and (self.highlight_hex or "").upper() == (other.highlight_hex or "").upper()
        )


@dataclass
class InlineImage:
    """Paragraf içi gömülü görsel."""

    data: bytes
    mime_type: str = "image/png"
    width_pt: Optional[float] = None
    height_pt: Optional[float] = None
    alt_text: str = ""


@dataclass
class TextRun:
    """Metin parçası (run) ve çözümlenmiş karakter biçimi."""

    text: str
    style: RunStyle = field(default_factory=RunStyle)
    is_tab: bool = False
    is_line_break: bool = False
    is_page_number: bool = False


InlineElement = Union[TextRun, InlineImage]


@dataclass
class ListInfo:
    """Madde işaretli veya numaralı liste bilgisi."""

    list_type: ListType = ListType.NONE
    level: int = 0
    list_id: int = 1
    bullet_type: str = "BULLET_TYPE_ELLIPSE"
    number_type: str = "NUMBER_TYPE_NUMBER_TRE"
    start_value: int = 1


@dataclass
class Paragraph:
    """Paragraf bloğu."""

    runs: List[InlineElement] = field(default_factory=list)
    alignment: Alignment = Alignment.LEFT
    left_indent_pt: float = 0.0
    right_indent_pt: float = 0.0
    first_line_indent_pt: float = 0.0
    line_spacing: float = 1.15         # Çarpan cinsinden (1.0, 1.15, 1.5, 2.0)
    space_before_pt: float = 0.0
    space_after_pt: float = 0.0
    heading_level: Optional[int] = None  # 1..6 (Word başlık stili varsa)
    list_info: Optional[ListInfo] = None
    page_break_before: bool = False
    keep_with_next: bool = False
    tab_stops_pt: List[float] = field(default_factory=list)
    background_hex: Optional[str] = None
    style_name: Optional[str] = None

    def plain_text(self) -> str:
        parts: List[str] = []
        for el in self.runs:
            if isinstance(el, TextRun):
                if el.is_tab:
                    parts.append("\t")
                elif el.is_line_break:
                    parts.append("\n")
                else:
                    parts.append(el.text)
        return "".join(parts)

    def coalesce_runs(self) -> None:
        """Bitişik ve aynı biçimli TextRun'ları birleştirerek temiz çıktı üretir."""
        if not self.runs:
            return
        merged: List[InlineElement] = []
        for el in self.runs:
            if (
                isinstance(el, TextRun)
                and not el.is_tab
                and not el.is_line_break
                and not el.is_page_number
                and merged
                and isinstance(merged[-1], TextRun)
                and not merged[-1].is_tab
                and not merged[-1].is_line_break
                and not merged[-1].is_page_number
                and merged[-1].style.is_same_visual(el.style)
            ):
                merged[-1].text += el.text
            else:
                merged.append(el)
        self.runs = merged


@dataclass
class TableCell:
    """Tablo hücresi."""

    blocks: List["BlockElement"] = field(default_factory=list)
    col_span: int = 1
    row_span: int = 1
    width_pt: Optional[float] = None
    background_hex: Optional[str] = None
    vertical_align: VerticalAlign = VerticalAlign.TOP
    border_style: Optional[BorderStyle] = None
    border_color_hex: Optional[str] = None
    is_merged_continuation: bool = False  # Word vMerge devam hücresi için

    def plain_text(self) -> str:
        parts: List[str] = []
        for b in self.blocks:
            if isinstance(b, Paragraph):
                parts.append(b.plain_text())
            elif isinstance(b, Table):
                parts.append(b.plain_text())
        return "\n".join(parts)


@dataclass
class TableRow:
    """Tablo satırı."""

    cells: List[TableCell] = field(default_factory=list)
    is_header: bool = False
    height_pt: Optional[float] = None


@dataclass
class Table:
    """Tablo bloğu."""

    rows: List[TableRow] = field(default_factory=list)
    column_widths_pt: List[float] = field(default_factory=list)
    border_style: BorderStyle = BorderStyle.SOLID
    border_color_hex: str = "#000000"
    border_width_pt: float = 0.5
    alignment: Alignment = Alignment.LEFT
    table_name: str = "Sabit"

    @property
    def column_count(self) -> int:
        if self.column_widths_pt:
            return len(self.column_widths_pt)
        max_cols = 0
        for r in self.rows:
            cols = sum(c.col_span for c in r.cells if not c.is_merged_continuation)
            if cols > max_cols:
                max_cols = cols
        return max_cols

    def plain_text(self) -> str:
        lines = []
        for r in self.rows:
            row_vals = [c.plain_text().replace("\n", " ") for c in r.cells if not c.is_merged_continuation]
            lines.append(" | ".join(row_vals))
        return "\n".join(lines)


@dataclass
class PageBreak:
    """Açık sayfa sonu bloğu."""


BlockElement = Union[Paragraph, Table, PageBreak]


@dataclass
class Document:
    """Tam belge modeli."""

    blocks: List[BlockElement] = field(default_factory=list)
    page_format: PageFormat = field(default_factory=PageFormat)
    header_blocks: List[BlockElement] = field(default_factory=list)
    footer_blocks: List[BlockElement] = field(default_factory=list)
    default_style: RunStyle = field(
        default_factory=lambda: RunStyle(
            font_family="Times New Roman",
            font_size_pt=12.0,
            bold=False,
            italic=False,
            underline=False,
            strikethrough=False,
        )
    )
    metadata: Dict[str, str] = field(default_factory=dict)
    has_signature: bool = False

    def plain_text(self) -> str:
        parts: List[str] = []
        for b in self.blocks:
            if isinstance(b, Paragraph):
                parts.append(b.plain_text())
            elif isinstance(b, Table):
                parts.append(b.plain_text())
            elif isinstance(b, PageBreak):
                parts.append("\f")
        return "\n".join(parts)


# ---------------------------------------------------------------------------
# Renk Dönüşüm Yardımcıları (Java Swing ARGB signed int <-> "#RRGGBB")
# ---------------------------------------------------------------------------

def java_color_to_hex(value: Optional[str]) -> Optional[str]:
    """UYAP Java Color.getRGB() signed int, '#RRGGBB' veya 'R,G,B' değerini '#RRGGBB' yapar."""
    if not value:
        return None
    s = value.strip()
    if not s:
        return None
    if s.startswith("#"):
        hex_part = s[1:]
        if len(hex_part) == 6:
            return f"#{hex_part.upper()}"
        if len(hex_part) == 8:
            return f"#{hex_part[2:].upper()}"
        return None
    if "," in s:
        parts = [p.strip() for p in s.split(",")]
        if len(parts) >= 3:
            try:
                r, g, b = int(parts[0]), int(parts[1]), int(parts[2])
                return f"#{r:02X}{g:02X}{b:02X}"
            except ValueError:
                return None
    try:
        argb = int(s) & 0xFFFFFFFF
        r = (argb >> 16) & 0xFF
        g = (argb >> 8) & 0xFF
        b = argb & 0xFF
        return f"#{r:02X}{g:02X}{b:02X}"
    except ValueError:
        return None


def hex_to_java_color(hex_color: Optional[str]) -> Optional[str]:
    """'#RRGGBB' rengini UYAP Java Swing signed 32-bit ARGB int stringine çevirir."""
    if not hex_color:
        return None
    s = hex_color.strip().lstrip("#")
    if len(s) != 6:
        return None
    try:
        rgb = int(s, 16)
    except ValueError:
        return None
    unsigned = 0xFF000000 | rgb
    signed = unsigned - 0x100000000 if unsigned >= 0x80000000 else unsigned
    return str(signed)
