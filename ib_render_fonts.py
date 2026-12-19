"""Font styling for rendered runs and font choice for rasterized text."""

import logging

from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

from render_styles import STYLE

logger = logging.getLogger("ib_renderer")


# ═══════════════════════════════════════════════════════════════════════════════
# FONT STYLER
# ═══════════════════════════════════════════════════════════════════════════════


class FontStyler:
    """Handles font styling including East Asian fonts"""

    @staticmethod
    def set_east_asian_font(element, font_name: str | None = None):
        """Set East Asian font (for Korean text) on a style or run element"""
        resolved_font = font_name or FontPolicy.resolve_korean_font()
        elm = element._element
        rPr = elm.get_or_add_rPr()
        if rPr.rFonts is None:
            rPr.get_or_add_rFonts()
        rPr.rFonts.set(qn("w:eastAsia"), resolved_font)
        # Theme attributes take precedence over explicit fonts in Word.
        for explicit, theme in (
            ("ascii", "asciiTheme"),
            ("hAnsi", "hAnsiTheme"),
            ("eastAsia", "eastAsiaTheme"),
        ):
            if rPr.rFonts.get(qn("w:" + explicit)):
                rPr.rFonts.attrib.pop(qn("w:" + theme), None)

    @staticmethod
    def apply_run_style(
        run,
        font_name: str | None = None,
        font_size: Pt | None = None,
        bold: bool | None = None,
        italic: bool | None = None,
        color: RGBColor | None = None,
        superscript: bool | None = None,
    ):
        """Apply styling to a run"""
        if font_name:
            run.font.name = font_name
        if font_size:
            run.font.size = font_size
        if bold is not None:
            run.font.bold = bold
        if italic is not None:
            run.font.italic = italic
        if color:
            run.font.color.rgb = color
        if superscript is not None:
            run.font.superscript = superscript
        FontStyler.set_east_asian_font(run, font_name=font_name)


class FontPolicy:
    """Declare Word fonts for the reader's machine, independently of raster fonts."""

    @classmethod
    def resolve_korean_font(cls, system_name: str | None = None) -> str:
        """Return the Korean font a document names: the style's, on every host.

        Until 2026-12-20 a Mac named Apple SD Gothic Neo whatever the theme or the
        institution design said, so the same source gave another document there
        and Windows readers got a font they do not have. Word for Mac ships the
        default Malgun Gothic; other Mac viewers substitute their own Korean font.

        Args:
            system_name: Kept for callers that passed a platform name; not read.

        Returns:
            The render-scoped style's Korean font.
        """
        return str(STYLE.KOREAN_FONT)
