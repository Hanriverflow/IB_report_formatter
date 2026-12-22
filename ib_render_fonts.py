"""Font styling for rendered runs and font choice for rasterized text.

Changelog (font slots, 2026-12-20):
    - FIXED: `apply_run_style` wrote its Latin font into the East Asian slot,
      so Hangul beside Arial or Calibri was drawn in whatever the reader's
      Word substituted (Batang on a Mac). The slot now names the style's
      Korean font, or the cover or contents font where the caller says so.
    - NEW: `name_default_fonts` names the style's fonts in the document
      defaults, so no slot of any run falls through to the template theme.
"""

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
    def name_default_fonts(doc) -> None:
        """Name the style's fonts in the document defaults, with no theme reference.

        A run or style that names only some slots takes the others from here.
        Left to the template's theme they were Cambria and, for Hangul, a face
        Word picks by the theme's `ja-JP` language.

        Args:
            doc: Document made from python-docx's template, which holds the defaults.
        """
        fonts = doc.styles.element.xpath("w:docDefaults/w:rPrDefault/w:rPr")[0].get_or_add_rFonts()
        fonts.attrib.clear()
        for slot in ("ascii", "hAnsi", "cs"):
            fonts.set(qn("w:" + slot), STYLE.BODY_FONT)
        fonts.set(qn("w:eastAsia"), STYLE.KOREAN_FONT)

    @staticmethod
    def set_east_asian_font(element, font_name: str | None = None):
        """Name a Korean font in the East Asian slot of a style or run.

        Args:
            element: Style or run.
            font_name: The style's cover or contents font, where the caller sets
                it in every slot; the style's Korean font otherwise. Never a
                Latin font: it has no Hangul, so Word draws another font.
        """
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
        # The complex-script slot is never named here; it falls to the document defaults.
        rPr.rFonts.attrib.pop(qn("w:cstheme"), None)

    @staticmethod
    def apply_run_style(
        run,
        font_name: str | None = None,
        font_size: Pt | None = None,
        bold: bool | None = None,
        italic: bool | None = None,
        color: RGBColor | None = None,
        superscript: bool | None = None,
        korean_font: str | None = None,
    ):
        """Apply styling to a run.

        Args:
            font_name: Latin font; Hangul beside it is in the style's Korean font.
            korean_font: The style's cover or contents font, for every slot.
        """
        if korean_font or font_name:
            run.font.name = korean_font or font_name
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
        FontStyler.set_east_asian_font(run, font_name=korean_font)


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
