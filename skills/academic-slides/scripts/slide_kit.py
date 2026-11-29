"""Reusable minimalist 16:9 academic slide layout engine built on python-pptx.

Features:
- Restrained 2-color institutional themes (5 presets + custom hex builder)
- Auto-numbered slide counters (N / Total) & dynamic top progress bar on save()
- Keyword bullet lists, Why-anchors, bottom takeaway strips, stat cards, tables
- Aspect-ratio-preserving framed image placement (zero stretching)
- Built-in Speaker Notes validator (word-count floor & truncation check)

Example:
    from slide_kit import SlideDeck, THEMES

    deck = SlideDeck(
        footer_text="Jane Doe  ·  Department Seminar 2026",
        theme=THEMES["purple_green"],
    )
    deck.add_title_slide(
        kicker="DEPARTMENT OF BIOLOGY  ·  FACULTY SEMINAR",
        title="Decoding Cellular Networks with Interpretable AI",
        speaker="Jane Doe, Ph.D.",
        affiliation="Postdoctoral Fellow · Example University",
        notes="[0:00 - 0:45] Thank you everyone for joining today...",
    )
    s2 = deck.add_content_slide(
        breadcrumb="01 · Introduction",
        title="Why Single-Cell Analysis Needs Interpretable Models",
        notes="[0:45 - 1:45] Let us begin with a quick question...",
    )
    deck.add_why_anchor(s2, "Why AI?", "High-dimensional data · Hidden cell states · Fast clinical triage")
    deck.add_bottom_line(s2, "Take-Home", "Biological features make lightweight models fast and trustworthy.")
    deck.save("seminar_deck.pptx")
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Optional, Sequence, Tuple

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


def rgb(hex_code: str) -> RGBColor:
    """Convert a '#RRGGBB' or 'RRGGBB' hex string into a python-pptx RGBColor."""
    h = hex_code.lstrip("#")
    if len(h) != 6:
        raise ValueError(f"Expected 6-character hex color, got {hex_code!r}")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


@dataclass(frozen=True)
class Theme:
    """Restrained 2-color institutional slide palette."""

    name: str
    white: RGBColor
    hero_bg: RGBColor
    card_neutral: RGBColor
    line_neutral: RGBColor
    ink: RGBColor
    slate: RGBColor
    muted: RGBColor
    primary_bg: RGBColor
    primary_bar: RGBColor
    primary_ink: RGBColor
    accent_bg: RGBColor
    accent_bar: RGBColor
    accent_ink: RGBColor
    font: str = "Segoe UI"


THEMES: dict[str, Theme] = {
    "purple_green": Theme(
        name="purple_green",
        white=rgb("#FFFFFF"),
        hero_bg=rgb("#F8F5FD"),
        card_neutral=rgb("#FAFAFC"),
        line_neutral=rgb("#E5E7EB"),
        ink=rgb("#2A1B3D"),
        slate=rgb("#4B5563"),
        muted=rgb("#8A8C9E"),
        primary_bg=rgb("#F3EAFC"),
        primary_bar=rgb("#C09EE8"),
        primary_ink=rgb("#742C8A"),
        accent_bg=rgb("#EBF9F0"),
        accent_bar=rgb("#86D6A8"),
        accent_ink=rgb("#1E7A46"),
    ),
    "navy_amber": Theme(
        name="navy_amber",
        white=rgb("#FFFFFF"),
        hero_bg=rgb("#F4F7FB"),
        card_neutral=rgb("#F9FAFB"),
        line_neutral=rgb("#E2E8F0"),
        ink=rgb("#0F2342"),
        slate=rgb("#475569"),
        muted=rgb("#8291A5"),
        primary_bg=rgb("#EAF1FB"),
        primary_bar=rgb("#7FA6DC"),
        primary_ink=rgb("#1D4E89"),
        accent_bg=rgb("#FEF6E6"),
        accent_bar=rgb("#E9B85B"),
        accent_ink=rgb("#9A5B06"),
    ),
    "crimson_slate": Theme(
        name="crimson_slate",
        white=rgb("#FFFFFF"),
        hero_bg=rgb("#FDF6F7"),
        card_neutral=rgb("#FAFAFB"),
        line_neutral=rgb("#E5E7EB"),
        ink=rgb("#2B1921"),
        slate=rgb("#4B5563"),
        muted=rgb("#8B8E98"),
        primary_bg=rgb("#FCECEF"),
        primary_bar=rgb("#DC8FA0"),
        primary_ink=rgb("#8F1D3A"),
        accent_bg=rgb("#EBF6F7"),
        accent_bar=rgb("#79BFC7"),
        accent_ink=rgb("#176670"),
    ),
    "forest_gold": Theme(
        name="forest_gold",
        white=rgb("#FFFFFF"),
        hero_bg=rgb("#F4FAF6"),
        card_neutral=rgb("#FAFBFA"),
        line_neutral=rgb("#E2E8E4"),
        ink=rgb("#182E22"),
        slate=rgb("#4A5951"),
        muted=rgb("#83948B"),
        primary_bg=rgb("#E8F5ED"),
        primary_bar=rgb("#7FC29B"),
        primary_ink=rgb("#1E6B43"),
        accent_bg=rgb("#FDF7E7"),
        accent_bar=rgb("#DFC06B"),
        accent_ink=rgb("#8B6408"),
    ),
    "indigo_coral": Theme(
        name="indigo_coral",
        white=rgb("#FFFFFF"),
        hero_bg=rgb("#F5F6FE"),
        card_neutral=rgb("#FAFAFC"),
        line_neutral=rgb("#E4E6F1"),
        ink=rgb("#1E2044"),
        slate=rgb("#4E536B"),
        muted=rgb("#8A8FA6"),
        primary_bg=rgb("#ECEEFE"),
        primary_bar=rgb("#9BA4F0"),
        primary_ink=rgb("#3B45A8"),
        accent_bg=rgb("#FFF0ED"),
        accent_bar=rgb("#F09D8C"),
        accent_ink=rgb("#B23D28"),
    ),
}


class SlideDeck:
    """High-level builder for clean, minimalist 16:9 academic presentations."""

    WIDTH_IN = 13.333
    HEIGHT_IN = 7.500

    def __init__(
        self,
        footer_text: str = "",
        theme: Theme = THEMES["purple_green"],
        font: Optional[str] = None,
    ) -> None:
        self.prs = Presentation()
        self.prs.slide_width = Inches(self.WIDTH_IN)
        self.prs.slide_height = Inches(self.HEIGHT_IN)
        self.blank_layout = self.prs.slide_layouts[6]
        self.footer_text = footer_text
        self.theme = theme
        self.font = font or theme.font
        self._chrome_refs: list[tuple[int, object, object]] = []

    # ------------------------------------------------------------------
    # Low-level primitives
    # ------------------------------------------------------------------
    def set_bg(self, slide, color: Optional[RGBColor] = None) -> None:
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = color or self.theme.white

    def add_box(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        fill: Optional[RGBColor] = None,
        border: Optional[RGBColor] = None,
        border_pt: float = 0.8,
        rounded: bool = True,
        use_default_fill: bool = True,
    ):
        shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
        shp = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
        if rounded:
            try:
                shp.adjustments[0] = 0.03
            except Exception:
                pass
        resolved_fill = fill if fill is not None else (self.theme.card_neutral if use_default_fill else None)
        if resolved_fill is None:
            shp.fill.background()
        else:
            shp.fill.solid()
            shp.fill.fore_color.rgb = resolved_fill
        if border is None or border_pt <= 0:
            shp.line.fill.background()
        else:
            shp.line.color.rgb = border
            shp.line.width = Pt(border_pt)
        shp.shadow.inherit = False
        return shp

    def add_txt(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        text: str,
        size: float = 14,
        bold: bool = False,
        italic: bool = False,
        color: Optional[RGBColor] = None,
        align=PP_ALIGN.LEFT,
        valign=MSO_ANCHOR.TOP,
        line_spacing: float = 1.15,
    ):
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = valign
        tf.margin_left = Inches(0.03)
        tf.margin_right = Inches(0.03)
        tf.margin_top = Inches(0.02)
        tf.margin_bottom = Inches(0.02)
        p = tf.paragraphs[0]
        p.alignment = align
        p.line_spacing = line_spacing
        r = p.add_run()
        r.text = text
        r.font.name = self.font
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.italic = italic
        r.font.color.rgb = color or self.theme.ink
        return tb

    def add_kw_list(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        items: Sequence[Tuple],
        size: float = 13.5,
        space_after: float = 12,
    ):
        """Add concise keyword bullets: [(keyword, detail[, highlight_bool]), ...]."""
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.04)
        tf.margin_right = Inches(0.04)
        tf.margin_top = Inches(0.02)
        tf.margin_bottom = Inches(0.02)
        for idx, item in enumerate(items):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.space_after = Pt(space_after)
            p.line_spacing = 1.2
            keyword = item[0]
            detail = item[1] if len(item) > 1 else ""
            highlight = bool(item[2]) if len(item) > 2 else False

            r_dot = p.add_run()
            r_dot.text = "▪  "
            r_dot.font.name = self.font
            r_dot.font.size = Pt(size)
            r_dot.font.bold = True
            r_dot.font.color.rgb = self.theme.accent_ink if highlight else self.theme.primary_bar

            r_k = p.add_run()
            r_k.text = keyword + ("   " if detail else "")
            r_k.font.name = self.font
            r_k.font.size = Pt(size)
            r_k.font.bold = True
            r_k.font.color.rgb = self.theme.accent_ink if highlight else self.theme.ink

            if detail:
                r_d = p.add_run()
                r_d.text = detail
                r_d.font.name = self.font
                r_d.font.size = Pt(size - 0.5)
                r_d.font.bold = False
                r_d.font.color.rgb = self.theme.slate
        return tb

    def add_pic(
        self,
        slide,
        path: str | Path,
        x: float,
        y: float,
        max_w: float,
        max_h: float,
        pad: float = 0.05,
        frame: bool = False,
        border_col: Optional[RGBColor] = None,
    ):
        """Insert an image preserving exact aspect ratio, centered inside its box."""
        img_path = str(path)
        if frame:
            self.add_box(
                slide,
                x,
                y,
                max_w,
                max_h,
                fill=self.theme.white,
                border=border_col or self.theme.line_neutral,
                border_pt=0.9,
            )
        ix, iy = x + pad, y + pad
        iw, ih = max_w - 2 * pad, max_h - 2 * pad
        with Image.open(img_path) as im:
            pw, ph = im.size
        asp = pw / ph
        basp = iw / ih
        if asp > basp:
            fw, fh = iw, iw / asp
            fx, fy = ix, iy + (ih - fh) / 2
        else:
            fh, fw = ih, ih * asp
            fx, fy = ix + (iw - fw) / 2, iy
        return slide.shapes.add_picture(img_path, Inches(fx), Inches(fy), width=Inches(fw), height=Inches(fh))

    # ------------------------------------------------------------------
    # High-level slide templates & components
    # ------------------------------------------------------------------
    def set_notes(self, slide, notes: str) -> None:
        slide.notes_slide.notes_text_frame.text = notes

    def add_title_slide(
        self,
        kicker: str,
        title: str,
        speaker: str,
        affiliation: str,
        portrait_path: Optional[str | Path] = None,
        badge_text: Optional[str] = None,
        notes: str = "",
    ):
        """Create a minimalist dual-ribbon cover slide."""
        t = self.theme
        s = self.prs.slides.add_slide(self.blank_layout)
        self.set_bg(s, t.hero_bg)
        self.add_box(s, 0, 0, 0.16, self.HEIGHT_IN, fill=t.primary_bar, border=None, rounded=False)
        self.add_box(s, 0.16, 0, 0.10, self.HEIGHT_IN, fill=t.accent_bar, border=None, rounded=False)

        has_right = bool(portrait_path or badge_text)
        title_w = 7.75 if has_right else 11.40
        if has_right:
            self.add_box(s, 8.95, 0, 4.383, self.HEIGHT_IN, fill=t.accent_bg, border=None, rounded=False)

        self.add_txt(s, 0.95, 1.12, title_w, 0.34, kicker.upper(), size=10.5, bold=True, color=t.primary_ink)
        self.add_txt(s, 0.90, 1.95, title_w, 1.90, title, size=34, bold=True, color=t.ink, valign=MSO_ANCHOR.MIDDLE)
        self.add_box(s, 0.95, 4.22, 1.10, 0.05, fill=t.primary_bar, border=None, rounded=False)
        self.add_box(s, 2.12, 4.22, 1.10, 0.05, fill=t.accent_bar, border=None, rounded=False)

        self.add_txt(s, 0.95, 4.55, title_w, 0.45, speaker, size=21, bold=True, color=t.ink)
        self.add_txt(s, 0.95, 5.05, title_w, 0.90, affiliation, size=13.5, color=t.slate)

        if portrait_path:
            self.add_pic(s, portrait_path, 9.85, 1.85, 2.58, 2.58, pad=0.06, frame=True, border_col=t.accent_bar)
        if badge_text:
            by = 4.65 if portrait_path else 3.10
            self.add_box(s, 9.55, by, 3.18, 0.86, fill=t.white, border=t.primary_bar, border_pt=0.9)
            self.add_txt(
                s, 9.65, by + 0.08, 2.98, 0.70, badge_text,
                size=11, bold=True, color=t.primary_ink, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
            )

        if notes:
            self.set_notes(s, notes)
        return s

    def add_content_slide(self, breadcrumb: str, title: str, notes: str = ""):
        """Create a standard 16:9 content slide with auto-updated progress bar and page number."""
        t = self.theme
        s = self.prs.slides.add_slide(self.blank_layout)
        slide_num = len(self.prs.slides)
        self.set_bg(s, t.white)

        # Dual-tone top progress bar (foreground width finalized in save())
        self.add_box(s, 0, 0, self.WIDTH_IN, 0.055, fill=t.primary_bg, border=None, rounded=False)
        prog_bar = self.add_box(s, 0, 0, 1.0, 0.055, fill=t.accent_bar, border=None, rounded=False)

        self.add_txt(s, 0.70, 0.27, 11.2, 0.26, breadcrumb.upper(), size=9.8, bold=True, color=t.primary_ink)
        self.add_txt(s, 0.70, 0.55, 11.93, 0.55, title, size=22.5, bold=True, color=t.ink, valign=MSO_ANCHOR.MIDDLE)
        self.add_box(s, 0.70, 1.15, 11.93, 0.015, fill=t.primary_bg, border=None, rounded=False)

        if self.footer_text:
            self.add_txt(s, 0.70, 7.12, 9.0, 0.25, self.footer_text, size=9.0, color=t.muted, valign=MSO_ANCHOR.MIDDLE)
        num_tb = self.add_txt(
            s, 11.20, 7.12, 1.43, 0.25, f"{slide_num}",
            size=9.5, bold=True, color=t.primary_ink, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE,
        )
        self._chrome_refs.append((slide_num, prog_bar, num_tb))

        if notes:
            self.set_notes(s, notes)
        return s

    def add_why_anchor(self, slide, question_label: str, keywords_text: str, y: float = 1.34) -> None:
        """Add a top rationalization banner ('Why Ecology?', 'Why Genome QC?', etc.)."""
        t = self.theme
        self.add_box(slide, 0.70, y, 11.93, 0.54, fill=t.primary_bg, border=t.primary_bar, border_pt=0.9)
        bw = max(len(question_label) * 0.105 + 0.36, 1.80)
        self.add_box(slide, 0.80, y + 0.09, bw, 0.36, fill=t.white, border=t.primary_bar, border_pt=1.0)
        self.add_txt(
            slide, 0.80, y + 0.09, bw, 0.36, question_label,
            size=10.5, bold=True, color=t.primary_ink, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
        )
        self.add_txt(
            slide, 0.80 + bw + 0.18, y + 0.07, 11.93 - bw - 0.40, 0.40, keywords_text,
            size=12.5, bold=True, color=t.ink, valign=MSO_ANCHOR.MIDDLE,
        )

    def add_bottom_line(self, slide, tag: str, message: str, mode: str = "accent", y: float = 6.42) -> None:
        """Add a single-line takeaway or transition strip along the bottom."""
        t = self.theme
        if mode in ("accent", "green"):
            bg, bar_c, txt_c = t.accent_bg, t.accent_bar, t.accent_ink
        else:
            bg, bar_c, txt_c = t.primary_bg, t.primary_bar, t.primary_ink
        self.add_box(slide, 0.70, y, 11.93, 0.54, fill=bg, border=None, rounded=False)
        self.add_box(slide, 0.70, y, 0.08, 0.54, fill=bar_c, border=None, rounded=False)
        tag_w = max(len(tag) * 0.11 + 0.22, 1.55)
        self.add_txt(slide, 0.90, y, tag_w, 0.54, tag.upper(), size=10, bold=True, color=txt_c, valign=MSO_ANCHOR.MIDDLE)
        self.add_txt(
            slide, 0.90 + tag_w + 0.10, y, 11.93 - tag_w - 0.45, 0.54, message,
            size=12.2, bold=True, color=t.ink, valign=MSO_ANCHOR.MIDDLE,
        )

    def add_stat_card(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        big_num: str,
        label: str,
        is_accent: bool = False,
    ) -> None:
        """Add a crisp KPI / benchmark metric card."""
        t = self.theme
        fill = t.accent_bg if is_accent else t.card_neutral
        bdr = t.accent_bar if is_accent else t.line_neutral
        self.add_box(slide, x, y, w, h, fill=fill, border=bdr, border_pt=1.3 if is_accent else 0.8)
        self.add_txt(
            slide, x + 0.10, y + 0.10, w - 0.20, h * 0.50, big_num,
            size=25, bold=True, color=t.accent_ink if is_accent else t.primary_ink,
            align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
        )
        self.add_txt(
            slide, x + 0.12, y + h * 0.56, w - 0.24, h * 0.38, label,
            size=11, color=t.slate, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
        )

    def add_table(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        headers: Sequence[str],
        rows: Sequence[Sequence[str]],
        highlight_row: Optional[int] = None,
        font_size: float = 11.5,
    ):
        """Add a clean minimalist table highlighting at most one winning/target row."""
        t = self.theme
        n_rows = len(rows) + 1
        n_cols = len(headers)
        tbl = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y), Inches(w), Inches(h)).table

        for c, text in enumerate(headers):
            cell = tbl.cell(0, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = t.primary_bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = str(text)
            r.font.name = self.font
            r.font.size = Pt(font_size)
            r.font.bold = True
            r.font.color.rgb = t.primary_ink

        for r_idx, row in enumerate(rows):
            is_hi = highlight_row is not None and r_idx == highlight_row
            for c, val in enumerate(row):
                cell = tbl.cell(r_idx + 1, c)
                cell.fill.solid()
                cell.fill.fore_color.rgb = t.accent_bg if is_hi else (t.white if r_idx % 2 == 0 else t.card_neutral)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                p = cell.text_frame.paragraphs[0]
                p.alignment = PP_ALIGN.LEFT if c == 0 else PP_ALIGN.CENTER
                run = p.add_run()
                run.text = str(val)
                run.font.name = self.font
                run.font.size = Pt(font_size)
                run.font.bold = is_hi or c == 0
                run.font.color.rgb = t.accent_ink if is_hi else t.ink
        return tbl

    # ------------------------------------------------------------------
    # Validation & Save
    # ------------------------------------------------------------------
    def _finalize_chrome(self) -> None:
        total = max(len(self.prs.slides), 1)
        for slide_num, prog_bar, num_tb in self._chrome_refs:
            prog_bar.width = Inches(self.WIDTH_IN * (slide_num / total))
            num_tb.text_frame.paragraphs[0].runs[0].text = f"{slide_num} / {total}"

    def validate_speaker_notes(self, min_words: int = 70, check_punctuation: bool = True) -> dict:
        """Verify every slide has complete, untruncated Speaker Notes."""
        issues: list[str] = []
        counts: list[int] = []
        for idx, sl in enumerate(self.prs.slides, 1):
            nt = sl.notes_slide.notes_text_frame.text.strip()
            wc = len(nt.split())
            counts.append(wc)
            if wc < min_words:
                issues.append(f"Slide {idx}: only {wc} words (minimum {min_words})")
            if check_punctuation and nt and nt[-1] not in ".!?\"'”’":
                issues.append(f"Slide {idx}: note may be truncated (ends with {nt[-12:]!r})")
        if issues:
            raise ValueError("Speaker Notes validation failed:\n  - " + "\n  - ".join(issues))
        total_words = sum(counts)
        return {
            "slides": len(counts),
            "min_words": min(counts) if counts else 0,
            "total_words": total_words,
            "est_minutes_135wpm": round(total_words / 135.0, 1),
        }

    def save(self, out_path: str | Path, validate_notes: bool = True, min_note_words: int = 70) -> dict:
        """Finalize dynamic slide numbering, optionally validate notes, and save .pptx."""
        self._finalize_chrome()
        stats = {}
        if validate_notes:
            stats = self.validate_speaker_notes(min_words=min_note_words)
        out = Path(out_path)
        out.parent.mkdir(parents=True, exist_ok=True)
        self.prs.save(str(out))
        return stats
