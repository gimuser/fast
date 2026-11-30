#!/usr/bin/env python3
"""Build v2.pptx: a clean Swiss-minimalist academic redesign of the FAST deck.

The source slide order and French scientific content are preserved. The script
normalizes typography, colors, title treatment, spacing inside text frames and
a restrained footer, while retaining existing diagrams and visual assets.
"""
from pathlib import Path
import sys

try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.util import Inches, Pt
except ImportError:
    raise SystemExit("Install dependency: python3 -m pip install python-pptx")

NAVY = RGBColor(23, 54, 93)       # #17365D
BLUE = RGBColor(39, 132, 199)     # #2784C7
PALE_BLUE = RGBColor(234, 240, 247)
TEXT = RGBColor(37, 43, 51)       # #252B33
MUTED = RGBColor(91, 102, 115)
WHITE = RGBColor(255, 255, 255)
LIGHT_LINE = RGBColor(220, 228, 237)
OUT = "v2.pptx"
FONT = "Aptos"


def remove_shape(shape):
    element = shape._element
    element.getparent().remove(element)


def shape_fill_rgb(shape):
    try:
        if shape.fill.type is not None and shape.fill.fore_color.type is not None:
            return shape.fill.fore_color.rgb
    except (AttributeError, TypeError, ValueError):
        pass
    return None


def add_logo_placeholder(slide):
    """Keep the previously requested neutral logo placeholder; never fake a logo."""
    if any("LOGO" in getattr(s, "text", "").upper() for s in slide.shapes):
        return
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(0.42), Inches(0.18), Inches(1.22), Inches(0.54)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = PALE_BLUE
    shape.line.color.rgb = LIGHT_LINE
    shape.line.width = Pt(0.8)
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "LOGO"
    r.font.name = FONT
    r.font.size = Pt(12)
    r.font.bold = True
    r.font.color.rgb = NAVY
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    p2.space_before = Pt(0)
    r2 = p2.add_run()
    r2.text = "À INSÉRER"
    r2.font.name = FONT
    r2.font.size = Pt(6)
    r2.font.color.rgb = MUTED


def get_font_size(shape):
    sizes = []
    if not getattr(shape, "has_text_frame", False):
        return 0
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            if r.font.size:
                sizes.append(r.font.size.pt)
    return max(sizes, default=0)


def normalize_text(shape, is_title=False, preserve_white=False):
    if not getattr(shape, "has_text_frame", False):
        return
    tf = shape.text_frame
    tf.word_wrap = True
    # Small, consistent internal padding without changing slide geometry.
    tf.margin_left = max(tf.margin_left or 0, Inches(0.04))
    tf.margin_right = max(tf.margin_right or 0, Inches(0.04))
    tf.margin_top = max(tf.margin_top or 0, Inches(0.025))
    tf.margin_bottom = max(tf.margin_bottom or 0, Inches(0.025))
    for p in tf.paragraphs:
        for run in p.runs:
            run.font.name = FONT
            if is_title:
                run.font.color.rgb = NAVY
                run.font.bold = True
                if run.font.size is None or run.font.size.pt < 26:
                    run.font.size = Pt(28)
            elif preserve_white:
                run.font.color.rgb = WHITE
            else:
                run.font.color.rgb = TEXT
                if run.font.size and run.font.size.pt < 10:
                    run.font.size = Pt(10)


def add_footer(slide, number, width):
    # Avoid duplicating a footer if a previous version already has a slide marker.
    marker = f"{number:02d} /"
    if any(marker in getattr(s, "text", "") for s in slide.shapes):
        return
    y = Inches(7.17)
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.62), y, width - Inches(1.24), Pt(0.7)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = LIGHT_LINE
    line.line.fill.background()
    box = slide.shapes.add_textbox(width - Inches(1.12), Inches(7.19),
                                  Inches(0.48), Inches(0.18))
    p = box.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    r = p.add_run()
    r.text = f"{number:02d}"
    r.font.name = FONT
    r.font.size = Pt(8)
    r.font.color.rgb = MUTED


def main():
    if len(sys.argv) < 2:
        raise SystemExit("Usage: python fast_generate.py <source_pptx>")
    source = Path(sys.argv[1]).expanduser()
    if not source.is_file():
        raise SystemExit(f"Input PowerPoint not found: {source}")

    prs = Presentation(str(source))
    if len(prs.slides) < 10:
        raise SystemExit("Unexpected source deck: expected at least 10 slides.")
    width, height = prs.slide_width, prs.slide_height
    if abs(width / height - 16 / 9) > 0.03:
        raise SystemExit("Expected a 16:9 widescreen source presentation.")

    # Retain the established neutral logo placeholder on the cover.
    first = prs.slides[0]
    for shape in list(first.shapes):
        txt = getattr(shape, "text", "").strip()
        if txt == "UNIVERSITÉ SULTAN MOULAY SLIMANE":
            remove_shape(shape)
        elif txt == "Master Data Science et Sécurité des Systèmes d’Information" and shape.left / 914400 < 2.2:
            remove_shape(shape)
    add_logo_placeholder(first)

    for slide_index, slide in enumerate(prs.slides):
        # A white canvas is the consistent base for the Swiss-minimalist system.
        try:
            slide.background.fill.solid()
            slide.background.fill.fore_color.rgb = WHITE
        except (AttributeError, TypeError):
            pass

        # Identify a slide heading conservatively: a text object near the top
        # with the largest type, excluding the cover's main title treatment.
        text_shapes = [s for s in slide.shapes
                       if getattr(s, "has_text_frame", False)
                       and getattr(s, "text", "").strip()]
        title_shape = None
        if slide_index > 0:
            candidates = [s for s in text_shapes if s.top < Inches(1.55)]
            if candidates:
                title_shape = max(candidates, key=lambda s: (get_font_size(s), -s.top))

        for shape in slide.shapes:
            if not getattr(shape, "has_text_frame", False):
                continue
            txt = getattr(shape, "text", "").strip()
            if not txt:
                continue
            fill_rgb = shape_fill_rgb(shape)
            dark_filled = fill_rgb in (NAVY, BLUE)
            is_title = shape is title_shape
            normalize_text(shape, is_title=is_title, preserve_white=dark_filled)

        # Correct known contrast issues from the source deck.
        if slide_index == 0:
            for shape in slide.shapes:
                txt = getattr(shape, "text", "").strip()
                if txt.startswith("LA MÉTHODE"):
                    normalize_text(shape, is_title=True)
                elif txt in ("Function Analysis System Technique",
                             "De l’expression du besoin à l’analyse des fonctions"):
                    for p in shape.text_frame.paragraphs:
                        for run in p.runs:
                            run.font.color.rgb = MUTED
        if slide_index == 10:
            for shape in slide.shapes:
                txt = getattr(shape, "text", "").strip()
                if txt in (
                    "À retenir",
                    "FAST transforme un besoin en fonctions organisées.",
                    "Les questions Pourquoi ? et Comment ? structurent le diagramme.",
                    "Les solutions techniques sont choisies après l’analyse des fonctions."
                ):
                    normalize_text(shape, is_title=(txt == "À retenir"))

        # Add a restrained, consistent page marker on content slides only.
        if slide_index > 0:
            add_footer(slide, slide_index + 1, width)

    prs.save(OUT)
    # Re-open the output to catch corrupt or incomplete PPTX files.
    check = Presentation(OUT)
    assert len(check.slides) == len(prs.slides)
    assert abs(check.slide_width / check.slide_height - 16 / 9) < 0.03
    print(f"[OK] Created and validated {OUT}")
    print(f"[INFO] Slides preserved: {len(check.slides)}")
    print("[INFO] French content and slide order retained; neutral logo placeholder retained.")
    print("[INFO] Applied Aptos typography, navy/blue palette, white canvas and restrained footer.")


if __name__ == "__main__":
    main()
