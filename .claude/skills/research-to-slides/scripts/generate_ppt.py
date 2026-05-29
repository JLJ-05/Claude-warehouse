"""Generate a PPTX file from a JSON slide definition.

Usage: python generate_ppt.py <input.json> <output.pptx>
"""

import json
import sys
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt, Emu


# ── theme constants ──────────────────────────────────────────────
PRIMARY_COLOR = RGBColor(0x1B, 0x3A, 0x5C)   # dark navy
ACCENT_COLOR = RGBColor(0x2E, 0x86, 0xC1)    # blue accent
TEXT_COLOR = RGBColor(0x33, 0x33, 0x33)       # dark gray
LIGHT_BG = RGBColor(0xF5, 0xF7, 0xFA)         # light gray-blue bg

SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)


def add_title_slide(prs, title, subtitle):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank layout

    # background
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = PRIMARY_COLOR

    # decorative accent bar at top
    bar = slide.shapes.add_shape(
        1, Inches(0), Inches(0), SLIDE_WIDTH, Inches(0.06)  # MSO_SHAPE.RECTANGLE
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = ACCENT_COLOR
    bar.line.fill.background()

    # title
    left = Inches(1.5)
    top = Inches(2.0)
    width = Inches(10.3)
    height = Inches(1.8)
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p.alignment = PP_ALIGN.CENTER

    # subtitle
    if subtitle:
        top2 = Inches(3.9)
        txBox2 = slide.shapes.add_textbox(left, top2, width, Inches(1.0))
        tf2 = txBox2.text_frame
        p2 = tf2.paragraphs[0]
        p2.text = subtitle
        p2.font.size = Pt(20)
        p2.font.color.rgb = RGBColor(0xBB, 0xCC, 0xDD)
        p2.alignment = PP_ALIGN.CENTER

    # bottom accent line
    bar2 = slide.shapes.add_shape(
        1, Inches(5), Inches(6.3), Inches(3.3), Inches(0.04)
    )
    bar2.fill.solid()
    bar2.fill.fore_color.rgb = ACCENT_COLOR
    bar2.line.fill.background()


def add_content_slide(prs, slide_title, bullets, notes_text=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank

    # top colored bar
    bar = slide.shapes.add_shape(
        1, Inches(0), Inches(0), SLIDE_WIDTH, Inches(0.06)
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = ACCENT_COLOR
    bar.line.fill.background()

    # slide number area (right side)
    num_box = slide.shapes.add_textbox(
        Inches(12.0), Inches(0.15), Inches(1.0), Inches(0.4)
    )
    nf = num_box.text_frame
    np = nf.paragraphs[0]
    np.text = str(len(prs.slides))
    np.font.size = Pt(10)
    np.font.color.rgb = RGBColor(0x99, 0x99, 0x99)
    np.alignment = PP_ALIGN.RIGHT

    # title
    left = Inches(1.2)
    top = Inches(0.8)
    width = Inches(10.9)
    txBox = slide.shapes.add_textbox(left, top, width, Inches(1.0))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = slide_title
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = PRIMARY_COLOR

    # underline below title
    ul = slide.shapes.add_shape(
        1, left, Inches(1.75), Inches(2.5), Inches(0.04)
    )
    ul.fill.solid()
    ul.fill.fore_color.rgb = ACCENT_COLOR
    ul.line.fill.background()

    # bullet points
    bullet_top = Inches(2.2)
    bullet_left = Inches(1.5)
    bullet_width = Inches(10.3)
    bullet_height = Inches(4.5)

    txBox2 = slide.shapes.add_textbox(bullet_left, bullet_top, bullet_width, bullet_height)
    tf2 = txBox2.text_frame
    tf2.word_wrap = True

    for i, bullet in enumerate(bullets):
        if i == 0:
            p2 = tf2.paragraphs[0]
        else:
            p2 = tf2.add_paragraph()

        p2.text = bullet
        p2.font.size = Pt(22)
        p2.font.color.rgb = TEXT_COLOR
        p2.space_after = Pt(14)
        p2.level = 0

        # bullet character
        p2.bullet = True
        p2.bullet_char = "●"  # ●

    # notes
    if notes_text:
        notes_slide = slide.notes_slide
        notes_slide.notes_text_frame.text = notes_text


def generate(input_path, output_path):
    data = json.loads(Path(input_path).read_text(encoding="utf-8-sig"))

    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT

    title = data.get("title", "Untitled")
    subtitle = data.get("subtitle", "")
    add_title_slide(prs, title, subtitle)

    for slide_data in data.get("slides", []):
        add_content_slide(
            prs,
            slide_data.get("title", ""),
            slide_data.get("content", []),
            slide_data.get("notes"),
        )

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    prs.save(output_path)
    print(f"PPT saved to: {output_path}")
    print(f"Total slides: {len(prs.slides)}")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("Usage: python generate_ppt.py <input.json> <output.pptx>")
        sys.exit(1)
    generate(sys.argv[1], sys.argv[2])
