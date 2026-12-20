"""Create the sample presentation for trying out the converter.

The deck explains the converter itself, and its speaker notes become the
narration. Presentations are not stored in this repository, so run this to
make one:

    python scripts/make_demo_deck.py
"""

import argparse
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

CREAM = RGBColor(0xFA, 0xF5, 0xEC)
INK = RGBColor(0x2B, 0x2A, 0x28)
MUTED = RGBColor(0x5F, 0x5B, 0x55)
ORANGE = RGBColor(0xB9, 0x4A, 0x12)
CARD = RGBColor(0xFF, 0xFF, 0xFF)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

TITLE_FONT = "Georgia"
BODY_FONT = "Segoe UI"
DEFAULT_OUTPUT = Path(__file__).resolve().parent.parent / "demo" / "ppt-to-video-demo.pptx"


def add_text(slide, text, left, top, width, height, size, color=INK, bold=False,
             font=BODY_FONT, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.word_wrap = True
    frame.vertical_anchor = anchor
    paragraph = frame.paragraphs[0]
    paragraph.alignment = align
    run = paragraph.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = font
    run.font.color.rgb = color
    return box


def add_shape(slide, kind, left, top, width, height, fill):
    shape = slide.shapes.add_shape(kind, Inches(left), Inches(top), Inches(width), Inches(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.fill.background()
    shape.shadow.inherit = False
    return shape


def new_slide(deck, title, notes):
    slide = deck.slides.add_slide(deck.slide_layouts[5])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = CREAM
    heading = slide.shapes.title
    heading.left, heading.top = Inches(0.9), Inches(0.7)
    heading.width, heading.height = Inches(11.5), Inches(1.1)
    frame = heading.text_frame
    frame.word_wrap = True
    frame.vertical_anchor = MSO_ANCHOR.TOP
    frame.text = title
    paragraph = frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.LEFT
    paragraph.font.size = Pt(38)
    paragraph.font.name = TITLE_FONT
    paragraph.font.color.rgb = INK
    slide.notes_slide.notes_text_frame.text = notes
    return slide


def add_cards(slide, cards, top, height):
    gap = 0.35
    width = (11.5 - gap * (len(cards) - 1)) / len(cards)
    for index, (heading, body) in enumerate(cards):
        left = 0.9 + index * (width + gap)
        add_shape(slide, MSO_SHAPE.RECTANGLE, left, top, width, height, CARD)
        add_text(slide, heading, left + 0.25, top + 0.25, width - 0.5, 0.9, 22, ORANGE, True)
        add_text(slide, body, left + 0.25, top + 1.15, width - 0.5, height - 1.35, 18)


def build(output: Path) -> Path:
    deck = Presentation()
    deck.slide_width, deck.slide_height = Inches(13.333), Inches(7.5)
    deck.core_properties.title = "From slides to narrated video"
    deck.core_properties.author = "Sulagna Sasmal"

    slide = new_slide(
        deck, "From slides to narrated video",
        "This short video explains how a PowerPoint presentation becomes a narrated video. "
        "The video was made the same way: the words you hear are the speaker notes from these slides.")
    slide.shapes.title.top = Inches(2.3)
    slide.shapes.title.text_frame.paragraphs[0].font.size = Pt(54)
    add_text(slide, "A walkthrough of the PPT to MP4 converter, narrated from its own speaker notes",
             0.9, 3.6, 10.5, 1.0, 24, MUTED)

    slide = new_slide(
        deck, "Recording a walkthrough by hand takes time",
        "Recording a walkthrough by hand means capturing the screen, recording your voice, and editing the two together. "
        "When one slide changes, you often have to record that part again.")
    add_cards(slide, [
        ("Capture", "Record every screen and slide transition."),
        ("Narrate", "Record the voice, and repeat any mistakes."),
        ("Edit", "Match the sound to the picture."),
        ("Repeat", "Do it again when a slide changes."),
    ], 2.4, 3.2)

    slide = new_slide(
        deck, "Your speaker notes are the script",
        "With this converter, you write the script in the notes panel under each slide. "
        "A slide with notes is narrated. A slide without notes stays on screen for a short time, in silence.")
    add_cards(slide, [
        ("Slide with notes", "The notes are read aloud. The slide stays on screen until the narration ends."),
        ("Slide without notes", "The slide is shown in silence for two seconds by default."),
    ], 2.4, 3.2)

    slide = new_slide(
        deck, "Five steps, with no manual editing",
        "The converter works in five steps. It reads the notes, turns them into speech, and sets each slide's timing to match. "
        "PowerPoint then exports the video, and the sound and picture are joined into one file.")
    steps = ["Read the\nnotes", "Create the\nspeech", "Set the slide\ntimings", "Export the\nvideo", "Join sound\nand picture"]
    for index, label in enumerate(steps):
        left = 0.9 + index * 2.36
        circle = add_shape(slide, MSO_SHAPE.OVAL, left + 0.58, 2.6, 0.9, 0.9, ORANGE)
        frame = circle.text_frame
        frame.text = str(index + 1)
        frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        paragraph = frame.paragraphs[0]
        paragraph.alignment = PP_ALIGN.CENTER
        paragraph.font.size = Pt(26)
        paragraph.font.bold = True
        paragraph.font.name = BODY_FONT
        paragraph.font.color.rgb = WHITE
        if index < len(steps) - 1:
            add_shape(slide, MSO_SHAPE.RECTANGLE, left + 1.68, 3.03, 1.06, 0.04, ORANGE)
        add_text(slide, label, left, 3.8, 2.06, 1.0, 20, align=PP_ALIGN.CENTER)

    slide = new_slide(
        deck, "When a slide changes, update the notes",
        "When something changes, edit the slide, update its notes, and run the converter again. "
        "You get a new video without recording anything.")
    add_cards(slide, [
        ("1. Edit", "Change the slide and its notes."),
        ("2. Run", "Upload the presentation again."),
        ("3. Publish", "Download the new MP4 file."),
    ], 2.4, 2.6)

    slide = new_slide(
        deck, "Try it with your own slides",
        "To try it yourself, add notes to a presentation, upload it, and download the finished video. "
        "Thanks for watching.")
    slide.shapes.title.top = Inches(2.3)
    slide.shapes.title.text_frame.paragraphs[0].font.size = Pt(48)
    add_text(slide, "Add notes, upload the presentation, download the video", 0.9, 3.5, 10.5, 0.8, 24, MUTED)

    output.parent.mkdir(parents=True, exist_ok=True)
    deck.save(output)
    return output


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Create the sample presentation.")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    print(f"Created {build(parser.parse_args().output)}")
