"""Regenerate the synthetic demo with python-pptx, Pillow and their dependencies."""

from datetime import datetime
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt


NAVY = "18243D"
WHITE = "F4F6FA"
MINT = "61E8BC"


def without_template_thumbnail(payload):
    """Drop the preview inherited from the library's blank document."""
    thumbnail = "docProps/thumbnail.jpeg"
    root_relationships = "_rels/.rels"
    result = BytesIO()
    with ZipFile(BytesIO(payload)) as original:
        relationships = ET.fromstring(original.read(root_relationships))
        for relationship in list(relationships):
            target = relationship.get("Target", "").lstrip("/")
            if target == thumbnail and relationship.get("Type", "").endswith("/metadata/thumbnail"):
                relationships.remove(relationship)
        with ZipFile(result, "w") as cleaned:
            cleaned.comment = original.comment
            for member in original.infolist():
                if member.filename == thumbnail:
                    continue
                if member.filename == root_relationships:
                    content = ET.tostring(relationships, encoding="utf-8", xml_declaration=True)
                else:
                    content = original.read(member)
                cleaned.writestr(member, content)
    return result.getvalue()


def text(slide, message, y, size, color=WHITE):
    box = slide.shapes.add_textbox(Inches(0.8), Inches(y), Inches(8), Inches(1))
    box.text_frame.text = message
    run = box.text_frame.paragraphs[0].runs[0]
    run.font.size = Pt(size)
    run.font.name = "Arial"
    run.font.color.rgb = RGBColor.from_string(color)


def native_slide(presentation, title, label):
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor.from_string(NAVY)
    text(slide, label, 0.8, 14, MINT)
    text(slide, title, 1.5, 40)
    return slide


def main():
    presentation = Presentation()
    presentation.slide_width = Inches(10)
    presentation.slide_height = Inches(5.625)
    metadata = presentation.core_properties
    metadata.author = "Demo fixture"
    metadata.last_modified_by = ""
    metadata.title = "Field report handoff"
    metadata.created = metadata.modified = datetime(2025, 1, 1)
    slide = native_slide(presentation, "A deck you can update", "FIELD REPORT / Q1")
    table = slide.shapes.add_table(3, 2, Inches(1), Inches(3), Inches(8), Inches(1.4)).table
    for row, pair in enumerate((("Survey", "Responses"), ("January", "24"), ("February", "31"))):
        for col, value in enumerate(pair):
            table.cell(row, col).text = value
    slide.notes_slide.notes_text_frame.text = "Explain how comparable the response windows are."

    flat = presentation.slides.add_slide(presentation.slide_layouts[6])
    picture = Image.new("RGB", (960, 540), "#" + NAVY)
    draw = ImageDraw.Draw(picture)
    draw.text((85, 90), "FIELD REPORT / Q1", fill="#" + MINT, font=ImageFont.load_default(size=20))
    draw.text((85, 160), "A deck you can update?", fill="#" + WHITE, font=ImageFont.load_default(size=55))
    draw.rounded_rectangle((90, 300, 870, 400), 12, fill="#2B416A")
    draw.text((115, 327), "Responses: 24 in January, 31 in February", fill="#" + WHITE,
              font=ImageFont.load_default(size=31))
    image = BytesIO()
    picture.save(image, "PNG")
    image.seek(0)
    flat.shapes.add_picture(image, 0, 0, presentation.slide_width, presentation.slide_height)

    backup = native_slide(presentation, "Fieldwork schedule", "APPENDIX")
    backup._element.set("show", "0")
    result = BytesIO()
    presentation.save(result)
    Path(__file__).with_name("field-report.pptx").write_bytes(without_template_thumbnail(result.getvalue()))


if __name__ == "__main__":
    main()
