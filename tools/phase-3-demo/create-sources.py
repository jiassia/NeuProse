"""Build the original Word methods note, diagram and PowerPoint master for the offline demo."""

import argparse
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.oxml import parse_xml as parse_pptx_xml
from pptx.util import Pt as PptPoint


def latin_font(size):
    for name in ("arial.ttf", "DejaVuSans.ttf", "LiberationSans-Regular.ttf"):
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            continue
    return ImageFont.load_default(size=size)


def key_diagram():
    image = Image.new("RGB", (1500, 580), "#EAF2F1")
    draw = ImageDraw.Draw(image)
    ink, teal, light = "#18313F", "#0D6863", "#F8FCFB"
    label, small, title = latin_font(32), latin_font(29), latin_font(64)
    draw.text((68, 50), "A key for every value", font=title, fill=ink)
    draw.text((72, 154), "3 sites × 2 years", font=label, fill=ink)
    draw.text((1050, 154), "6 rows to check", font=label, fill=ink)
    for row in range(3):
        for column in range(2):
            x, y = 74 + 173 * column, 220 + 94 * row
            draw.rounded_rectangle((x, y, x + 152, y + 70), radius=10, fill=teal if column == 0 else "#C48134")
    draw.line((472, 351, 1003, 351), fill=teal, width=7)
    draw.polygon([(1004, 351), (970, 330), (970, 372)], fill=teal)
    draw.text((735, 286), "site + year", fill=teal, font=label, anchor="mm")
    for row in range(6):
        x, y = 1050, 219 + 45 * row
        draw.rounded_rectangle((x, y, x + 322, y + 36), radius=7, fill=light)
        draw.rounded_rectangle((x, y, x + 55, y + 36), radius=7, fill=teal if row % 2 == 0 else "#C48134")
    draw.text((72, 512), "NeuProse demo illustration", font=small, fill=ink)
    picture = BytesIO()
    image.save(picture, format="PNG")
    picture.seek(0)
    return picture


def create_manuscript(output):
    manuscript = Document()
    section = manuscript.sections[0]
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    for name, size in (("Normal", 12), ("Title", 20), ("Caption", 10)):
        style = manuscript.styles[name]
        style.font.name = "Times New Roman"
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor.from_string("18313F")
        style.element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
        style.paragraph_format.space_after = Pt(7)
    manuscript.styles["Normal"].paragraph_format.line_spacing = 1.15
    manuscript.core_properties.title = "宽表重整后的逐值核对"
    manuscript.core_properties.author = "NeuProse"
    manuscript.add_heading("宽表重整后的逐值核对", 0)
    manuscript.add_paragraph("演示方法稿。输入为 Wilson 等人（2017）图 1 的六个示例值。出处为 doi:10.1371/journal.pcbi.1005510，原文采用 CC BY 4.0 许可。")
    manuscript.add_paragraph("以站点与年份组成复合键，逐一比较重整前后的六个值。")
    manuscript.add_picture(key_diagram(), width=Inches(5.8))
    manuscript.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    manuscript.paragraphs[-1].paragraph_format.keep_with_next = True
    caption = manuscript.add_paragraph("图 1 按站点和年份逐值核对", style="Caption")
    caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
    formula = manuscript.add_paragraph()
    formula.alignment = WD_ALIGN_PARAGRAPH.CENTER
    formula._p.append(parse_xml(
        '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
        '<m:r><m:t>δ = </m:t></m:r><m:f>'
        '<m:num><m:r><m:t>N′ − N</m:t></m:r></m:num>'
        '<m:den><m:r><m:t>N</m:t></m:r></m:den></m:f></m:oMath>'
    ))
    manuscript.add_paragraph("式 1 为本演示定义的相对差异。N 来自原表，N′ 来自重整后的同键记录。当 N 为零时，改用逐值比较。")
    manuscript.add_paragraph("六个键逐一匹配且数值相等。这里的计算只验证示例数据重整前后的一致性。")
    manuscript.save(output / "manuscript-draft.docx")


def create_template(output):
    presentation = Presentation()
    presentation.slide_width = PptPoint(960)
    presentation.slide_height = PptPoint(540)
    presentation.core_properties.title = "NeuProse Lab Meeting"
    presentation.core_properties.author = "NeuProse"
    master_xml = presentation.slide_masters[0]._element
    master_xml.cSld.spTree.insert_element_before(parse_pptx_xml('''
      <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <p:nvSpPr><p:cNvPr id="901" name="Lab master footer"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="0" y="6527800"/><a:ext cx="12192000" cy="330200"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:solidFill><a:srgbClr val="18313F"/></a:solidFill><a:ln><a:noFill/></a:ln>
        </p:spPr>
        <p:txBody>
          <a:bodyPr lIns="609600" anchor="ctr"/><a:lstStyle/>
          <a:p><a:r><a:rPr sz="1100" b="1">
            <a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>
            <a:latin typeface="Arial"/>
          </a:rPr><a:t>NEUPROSE   /   LAB MEETING</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    '''), "p:extLst")
    presentation.slides.add_slide(presentation.slide_layouts[6])
    presentation.save(output / "lab-template.pptx")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    output = parser.parse_args().output
    output.mkdir(parents=True, exist_ok=True)
    create_manuscript(output)
    create_template(output)


if __name__ == "__main__":
    main()
