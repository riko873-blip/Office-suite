"""Generates sample.pptx used by the slides tests. Run: python3 make_fixtures.py"""
import io, struct, zlib
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor

def png(w, h, rgb):
    raw = b"".join(b"\x00" + bytes(rgb) * w for _ in range(h))
    def chunk(t, d):
        return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0)) + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b"")

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)

s = prs.slides.add_slide(prs.slide_layouts[0])
s.shapes.title.text = "Quarterly Review"
s.placeholders[1].text = "Shop scheduling update"

s = prs.slides.add_slide(prs.slide_layouts[1])
s.shapes.title.text = "Agenda"
tf = s.placeholders[1].text_frame
tf.text = "Work orders"
for t, lvl in [("Backlog", 1), ("Due this week", 1), ("Staffing", 0)]:
    p = tf.add_paragraph(); p.text = t; p.level = lvl
r = tf.paragraphs[0].runs[0]; r.font.bold = True
s.notes_slide.notes_text_frame.text = "Remember to mention overtime."

s = prs.slides.add_slide(prs.slide_layouts[6])
box = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(1), Inches(3), Inches(1.5))
box.text = "Rounded"
box.fill.solid(); box.fill.fore_color.rgb = RGBColor(0x2E, 0x75, 0xB6)
s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(5), Inches(1), Inches(2), Inches(2)).text = "Oval"
s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(8), Inches(1), Inches(3), Inches(1))
tb = s.shapes.add_textbox(Inches(1), Inches(3.5), Inches(5), Inches(1))
tb.text_frame.text = "Plain text box"
tb.text_frame.paragraphs[0].runs[0].font.size = Pt(28)
s.shapes.add_picture(io.BytesIO(png(40, 30, (200, 60, 40))), Inches(7), Inches(3.5), Inches(2), Inches(1.5))
tbl = s.shapes.add_table(3, 3, Inches(1), Inches(5), Inches(6), Inches(1.5)).table
for i in range(3):
    for j in range(3):
        tbl.cell(i, j).text = f"R{i}C{j}"
grp = s.shapes.add_group_shape()
grp.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(9), Inches(5), Inches(1), Inches(1))
grp.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(10.5), Inches(5), Inches(1), Inches(1))

prs.save("sample.pptx")
print("wrote sample.pptx")
