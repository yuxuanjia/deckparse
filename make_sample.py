from pptx import Presentation
from pptx.util import Inches
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from reportlab.pdfgen.canvas import Canvas
from PIL import Image
from io import BytesIO

deck = Presentation()
pdf = Canvas("examples/parallel.pdf", pagesize=(720, 540))
for i, label in enumerate(["Garden rehearsal", "Scratch", "Movement", "Crossings"]):
    slide = deck.slides.add_slide(deck.slide_layouts[[0, 1, 2, 5][i]])
    slide.shapes.title.text = label
    if i == 1:
        slide._element.set("show", "0")
        continue
    pdf.drawString(60, 450, label)
    if i == 0:
        slide.notes_slide.notes_text_frame.text = "Check the opening cue."
        buf = BytesIO()
        Image.new("RGB", (80, 40), "#166355").save(buf, "PNG")
        slide.shapes.add_picture(buf, Inches(1), Inches(1))
    if i == 3:
        data = CategoryChartData()
        data.categories = ["A", "B"]
        data.add_series("Steps", [4, 9])
        slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, *map(Inches,[1,2,5,3]), data)
        table = slide.shapes.add_table(1, 2, *map(Inches,[7,2,2,1])).table
        table.cell(0,0).text = "Gate"
        table.cell(0,1).text = "4"
    pdf.showPage()
deck.save("examples/garden.pptx")
pdf.save()
