"""Regenerates the healthy files in test/fixtures that come from Python libraries.

    pip install python-pptx openpyxl python-docx pillow
    python scripts/generate-python-fixtures.py

All content is invented for the tests.
"""
import datetime
import io
import pathlib

import docx
import openpyxl
import pptx
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from PIL import Image
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

OUT = pathlib.Path(__file__).resolve().parent.parent / "test" / "fixtures"
WHEN = datetime.datetime(2026, 1, 1)


def picture():
    buffer = io.BytesIO()
    Image.new("RGB", (32, 24), (31, 78, 121)).save(buffer, "PNG")
    buffer.seek(0)
    return buffer


def stamp(properties):
    properties.author = properties.last_modified_by = "ooxml-repair tests"
    properties.created = properties.modified = WHEN


def make_pptx():
    deck = pptx.Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[0])
    slide.shapes.title.text = "Quarterly report"
    slide.placeholders[1].text = "Invented figures & <sample> text"
    slide = deck.slides.add_slide(deck.slide_layouts[5])
    slide.shapes.title.text = "Shapes"
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(2), Inches(3), Inches(1))
    box.fill.solid()
    box.fill.fore_color.rgb = RGBColor(0x1F, 0x4E, 0x79)
    box.text_frame.text = "Hello"
    box.text_frame.paragraphs[0].runs[0].font.size = Pt(18)
    slide.shapes.add_picture(picture(), Inches(5), Inches(2))
    table = slide.shapes.add_table(3, 3, Inches(1), Inches(4), Inches(6), Inches(1.5)).table
    for r in range(3):
        for c in range(3):
            table.cell(r, c).text = f"R{r}C{c}"
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    data = CategoryChartData()
    data.categories = ["North", "South", "East"]
    data.add_series("Sales", (19.2, 21.4, 16.7))
    slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1), Inches(6), Inches(4), data)
    slide.notes_slide.notes_text_frame.text = "Speaker notes"
    stamp(deck.core_properties)
    deck.save(OUT / "python-pptx.pptx")


def make_xlsx():
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "Sales"
    rows = [("Region", "Units", "Price"), ("North", 12, 9.5), ("South", 30, 8.25), ("East", 7, 11)]
    for row in rows:
        sheet.append(row)
    sheet["A1"].font = Font(bold=True, color="FF1F4E79")
    sheet["B2"].fill = PatternFill("solid", fgColor="FFFFEB9C")
    sheet["E1"] = "=SUM(B2:B4)"
    sheet["E2"] = "Q&A <notes>"
    sheet["E2"].hyperlink = "https://example.com/?a=1&b=2"
    sheet["E3"].comment = Comment("Check this", "tests")
    table = Table(displayName="SalesTable", ref="A1:C4")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
    sheet.add_table(table)
    sheet.merge_cells("G1:H2")
    sheet.conditional_formatting.add("B2:B4", CellIsRule(operator="greaterThan", formula=["10"], font=Font(bold=True)))
    validation = DataValidation(type="list", formula1='"yes,no"')
    sheet.add_data_validation(validation)
    validation.add("F2")
    chart = BarChart()
    chart.add_data(Reference(sheet, min_col=2, min_row=1, max_row=4), titles_from_data=True)
    chart.set_categories(Reference(sheet, min_col=1, min_row=2, max_row=4))
    sheet.add_chart(chart, "J2")
    other = book.create_sheet("Other sheet")
    other["A1"] = "='Sales'!B2*2"
    book.properties.creator = "ooxml-repair tests"
    book.properties.created = book.properties.modified = WHEN
    book.save(OUT / "openpyxl.xlsx")


def make_docx():
    document = docx.Document()
    document.add_heading("Meeting notes", 0)
    paragraph = document.add_paragraph("Plain, ")
    paragraph.add_run("bold").bold = True
    paragraph.add_run(" & <escaped>.").italic = True
    document.add_paragraph("First", style="List Bullet")
    document.add_paragraph("Second", style="List Number")
    table = document.add_table(rows=2, cols=2, style="Table Grid")
    table.cell(0, 0).text = "A"
    table.cell(1, 1).text = "B"
    document.add_picture(picture())
    document.sections[0].header.paragraphs[0].text = "Header"
    stamp(document.core_properties)
    document.save(OUT / "python-docx.docx")


OUT.mkdir(parents=True, exist_ok=True)
make_pptx()
make_xlsx()
make_docx()
