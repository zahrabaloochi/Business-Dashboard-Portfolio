"""
components.py
--------------------------------------------------
Business Dashboard Portfolio

Reusable PowerPoint Components
Author: Zahra B.
"""


from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.chart.data import ChartData

from core.theme import (
    COLOR_WHITE,
    COLOR_PRIMARY,
    COLOR_GRAY,
    COLOR_ACCENT,
    COLOR_SUCCESS,
    COLOR_WARNING,
    FONT_TITLE,
    FONT_BODY,
    BODY_SIZE,
    SMALL_SIZE,
)


# ==========================================================
# TEXT BOX
# ==========================================================

def add_textbox(
    slide,
    text,
    left,
    top,
    width,
    height,
    font_size=BODY_SIZE,
    color=COLOR_PRIMARY,
    bold=False,
    font_name=FONT_BODY
):
    """
    ساخت یک باکس متن استاندارد
    """

    box = slide.shapes.add_textbox(
        left,
        top,
        width,
        height
    )

    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.margin_left = 0
    frame.margin_right = 0

    paragraph = frame.paragraphs[0]

    run = paragraph.add_run()
    run.text = text

    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color

    paragraph.alignment = PP_ALIGN.LEFT

    return box



# ==========================================================
# CARD
# ==========================================================

def add_card(
    slide,
    left,
    top,
    width,
    height,
    fill_color=COLOR_WHITE
):
    """
    ساخت کارت داشبورد
    """

    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        left,
        top,
        width,
        height
    )


    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color


    shape.line.fill.background()


    return shape



# ==========================================================
# KPI CARD
# ==========================================================

def add_kpi_card(
    slide,
    title,
    value,
    left,
    top,
    width,
    height,
    accent_color=COLOR_ACCENT
):
    """
    کارت KPI شامل:
    عنوان
    مقدار اصلی
    نوار رنگی
    """

    card = add_card(
        slide,
        left,
        top,
        width,
        height
    )

    # accent bar
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        left,
        top,
        Inches(0.08),
        height
    )

    bar.fill.solid()
    bar.fill.fore_color.rgb = accent_color
    bar.line.fill.background()


    # title

    add_textbox(
        slide,
        title,
        left + Inches(0.2),
        top + Inches(0.15),
        width - Inches(0.3),
        Inches(0.25),
        font_size=SMALL_SIZE,
        color=COLOR_GRAY
    )


    # value

    add_textbox(
        slide,
        value,
        left + Inches(0.2),
        top + Inches(0.45),
        width - Inches(0.3),
        Inches(0.5),
        font_size=28,
        color=COLOR_PRIMARY,
        bold=True
    )


    return card

def add_mini_chart(slide, left, top):
    """
    نمودار روند کوچک برای پیش نمایش داشبورد
    """

    from pptx.enum.shapes import MSO_CONNECTOR

    # ======================================================
    # Chart Container
    # ======================================================

    box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        left - Inches(0.7),
        top - Inches(0.25),
        Inches(4.6),
        Inches(1.8)
    )

    box.fill.solid()
    box.fill.fore_color.rgb = COLOR_WHITE
    box.line.color.rgb = COLOR_GRAY

    # ======================================================
    # Data
    # ======================================================

    points = [
        (0.0, 0.90),
        (0.50, 0.60),
        (1.00, 0.70),
        (1.50, 0.35),
        (2.00, 0.50),
        (2.70, 0.15),
    ]

    # ======================================================
    # Line Chart
    # ======================================================

    for i in range(len(points) - 1):

        x1 = left + Inches(points[i][0])
        y1 = top + Inches(points[i][1])

        x2 = left + Inches(points[i + 1][0])
        y2 = top + Inches(points[i + 1][1])

        line = slide.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT,
            x1,
            y1,
            x2,
            y2
        )

        line.line.color.rgb = COLOR_ACCENT
        line.line.width = Pt(2)

    # ======================================================
    # Data Points
    # ======================================================

    for x, y in points:

        circle = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            left + Inches(x) - Inches(0.04),
            top + Inches(y) - Inches(0.04),
            Inches(0.08),
            Inches(0.08)
        )

        circle.fill.solid()
        circle.fill.fore_color.rgb = COLOR_ACCENT
        circle.line.fill.background()

    # ======================================================
    # Month Labels
    # ======================================================

    labels = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"]

    for i, label in enumerate(labels):

        add_textbox(
            slide,
            label,
            left + Inches(i * 0.5) - Inches(0.08),
            top + Inches(1.05),
            Inches(0.35),
            Inches(0.2),
            font_size=8,
            color=COLOR_GRAY
        )

    # ======================================================
    # Last Value
    # ======================================================

    add_textbox(
        slide,
        "+24%",
        left + Inches(2.75),
        top - Inches(0.18),
        Inches(0.5),
        Inches(0.2),
        font_size=9,
        color=COLOR_ACCENT,
        bold=True
    )


def add_footer_tags(slide, left, top):
    """
    Footer tags for dashboard preview
    """

    text = "Analytics      Growth      Performance"

    box = slide.shapes.add_textbox(
        left,
        top,
        Inches(3.8),
        Inches(0.3)
    )

    frame = box.text_frame
    p = frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER

    run = p.add_run()
    run.text = text

    run.font.name = FONT_BODY
    run.font.size = Pt(11)
    run.font.color.rgb = COLOR_GRAY


def add_line_chart(
    slide,
    left,
    top,
    width,
    height
):
    """
    Real PowerPoint Line Chart
    """

    chart_data = CategoryChartData()

    chart_data.categories = [
        "Jan", "Feb", "Mar", "Apr",
        "May", "Jun", "Jul", "Aug",
        "Sep", "Oct", "Nov", "Dec"
    ]

    chart_data.add_series(
        "Sales",
        (
            120,
            145,
            138,
            170,
            185,
            210,
            225,
            240,
            235,
            260,
            285,
            310
        )
    )

    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.LINE_MARKERS,
        left,
        top,
        width,
        height,
        chart_data
    ).chart 

    chart.category_axis.tick_labels.font.size = Pt(9)
    chart.value_axis.tick_labels.font.size = Pt(9)   

    # حذف Legend
    chart.has_legend = False

    # حذف عنوان نمودار
    chart.has_title = False

    # حذف خطوط شبکه
    chart.value_axis.has_major_gridlines = False

    # رنگ خط
    series = chart.series[0]
    series.format.line.color.rgb = COLOR_ACCENT
    series.format.line.width = Pt(2)

    # اندازه نقاط
    series.marker.size = 7

    chart.category_axis.tick_labels.font.size = Pt(9)
    chart.value_axis.tick_labels.font.size = Pt(9)

def add_donut_chart(
    slide,
    left,
    top,
    width,
    height
):
    """
    Real PowerPoint Donut Chart
    """

    chart_data = ChartData()

    chart_data.categories = [
        "North America",
        "Europe",
        "Asia",
        "Other"
    ]

    chart_data.add_series(
        "Sales",
        (
            35,
            30,
            25,
            10
        )
    )

    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.DOUGHNUT,
        left,
        top,
        width,
        height,
        chart_data
    ).chart

    chart.has_legend = False
    chart.has_title = False


 
    series = chart.series[0]

    for idx, point in enumerate(series.points):
        point.format.fill.solid()
        point.format.fill.fore_color.rgb = [
            COLOR_ACCENT,
            COLOR_SUCCESS,
            COLOR_WARNING,
            COLOR_GRAY
        ][idx]


    

def add_legend_item(
    slide,
    text,
    color,
    left,
    top
):
    """
    Legend Item
    """

    # مربع رنگی
    square = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        left,
        top,
        Inches(0.12),
        Inches(0.12)
    )

    square.fill.solid()
    square.fill.fore_color.rgb = color
    square.line.fill.background()

    # متن
    add_textbox(
        slide,
        text,
        left + Inches(0.18),
        top - Inches(0.03),
        Inches(1.6),
        Inches(0.2),
        font_size=10,
        color=COLOR_PRIMARY
    ) 
  

def add_bar_chart(
    slide,
    left,
    top,
    width,
    height
):
    """
    Product Category Bar Chart
    """

    chart_data = ChartData()

    chart_data.categories = [
        "Electronics",
        "Furniture",
        "Office",
        "Accessories"
    ]

    chart_data.add_series(
        "Sales",
        (42, 31, 24, 18)
    )

    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        left,
        top,
        width,
        height,
        chart_data
    ).chart

    chart.has_title = False
    chart.has_legend = False

    chart.category_axis.tick_labels.font.size = Pt(8)
    chart.value_axis.tick_labels.font.size = Pt(8)

    # حذف خطوط پس زمینه نمودار
    chart.value_axis.major_gridlines.format.line.fill.background()
    chart.category_axis.major_gridlines.format.line.fill.background()

    chart.has_title = False
    chart.has_legend = False

    series = chart.series[0]

    colors = [
    COLOR_ACCENT,
    COLOR_SUCCESS,
    COLOR_WARNING,
    COLOR_GRAY,
]

    for i, point in enumerate(series.points):
        point.format.fill.solid()
        point.format.fill.fore_color.rgb = colors[i]


    chart.value_axis.major_gridlines.format.line.fill.background()
    CHART_AXIS_SIZE = 8
    chart.category_axis.tick_labels.font.size = Pt(CHART_AXIS_SIZE)


def add_top_products_table(
    slide,
    left,
    top,
    width,
    height
):
    """
    Top Products Table
    """

    rows = [
        ("Product", "Sales", "Growth"),
        ("Laptop", "$420K", "+12%"),
        ("Phone", "$350K", "+18%"),
        ("Tablet", "$210K", "+8%"),
        ("Monitor", "$160K", "+5%"),
    ]

    row_height = Inches(0.25)

    for i, row in enumerate(rows):

        y = top + row_height * i

        is_header = i == 0

        # Product column
        add_textbox(
            slide,
            row[0],
            left,
            y,
            Inches(1.5),
            row_height,
            font_size=10,
            color=COLOR_GRAY if is_header else COLOR_PRIMARY,
            bold=is_header
        )

        # Sales column
        add_textbox(
            slide,
            row[1],
            left + Inches(1.8),
            y,
            Inches(1),
            row_height,
            font_size=10,
            color=COLOR_GRAY if is_header else COLOR_PRIMARY,
            bold=is_header
        )

        # Growth column
        add_textbox(
            slide,
            row[2],
            left + Inches(3),
            y,
            Inches(1),
            row_height,
            font_size=10,
            color=COLOR_GRAY if is_header else COLOR_SUCCESS,
            bold=is_header
        )