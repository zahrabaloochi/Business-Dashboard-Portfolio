"""
components.py
--------------------------------------------------
Business Dashboard Portfolio

Reusable PowerPoint Components
Author: Zahra B.
"""


from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from core.theme import COLOR_BACKGROUND, FONT_BODY

from core.theme import (
    COLOR_WHITE,
    COLOR_PRIMARY,
    COLOR_GRAY,
    FONT_TITLE,
    FONT_BODY,
    BODY_SIZE,
    SMALL_SIZE,
)
# ==========================================================
# background
# ==========================================================

def set_background(slide):
    """
    تنظیم رنگ پس زمینه اسلاید
    """

    background = slide.background

    fill = background.fill
    fill.solid()

    fill.fore_color.rgb = COLOR_BACKGROUND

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

    paragraph = frame.paragraphs[0]

    run = paragraph.add_run()
    run.text = text

    run.font.name = font_name
    run.font.size = font_size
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
    height
):
    """
    کارت KPI شامل:
    عنوان
    مقدار اصلی
    """

    card = add_card(
        slide,
        left,
        top,
        width,
        height
    )


    add_textbox(
        slide,
        title,
        left + 0.15,
        top + 0.15,
        width - 0.3,
        0.3,
        font_size=SMALL_SIZE,
        color=COLOR_GRAY
    )


    add_textbox(
        slide,
        value,
        left + 0.15,
        top + 0.45,
        width - 0.3,
        0.5,
        font_size=28,
        color=COLOR_PRIMARY,
        bold=True
    )


    return card
