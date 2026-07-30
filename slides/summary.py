"""
summary.py
--------------------------------------------------
Business Dashboard Portfolio

Summary & Business Insights Slide
Author: Zahra B.
"""
from pptx.util import Inches

from core.theme import *
from core.constants import *
from core.components import (
    add_textbox,
    add_card
)


def create_summary(slide):
    """
    Summary & Business Insights Slide
    """


    add_textbox(
        slide,
        "Business Insights & Summary",
        LEFT_MARGIN,
        TOP_MARGIN,
        Inches(7),
        Inches(0.5),
        font_size=30,
        color=COLOR_PRIMARY,
        bold=True
    )


    add_textbox(
        slide,
        "Key findings and strategic recommendations",
        LEFT_MARGIN,
        TOP_MARGIN + Inches(0.55),
        Inches(7),
        Inches(0.3),
        font_size=14,
        color=COLOR_GRAY
    )


    # Insight Cards

    insights = [
        (
            "Revenue Growth",
            "Sales increased by 18.6% with strong monthly performance."
        ),
        (
            "Customer Performance",
            "Active users reached 128K showing positive engagement."
        ),
        (
            "Product Strategy",
            "Top categories contributed significantly to revenue."
        ),
        (
            "Recommendation",
            "Focus on high-performing segments to improve profit."
        )
    ]


    positions = [
        (0.8, 2),
        (6.8, 2),
        (0.8, 4.5),
        (6.8, 4.5)
    ]


    for (title, text), (x, y) in zip(insights, positions):

        add_card(
            slide,
            Inches(x),
            Inches(y),
            Inches(5),
            Inches(1.7)
        )


        add_textbox(
            slide,
            title,
            Inches(x + 0.25),
            Inches(y + 0.25),
            Inches(4),
            Inches(0.3),
            font_size=18,
            color=COLOR_PRIMARY,
            bold=True
        )


        add_textbox(
            slide,
            text,
            Inches(x + 0.25),
            Inches(y + 0.7),
            Inches(4.3),
            Inches(0.6),
            font_size=11,
            color=COLOR_GRAY
        )