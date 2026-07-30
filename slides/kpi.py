"""
kpi.py
--------------------------------------------------
Business Dashboard Portfolio

KPI Overview Slide
Author: Zahra B.
"""

from pptx.util import Inches

from core.components import (
    add_textbox,
    add_kpi_card,
    add_bar_chart
)

from core.theme import *
from core.constants import *


def create_kpi(slide):
    """
    KPI Overview Slide
    """


    add_textbox(
        slide,
        "Business KPI Overview",
        LEFT_MARGIN,
        TOP_MARGIN,
        Inches(6),
        Inches(0.5),
        font_size=30,
        color=COLOR_PRIMARY,
        bold=True
    )


    add_textbox(
        slide,
        "Key performance indicators summary",
        LEFT_MARGIN,
        TOP_MARGIN + Inches(0.55),
        Inches(6),
        Inches(0.3),
        font_size=14,
        color=COLOR_GRAY
    )


    add_kpi_card(
        slide,
        KPI_REVENUE,
        TOTAL_REVENUE,
        Inches(0.8),
        Inches(2),
        Inches(2.7),
        Inches(1.2),
        COLOR_ACCENT
    )


    add_kpi_card(
        slide,
        KPI_USERS,
        TOTAL_USERS,
        Inches(3.8),
        Inches(2),
        Inches(2.7),
        Inches(1.2),
        COLOR_SUCCESS
    )


    add_kpi_card(
        slide,
        KPI_GROWTH,
        GROWTH_RATE,
        Inches(6.8),
        Inches(2),
        Inches(2.7),
        Inches(1.2),
        COLOR_WARNING
    )


    add_kpi_card(
        slide,
        KPI_CONVERSION,
        CONVERSION_RATE,
        Inches(9.8),
        Inches(2),
        Inches(2.7),
        Inches(1.2),
        COLOR_PRIMARY
    )


    add_textbox(
    slide,
    "Performance by Category",
    Inches(0.8),
    Inches(4),
    Inches(4),
    Inches(0.3),
    font_size=16,
    color=COLOR_PRIMARY,
    bold=True
)

    add_bar_chart(
    slide,
    Inches(0.8),
    Inches(4.8),
    Inches(11.5),
    Inches(2.4)
)