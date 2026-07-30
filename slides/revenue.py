"""
revenue.py
--------------------------------------------------
Business Dashboard Portfolio

Revenue Analysis Slide
Author: Zahra B.
"""

from pptx.util import Inches

from core.components import (
    add_textbox,
    add_kpi_card,
    add_card,
    add_line_chart,
    add_bar_chart
)

from core.theme import *
from core.constants import *


def create_revenue(slide):

    add_textbox(
        slide,
        "Revenue Analysis",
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
        "Sales performance overview",
        LEFT_MARGIN,
        TOP_MARGIN + Inches(0.55),
        Inches(5),
        Inches(0.3),
        font_size=14,
        color=COLOR_GRAY
    )


    # KPI CARDS

    add_kpi_card(
        slide,
        "Revenue",
        "$2.4M",
        Inches(0.5),
        Inches(2.0),
        Inches(2.7),
        Inches(1),
        COLOR_ACCENT
    )

    add_kpi_card(
        slide,
        "Profit",
        "$680K",
        Inches(3.5),
        Inches(2.0),
        Inches(2.7),
        Inches(1),
        COLOR_SUCCESS
    )

    add_kpi_card(
        slide,
        "Orders",
        "12,540",
        Inches(6.5),
        Inches(2.0),
        Inches(2.7),
        Inches(1),
        COLOR_WARNING
    )

    add_kpi_card(
        slide,
        "Growth",
        "+18.6%",
        Inches(9.5),
        Inches(2.0),
        Inches(2.7),
        Inches(1),
        COLOR_PRIMARY
    )


    # LINE CHART

    add_card(
    slide,
    Inches(0.5),
    Inches(4.2),
    Inches(6.2),
    Inches(2.8)
)

    add_textbox(
        slide,
        "Monthly Revenue Trend",
        Inches(0.8),
        Inches(3.6),
        Inches(3),
        Inches(0.3),
        font_size=16,
        color=COLOR_PRIMARY,
        bold=True
    )

    add_line_chart(
    slide,
    Inches(0.8),
    Inches(5.0),
    Inches(5.5),
    Inches(2)
)


    # BAR CHART

    add_card(
    slide,
    Inches(7),
    Inches(4.2),
    Inches(5.8),
    Inches(2.8)
)

    add_textbox(
        slide,
        "Revenue by Category",
        Inches(7.3),
        Inches(3.6),
        Inches(3),
        Inches(0.3),
        font_size=16,
        color=COLOR_PRIMARY,
        bold=True
    )



    add_bar_chart(
    slide,
    Inches(7),
    Inches(4.0),
    Inches(5.2),
    Inches(3)
)