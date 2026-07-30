"""
executive_dashboard.py
--------------------------------------------------
Business Dashboard Portfolio

Executive Dashboard Slide
Author: Zahra B.
"""

from pptx.util import Inches

from core.components import (
    add_textbox,
    add_card,
    add_kpi_card,
    add_line_chart,
    add_donut_chart,
    add_legend_item,
    add_bar_chart,
    add_top_products_table,
)

from core.theme import *
from core.constants import *
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE


def create_executive_dashboard(slide):
    """
    Executive Dashboard
    """

    add_textbox(
    slide,
    "Executive Sales Dashboard",
    LEFT_MARGIN,
    TOP_MARGIN,
    Inches(6),
    Inches(0.6),
    font_size=30,
    color=COLOR_PRIMARY,
    bold=True
)

    add_textbox(
    slide,
    "Real-time business performance overview",
    LEFT_MARGIN,
    TOP_MARGIN + Inches(0.55),
    Inches(6),
    Inches(0.3),
    font_size=14,
    color=COLOR_GRAY
)

# KPI Cards

    add_kpi_card(
        slide,
        "Total Revenue",
        "$2.4M",
        Inches(0.5),
        Inches(1.9),
        Inches(2.8),
        Inches(1.2),
        COLOR_ACCENT
    )


    add_kpi_card(
        slide,
        "Net Profit",
        "$680K",
        Inches(3.7),
        Inches(1.9),
        Inches(2.8),
        Inches(1.2),
        COLOR_SUCCESS
    )


    add_kpi_card(
        slide,
        "Total Orders",
        "12,540",
        Inches(6.9),
        Inches(1.9),
        Inches(2.8),
        Inches(1.2),
        COLOR_WARNING
    )


    add_kpi_card(
        slide,
        "Growth Rate",
        "18.5%",
        Inches(10.1),
        Inches(1.9),
        Inches(2.7),
        Inches(1.2),
        COLOR_PRIMARY
    )


    
    

    # Dashboard Sections


    # Monthly Sales

    add_card(
        slide,
        Inches(0.5),
        Inches(3.8),
        Inches(6.0),
        Inches(1.8)
    )

    
    add_textbox(
        slide,
        "Monthly Sales",
        Inches(0.7),
        Inches(3.35),
        Inches(2),
        Inches(0.3),
        font_size=16,
        color=COLOR_PRIMARY,
        bold=True
    )

    add_line_chart(
        slide,
        Inches(0.5),
        Inches(3.95),
        Inches(6.0),
        Inches(1.65)
    )


    # Sales by Region

    add_card(
            slide,
            Inches(6.8),
            Inches(3.8),
            Inches(6.0),
            Inches(1.8)
        )

    add_donut_chart(
    slide,
    Inches(8.6),
    Inches(3.85),
    Inches(2.1),
    Inches(1.6)
)

    add_legend_item(
    slide,
    "North America",
    COLOR_ACCENT,
    Inches(10.4),
    Inches(4.10)
)

    add_legend_item(
    slide,
    "Europe",
    COLOR_SUCCESS,
    Inches(10.4),
    Inches(4.40)
)

    add_legend_item(
    slide,
    "Asia",
    COLOR_WARNING,
    Inches(10.4),
    Inches(4.70)
)

    add_legend_item(
    slide,
    "Other",
    COLOR_GRAY,
    Inches(10.4),
    Inches(5.00)
)
    add_textbox(
        slide,
        "Sales by Region",
        Inches(7.0),
        Inches(3.35),
        Inches(2),
        Inches(0.3),
        font_size=16,
        color=COLOR_PRIMARY,
        bold=True
    )

  


    # Product Category

    add_card(
            slide,
            Inches(0.5),
            Inches(6.0),
            Inches(6.0),
            Inches(1.4)
        )
    
    add_bar_chart(
    slide,
    Inches(0.7),
    Inches(6.0),
    Inches(5.6),
    Inches(1.5)
)

    add_textbox(
        slide,
        "Product Category",
        Inches(0.7),
        Inches(5.65),
        Inches(2),
        Inches(0.3),
        font_size=16,
        color=COLOR_PRIMARY,
        bold=True
    )

  


    # Top Products

    add_card(
            slide,
            Inches(6.8),
            Inches(6.0),
            Inches(6.0),
            Inches(1.4)
        )

    add_top_products_table(
    slide,
    Inches(7.2),
    Inches(6.1),
    Inches(5),
    Inches(1.5)
)

    add_textbox(
        slide,
        "Top Products",
        Inches(7.0),
        Inches(5.65),
        Inches(2),
        Inches(0.3),
        font_size=16,
        color=COLOR_PRIMARY,
        bold=True
    )

