"""
cover.py
--------------------------------------------------
Business Dashboard Portfolio

Cover Slide
Author: Zahra B.
"""
from pptx.util import Inches
from core.components import (
    add_textbox,
    add_card,
    add_kpi_card,
    add_mini_chart
)

from core.theme import (
    TITLE_LEFT,
    TITLE_TOP,
    TITLE_WIDTH,
    TITLE_HEIGHT,

    SUBTITLE_LEFT,
    SUBTITLE_TOP,
    SUBTITLE_WIDTH,
    SUBTITLE_HEIGHT,

    CARD_LEFT,
    CARD_TOP,
    CARD_WIDTH,
    CARD_HEIGHT,

    AUTHOR_LEFT,
    AUTHOR_TOP,
    AUTHOR_WIDTH,
    AUTHOR_HEIGHT,

    COLOR_PRIMARY,
    COLOR_ACCENT,
    COLOR_WARNING,
    COLOR_SUCCESS,
    COLOR_WHITE,
    LEFT_MARGIN,
    COLOR_GRAY,
)


from core.components import (
    add_textbox,
    add_card,
    add_kpi_card
)


from core.constants import (
    PRESENTATION_TITLE,
    PRESENTATION_SUBTITLE,
    AUTHOR_NAME,
    AUTHOR_TITLE,
    AUTHOR_SKILLS
)


def create_cover(slide):
    """
    ساخت اسلاید کاور
    """


    # ==============================================
    # TITLE
    # ==============================================

    add_textbox(
        slide,
        PRESENTATION_TITLE,
        TITLE_LEFT,
        TITLE_TOP,
        TITLE_WIDTH,
        TITLE_HEIGHT,
        font_size=38,
        color=COLOR_PRIMARY,
        bold=True
    )


    # ==============================================
    # SUBTITLE
    # ==============================================

    add_textbox(
        slide,
        PRESENTATION_SUBTITLE,
        SUBTITLE_LEFT,
        SUBTITLE_TOP,
        SUBTITLE_WIDTH,
        SUBTITLE_HEIGHT,
        font_size=18,
        color=COLOR_ACCENT
    )


    # ==============================================
    # DASHBOARD PREVIEW CARD
    # ==============================================

    add_card(
        slide,
        CARD_LEFT,
        CARD_TOP,
        CARD_WIDTH,
        CARD_HEIGHT
    )


    add_textbox(
    slide,
    "BUSINESS OVERVIEW",
    CARD_LEFT + Inches(0.3),
    CARD_TOP + Inches(0.25),
    Inches(3),
    Inches(0.3),
    font_size=12,
    color=COLOR_GRAY,
    bold=True
)

    # KPI Examples

    add_kpi_card(
        slide,
        "Revenue",
        "$2.4M",
        CARD_LEFT + Inches(0.3),
        CARD_TOP + Inches(0.7),
        Inches(2.1),
        Inches(1.2),
        accent_color=COLOR_ACCENT
    )


    add_kpi_card(
        slide,
        "Growth",
        "+18.6%",
        CARD_LEFT + Inches(2.7),
        CARD_TOP + Inches(0.7),
        Inches(2.1),
        Inches(1.2),
        accent_color=COLOR_SUCCESS
    )

    add_kpi_card(
        slide,
        "Users",
        "84K",
        CARD_LEFT + Inches(0.3),
        CARD_TOP + Inches(2.2),
        Inches(2.1),
        Inches(1.2),
        accent_color=COLOR_PRIMARY
    )


    add_kpi_card(
        slide,
        "Conversion",
        "6.8%",
        CARD_LEFT + Inches(2.7),
        CARD_TOP + Inches(2.2),
        Inches(2.1),
        Inches(1.2),
        accent_color=COLOR_WARNING
    )
    # ==============================================
    # MINI CHART
    # ==============================================

    add_textbox(
    slide,
    "Performance Trend",
    CARD_LEFT + Inches(0.3),
    CARD_TOP + Inches(3.5),
    Inches(2.1),
    Inches(1.2),
    font_size=12,
    color=COLOR_GRAY,
    bold=True
)


    add_mini_chart(
    slide,
    CARD_LEFT + Inches(1.0),
    CARD_TOP + Inches(4.10)
)

    # ==============================================
    # AUTHOR
    # ==============================================

    add_textbox(
    slide,
    AUTHOR_NAME,
    AUTHOR_LEFT,
    AUTHOR_TOP,
    Inches(4),
    Inches(0.25),
    font_size=14,
    color=COLOR_PRIMARY,
    bold=True
)

    add_textbox(
    slide,
    AUTHOR_TITLE,
    AUTHOR_LEFT,
    AUTHOR_TOP + Inches(0.22),
    Inches(4),
    Inches(0.25),
    font_size=11,
    color=COLOR_GRAY
)

    add_textbox(
    slide,
    AUTHOR_SKILLS,
    AUTHOR_LEFT,
    AUTHOR_TOP + Inches(0.45),
    Inches(5),
    Inches(0.25),
    font_size=10,
    color=COLOR_ACCENT
)

    add_textbox(
    slide,
    "Data-driven dashboards and business insights designed for modern organizations.",
    Inches(0.8),
    Inches(2.45),
    Inches(4.2),
    Inches(0.9),
    font_size=15,
    color=COLOR_GRAY
)