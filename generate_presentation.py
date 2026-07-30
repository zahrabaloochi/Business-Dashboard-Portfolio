"""
generate_presentation.py
--------------------------------------------------
Business Dashboard Portfolio

Main Generator
Author: Zahra B.
"""


from pptx import Presentation

from core.theme import (
    SLIDE_WIDTH,
    SLIDE_HEIGHT
)

from core.utils import (
    set_background
)

from slides.cover import (
    create_cover
)

from core.constants import (
    OUTPUT_FILE
)

from slides.executive_dashboard import create_executive_dashboard
from slides.kpi import create_kpi
from slides.revenue import create_revenue
from slides.summary import create_summary

# ==========================================================
# CREATE PRESENTATION
# ==========================================================

def create_presentation():

    """
    ساخت فایل پاورپوینت
    """

    prs = Presentation()

    # تنظیم اندازه اسلاید
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT


    # Cover Slide

    slide = prs.slides.add_slide(
        prs.slide_layouts[6]
    )

    set_background(slide)

    create_cover(slide)
  

    # Executive Dashboard Slide

    slide = prs.slides.add_slide(
        prs.slide_layouts[6]
    )

    set_background(slide)

    create_executive_dashboard(slide)


       # Revenue Slide

    slide = prs.slides.add_slide(
        prs.slide_layouts[6]
    )

    set_background(slide)

    create_revenue(slide)


    # KPI Slide

    slide = prs.slides.add_slide(
        prs.slide_layouts[6]
    )

    set_background(slide)

    create_kpi(slide)

    # Summary Slide

    slide = prs.slides.add_slide(
    prs.slide_layouts[6]
)

    set_background(slide)

    create_summary(slide)


    prs.save(
        OUTPUT_FILE
    )

    print(
        f"Presentation created: {OUTPUT_FILE}"
    )


if __name__ == "__main__":
    create_presentation() 