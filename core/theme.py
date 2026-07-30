"""
theme.py
--------------------------------------------------
Business Dashboard Portfolio

Design System
Author: Zahra B.
"""

from pptx.dml.color import RGBColor
from pptx.util import Inches

# ==========================================================
# COLORS
# ==========================================================

COLOR_PRIMARY = RGBColor(15, 23, 42)

COLOR_ACCENT = RGBColor(37, 99, 235)

COLOR_BACKGROUND = RGBColor(248, 250, 252)

COLOR_WHITE = RGBColor(255, 255, 255)

COLOR_GRAY = RGBColor(100, 116, 139)

COLOR_SUCCESS = RGBColor(16, 185, 129)

COLOR_WARNING = RGBColor(245, 158, 11)

COLOR_DANGER = RGBColor(239, 68, 68)

# ==========================================================
# TYPOGRAPHY
# ==========================================================

FONT_TITLE = "Segoe UI"
FONT_BODY = "Segoe UI"

TITLE_SIZE = 38
SUBTITLE_SIZE = 20
BODY_SIZE = 15
SMALL_SIZE = 11


# ==========================================================
# SLIDE
# ==========================================================

SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)


# ==========================================================
# LAYOUT
# ==========================================================

LEFT_MARGIN = Inches(0.8)
RIGHT_MARGIN = Inches(0.8)

TOP_MARGIN = Inches(0.8)
BOTTOM_MARGIN = Inches(0.6)

CONTENT_WIDTH = Inches(5.4)
FULL_WIDTH = Inches(11.7)
# ==========================================================
# TITLE
# ==========================================================

TITLE_LEFT = LEFT_MARGIN
TITLE_TOP = Inches(1.0)

TITLE_WIDTH = CONTENT_WIDTH
TITLE_HEIGHT = Inches(0.8)


# ==========================================================
# SUBTITLE
# ==========================================================

SUBTITLE_LEFT = LEFT_MARGIN
SUBTITLE_TOP = Inches(1.85)

SUBTITLE_WIDTH = CONTENT_WIDTH
SUBTITLE_HEIGHT = Inches(0.5)


# ==========================================================
# AUTHOR
# ==========================================================

AUTHOR_LEFT = LEFT_MARGIN
AUTHOR_TOP = Inches(6.6)

AUTHOR_WIDTH = Inches(3)
AUTHOR_HEIGHT = Inches(0.3)


# ==========================================================
# DASHBOARD CARD
# ==========================================================

CARD_LEFT = Inches(7.25)
CARD_TOP = Inches(0.8)

CARD_WIDTH = Inches(5.3)
CARD_HEIGHT = Inches(5.9)

CARD_PADDING = Inches(0.25)

CARD_TITLE_SIZE = 14
CARD_VALUE_SIZE = 28
CARD_LABEL_SIZE = 11

# ==========================================================
# BORDER RADIUS
# ==========================================================

CARD_RADIUS = 0.18


# ==========================================================
# SPACING
# ==========================================================

SPACE_SMALL = Inches(0.15)
SPACE_MEDIUM = Inches(0.30)
SPACE_LARGE = Inches(0.60)

# ==========================================================
# EXECUTIVE DASHBOARD
# ==========================================================

DASH_TITLE_LEFT = LEFT_MARGIN
DASH_TITLE_TOP = Inches(0.6)

DASH_SUBTITLE_TOP = Inches(1.05)

KPI_TOP = Inches(1.6)

KPI_WIDTH = Inches(2.55)
KPI_HEIGHT = Inches(1.1)

KPI_GAP = Inches(0.20)

CHART_TOP = Inches(3.0)

LEFT_CHART_WIDTH = Inches(6.3)
RIGHT_CHART_WIDTH = Inches(3.9)

BOTTOM_TOP = Inches(5.0)

# Chart Typography

CHART_LABEL_FONT = FONT_BODY

CHART_AXIS_SIZE = 9
CHART_TITLE_SIZE = FONT_BODY

# ==========================
# Chart Fonts
# ==========================

CHART_TITLE_SIZE = 16
CHART_AXIS_SIZE = 9
CHART_LABEL_SIZE = 10

# ==========================
# Chart Colors
# ==========================

CHART_COLOR_1 = COLOR_ACCENT
CHART_COLOR_2 = COLOR_SUCCESS
CHART_COLOR_3 = COLOR_WARNING
CHART_COLOR_4 = COLOR_GRAY

# ==========================
# Legend
# ==========================

LEGEND_BOX_SIZE = Inches(0.12)
LEGEND_FONT_SIZE = 10


