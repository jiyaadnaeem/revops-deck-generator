"""
deck_builder.py — branded slide construction helpers (Claude clay/cream palette).

Usage:
    from deck_builder import (
        new_presentation, save_deck,
        add_title_slide, add_section_divider,
        add_content_slide, add_chart_text_slide,
        add_full_chart_slide, add_table_slide,
        add_two_column_slide,
        make_bar_chart_data, make_line_chart_data, make_pie_chart_data,
        format_currency, format_number, format_percent,
        sf_records_to_table,
    )
    from pptx.enum.chart import XL_CHART_TYPE

All charts are created with add_chart() — native Office charts, fully
editable in PowerPoint/Keynote (double-click to edit data).
"""

import datetime
import os

from pptx import Presentation
from pptx.chart.data import ChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt, Emu

# ── Paths ──────────────────────────────────────────────────────────────────────
_HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_PATH = os.path.join(_HERE, "templates", "corporate_template.pptx")
OUTPUTS_DIR   = os.path.join(_HERE, "outputs")

# ── Slide dimensions ───────────────────────────────────────────────────────────
SLIDE_W = Inches(13.33)
SLIDE_H = Inches(7.5)

# ── Brand Palette (Claude clay/cream) ───────────────────────────────────────────
CLAY  = RGBColor(0xD9, 0x77, 0x57)   # primary accent — header/section bars, chart series 1
INK   = RGBColor(0x1F, 0x1B, 0x16)   # dark warm ink — title/section backgrounds, table headers
SAGE  = RGBColor(0x5E, 0x8C, 0x61)   # muted green — positive deltas, chart series 2
SAND  = RGBColor(0xDD, 0xB8, 0x92)   # warm sand — subtitles, chart series 3
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
CREAM = RGBColor(0xF0, 0xE9, 0xDC)   # warm cream — alternating rows / metric boxes
TAUPE = RGBColor(0x8C, 0x81, 0x75)   # warm gray — footnotes / labels
BODY  = RGBColor(0x2A, 0x25, 0x20)   # near-black warm — body text

CHART_COLORS = [CLAY, SAGE, SAND, INK, TAUPE]

FONT = "Segoe UI"


# ══════════════════════════════════════════════════════════════════════════════
# Core helpers
# ══════════════════════════════════════════════════════════════════════════════

def new_presentation() -> Presentation:
    """Load the branded template and return a Presentation object."""
    if not os.path.exists(TEMPLATE_PATH):
        raise FileNotFoundError(
            f"Template not found at {TEMPLATE_PATH}. "
            "Run create_template.py first."
        )
    return Presentation(TEMPLATE_PATH)


def save_deck(prs: Presentation, filename: str, output_dir: str = None) -> str:
    """
    Save the presentation to the outputs directory.
    Appends a timestamp to the filename and returns the absolute path.
    """
    if output_dir is None:
        output_dir = OUTPUTS_DIR
    os.makedirs(output_dir, exist_ok=True)

    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    # Normalise filename
    base = filename.rstrip(".pptx").replace(" ", "_")
    name = f"{base}_{ts}.pptx"
    path = os.path.join(output_dir, name)
    prs.save(path)
    return path


def _blank_slide(prs: Presentation):
    """Add a blank slide (uses the last layout which is fully blank)."""
    # python-pptx default master has 11 layouts (0–10); index 6 is Blank
    blank_layout = prs.slide_layouts[6]
    return prs.slides.add_slide(blank_layout)


def _rect(slide, left, top, width, height, fill: RGBColor, no_border=True):
    """Add a solid-filled rectangle shape."""
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    shape = slide.shapes.add_shape(
        1,  # MSO_CONNECTOR_TYPE.STRAIGHT (1 == rectangle in add_shape)
        left, top, width, height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    if no_border:
        shape.line.fill.background()
    return shape


def _textbox(slide, left, top, width, height, text: str,
             font_size: float, bold=False, italic=False,
             color: RGBColor = WHITE, font_name: str = FONT,
             align=PP_ALIGN.LEFT, wrap=True):
    """Add a styled textbox."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = font_name
    return txBox


def _header_bar(slide, title: str, bg: RGBColor = INK,
                text_color: RGBColor = WHITE, bar_height=Inches(1.1)):
    """Add a full-width header bar with title text."""
    _rect(slide, 0, 0, SLIDE_W, bar_height, fill=bg)
    _textbox(slide, Inches(0.4), Inches(0.15), SLIDE_W - Inches(0.8),
             bar_height - Inches(0.1), title,
             font_size=28, bold=True, color=text_color, align=PP_ALIGN.LEFT)


def _footnote(slide, text: str):
    """Add a small footnote at the bottom of the slide."""
    _textbox(slide, Inches(0.4), Inches(7.1), SLIDE_W - Inches(0.8), Inches(0.35),
             text, font_size=9, color=TAUPE, italic=True)


def _apply_chart_colors(chart):
    """Apply brand colors to chart series in order."""
    for i, series in enumerate(chart.series):
        color = CHART_COLORS[i % len(CHART_COLORS)]
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = color


# ══════════════════════════════════════════════════════════════════════════════
# Slide builders
# ══════════════════════════════════════════════════════════════════════════════

def add_title_slide(prs: Presentation, title: str, subtitle: str = "",
                    date: str = None) -> None:
    """
    Layout: Ink full-bleed background.
    Clay left accent bar. Large white title. Sand subtitle.
    """
    slide = _blank_slide(prs)

    # Full-bleed ink background
    _rect(slide, 0, 0, SLIDE_W, SLIDE_H, fill=INK)

    # Clay left accent bar
    _rect(slide, 0, 0, Inches(0.12), SLIDE_H, fill=CLAY)

    # Title
    _textbox(slide, Inches(0.5), Inches(2.2), Inches(11), Inches(1.8),
             title, font_size=52, bold=True, color=WHITE,
             align=PP_ALIGN.LEFT)

    # Subtitle
    if subtitle:
        _textbox(slide, Inches(0.5), Inches(4.1), Inches(10), Inches(0.8),
                 subtitle, font_size=24, color=SAND, align=PP_ALIGN.LEFT)

    # Date (bottom right)
    date_text = date or datetime.date.today().strftime("%B %d, %Y")
    _textbox(slide, Inches(9.5), Inches(6.8), Inches(3.5), Inches(0.5),
             date_text, font_size=12, color=TAUPE, align=PP_ALIGN.RIGHT)

    # Thin clay bottom bar
    _rect(slide, 0, SLIDE_H - Inches(0.06), SLIDE_W, Inches(0.06), fill=CLAY)


def add_section_divider(prs: Presentation, section_title: str,
                         section_number: str = "", subtitle: str = "") -> None:
    """
    Layout: Clay full-bleed. Large section number (ghost). White title.
    """
    slide = _blank_slide(prs)

    # Full-bleed clay background
    _rect(slide, 0, 0, SLIDE_W, SLIDE_H, fill=CLAY)

    # Ghost section number
    if section_number:
        ghost = slide.shapes.add_textbox(Inches(7.5), Inches(0.5), Inches(5.5), Inches(6))
        tf = ghost.text_frame
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT
        run = p.add_run()
        run.text = section_number
        run.font.size = Pt(180)
        run.font.bold = True
        run.font.name = FONT
        from pptx.oxml.ns import qn
        from lxml import etree
        # Set transparency ~80% via solidFill XML
        rPr = run._r.get_or_add_rPr()
        solidFill = etree.SubElement(rPr, qn("a:solidFill"))
        srgb = etree.SubElement(solidFill, qn("a:srgbClr"))
        srgb.set("val", "FFFFFF")
        alpha = etree.SubElement(srgb, qn("a:alpha"))
        alpha.set("val", "20000")  # 20% opacity (80% transparent)

    # Section title
    _textbox(slide, Inches(0.6), Inches(2.8), Inches(9), Inches(1.5),
             section_title, font_size=48, bold=True, color=WHITE,
             align=PP_ALIGN.LEFT)

    # Subtitle
    if subtitle:
        _textbox(slide, Inches(0.6), Inches(4.4), Inches(9), Inches(0.8),
                 subtitle, font_size=22, color=SAND, align=PP_ALIGN.LEFT)


def add_content_slide(prs: Presentation, title: str, bullets: list,
                       footer: str = "") -> None:
    """
    Layout: White background, ink header bar.
    Bulleted list in body.
    """
    slide = _blank_slide(prs)

    # Header bar
    _header_bar(slide, title)

    # White body background (implicit — slide bg is white by default in blank layout)
    # Bullets
    body_top = Inches(1.25)
    body_h   = Inches(5.6)
    txBox = slide.shapes.add_textbox(Inches(0.5), body_top, SLIDE_W - Inches(1.0), body_h)
    tf = txBox.text_frame
    tf.word_wrap = True

    for i, bullet in enumerate(bullets):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.space_before = Pt(4)
        run = p.add_run()
        run.text = f"  \u2022  {bullet}"
        run.font.size = Pt(18)
        run.font.color.rgb = BODY
        run.font.name = FONT

    if footer:
        _footnote(slide, footer)


def add_full_chart_slide(prs: Presentation, title: str, chart_data: ChartData,
                          chart_type=XL_CHART_TYPE.COLUMN_CLUSTERED,
                          chart_title: str = "", footnote: str = "") -> None:
    """
    Layout: Full-width native editable chart below branded header.
    Double-click the chart in PowerPoint/Keynote to edit data.
    """
    slide = _blank_slide(prs)
    _header_bar(slide, title)

    chart_frame = slide.shapes.add_chart(
        chart_type,
        Inches(0.4), Inches(1.25),
        Inches(12.5), Inches(5.6),
        chart_data
    )
    chart = chart_frame.chart

    if chart_title:
        chart.has_title = True
        chart.chart_title.text_frame.text = chart_title

    chart.has_legend = len(chart_data._series) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False

    _apply_chart_colors(chart)

    if footnote:
        _footnote(slide, footnote)


def add_chart_text_slide(prs: Presentation, title: str, chart_data: ChartData,
                          bullets: list, chart_type=XL_CHART_TYPE.BAR_CLUSTERED,
                          chart_title: str = "", footnote: str = "") -> None:
    """
    Layout: Left 55% native chart, right 45% bullet text.
    """
    slide = _blank_slide(prs)
    _header_bar(slide, title)

    chart_frame = slide.shapes.add_chart(
        chart_type,
        Inches(0.3), Inches(1.3),
        Inches(7.2), Inches(5.5),
        chart_data
    )
    chart = chart_frame.chart

    if chart_title:
        chart.has_title = True
        chart.chart_title.text_frame.text = chart_title

    chart.has_legend = len(chart_data._series) > 1
    _apply_chart_colors(chart)

    # Right-side text
    txBox = slide.shapes.add_textbox(Inches(7.8), Inches(1.4), Inches(5.1), Inches(5.4))
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, bullet in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(6)
        run = p.add_run()
        run.text = f"\u2022  {bullet}"
        run.font.size = Pt(16)
        run.font.color.rgb = BODY
        run.font.name = FONT

    if footnote:
        _footnote(slide, footnote)


def add_table_slide(prs: Presentation, title: str, headers: list,
                    rows: list, footnote: str = "") -> None:
    """
    Layout: Branded table with ink header row, alternating cream rows.
    Native PowerPoint table — editable after export.
    """
    slide = _blank_slide(prs)
    _header_bar(slide, title)

    n_rows = len(rows) + 1  # +1 for header
    n_cols = len(headers)

    # Fit table height based on row count (max 20 rows before text gets tiny)
    row_h = min(Inches(0.42), Inches(5.5 / n_rows))

    table_shape = slide.shapes.add_table(
        n_rows, n_cols,
        Inches(0.4), Inches(1.3),
        Inches(12.5), row_h * n_rows
    )
    table = table_shape.table
    table.first_row = True

    # Header row
    for col_i, header in enumerate(headers):
        cell = table.cell(0, col_i)
        cell.text = header
        cell.fill.solid()
        cell.fill.fore_color.rgb = INK
        for para in cell.text_frame.paragraphs:
            para.alignment = PP_ALIGN.CENTER
            for run in para.runs:
                run.font.bold = True
                run.font.size = Pt(11)
                run.font.color.rgb = WHITE
                run.font.name = FONT

    # Data rows
    for row_i, row_data in enumerate(rows):
        bg = CREAM if row_i % 2 == 0 else WHITE
        for col_i, cell_val in enumerate(row_data):
            cell = table.cell(row_i + 1, col_i)
            cell.text = str(cell_val)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            for para in cell.text_frame.paragraphs:
                para.alignment = PP_ALIGN.LEFT
                for run in para.runs:
                    run.font.size = Pt(11)
                    run.font.color.rgb = BODY
                    run.font.name = FONT

    if footnote:
        _footnote(slide, footnote)


def add_two_column_slide(prs: Presentation, title: str,
                          left_title: str, left_bullets: list,
                          right_title: str, right_bullets: list,
                          footnote: str = "") -> None:
    """
    Layout: Two equal content columns, thin clay divider.
    """
    slide = _blank_slide(prs)
    _header_bar(slide, title)

    # Clay vertical divider
    _rect(slide, SLIDE_W / 2 - Inches(0.02), Inches(1.3),
          Inches(0.04), Inches(5.8), fill=CLAY)

    for side, col_title, bullets in [
        ("left",  left_title,  left_bullets),
        ("right", right_title, right_bullets),
    ]:
        left_x = Inches(0.4) if side == "left" else SLIDE_W / 2 + Inches(0.3)
        col_w  = SLIDE_W / 2 - Inches(0.6)

        # Column heading
        _textbox(slide, left_x, Inches(1.35), col_w, Inches(0.5),
                 col_title, font_size=16, bold=True, color=CLAY)

        # Bullets
        txBox = slide.shapes.add_textbox(left_x, Inches(1.9), col_w, Inches(5.0))
        tf = txBox.text_frame
        tf.word_wrap = True
        for i, bullet in enumerate(bullets):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.space_before = Pt(5)
            run = p.add_run()
            run.text = f"\u2022  {bullet}"
            run.font.size = Pt(16)
            run.font.color.rgb = BODY
            run.font.name = FONT

    if footnote:
        _footnote(slide, footnote)


def add_metric_slide(prs: Presentation, title: str,
                      metrics: list, footnote: str = "") -> None:
    """
    Executive summary / KPI slide. metrics is a list of dicts:
      [{"label": "Total Pipeline", "value": "$14.2M", "delta": "+12%", "positive": True}, ...]
    Up to 4 metrics displayed as large callout boxes.
    """
    slide = _blank_slide(prs)
    _header_bar(slide, title)

    n = min(len(metrics), 4)
    box_w = (SLIDE_W - Inches(0.6)) / n
    box_h = Inches(4.2)
    top   = Inches(1.8)

    for i, m in enumerate(metrics[:n]):
        left = Inches(0.3) + i * box_w

        # Box background (alternating subtle color)
        bg = CREAM if i % 2 == 0 else WHITE
        _rect(slide, left + Inches(0.05), top, box_w - Inches(0.1), box_h, fill=bg)

        # Clay top accent on each box
        _rect(slide, left + Inches(0.05), top, box_w - Inches(0.1), Inches(0.06),
              fill=CLAY)

        # Value (large)
        _textbox(slide, left + Inches(0.15), top + Inches(0.5),
                 box_w - Inches(0.2), Inches(1.5),
                 m.get("value", ""), font_size=40, bold=True,
                 color=INK, align=PP_ALIGN.CENTER)

        # Delta
        delta = m.get("delta", "")
        if delta:
            positive = m.get("positive", True)
            delta_color = SAGE if positive else RGBColor(0xE0, 0x2B, 0x2B)
            _textbox(slide, left + Inches(0.15), top + Inches(2.1),
                     box_w - Inches(0.2), Inches(0.7),
                     delta, font_size=20, bold=True,
                     color=delta_color, align=PP_ALIGN.CENTER)

        # Label
        _textbox(slide, left + Inches(0.1), top + Inches(2.9),
                 box_w - Inches(0.2), Inches(1.0),
                 m.get("label", ""), font_size=14,
                 color=TAUPE, align=PP_ALIGN.CENTER)

    if footnote:
        _footnote(slide, footnote)


# ══════════════════════════════════════════════════════════════════════════════
# Chart data factories
# ══════════════════════════════════════════════════════════════════════════════

def make_bar_chart_data(categories: list, series: dict) -> ChartData:
    """
    Build ChartData for bar/column charts.
    series = {"Series Name": [v1, v2, ...], ...}
    categories = ["Cat A", "Cat B", ...]
    """
    cd = ChartData()
    cd.categories = [str(c) for c in categories]
    for name, values in series.items():
        cd.add_series(name, [float(v or 0) for v in values])
    return cd


def make_line_chart_data(categories: list, series: dict) -> ChartData:
    """Same as make_bar_chart_data — used with XL_CHART_TYPE.LINE."""
    return make_bar_chart_data(categories, series)


def make_pie_chart_data(categories: list, values: list) -> ChartData:
    """Single-series pie/donut chart data."""
    cd = ChartData()
    cd.categories = [str(c) for c in categories]
    cd.add_series("", [float(v or 0) for v in values])
    return cd


# ══════════════════════════════════════════════════════════════════════════════
# Formatters
# ══════════════════════════════════════════════════════════════════════════════

def format_currency(value, symbol="$", decimals=0) -> str:
    """Format as $1,234,567."""
    try:
        return f"{symbol}{float(value):,.{decimals}f}"
    except (TypeError, ValueError):
        return str(value)


def format_number(value, decimals=1, suffix="") -> str:
    """Format large numbers: 1.2M, 847K, etc."""
    try:
        v = float(value)
    except (TypeError, ValueError):
        return str(value)
    if abs(v) >= 1_000_000:
        return f"{v / 1_000_000:.{decimals}f}M{suffix}"
    elif abs(v) >= 1_000:
        return f"{v / 1_000:.{decimals}f}K{suffix}"
    return f"{v:.{decimals}f}{suffix}"


def format_percent(value, decimals=1) -> str:
    """Format as percentage string."""
    try:
        return f"{float(value):.{decimals}f}%"
    except (TypeError, ValueError):
        return str(value)


# ══════════════════════════════════════════════════════════════════════════════
# Salesforce result helpers
# ══════════════════════════════════════════════════════════════════════════════

def sf_records_to_table(records: list, fields: list,
                         headers: list = None) -> tuple:
    """
    Convert Salesforce query result records to (headers, rows) for add_table_slide().

    Handles both:
      - Flat records: {"Name": "Acme", "Amount": 50000}
      - Nested records: {"Owner": {"Name": "Jane"}} — access as "Owner.Name"

    Returns (headers, rows) where rows is a list of string lists.
    """
    display_headers = headers or fields
    rows = []
    for rec in records:
        row = []
        for field in fields:
            if "." in field:
                parts = field.split(".", 1)
                parent = rec.get(parts[0])
                if isinstance(parent, dict):
                    val = parent.get(parts[1], "")
                else:
                    val = rec.get(field, "")
            else:
                val = rec.get(field, "")
            row.append("" if val is None else str(val))
        rows.append(row)
    return display_headers, rows
