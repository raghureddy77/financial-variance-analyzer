"""report_exporter.py — exports variance analysis to PowerPoint and PDF."""
import io
from datetime import datetime
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER

from variance_engine import VarianceSummary

NAVY  = RGBColor(0x1E, 0x27, 0x61)
ICE   = RGBColor(0xCA, 0xDC, 0xFC)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GREEN = RGBColor(0x2E, 0x7D, 0x32)
RED   = RGBColor(0xC6, 0x28, 0x28)
GREY  = RGBColor(0x55, 0x55, 0x55)

SLIDE_W = Inches(13.33)
SLIDE_H = Inches(7.5)


def _fmt(n: float) -> str:
    sign = "+" if n > 0 else ""
    return f"${sign}{n:,.0f}"


def _add_rect(slide, left, top, width, height, fill_rgb):
    shape = slide.shapes.add_shape(1, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_rgb
    shape.line.fill.background()
    return shape


def _add_text(slide, text, left, top, width, height,
              size=14, bold=False, color=WHITE, align=PP_ALIGN.LEFT, wrap=True):
    txb = slide.shapes.add_textbox(left, top, width, height)
    txb.word_wrap = wrap
    tf = txb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    return txb


# ── PowerPoint ────────────────────────────────────────────────────────────────

def export_pptx(summary: VarianceSummary, commentary: str) -> bytes:
    prs = Presentation()
    prs.slide_width  = SLIDE_W
    prs.slide_height = SLIDE_H
    blank = prs.slide_layouts[6]

    _slide_cover(prs, blank)
    _slide_kpi(prs, blank, summary)
    _slide_category(prs, blank, summary)
    _slide_movers(prs, blank, summary)
    _slide_commentary(prs, blank, commentary)

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def _slide_cover(prs, layout):
    s = prs.slides.add_slide(layout)
    _add_rect(s, 0, 0, SLIDE_W, SLIDE_H, NAVY)
    _add_text(s, "Financial Variance Analysis",
              Inches(1), Inches(2.2), Inches(11), Inches(1.2),
              size=44, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    _add_text(s, f"Budget vs Actuals  ·  {datetime.now().strftime('%B %Y')}",
              Inches(1), Inches(3.5), Inches(11), Inches(0.6),
              size=18, color=ICE, align=PP_ALIGN.CENTER)
    _add_text(s, "Prepared by Financial Variance Analyzer",
              Inches(1), Inches(6.5), Inches(11), Inches(0.5),
              size=11, color=ICE, align=PP_ALIGN.CENTER)


def _slide_kpi(prs, layout, s: VarianceSummary):
    sl = prs.slides.add_slide(layout)
    _add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, RGBColor(0xF5, 0xF7, 0xFF))
    _add_rect(sl, 0, 0, SLIDE_W, Inches(1.1), NAVY)
    _add_text(sl, "Performance Overview", Inches(0.5), Inches(0.25),
              Inches(12), Inches(0.7), size=24, bold=True, color=WHITE)

    kpis = [
        ("Total Budget",  f"${s.total_budget/1e6:.2f}M",  ""),
        ("Total Actuals", f"${s.total_actuals/1e6:.2f}M", ""),
        ("Variance ($)",  _fmt(s.total_variance),          "pos" if s.total_variance >= 0 else "neg"),
        ("Variance (%)",  f"{s.variance_pct:+.1%}",        "pos" if s.variance_pct >= 0 else "neg"),
    ]
    card_w, card_h = Inches(2.8), Inches(2.0)
    gap = Inches(0.4)
    start_x = Inches(0.65)
    for i, (label, value, sentiment) in enumerate(kpis):
        x = start_x + i * (card_w + gap)
        y = Inches(1.8)
        _add_rect(sl, x, y, card_w, card_h, WHITE)
        val_color = (GREEN if sentiment == "pos" else RED) if sentiment else NAVY
        _add_text(sl, value, x + Inches(0.15), y + Inches(0.25),
                  card_w - Inches(0.3), Inches(0.9),
                  size=28, bold=True, color=val_color, align=PP_ALIGN.CENTER)
        _add_text(sl, label, x + Inches(0.15), y + Inches(1.25),
                  card_w - Inches(0.3), Inches(0.5),
                  size=13, color=GREY, align=PP_ALIGN.CENTER)


def _slide_category(prs, layout, s: VarianceSummary):
    sl = prs.slides.add_slide(layout)
    _add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, RGBColor(0xF5, 0xF7, 0xFF))
    _add_rect(sl, 0, 0, SLIDE_W, Inches(1.1), NAVY)
    _add_text(sl, "Category Breakdown", Inches(0.5), Inches(0.25),
              Inches(12), Inches(0.7), size=24, bold=True, color=WHITE)

    cols   = ["Category", "Budget", "Actuals", "Variance $", "Variance %"]
    col_x  = [Inches(0.4), Inches(2.8), Inches(5.2), Inches(7.6), Inches(10.1)]
    col_w  = [Inches(2.2)] * 5
    header_y = Inches(1.3)
    _add_rect(sl, Inches(0.3), header_y, Inches(12.5), Inches(0.45), NAVY)
    for i, col in enumerate(cols):
        _add_text(sl, col, col_x[i], header_y + Inches(0.05), col_w[i], Inches(0.4),
                  size=11, bold=True, color=WHITE)

    for row_i, (cat, v) in enumerate(s.category_stats.items()):
        y = header_y + Inches(0.5) + row_i * Inches(0.55)
        bg = RGBColor(0xE8, 0xEC, 0xFF) if row_i % 2 == 0 else WHITE
        _add_rect(sl, Inches(0.3), y, Inches(12.5), Inches(0.5), bg)
        vc = GREEN if v["variance"] >= 0 else RED
        vals = [
            (cat, NAVY),
            (f"${v['budget']:,.0f}", GREY),
            (f"${v['actuals']:,.0f}", GREY),
            (_fmt(v["variance"]), vc),
            (f"{v['variance_pct']:+.1%}", vc),
        ]
        for i, (txt, clr) in enumerate(vals):
            _add_text(sl, txt, col_x[i], y + Inches(0.07), col_w[i], Inches(0.4),
                      size=11, bold=(i == 0), color=clr)


def _slide_movers(prs, layout, s: VarianceSummary):
    sl = prs.slides.add_slide(layout)
    _add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, RGBColor(0xF5, 0xF7, 0xFF))
    _add_rect(sl, 0, 0, SLIDE_W, Inches(1.1), NAVY)
    _add_text(sl, "Top Variance Drivers", Inches(0.5), Inches(0.25),
              Inches(12), Inches(0.7), size=24, bold=True, color=WHITE)

    def _panel(title, items, color, left):
        _add_rect(sl, left, Inches(1.3), Inches(5.8), Inches(0.5), color)
        _add_text(sl, title, left + Inches(0.15), Inches(1.35),
                  Inches(5.5), Inches(0.4), size=14, bold=True, color=WHITE)
        for i, row in enumerate(items):
            y = Inches(2.0) + i * Inches(1.4)
            _add_rect(sl, left, y, Inches(5.8), Inches(1.2), WHITE)
            _add_text(sl, row["Sub-Category"], left + Inches(0.15), y + Inches(0.1),
                      Inches(5.5), Inches(0.45), size=13, bold=True, color=NAVY)
            _add_text(sl,
                      f"{row['Category']}  |  {_fmt(row['Variance ($)'])}  ({row['Variance (%)']:+.1%})",
                      left + Inches(0.15), y + Inches(0.55),
                      Inches(5.5), Inches(0.4), size=11, color=color)

    _panel("Adverse Variances",   s.top_adverse,   RED,   Inches(0.4))
    _panel("Favorable Variances", s.top_favorable, GREEN, Inches(6.8))


def _slide_commentary(prs, layout, commentary: str):
    sl = prs.slides.add_slide(layout)
    _add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, RGBColor(0xF5, 0xF7, 0xFF))
    _add_rect(sl, 0, 0, SLIDE_W, Inches(1.1), NAVY)
    _add_text(sl, "Executive Commentary", Inches(0.5), Inches(0.25),
              Inches(12), Inches(0.7), size=24, bold=True, color=WHITE)
    _add_rect(sl, Inches(0.5), Inches(1.3), Inches(12.3), Inches(5.7), WHITE)
    _add_text(sl, commentary,
              Inches(0.7), Inches(1.5), Inches(11.9), Inches(5.3),
              size=13, color=NAVY, align=PP_ALIGN.LEFT, wrap=True)


# ── PDF (ReportLab) ───────────────────────────────────────────────────────────

def export_pdf(summary: VarianceSummary, commentary: str) -> bytes:
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4,
                            leftMargin=2*cm, rightMargin=2*cm,
                            topMargin=2*cm, bottomMargin=2*cm)

    styles = getSampleStyleSheet()
    navy_hex = "#1E2761"

    title_style = ParagraphStyle("title", parent=styles["Heading1"],
                                 textColor=colors.HexColor(navy_hex),
                                 fontSize=18, spaceAfter=6)
    h2_style    = ParagraphStyle("h2", parent=styles["Heading2"],
                                 textColor=colors.HexColor(navy_hex),
                                 fontSize=13, spaceBefore=12, spaceAfter=4)
    body_style  = ParagraphStyle("body", parent=styles["Normal"],
                                 fontSize=10, leading=14)

    story = []

    # title
    story.append(Paragraph("Financial Variance Analysis Report", title_style))
    story.append(Paragraph(
        f"Budget vs Actuals  ·  {datetime.now().strftime('%B %Y')}",
        ParagraphStyle("sub", parent=styles["Normal"],
                       textColor=colors.grey, fontSize=10)))
    story.append(Spacer(1, 0.4*cm))

    # KPI table
    story.append(Paragraph("Performance Overview", h2_style))
    vc = colors.HexColor("#2e7d32") if summary.total_variance >= 0 else colors.HexColor("#c62828")
    kpi_data = [
        ["Total Budget",  f"${summary.total_budget:,.0f}"],
        ["Total Actuals", f"${summary.total_actuals:,.0f}"],
        ["Variance ($)",  _fmt(summary.total_variance)],
        ["Variance (%)",  f"{summary.variance_pct:+.1%}"],
    ]
    kpi_table = Table(kpi_data, colWidths=[6*cm, 6*cm])
    kpi_table.setStyle(TableStyle([
        ("FONTNAME",  (0,0), (-1,-1), "Helvetica"),
        ("FONTSIZE",  (0,0), (-1,-1), 10),
        ("FONTNAME",  (1,0), (1,-1), "Helvetica-Bold"),
        ("TEXTCOLOR", (0,0), (0,-1), colors.HexColor("#555555")),
        ("TEXTCOLOR", (1,2), (1,3), vc),
        ("ROWBACKGROUNDS", (0,0), (-1,-1), [colors.HexColor("#f0f4ff"), colors.white]),
        ("BOTTOMPADDING", (0,0), (-1,-1), 5),
        ("TOPPADDING",    (0,0), (-1,-1), 5),
    ]))
    story.append(kpi_table)
    story.append(Spacer(1, 0.5*cm))

    # category breakdown
    story.append(Paragraph("Category Breakdown", h2_style))
    cat_header = ["Category", "Budget ($)", "Actuals ($)", "Variance ($)", "Variance (%)"]
    cat_rows = [cat_header]
    for cat, v in summary.category_stats.items():
        cat_rows.append([
            cat,
            f"${v['budget']:,.0f}",
            f"${v['actuals']:,.0f}",
            _fmt(v["variance"]),
            f"{v['variance_pct']:+.1%}",
        ])
    cat_table = Table(cat_rows, colWidths=[3.5*cm, 3.5*cm, 3.5*cm, 3.5*cm, 3*cm])
    cat_table.setStyle(TableStyle([
        ("BACKGROUND",   (0,0), (-1,0), colors.HexColor(navy_hex)),
        ("TEXTCOLOR",    (0,0), (-1,0), colors.white),
        ("FONTNAME",     (0,0), (-1,0), "Helvetica-Bold"),
        ("FONTSIZE",     (0,0), (-1,-1), 9),
        ("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.HexColor("#e8ecff"), colors.white]),
        ("GRID",         (0,0), (-1,-1), 0.25, colors.HexColor("#cccccc")),
        ("BOTTOMPADDING",(0,0),(-1,-1), 5),
        ("TOPPADDING",   (0,0),(-1,-1), 5),
    ]))
    story.append(cat_table)
    story.append(Spacer(1, 0.5*cm))

    # commentary
    story.append(Paragraph("Executive Commentary", h2_style))
    for para in commentary.split("\n\n"):
        if para.strip():
            story.append(Paragraph(para.strip(), body_style))
            story.append(Spacer(1, 0.2*cm))

    doc.build(story)
    return buf.getvalue()
