import io
from datetime import datetime
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

from telematics_system.analytics.chart_generator import (
    generate_corridor_wow_chart,
    generate_behavioral_frequency_chart,
    generate_geofence_frequency_chart,
    generate_weekly_daily_trend_chart,
    generate_time_curve_chart,
    generate_monthly_geofence_chart,
    generate_monthly_total_trend_chart
)

# BAU Standard Constants
FONT_NAME = "Helvetica Neue"
FONT_FALLBACK = "Arial"
COLOR_CHARCOAL = RGBColor(51, 51, 51)      # Hex 333333 (Dark Charcoal / Gray20)
COLOR_MUTED = RGBColor(128, 128, 128)

def apply_font_formatting(paragraph, text, size_pt, bold=False, italic=False, color=COLOR_CHARCOAL, align=PP_ALIGN.LEFT):
    paragraph.text = text
    paragraph.alignment = align
    paragraph.font.name = FONT_NAME
    paragraph.font.size = Pt(size_pt)
    paragraph.font.bold = bold
    paragraph.font.italic = italic
    paragraph.font.color.rgb = color

def create_bau_content_slide(prs, main_title, subtitle, img_bytes, narrative_text, slide_num_str):
    """
    Creates a content slide adhering strictly to BAU Presentation Standards and
    Weekly Report from Nov 02-08, 2026 reference dimensions:
      - Title box: left 0.92", top 0.40", width 11.50", height 1.25"
      - Chart picture: left 0.92", top 1.77", width 11.50", height 3.88"
      - Insight narrative box: left 0.92", top 5.76", width 11.50", height 1.15"
      - Threshold note: left 0.92", top 7.05", width 6.00", height 0.30"
    """
    slide = prs.slides.add_slide(prs.slide_layouts[6]) # blank layout

    # 1. Title & Subtitle Box
    title_box = slide.shapes.add_textbox(Inches(0.92), Inches(0.40), Inches(11.50), Inches(1.25))
    tf = title_box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0

    p_title = tf.paragraphs[0]
    apply_font_formatting(p_title, main_title, size_pt=24, bold=True, color=COLOR_CHARCOAL)
    
    p_sub = tf.add_paragraph()
    apply_font_formatting(p_sub, subtitle, size_pt=14, bold=False, color=COLOR_CHARCOAL)
    p_sub.space_before = Pt(4)

    # 2. Chart Image (exact 11.5" x 3.88" from BAU Slide 6)
    img_stream = io.BytesIO(img_bytes)
    slide.shapes.add_picture(img_stream, Inches(0.92), Inches(1.77), width=Inches(11.50), height=Inches(3.88))

    # 3. Narrative Text Box below graph (width matches graph width = 11.5", min font 14)
    text_box = slide.shapes.add_textbox(Inches(0.92), Inches(5.76), Inches(11.50), Inches(1.15))
    tf_narrative = text_box.text_frame
    tf_narrative.word_wrap = True
    tf_narrative.margin_left = tf_narrative.margin_top = tf_narrative.margin_right = tf_narrative.margin_bottom = 0

    p_narrative = tf_narrative.paragraphs[0]
    apply_font_formatting(p_narrative, narrative_text, size_pt=14, color=COLOR_CHARCOAL)

    # 4. Mandatory Threshold Note (Slides 2 to 8)
    note_box = slide.shapes.add_textbox(Inches(0.92), Inches(7.05), Inches(6.00), Inches(0.30))
    tf_note = note_box.text_frame
    tf_note.margin_left = tf_note.margin_top = tf_note.margin_right = tf_note.margin_bottom = 0
    p_note = tf_note.paragraphs[0]
    apply_font_formatting(p_note, "Note: This shows the threshold of 80kph for Expressway", size_pt=10, italic=True, color=COLOR_CHARCOAL)

    # 5. Slide Number in corner
    s_box = slide.shapes.add_textbox(Inches(11.0), Inches(7.05), Inches(1.42), Inches(0.30))
    tf_s = s_box.text_frame
    tf_s.margin_left = tf_s.margin_top = tf_s.margin_right = tf_s.margin_bottom = 0
    p_s = tf_s.paragraphs[0]
    apply_font_formatting(p_s, slide_num_str, size_pt=10, color=COLOR_MUTED, align=PP_ALIGN.RIGHT)

def generate_weekly_report_pptx(company: str, date_range_str: str = "November 19-25, 2026") -> bytes:
    """
    Generates the official 9-slide PowerPoint presentation aligning strictly with:
    1. Primary: BAU Presentation Standards.pptx (Helvetica Neue, #333333 font, BAU color palette, 11.5" x 3.88" graphs)
    2. Fallback: Weekly Report from Nov 02-08, 2026.pptx (exact slide flow, title positioning, threshold notes)
    """
    prs = Presentation()
    prs.slide_width = Inches(13.333) # 16:9 widescreen
    prs.slide_height = Inches(7.5)

    # ==========================================
    # SLIDE 1: COVER SLIDE
    # ==========================================
    slide_cover = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Title & Subtitle matching Nov 02-08 Cover slide
    tb_cov = slide_cover.shapes.add_textbox(Inches(0.92), Inches(3.60), Inches(11.50), Inches(2.80))
    tf_cov = tb_cov.text_frame
    tf_cov.word_wrap = True

    p_t = tf_cov.paragraphs[0]
    apply_font_formatting(p_t, "Overspeeding and Idle Weekly Report", size_pt=34, bold=True, color=COLOR_CHARCOAL)

    p_s1 = tf_cov.add_paragraph()
    apply_font_formatting(p_s1, f"GPS Data Management  |  {company.upper()} Bus Operations", size_pt=20, bold=True, color=COLOR_CHARCOAL)
    p_s1.space_before = Pt(12)

    p_s2 = tf_cov.add_paragraph()
    apply_font_formatting(p_s2, f"Operational Audit Period: {date_range_str}", size_pt=16, color=COLOR_CHARCOAL)
    p_s2.space_before = Pt(8)

    p_s3 = tf_cov.add_paragraph()
    apply_font_formatting(p_s3, f"Prepared by: Gregor Shane A. Nayre (GPS Analyst)  |  Report Date: {datetime.now().strftime('%B %d, %Y')}", size_pt=12, color=COLOR_MUTED)
    p_s3.space_before = Pt(20)

    # ==========================================
    # SLIDES 2 TO 8: CONTENT MODULES
    # ==========================================
    slides_config = [
        (
            "Overspeeding Events",
            f"Weekly-Based Frequency: Corridor Week-over-Week Comparison ({company})",
            generate_corridor_wow_chart(company),
            f"Overall fleet overspeeding incidents reflected steady operational discipline across {company} corridors. Expressway operations continued to represent the primary share of total weekly activity, while provincial road violations remained controlled as drivers observed corridor safety limits.",
            "Slide 2 of 9"
        ),
        (
            "Overspeeding Events",
            f"Overspeeding Behavioral Frequency (Route Trip Average - {company})",
            generate_behavioral_frequency_chart(company),
            f"Fleet behavioral frequency reflected distinct line-by-line variations across assigned provincial franchises. Express and long-haul runs demonstrated higher single-trip event rates, while secondary provincial routes maintained lower baseline violation frequencies.",
            "Slide 3 of 9"
        ),
        (
            "Overspeeding Events",
            f"Overspeeding Geofence Frequency (% Incident Share Across Corridors - {company})",
            generate_geofence_frequency_chart(company),
            f"Incident volumes remained heavily concentrated within major northern tollway segments and express corridors. Targeted driver briefings and corridor-specific speed alerts continue to be directed at the highest-density geofence clusters.",
            "Slide 4 of 9"
        ),
        (
            "Overspeeding Events",
            f"Overspeeding Weekly Frequency (Sunday–Saturday Daily Trend - {company})",
            generate_weekly_daily_trend_chart(company),
            f"Day-to-day operations exhibited typical weekly volume concentration, peaking during weekend and post-holiday travel surges as express dispatches increased to meet commuter demand.",
            "Slide 5 of 9"
        ),
        (
            "Overspeeding Events",
            f"Time-Based Frequency (24-Hour Midday Surge Curve - {company})",
            generate_time_curve_chart(company),
            f"Hourly incident patterns maintained a prominent midday and early-afternoon concentration between 11:00 AM and 3:00 PM, correlating with open-throttle expressway segments and clear road conditions.",
            "Slide 6 of 9"
        ),
        (
            "Overspeeding Monthly Events",
            f"Monthly Geofence Frequency (August–November Distribution - {company})",
            generate_monthly_geofence_chart(company),
            f"Long-term telemetry demonstrates that expressway corridors consistently serve as the primary locus of sustained speed events, while outside-expressway municipal roadways showed continued month-over-month reductions.",
            "Slide 7 of 9"
        ),
        (
            "Overspeeding Monthly Events",
            f"Monthly Frequency (Total Trend & MoM Fleet Improvement - {company})",
            generate_monthly_total_trend_chart(company),
            f"Monthly fleet volume trended favorably through the second half of the year, demonstrating a sustained downward trajectory in total overspeeding violations as active GPS coaching and SOP compliance deepened.",
            "Slide 8 of 9"
        ),
    ]

    for main_title, subtitle, img_bytes, narrative, s_num in slides_config:
        create_bau_content_slide(prs, main_title, subtitle, img_bytes, narrative, s_num)

    # ==========================================
    # SLIDE 9: CLOSING SLIDE
    # ==========================================
    slide_end = prs.slides.add_slide(prs.slide_layouts[6])
    tb_end = slide_end.shapes.add_textbox(Inches(1.17), Inches(2.20), Inches(11.00), Inches(3.20))
    tf_end = tb_end.text_frame
    tf_end.word_wrap = True

    p_end = tf_end.paragraphs[0]
    apply_font_formatting(p_end, "Thank You!", size_pt=48, bold=True, color=COLOR_CHARCOAL, align=PP_ALIGN.CENTER)

    p_end_sub = tf_end.add_paragraph()
    apply_font_formatting(p_end_sub, "Fleet Telematics & GPS Data Management Team", size_pt=20, bold=False, color=COLOR_MUTED, align=PP_ALIGN.CENTER)
    p_end_sub.space_before = Pt(16)

    # Output presentation to bytes
    out_buf = io.BytesIO()
    prs.save(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue()
