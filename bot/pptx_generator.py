"""PowerPoint Presentation Generator - Creates professional slide decks."""

import json
import os
from datetime import datetime
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.chart import XL_CHART_TYPE


class PowerPointGenerator:
    """Generates professional PowerPoint presentations."""

    BROWN = RGBColor(0x6F, 0x4E, 0x37)
    LIGHT_BROWN = RGBColor(0xF5, 0xF0, 0xEB)
    DARK = RGBColor(0x33, 0x33, 0x33)
    WHITE = RGBColor(0xFF, 0xFF, 0xFF)
    ACCENT_COLORS = [
        RGBColor(0x6F, 0x4E, 0x37),
        RGBColor(0xA0, 0x7B, 0x5F),
        RGBColor(0xD4, 0xA5, 0x74),
        RGBColor(0x8B, 0x45, 0x13),
        RGBColor(0xC4, 0x96, 0x6E),
    ]

    def __init__(self, config_path="config.json"):
        with open(config_path, "r") as f:
            self.config = json.load(f)
        self.company = self.config["company"]
        self.output_dir = self.config["output_dir"]
        os.makedirs(self.output_dir, exist_ok=True)

    def _add_background(self, slide, color=None):
        """Set slide background color."""
        background = slide.background
        fill = background.fill
        fill.solid()
        fill.fore_color.rgb = color or self.WHITE

    def _add_text_box(self, slide, left, top, width, height, text,
                      font_size=18, bold=False, color=None, alignment=PP_ALIGN.LEFT):
        """Add a styled text box to a slide."""
        txBox = slide.shapes.add_textbox(left, top, width, height)
        tf = txBox.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = text
        p.font.size = Pt(font_size)
        p.font.bold = bold
        p.font.color.rgb = color or self.DARK
        p.alignment = alignment
        return txBox

    def generate_business_report(self, report_data):
        """
        Generate a business report presentation.

        Args:
            report_data: dict with keys:
                - title: Presentation title
                - subtitle: Subtitle
                - sections: List of dicts with 'title', 'content' (list of bullet points)
                - financial_summary: dict with 'revenue', 'expenses', 'profit'
                - highlights: list of key highlights strings

        Returns:
            Path to the generated file
        """
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)

        # ===== SLIDE 1: Title Slide =====
        slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout
        self._add_background(slide, self.BROWN)

        # Brown accent bar at top
        shape = slide.shapes.add_shape(
            1, Inches(0), Inches(0), prs.slide_width, Inches(0.15)
        )
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor(0xD4, 0xA5, 0x74)
        shape.line.fill.background()

        # Company name
        self._add_text_box(slide, Inches(1), Inches(1.5), Inches(11), Inches(1),
                           self.company["name"], font_size=20, color=RGBColor(0xD4, 0xA5, 0x74))

        # Title
        self._add_text_box(slide, Inches(1), Inches(2.5), Inches(11), Inches(2),
                           report_data.get("title", "Business Report"),
                           font_size=44, bold=True, color=self.WHITE)

        # Subtitle
        self._add_text_box(slide, Inches(1), Inches(4.5), Inches(11), Inches(1),
                           report_data.get("subtitle", datetime.now().strftime("%B %Y")),
                           font_size=22, color=self.LIGHT_BROWN)

        # Date
        self._add_text_box(slide, Inches(1), Inches(6), Inches(11), Inches(0.5),
                           f"Generated: {datetime.now().strftime('%Y-%m-%d')}",
                           font_size=12, color=RGBColor(0xA0, 0x7B, 0x5F))

        # ===== SLIDE 2: Agenda / Table of Contents =====
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        self._add_background(slide)

        # Header bar
        shape = slide.shapes.add_shape(1, Inches(0), Inches(0), prs.slide_width, Inches(1.2))
        shape.fill.solid()
        shape.fill.fore_color.rgb = self.BROWN
        shape.line.fill.background()

        self._add_text_box(slide, Inches(0.8), Inches(0.2), Inches(11), Inches(0.8),
                           "AGENDA", font_size=32, bold=True, color=self.WHITE)

        sections = report_data.get("sections", [])
        for i, section in enumerate(sections):
            y = Inches(1.8) + Inches(i * 0.8)
            # Number circle
            num_shape = slide.shapes.add_shape(9, Inches(1), y, Inches(0.5), Inches(0.5))
            num_shape.fill.solid()
            num_shape.fill.fore_color.rgb = self.BROWN
            num_shape.line.fill.background()
            tf = num_shape.text_frame
            tf.paragraphs[0].text = str(i + 1)
            tf.paragraphs[0].font.size = Pt(16)
            tf.paragraphs[0].font.color.rgb = self.WHITE
            tf.paragraphs[0].font.bold = True
            tf.paragraphs[0].alignment = PP_ALIGN.CENTER

            self._add_text_box(slide, Inches(1.8), y, Inches(9), Inches(0.5),
                               section["title"], font_size=20, color=self.DARK)

        # ===== CONTENT SLIDES =====
        for section in sections:
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            self._add_background(slide)

            # Header bar
            shape = slide.shapes.add_shape(1, Inches(0), Inches(0), prs.slide_width, Inches(1.2))
            shape.fill.solid()
            shape.fill.fore_color.rgb = self.BROWN
            shape.line.fill.background()

            self._add_text_box(slide, Inches(0.8), Inches(0.2), Inches(11), Inches(0.8),
                               section["title"].upper(), font_size=28, bold=True, color=self.WHITE)

            # Bullet points
            content_items = section.get("content", [])
            txBox = slide.shapes.add_textbox(Inches(1), Inches(1.8), Inches(11), Inches(5))
            tf = txBox.text_frame
            tf.word_wrap = True

            for j, point in enumerate(content_items):
                p = tf.paragraphs[0] if j == 0 else tf.add_paragraph()
                p.text = f"  {point}"
                p.font.size = Pt(18)
                p.font.color.rgb = self.DARK
                p.space_after = Pt(12)
                p.level = 0

        # ===== FINANCIAL SUMMARY SLIDE =====
        fin = report_data.get("financial_summary")
        if fin:
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            self._add_background(slide)

            shape = slide.shapes.add_shape(1, Inches(0), Inches(0), prs.slide_width, Inches(1.2))
            shape.fill.solid()
            shape.fill.fore_color.rgb = self.BROWN
            shape.line.fill.background()

            self._add_text_box(slide, Inches(0.8), Inches(0.2), Inches(11), Inches(0.8),
                               "FINANCIAL SUMMARY", font_size=28, bold=True, color=self.WHITE)

            currency = self.config["invoice"]["currency"]
            metrics = [
                ("Revenue", fin.get("revenue", 0), RGBColor(0x27, 0xAE, 0x60)),
                ("Expenses", fin.get("expenses", 0), RGBColor(0xE7, 0x4C, 0x3C)),
                ("Net Profit", fin.get("profit", 0), self.BROWN),
            ]

            for i, (label, value, color) in enumerate(metrics):
                x = Inches(1.5) + Inches(i * 3.8)
                # Card background
                card = slide.shapes.add_shape(1, x, Inches(2.5), Inches(3.2), Inches(2.5))
                card.fill.solid()
                card.fill.fore_color.rgb = self.LIGHT_BROWN
                card.line.fill.background()

                self._add_text_box(slide, x + Inches(0.2), Inches(2.8), Inches(2.8), Inches(0.6),
                                   label, font_size=16, bold=True, color=RGBColor(0x66, 0x66, 0x66),
                                   alignment=PP_ALIGN.CENTER)
                self._add_text_box(slide, x + Inches(0.2), Inches(3.5), Inches(2.8), Inches(1),
                                   f"{value:,.2f} {currency}", font_size=28, bold=True,
                                   color=color, alignment=PP_ALIGN.CENTER)

        # ===== HIGHLIGHTS SLIDE =====
        highlights = report_data.get("highlights", [])
        if highlights:
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            self._add_background(slide)

            shape = slide.shapes.add_shape(1, Inches(0), Inches(0), prs.slide_width, Inches(1.2))
            shape.fill.solid()
            shape.fill.fore_color.rgb = self.BROWN
            shape.line.fill.background()

            self._add_text_box(slide, Inches(0.8), Inches(0.2), Inches(11), Inches(0.8),
                               "KEY HIGHLIGHTS", font_size=28, bold=True, color=self.WHITE)

            for i, hl in enumerate(highlights):
                y = Inches(1.8) + Inches(i * 1.0)
                # Icon circle
                circle = slide.shapes.add_shape(9, Inches(1), y, Inches(0.4), Inches(0.4))
                circle.fill.solid()
                circle.fill.fore_color.rgb = self.ACCENT_COLORS[i % len(self.ACCENT_COLORS)]
                circle.line.fill.background()

                self._add_text_box(slide, Inches(1.7), y, Inches(10), Inches(0.5),
                                   hl, font_size=18, color=self.DARK)

        # ===== THANK YOU SLIDE =====
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        self._add_background(slide, self.BROWN)

        self._add_text_box(slide, Inches(1), Inches(2), Inches(11), Inches(2),
                           "Thank You!", font_size=48, bold=True, color=self.WHITE,
                           alignment=PP_ALIGN.CENTER)
        self._add_text_box(slide, Inches(1), Inches(4), Inches(11), Inches(1),
                           self.company["name"], font_size=20, color=self.LIGHT_BROWN,
                           alignment=PP_ALIGN.CENTER)
        self._add_text_box(slide, Inches(1), Inches(5), Inches(11), Inches(1),
                           f"{self.company['email']}  |  {self.company['phone']}",
                           font_size=14, color=RGBColor(0xA0, 0x7B, 0x5F),
                           alignment=PP_ALIGN.CENTER)

        # Save
        safe_title = report_data.get("title", "Report").replace(" ", "_")[:30]
        filename = f"{safe_title}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pptx"
        filepath = os.path.join(self.output_dir, filename)
        prs.save(filepath)
        print(f"  [PowerPoint] Saved: {filepath}")
        return filepath
