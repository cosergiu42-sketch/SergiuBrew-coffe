"""Invoice Generator - Creates invoices in Word (DOCX) and PDF formats."""

import json
import os
from datetime import datetime, timedelta
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.lib.colors import HexColor
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle


class InvoiceGenerator:
    """Generates professional invoices in Word and PDF formats."""

    def __init__(self, config_path="config.json"):
        with open(config_path, "r") as f:
            self.config = json.load(f)
        self.company = self.config["company"]
        self.invoice_config = self.config["invoice"]
        self.output_dir = self.config["output_dir"]
        os.makedirs(self.output_dir, exist_ok=True)

    def _generate_invoice_number(self):
        """Generate a unique invoice number based on timestamp."""
        now = datetime.now()
        return f"INV-{now.strftime('%Y%m%d')}-{now.strftime('%H%M%S')}"

    def create_invoice_data(self, client_name, client_email, client_address, items):
        """
        Build invoice data dictionary.

        Args:
            client_name: Customer name
            client_email: Customer email
            client_address: Customer address
            items: List of dicts with 'description', 'quantity', 'unit_price'

        Returns:
            dict with all invoice data including totals
        """
        subtotal = sum(item["quantity"] * item["unit_price"] for item in items)
        tax = subtotal * (self.invoice_config["tax_rate"] / 100)
        total = subtotal + tax

        return {
            "invoice_number": self._generate_invoice_number(),
            "date": datetime.now().strftime("%Y-%m-%d"),
            "due_date": (datetime.now() + timedelta(days=30)).strftime("%Y-%m-%d"),
            "client_name": client_name,
            "client_email": client_email,
            "client_address": client_address,
            "items": items,
            "subtotal": round(subtotal, 2),
            "tax_rate": self.invoice_config["tax_rate"],
            "tax": round(tax, 2),
            "total": round(total, 2),
            "currency": self.invoice_config["currency"],
            "payment_terms": self.invoice_config["payment_terms"],
        }

    def generate_word_invoice(self, invoice_data):
        """Generate a professional Word invoice document."""
        doc = Document()

        # -- Page margins --
        for section in doc.sections:
            section.top_margin = Cm(1.5)
            section.bottom_margin = Cm(1.5)
            section.left_margin = Cm(2)
            section.right_margin = Cm(2)

        # -- Company Header --
        header = doc.add_paragraph()
        header.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = header.add_run(self.company["name"])
        run.bold = True
        run.font.size = Pt(22)
        run.font.color.rgb = RGBColor(0x6F, 0x4E, 0x37)  # Coffee brown

        sub = doc.add_paragraph()
        sub.alignment = WD_ALIGN_PARAGRAPH.LEFT
        for line in [self.company["address"], self.company["phone"], self.company["email"]]:
            run = sub.add_run(line + "\n")
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

        # -- INVOICE title --
        title = doc.add_paragraph()
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = title.add_run("INVOICE")
        run.bold = True
        run.font.size = Pt(28)
        run.font.color.rgb = RGBColor(0x6F, 0x4E, 0x37)

        # -- Invoice info table --
        info_table = doc.add_table(rows=3, cols=2)
        info_table.alignment = WD_TABLE_ALIGNMENT.CENTER
        info_data = [
            ("Invoice Number:", invoice_data["invoice_number"]),
            ("Date:", invoice_data["date"]),
            ("Due Date:", invoice_data["due_date"]),
        ]
        for i, (label, value) in enumerate(info_data):
            cell_label = info_table.cell(i, 0)
            cell_value = info_table.cell(i, 1)
            run_l = cell_label.paragraphs[0].add_run(label)
            run_l.bold = True
            run_l.font.size = Pt(10)
            run_v = cell_value.paragraphs[0].add_run(value)
            run_v.font.size = Pt(10)

        doc.add_paragraph("")

        # -- Bill To --
        bill_to = doc.add_paragraph()
        run = bill_to.add_run("Bill To:")
        run.bold = True
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(0x6F, 0x4E, 0x37)

        client_p = doc.add_paragraph()
        client_p.add_run(invoice_data["client_name"] + "\n").bold = True
        client_p.add_run(invoice_data["client_address"] + "\n")
        client_p.add_run(invoice_data["client_email"])

        doc.add_paragraph("")

        # -- Items Table --
        currency = invoice_data["currency"]
        items = invoice_data["items"]
        table = doc.add_table(rows=1, cols=4)
        table.style = "Light Shading Accent 1"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER

        headers = ["Description", "Qty", f"Unit Price ({currency})", f"Total ({currency})"]
        hdr_cells = table.rows[0].cells
        for i, h in enumerate(headers):
            run = hdr_cells[i].paragraphs[0].add_run(h)
            run.bold = True
            run.font.size = Pt(10)

        for item in items:
            row_cells = table.add_row().cells
            row_cells[0].text = item["description"]
            row_cells[1].text = str(item["quantity"])
            row_cells[2].text = f"{item['unit_price']:.2f}"
            row_cells[3].text = f"{item['quantity'] * item['unit_price']:.2f}"

        doc.add_paragraph("")

        # -- Totals --
        totals = [
            ("Subtotal:", f"{invoice_data['subtotal']:.2f} {currency}"),
            (f"Tax ({invoice_data['tax_rate']}%):", f"{invoice_data['tax']:.2f} {currency}"),
            ("TOTAL:", f"{invoice_data['total']:.2f} {currency}"),
        ]
        for label, value in totals:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            run_l = p.add_run(label + "  ")
            run_l.bold = True
            run_l.font.size = Pt(11)
            run_v = p.add_run(value)
            run_v.font.size = Pt(11)
            if label == "TOTAL:":
                run_l.font.size = Pt(14)
                run_v.font.size = Pt(14)
                run_l.font.color.rgb = RGBColor(0x6F, 0x4E, 0x37)
                run_v.font.color.rgb = RGBColor(0x6F, 0x4E, 0x37)

        doc.add_paragraph("")

        # -- Payment Info --
        pay = doc.add_paragraph()
        run = pay.add_run("Payment Information")
        run.bold = True
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(0x6F, 0x4E, 0x37)

        pay_details = doc.add_paragraph()
        pay_details.add_run(f"Payment Terms: {invoice_data['payment_terms']}\n")
        pay_details.add_run(f"Bank: {self.invoice_config['bank_name']}\n")
        pay_details.add_run(f"IBAN: {self.invoice_config['bank_iban']}\n")

        # -- Footer --
        footer = doc.add_paragraph()
        footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = footer.add_run("\nThank you for your business!")
        run.italic = True
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(0x6F, 0x4E, 0x37)

        # Save
        filename = f"{invoice_data['invoice_number']}.docx"
        filepath = os.path.join(self.output_dir, filename)
        doc.save(filepath)
        print(f"  [Word Invoice] Saved: {filepath}")
        return filepath

    def generate_pdf_invoice(self, invoice_data):
        """Generate a professional PDF invoice."""
        filename = f"{invoice_data['invoice_number']}.pdf"
        filepath = os.path.join(self.output_dir, filename)

        doc = SimpleDocTemplate(filepath, pagesize=A4,
                                topMargin=1.5 * cm, bottomMargin=1.5 * cm,
                                leftMargin=2 * cm, rightMargin=2 * cm)

        styles = getSampleStyleSheet()
        brown = HexColor("#6F4E37")

        # Custom styles
        styles.add(ParagraphStyle(name="CompanyName", fontSize=20, textColor=brown,
                                  spaceAfter=4, fontName="Helvetica-Bold"))
        styles.add(ParagraphStyle(name="CompanyDetail", fontSize=9,
                                  textColor=HexColor("#666666"), spaceAfter=2))
        styles.add(ParagraphStyle(name="InvoiceTitle", fontSize=26, textColor=brown,
                                  alignment=1, spaceAfter=12, fontName="Helvetica-Bold"))
        styles.add(ParagraphStyle(name="SectionHead", fontSize=12, textColor=brown,
                                  spaceAfter=6, fontName="Helvetica-Bold"))
        styles.add(ParagraphStyle(name="Footer", fontSize=11, textColor=brown,
                                  alignment=1, fontName="Helvetica-Oblique"))

        elements = []
        currency = invoice_data["currency"]

        # Header
        elements.append(Paragraph(self.company["name"], styles["CompanyName"]))
        elements.append(Paragraph(self.company["address"], styles["CompanyDetail"]))
        elements.append(Paragraph(f"{self.company['phone']}  |  {self.company['email']}", styles["CompanyDetail"]))
        elements.append(Spacer(1, 0.5 * cm))
        elements.append(Paragraph("INVOICE", styles["InvoiceTitle"]))

        # Invoice meta
        meta = [
            ["Invoice #:", invoice_data["invoice_number"]],
            ["Date:", invoice_data["date"]],
            ["Due Date:", invoice_data["due_date"]],
        ]
        meta_table = Table(meta, colWidths=[4 * cm, 6 * cm])
        meta_table.setStyle(TableStyle([
            ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 10),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        elements.append(meta_table)
        elements.append(Spacer(1, 0.5 * cm))

        # Bill To
        elements.append(Paragraph("Bill To:", styles["SectionHead"]))
        elements.append(Paragraph(f"<b>{invoice_data['client_name']}</b>", styles["Normal"]))
        elements.append(Paragraph(invoice_data["client_address"], styles["Normal"]))
        elements.append(Paragraph(invoice_data["client_email"], styles["Normal"]))
        elements.append(Spacer(1, 0.5 * cm))

        # Items table
        table_data = [["Description", "Qty", f"Unit Price ({currency})", f"Total ({currency})"]]
        for item in invoice_data["items"]:
            table_data.append([
                item["description"],
                str(item["quantity"]),
                f"{item['unit_price']:.2f}",
                f"{item['quantity'] * item['unit_price']:.2f}",
            ])

        items_table = Table(table_data, colWidths=[8 * cm, 2 * cm, 3.5 * cm, 3.5 * cm])
        items_table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), brown),
            ("TEXTCOLOR", (0, 0), (-1, 0), HexColor("#FFFFFF")),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 10),
            ("BOTTOMPADDING", (0, 0), (-1, 0), 8),
            ("TOPPADDING", (0, 0), (-1, 0), 8),
            ("GRID", (0, 0), (-1, -1), 0.5, HexColor("#CCCCCC")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [HexColor("#FFFFFF"), HexColor("#F5F0EB")]),
            ("ALIGN", (1, 0), (-1, -1), "CENTER"),
        ]))
        elements.append(items_table)
        elements.append(Spacer(1, 0.5 * cm))

        # Totals
        totals_data = [
            ["", "", "Subtotal:", f"{invoice_data['subtotal']:.2f} {currency}"],
            ["", "", f"Tax ({invoice_data['tax_rate']}%):", f"{invoice_data['tax']:.2f} {currency}"],
            ["", "", "TOTAL:", f"{invoice_data['total']:.2f} {currency}"],
        ]
        totals_table = Table(totals_data, colWidths=[8 * cm, 2 * cm, 3.5 * cm, 3.5 * cm])
        totals_table.setStyle(TableStyle([
            ("FONTNAME", (2, -1), (-1, -1), "Helvetica-Bold"),
            ("FONTSIZE", (2, -1), (-1, -1), 13),
            ("TEXTCOLOR", (2, -1), (-1, -1), brown),
            ("FONTNAME", (2, 0), (2, 1), "Helvetica-Bold"),
            ("ALIGN", (2, 0), (-1, -1), "RIGHT"),
            ("LINEABOVE", (2, -1), (-1, -1), 1, brown),
        ]))
        elements.append(totals_table)
        elements.append(Spacer(1, 1 * cm))

        # Payment info
        elements.append(Paragraph("Payment Information", styles["SectionHead"]))
        elements.append(Paragraph(f"Payment Terms: {invoice_data['payment_terms']}", styles["Normal"]))
        elements.append(Paragraph(f"Bank: {self.invoice_config['bank_name']}", styles["Normal"]))
        elements.append(Paragraph(f"IBAN: {self.invoice_config['bank_iban']}", styles["Normal"]))
        elements.append(Spacer(1, 1.5 * cm))

        # Footer
        elements.append(Paragraph("Thank you for your business!", styles["Footer"]))

        doc.build(elements)
        print(f"  [PDF Invoice] Saved: {filepath}")
        return filepath
