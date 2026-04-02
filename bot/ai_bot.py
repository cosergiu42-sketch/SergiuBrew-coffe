"""AI Document Bot - Main controller that orchestrates invoice, document, and email operations."""

import json
import os
from datetime import datetime

from bot.invoice_generator import InvoiceGenerator
from bot.excel_generator import ExcelGenerator
from bot.pptx_generator import PowerPointGenerator
from bot.email_sender import EmailSender


class AIDocumentBot:
    """
    AI-powered bot for generating invoices, documents, and sending emails.

    Capabilities:
    - Generate invoices (Word + PDF) and email them to clients
    - Generate Excel sales reports and invoice trackers
    - Generate PowerPoint business report presentations
    - Send any document via email with professional templates
    """

    def __init__(self, config_path="config.json"):
        self.config_path = config_path
        self.invoice_gen = InvoiceGenerator(config_path)
        self.excel_gen = ExcelGenerator(config_path)
        self.pptx_gen = PowerPointGenerator(config_path)
        self.email_sender = EmailSender(config_path)

        with open(config_path, "r") as f:
            self.config = json.load(f)

        print(f"\n{'='*60}")
        print(f"  SergiuBrew Coffee - AI Document Bot v1.0")
        print(f"  Company: {self.config['company']['name']}")
        print(f"{'='*60}\n")

    # ------------------------------------------------------------------ #
    #  INVOICE OPERATIONS
    # ------------------------------------------------------------------ #

    def create_and_send_invoice(self, client_name, client_email, client_address, items,
                                send_email=True, formats=None):
        """
        Create an invoice in Word + PDF and optionally email it to the client.

        Args:
            client_name: Customer name
            client_email: Customer email address
            client_address: Customer billing address
            items: List of dicts with 'description', 'quantity', 'unit_price'
            send_email: Whether to send the invoice via email
            formats: List of formats to generate ('word', 'pdf'). Default: both.

        Returns:
            dict with invoice_data and file paths
        """
        if formats is None:
            formats = ["word", "pdf"]

        print(f"[Bot] Creating invoice for {client_name}...")

        invoice_data = self.invoice_gen.create_invoice_data(
            client_name, client_email, client_address, items
        )

        generated_files = []

        if "word" in formats:
            word_path = self.invoice_gen.generate_word_invoice(invoice_data)
            generated_files.append(word_path)

        if "pdf" in formats:
            pdf_path = self.invoice_gen.generate_pdf_invoice(invoice_data)
            generated_files.append(pdf_path)

        if send_email and client_email:
            print(f"[Bot] Sending invoice email to {client_email}...")
            self.email_sender.send_invoice_email(
                to_email=client_email,
                client_name=client_name,
                invoice_number=invoice_data["invoice_number"],
                total=invoice_data["total"],
                currency=invoice_data["currency"],
                attachments=generated_files,
            )

        result = {
            "invoice_data": invoice_data,
            "files": generated_files,
            "email_sent": send_email,
        }
        print(f"[Bot] Invoice {invoice_data['invoice_number']} completed!\n")
        return result

    # ------------------------------------------------------------------ #
    #  EXCEL OPERATIONS
    # ------------------------------------------------------------------ #

    def create_sales_report(self, sales_data, title="Monthly Sales Report",
                            send_to=None, recipient_name=None):
        """
        Generate an Excel sales report with charts, optionally email it.

        Args:
            sales_data: List of dicts with 'product', 'quantity', 'unit_price', 'date'
            title: Report title
            send_to: Email address to send to (optional)
            recipient_name: Name of the recipient

        Returns:
            dict with file path
        """
        print(f"[Bot] Generating Excel sales report: {title}...")
        filepath = self.excel_gen.generate_sales_report(sales_data, title)

        if send_to:
            print(f"[Bot] Sending report to {send_to}...")
            self.email_sender.send_report_email(
                to_email=send_to,
                client_name=recipient_name or "Team",
                report_type=title,
                attachments=[filepath],
                description="Please review the attached sales report with charts and analysis.",
            )

        print(f"[Bot] Sales report completed!\n")
        return {"file": filepath, "email_sent": bool(send_to)}

    def create_invoice_tracker(self, invoices, send_to=None, recipient_name=None):
        """
        Generate an Excel invoice tracking spreadsheet.

        Args:
            invoices: List of dicts with 'invoice_number', 'client', 'amount',
                      'date', 'due_date', 'status'
            send_to: Email address to send to (optional)
            recipient_name: Recipient name

        Returns:
            dict with file path
        """
        print(f"[Bot] Generating invoice tracker spreadsheet...")
        filepath = self.excel_gen.generate_invoice_tracker(invoices)

        if send_to:
            self.email_sender.send_report_email(
                to_email=send_to,
                client_name=recipient_name or "Team",
                report_type="Invoice Tracker",
                attachments=[filepath],
            )

        print(f"[Bot] Invoice tracker completed!\n")
        return {"file": filepath, "email_sent": bool(send_to)}

    # ------------------------------------------------------------------ #
    #  POWERPOINT OPERATIONS
    # ------------------------------------------------------------------ #

    def create_business_presentation(self, report_data, send_to=None, recipient_name=None):
        """
        Generate a PowerPoint business report presentation.

        Args:
            report_data: dict with 'title', 'subtitle', 'sections',
                         'financial_summary', 'highlights'
            send_to: Email address to send to (optional)
            recipient_name: Recipient name

        Returns:
            dict with file path
        """
        title = report_data.get("title", "Business Report")
        print(f"[Bot] Generating PowerPoint presentation: {title}...")
        filepath = self.pptx_gen.generate_business_report(report_data)

        if send_to:
            self.email_sender.send_report_email(
                to_email=send_to,
                client_name=recipient_name or "Team",
                report_type=title,
                attachments=[filepath],
                description="Please find attached the business presentation.",
            )

        print(f"[Bot] Presentation completed!\n")
        return {"file": filepath, "email_sent": bool(send_to)}

    # ------------------------------------------------------------------ #
    #  BATCH OPERATIONS
    # ------------------------------------------------------------------ #

    def generate_full_business_package(self, client_name, client_email, client_address,
                                       invoice_items, sales_data, report_data):
        """
        Generate a complete business package: Invoice + Excel Report + PowerPoint.

        Returns:
            dict with all generated file paths
        """
        print(f"\n{'='*60}")
        print(f"  GENERATING FULL BUSINESS PACKAGE")
        print(f"  Client: {client_name}")
        print(f"{'='*60}\n")

        # 1. Invoice
        invoice_result = self.create_and_send_invoice(
            client_name, client_email, client_address, invoice_items, send_email=False
        )

        # 2. Sales Report
        sales_result = self.create_sales_report(sales_data)

        # 3. PowerPoint
        pptx_result = self.create_business_presentation(report_data)

        all_files = invoice_result["files"] + [sales_result["file"], pptx_result["file"]]

        # Send all documents in one email
        if client_email:
            print(f"[Bot] Sending complete business package to {client_email}...")
            self.email_sender.send_report_email(
                to_email=client_email,
                client_name=client_name,
                report_type="Complete Business Package",
                attachments=all_files,
                description="Attached you will find your invoice, sales report, and business presentation.",
            )

        print(f"\n{'='*60}")
        print(f"  PACKAGE COMPLETE - {len(all_files)} documents generated")
        print(f"{'='*60}\n")

        return {
            "invoice": invoice_result,
            "sales_report": sales_result,
            "presentation": pptx_result,
            "all_files": all_files,
        }
