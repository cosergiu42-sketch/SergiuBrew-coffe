"""Excel Report Generator - Creates spreadsheets for financial reports and data."""

import json
import os
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.utils import get_column_letter


class ExcelGenerator:
    """Generates professional Excel reports and spreadsheets."""

    BROWN = "6F4E37"
    LIGHT_BROWN = "F5F0EB"
    WHITE = "FFFFFF"
    DARK_GRAY = "333333"

    def __init__(self, config_path="config.json"):
        with open(config_path, "r") as f:
            self.config = json.load(f)
        self.company = self.config["company"]
        self.output_dir = self.config["output_dir"]
        os.makedirs(self.output_dir, exist_ok=True)

    def _apply_header_style(self, ws, row, max_col):
        """Apply branded header styling to a row."""
        header_font = Font(name="Calibri", size=11, bold=True, color=self.WHITE)
        header_fill = PatternFill(start_color=self.BROWN, end_color=self.BROWN, fill_type="solid")
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")

    def _apply_data_style(self, ws, start_row, end_row, max_col):
        """Apply alternating row colors to data."""
        alt_fill = PatternFill(start_color=self.LIGHT_BROWN, end_color=self.LIGHT_BROWN, fill_type="solid")
        thin_border = Border(
            left=Side(style="thin", color="CCCCCC"),
            right=Side(style="thin", color="CCCCCC"),
            top=Side(style="thin", color="CCCCCC"),
            bottom=Side(style="thin", color="CCCCCC"),
        )
        for row in range(start_row, end_row + 1):
            for col in range(1, max_col + 1):
                cell = ws.cell(row=row, column=col)
                cell.border = thin_border
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if (row - start_row) % 2 == 1:
                    cell.fill = alt_fill

    def generate_sales_report(self, sales_data, title="Monthly Sales Report"):
        """
        Generate a sales report Excel file with charts.

        Args:
            sales_data: List of dicts with 'product', 'quantity', 'unit_price', 'date'
            title: Report title

        Returns:
            Path to the generated file
        """
        wb = Workbook()

        # --- Sales Data Sheet ---
        ws = wb.active
        ws.title = "Sales Data"

        # Title
        ws.merge_cells("A1:F1")
        title_cell = ws["A1"]
        title_cell.value = f"{self.company['name']} - {title}"
        title_cell.font = Font(name="Calibri", size=16, bold=True, color=self.BROWN)
        title_cell.alignment = Alignment(horizontal="center")

        ws.merge_cells("A2:F2")
        ws["A2"].value = f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
        ws["A2"].font = Font(size=9, color="666666")
        ws["A2"].alignment = Alignment(horizontal="center")

        # Headers
        headers = ["#", "Date", "Product", "Quantity", "Unit Price", "Total"]
        header_row = 4
        for i, h in enumerate(headers, 1):
            ws.cell(row=header_row, column=i, value=h)
        self._apply_header_style(ws, header_row, len(headers))

        # Data
        currency = self.config["invoice"]["currency"]
        for idx, item in enumerate(sales_data, 1):
            row = header_row + idx
            total = item["quantity"] * item["unit_price"]
            ws.cell(row=row, column=1, value=idx)
            ws.cell(row=row, column=2, value=item.get("date", datetime.now().strftime("%Y-%m-%d")))
            ws.cell(row=row, column=3, value=item["product"])
            ws.cell(row=row, column=4, value=item["quantity"])
            ws.cell(row=row, column=5, value=item["unit_price"])
            ws.cell(row=row, column=5).number_format = f'#,##0.00 "{currency}"'
            ws.cell(row=row, column=6, value=total)
            ws.cell(row=row, column=6).number_format = f'#,##0.00 "{currency}"'

        last_data_row = header_row + len(sales_data)
        self._apply_data_style(ws, header_row + 1, last_data_row, len(headers))

        # Summary row
        summary_row = last_data_row + 2
        ws.cell(row=summary_row, column=5, value="Grand Total:").font = Font(bold=True, size=12, color=self.BROWN)
        ws.cell(row=summary_row, column=6).value = f"=SUM(F{header_row + 1}:F{last_data_row})"
        ws.cell(row=summary_row, column=6).font = Font(bold=True, size=12, color=self.BROWN)
        ws.cell(row=summary_row, column=6).number_format = f'#,##0.00 "{currency}"'

        # Column widths
        widths = [5, 14, 30, 10, 14, 14]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

        # --- Chart Sheet ---
        ws_chart = wb.create_sheet("Charts")
        ws_chart.merge_cells("A1:H1")
        ws_chart["A1"].value = "Sales Analysis"
        ws_chart["A1"].font = Font(size=16, bold=True, color=self.BROWN)
        ws_chart["A1"].alignment = Alignment(horizontal="center")

        # Bar Chart - Sales by Product
        bar_chart = BarChart()
        bar_chart.type = "col"
        bar_chart.title = "Sales by Product"
        bar_chart.y_axis.title = f"Revenue ({currency})"
        bar_chart.x_axis.title = "Product"
        bar_chart.style = 10

        data_ref = Reference(ws, min_col=6, min_row=header_row, max_row=last_data_row)
        cats_ref = Reference(ws, min_col=3, min_row=header_row + 1, max_row=last_data_row)
        bar_chart.add_data(data_ref, titles_from_data=True)
        bar_chart.set_categories(cats_ref)
        bar_chart.width = 20
        bar_chart.height = 12
        ws_chart.add_chart(bar_chart, "A3")

        # Pie Chart - Quantity Distribution
        pie_chart = PieChart()
        pie_chart.title = "Quantity Distribution"
        pie_chart.style = 10
        qty_ref = Reference(ws, min_col=4, min_row=header_row, max_row=last_data_row)
        pie_chart.add_data(qty_ref, titles_from_data=True)
        pie_chart.set_categories(cats_ref)
        pie_chart.width = 16
        pie_chart.height = 12
        ws_chart.add_chart(pie_chart, "A20")

        # Save
        filename = f"Sales_Report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        filepath = os.path.join(self.output_dir, filename)
        wb.save(filepath)
        print(f"  [Excel Report] Saved: {filepath}")
        return filepath

    def generate_invoice_tracker(self, invoices):
        """
        Generate an invoice tracking spreadsheet.

        Args:
            invoices: List of dicts with 'invoice_number', 'client', 'amount',
                      'date', 'due_date', 'status'

        Returns:
            Path to the generated file
        """
        wb = Workbook()
        ws = wb.active
        ws.title = "Invoice Tracker"

        # Title
        ws.merge_cells("A1:G1")
        ws["A1"].value = f"{self.company['name']} - Invoice Tracker"
        ws["A1"].font = Font(size=16, bold=True, color=self.BROWN)
        ws["A1"].alignment = Alignment(horizontal="center")

        # Headers
        headers = ["#", "Invoice Number", "Client", "Amount", "Date", "Due Date", "Status"]
        header_row = 3
        for i, h in enumerate(headers, 1):
            ws.cell(row=header_row, column=i, value=h)
        self._apply_header_style(ws, header_row, len(headers))

        # Data
        currency = self.config["invoice"]["currency"]
        status_colors = {
            "Paid": "27AE60",
            "Pending": "F39C12",
            "Overdue": "E74C3C",
        }

        for idx, inv in enumerate(invoices, 1):
            row = header_row + idx
            ws.cell(row=row, column=1, value=idx)
            ws.cell(row=row, column=2, value=inv["invoice_number"])
            ws.cell(row=row, column=3, value=inv["client"])
            ws.cell(row=row, column=4, value=inv["amount"])
            ws.cell(row=row, column=4).number_format = f'#,##0.00 "{currency}"'
            ws.cell(row=row, column=5, value=inv["date"])
            ws.cell(row=row, column=6, value=inv["due_date"])
            status = inv.get("status", "Pending")
            status_cell = ws.cell(row=row, column=7, value=status)
            color = status_colors.get(status, "666666")
            status_cell.font = Font(bold=True, color=color)

        last_row = header_row + len(invoices)
        self._apply_data_style(ws, header_row + 1, last_row, len(headers))

        # Total
        total_row = last_row + 2
        ws.cell(row=total_row, column=3, value="Total:").font = Font(bold=True, size=12, color=self.BROWN)
        ws.cell(row=total_row, column=4).value = f"=SUM(D{header_row + 1}:D{last_row})"
        ws.cell(row=total_row, column=4).font = Font(bold=True, size=12, color=self.BROWN)
        ws.cell(row=total_row, column=4).number_format = f'#,##0.00 "{currency}"'

        # Column widths
        widths = [5, 22, 25, 14, 14, 14, 12]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

        filename = f"Invoice_Tracker_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        filepath = os.path.join(self.output_dir, filename)
        wb.save(filepath)
        print(f"  [Excel Tracker] Saved: {filepath}")
        return filepath
