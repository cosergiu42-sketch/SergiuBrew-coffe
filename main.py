#!/usr/bin/env python3
"""
SergiuBrew Coffee - AI Invoice & Document Bot
Main CLI interface for interacting with the bot.

Usage:
    python main.py                  # Interactive menu
    python main.py --demo           # Run demo with sample data
    python main.py --invoice        # Create an invoice
    python main.py --report         # Create a sales report
    python main.py --presentation   # Create a PowerPoint
    python main.py --full-package   # Generate everything
"""

import argparse
import sys
from bot.ai_bot import AIDocumentBot


# ============================================================
#  SAMPLE DATA (used for demo and as defaults)
# ============================================================

SAMPLE_INVOICE_ITEMS = [
    {"description": "Espresso Blend - Premium (1kg)", "quantity": 50, "unit_price": 18.50},
    {"description": "Cappuccino Mix - House Special (500g)", "quantity": 30, "unit_price": 12.00},
    {"description": "Cold Brew Concentrate (1L)", "quantity": 20, "unit_price": 8.75},
    {"description": "Coffee Beans - Single Origin Ethiopia (1kg)", "quantity": 15, "unit_price": 24.00},
    {"description": "Hot Chocolate Mix (500g)", "quantity": 25, "unit_price": 9.50},
]

SAMPLE_SALES_DATA = [
    {"product": "Espresso Blend", "quantity": 150, "unit_price": 18.50, "date": "2026-03-01"},
    {"product": "Cappuccino Mix", "quantity": 90, "unit_price": 12.00, "date": "2026-03-05"},
    {"product": "Cold Brew Concentrate", "quantity": 60, "unit_price": 8.75, "date": "2026-03-10"},
    {"product": "Ethiopian Single Origin", "quantity": 45, "unit_price": 24.00, "date": "2026-03-15"},
    {"product": "Hot Chocolate Mix", "quantity": 75, "unit_price": 9.50, "date": "2026-03-20"},
    {"product": "Decaf Blend", "quantity": 35, "unit_price": 16.00, "date": "2026-03-22"},
    {"product": "Mocha Syrup", "quantity": 100, "unit_price": 6.50, "date": "2026-03-25"},
]

SAMPLE_REPORT_DATA = {
    "title": "Q1 2026 Business Report",
    "subtitle": "SergiuBrew Coffee - Quarterly Performance",
    "sections": [
        {
            "title": "Sales Performance",
            "content": [
                "Total revenue increased by 23% compared to Q4 2025",
                "Espresso Blend remains the top-selling product",
                "Cold Brew category grew 45% month-over-month",
                "New Ethiopian Single Origin line exceeded projections by 30%",
            ],
        },
        {
            "title": "Market Expansion",
            "content": [
                "Launched online store with 500+ orders in first month",
                "Partnership with 12 new cafes in Bucharest area",
                "Entered the corporate gifting market segment",
                "Social media following grew to 15,000+ across platforms",
            ],
        },
        {
            "title": "Operations & Quality",
            "content": [
                "Achieved ISO 22000 food safety certification",
                "Reduced packaging waste by 18% through eco-friendly materials",
                "Implemented new roasting profile for consistent quality",
                "Customer satisfaction score: 4.8/5.0",
            ],
        },
    ],
    "financial_summary": {
        "revenue": 48750.00,
        "expenses": 31200.00,
        "profit": 17550.00,
    },
    "highlights": [
        "Revenue up 23% quarter-over-quarter",
        "12 new cafe partnerships established",
        "Customer satisfaction at 4.8/5.0",
        "Eco-packaging initiative saved 18% waste",
        "Online store launch exceeded targets",
    ],
}

SAMPLE_INVOICES_TRACKER = [
    {"invoice_number": "INV-20260301-001", "client": "Cafe Central", "amount": 1850.00, "date": "2026-03-01", "due_date": "2026-03-31", "status": "Paid"},
    {"invoice_number": "INV-20260305-002", "client": "Morning Brew Co.", "amount": 2340.00, "date": "2026-03-05", "due_date": "2026-04-04", "status": "Paid"},
    {"invoice_number": "INV-20260310-003", "client": "The Bean House", "amount": 975.00, "date": "2026-03-10", "due_date": "2026-04-09", "status": "Pending"},
    {"invoice_number": "INV-20260315-004", "client": "Office Supplies Ltd", "amount": 3200.00, "date": "2026-03-15", "due_date": "2026-04-14", "status": "Pending"},
    {"invoice_number": "INV-20260320-005", "client": "Hotel Grand", "amount": 5100.00, "date": "2026-03-20", "due_date": "2026-04-19", "status": "Overdue"},
]


# ============================================================
#  INTERACTIVE MENU
# ============================================================

def interactive_menu(bot):
    """Run the interactive CLI menu."""
    while True:
        print("\n" + "=" * 50)
        print("  AI DOCUMENT BOT - MAIN MENU")
        print("=" * 50)
        print("  1. Create Invoice (Word + PDF)")
        print("  2. Create Sales Report (Excel)")
        print("  3. Create Invoice Tracker (Excel)")
        print("  4. Create Business Presentation (PowerPoint)")
        print("  5. Generate Full Business Package (All)")
        print("  6. Run Demo (Sample Data)")
        print("  0. Exit")
        print("=" * 50)

        choice = input("\n  Select option: ").strip()

        if choice == "1":
            create_invoice_interactive(bot)
        elif choice == "2":
            run_sales_report(bot)
        elif choice == "3":
            run_invoice_tracker(bot)
        elif choice == "4":
            run_presentation(bot)
        elif choice == "5":
            run_full_package(bot)
        elif choice == "6":
            run_demo(bot)
        elif choice == "0":
            print("\nGoodbye!\n")
            sys.exit(0)
        else:
            print("  Invalid option. Please try again.")


def create_invoice_interactive(bot):
    """Create an invoice with user input."""
    print("\n--- CREATE INVOICE ---")
    name = input("  Client name: ").strip() or "Demo Client"
    email = input("  Client email: ").strip() or "client@example.com"
    address = input("  Client address: ").strip() or "123 Client St, City"

    print("\n  Enter items (empty description to finish):")
    items = []
    while True:
        desc = input("    Description: ").strip()
        if not desc:
            break
        qty = int(input("    Quantity: ").strip() or "1")
        price = float(input("    Unit price: ").strip() or "10.00")
        items.append({"description": desc, "quantity": qty, "unit_price": price})

    if not items:
        print("  No items entered, using sample data.")
        items = SAMPLE_INVOICE_ITEMS

    send = input("  Send email? (y/n): ").strip().lower() == "y"
    bot.create_and_send_invoice(name, email, address, items, send_email=send)


def run_sales_report(bot):
    """Generate a sales report with sample data."""
    print("\n--- SALES REPORT ---")
    title = input("  Report title (Enter for default): ").strip() or "Monthly Sales Report"
    bot.create_sales_report(SAMPLE_SALES_DATA, title=title)


def run_invoice_tracker(bot):
    """Generate an invoice tracker with sample data."""
    print("\n--- INVOICE TRACKER ---")
    bot.create_invoice_tracker(SAMPLE_INVOICES_TRACKER)


def run_presentation(bot):
    """Generate a PowerPoint presentation with sample data."""
    print("\n--- BUSINESS PRESENTATION ---")
    bot.create_business_presentation(SAMPLE_REPORT_DATA)


def run_full_package(bot):
    """Generate a full business package with sample data."""
    bot.generate_full_business_package(
        client_name="Cafe Central",
        client_email="cafecentral@example.com",
        client_address="45 Main Boulevard, Bucharest, Romania",
        invoice_items=SAMPLE_INVOICE_ITEMS,
        sales_data=SAMPLE_SALES_DATA,
        report_data=SAMPLE_REPORT_DATA,
    )


def run_demo(bot):
    """Run a full demo generating all document types."""
    print("\n[Demo] Generating all document types with sample data...\n")

    # 1. Invoice
    bot.create_and_send_invoice(
        client_name="Cafe Central",
        client_email="cafecentral@example.com",
        client_address="45 Main Boulevard, Bucharest, Romania",
        items=SAMPLE_INVOICE_ITEMS,
        send_email=False,
    )

    # 2. Sales Report
    bot.create_sales_report(SAMPLE_SALES_DATA, title="March 2026 Sales Report")

    # 3. Invoice Tracker
    bot.create_invoice_tracker(SAMPLE_INVOICES_TRACKER)

    # 4. Presentation
    bot.create_business_presentation(SAMPLE_REPORT_DATA)

    print("\n[Demo] All documents generated! Check the 'output/' folder.\n")


# ============================================================
#  MAIN
# ============================================================

def main():
    parser = argparse.ArgumentParser(description="SergiuBrew Coffee - AI Document Bot")
    parser.add_argument("--demo", action="store_true", help="Run demo with sample data")
    parser.add_argument("--invoice", action="store_true", help="Create an invoice")
    parser.add_argument("--report", action="store_true", help="Create a sales report")
    parser.add_argument("--tracker", action="store_true", help="Create invoice tracker")
    parser.add_argument("--presentation", action="store_true", help="Create a PowerPoint")
    parser.add_argument("--full-package", action="store_true", help="Generate everything")
    args = parser.parse_args()

    bot = AIDocumentBot()

    if args.demo:
        run_demo(bot)
    elif args.invoice:
        create_invoice_interactive(bot)
    elif args.report:
        run_sales_report(bot)
    elif args.tracker:
        run_invoice_tracker(bot)
    elif args.presentation:
        run_presentation(bot)
    elif args.full_package:
        run_full_package(bot)
    else:
        interactive_menu(bot)


if __name__ == "__main__":
    main()
