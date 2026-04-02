# SergiuBrew Coffee - AI Invoice & Document Bot

An AI-powered bot that generates professional invoices, Excel reports, PowerPoint presentations, and sends them via email.

## Features

- **Invoice Generator** - Creates professional invoices in Word (.docx) and PDF formats with branded styling
- **Excel Reports** - Generates sales reports with charts and invoice tracking spreadsheets
- **PowerPoint Presentations** - Creates business report slide decks with financial summaries
- **Email Sender** - Sends documents via SMTP with professional HTML email templates
- **Full Business Package** - Generates all document types in one command

## Quick Start

```bash
# Install dependencies
pip install -r requirements.txt

# Run demo (generates all document types with sample data)
python main.py --demo

# Interactive menu
python main.py

# Individual commands
python main.py --invoice          # Create an invoice
python main.py --report           # Create Excel sales report
python main.py --tracker          # Create Excel invoice tracker
python main.py --presentation     # Create PowerPoint presentation
python main.py --full-package     # Generate everything
```

## Configuration

Edit `config.json` to set your company details, email SMTP settings, and invoice defaults:

```json
{
  "company": {
    "name": "SergiuBrew Coffee",
    "address": "123 Coffee Street, Bucharest, Romania",
    "email": "contact@sergiubrew.com"
  },
  "email": {
    "smtp_server": "smtp.gmail.com",
    "smtp_port": 587,
    "sender_email": "your-email@gmail.com",
    "sender_password": "your-app-password"
  }
}
```

## Project Structure

```
SergiuBrew-coffe/
├── main.py                  # CLI entry point with interactive menu
├── config.json              # Company, email, and invoice settings
├── requirements.txt         # Python dependencies
├── bot/
│   ├── __init__.py
│   ├── ai_bot.py            # Main bot controller
│   ├── invoice_generator.py # Word & PDF invoice creation
│   ├── excel_generator.py   # Excel reports & trackers
│   ├── pptx_generator.py    # PowerPoint presentations
│   └── email_sender.py      # SMTP email with HTML templates
├── output/                  # Generated documents (gitignored)
└── templates/               # Custom templates (optional)
```

## Usage as a Library

```python
from bot.ai_bot import AIDocumentBot

bot = AIDocumentBot()

# Create and email an invoice
bot.create_and_send_invoice(
    client_name="Cafe Central",
    client_email="cafe@example.com",
    client_address="45 Main Blvd, Bucharest",
    items=[
        {"description": "Espresso Blend 1kg", "quantity": 50, "unit_price": 18.50},
        {"description": "Cold Brew 1L", "quantity": 20, "unit_price": 8.75},
    ]
)

# Create Excel sales report
bot.create_sales_report(sales_data=[...])

# Create PowerPoint presentation
bot.create_business_presentation(report_data={...})
```
