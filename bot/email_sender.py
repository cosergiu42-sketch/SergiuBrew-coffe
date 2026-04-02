"""Email Sender - Sends emails with attachments via SMTP."""

import json
import os
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders


class EmailSender:
    """Sends professional emails with document attachments."""

    def __init__(self, config_path="config.json"):
        with open(config_path, "r") as f:
            self.config = json.load(f)
        self.email_config = self.config["email"]
        self.company = self.config["company"]

    def _build_invoice_html(self, client_name, invoice_number, total, currency):
        """Build a professional HTML email body for an invoice."""
        return f"""
        <html>
        <body style="font-family: 'Segoe UI', Arial, sans-serif; color: #333; margin: 0; padding: 0;">
            <div style="max-width: 600px; margin: 0 auto; padding: 20px;">
                <div style="background-color: #6F4E37; padding: 30px; text-align: center; border-radius: 8px 8px 0 0;">
                    <h1 style="color: #FFFFFF; margin: 0; font-size: 24px;">{self.company['name']}</h1>
                    <p style="color: #D4A574; margin: 5px 0 0 0; font-size: 14px;">Invoice Notification</p>
                </div>
                <div style="background-color: #F5F0EB; padding: 30px; border-radius: 0 0 8px 8px;">
                    <p style="font-size: 16px;">Dear <strong>{client_name}</strong>,</p>
                    <p>Please find attached your invoice <strong>{invoice_number}</strong>.</p>
                    <div style="background: white; padding: 20px; border-radius: 8px; margin: 20px 0; text-align: center;">
                        <p style="color: #666; font-size: 14px; margin: 0;">Amount Due</p>
                        <p style="color: #6F4E37; font-size: 32px; font-weight: bold; margin: 5px 0;">
                            {total:.2f} {currency}
                        </p>
                    </div>
                    <p>Payment terms and bank details are included in the attached invoice.</p>
                    <p style="margin-top: 30px;">
                        Best regards,<br>
                        <strong>{self.company['name']}</strong><br>
                        <span style="color: #666; font-size: 12px;">{self.company['email']} | {self.company['phone']}</span>
                    </p>
                </div>
            </div>
        </body>
        </html>
        """

    def _build_report_html(self, client_name, report_type, description=""):
        """Build HTML email body for sending a report."""
        return f"""
        <html>
        <body style="font-family: 'Segoe UI', Arial, sans-serif; color: #333; margin: 0; padding: 0;">
            <div style="max-width: 600px; margin: 0 auto; padding: 20px;">
                <div style="background-color: #6F4E37; padding: 30px; text-align: center; border-radius: 8px 8px 0 0;">
                    <h1 style="color: #FFFFFF; margin: 0; font-size: 24px;">{self.company['name']}</h1>
                    <p style="color: #D4A574; margin: 5px 0 0 0; font-size: 14px;">{report_type}</p>
                </div>
                <div style="background-color: #F5F0EB; padding: 30px; border-radius: 0 0 8px 8px;">
                    <p style="font-size: 16px;">Dear <strong>{client_name}</strong>,</p>
                    <p>Please find attached your <strong>{report_type}</strong>.</p>
                    {"<p>" + description + "</p>" if description else ""}
                    <p style="margin-top: 30px;">
                        Best regards,<br>
                        <strong>{self.company['name']}</strong><br>
                        <span style="color: #666; font-size: 12px;">{self.company['email']} | {self.company['phone']}</span>
                    </p>
                </div>
            </div>
        </body>
        </html>
        """

    def send_email(self, to_email, subject, html_body, attachments=None):
        """
        Send an email with optional attachments.

        Args:
            to_email: Recipient email address
            subject: Email subject
            html_body: HTML email body
            attachments: List of file paths to attach

        Returns:
            True if sent successfully, False otherwise
        """
        msg = MIMEMultipart()
        msg["From"] = self.email_config["sender_email"]
        msg["To"] = to_email
        msg["Subject"] = subject

        msg.attach(MIMEText(html_body, "html"))

        # Attach files
        if attachments:
            for filepath in attachments:
                if not os.path.exists(filepath):
                    print(f"  [Warning] Attachment not found: {filepath}")
                    continue
                with open(filepath, "rb") as f:
                    part = MIMEBase("application", "octet-stream")
                    part.set_payload(f.read())
                encoders.encode_base64(part)
                part.add_header(
                    "Content-Disposition",
                    f"attachment; filename={os.path.basename(filepath)}",
                )
                msg.attach(part)

        try:
            server = smtplib.SMTP(
                self.email_config["smtp_server"],
                self.email_config["smtp_port"],
            )
            if self.email_config.get("use_tls", True):
                server.starttls()
            server.login(
                self.email_config["sender_email"],
                self.email_config["sender_password"],
            )
            server.sendmail(
                self.email_config["sender_email"],
                to_email,
                msg.as_string(),
            )
            server.quit()
            print(f"  [Email] Sent to {to_email}")
            return True
        except Exception as e:
            print(f"  [Email Error] {e}")
            return False

    def send_invoice_email(self, to_email, client_name, invoice_number, total, currency, attachments):
        """Send an invoice email with attachments."""
        subject = f"Invoice {invoice_number} from {self.company['name']}"
        body = self._build_invoice_html(client_name, invoice_number, total, currency)
        return self.send_email(to_email, subject, body, attachments)

    def send_report_email(self, to_email, client_name, report_type, attachments, description=""):
        """Send a report email with attachments."""
        subject = f"{report_type} from {self.company['name']}"
        body = self._build_report_html(client_name, report_type, description)
        return self.send_email(to_email, subject, body, attachments)
