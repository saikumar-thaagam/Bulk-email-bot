import smtplib
import pandas as pd
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.image import MIMEImage
from email.mime.base import MIMEBase
from email import encoders
import os

# SMTP Configuration
SENDER = "admin@cncaudits.com"
REPLY_TO = "charles@icai.org"
SMTP_USERNAME = "AKIAQ3EGUD35A2JVSRYA"
SMTP_PASSWORD = "BMLZW2YyaJPlcUIvSdaBZHVwMlCbqT059yMLRU22z0nG"
SMTP_SERVER = "email-smtp.ap-south-1.amazonaws.com"
SMTP_PORT = 587

# File paths
EXCEL_FILE = r"C:\Users\Thaagam_Tech_Hareesh\PycharmProjects\Bulk_email_send\testmail.xlsx"
IMAGE_PATH = r"C:\Users\Thaagam_Tech_Hareesh\PycharmProjects\Bulk_email_send\greetings.jpg"
PDF_PATH = r"C:\Users\Thaagam_Tech_Hareesh\PycharmProjects\Bulk_email_send\CNC LLP Profile.pdf"

# Email Content
subject = "Statutory Audit & AGM – Due Dates for FY 2024–25"
body = """
Dear Client,

We are pleased to share that Charles & Chandrasekar LLP, Chartered Accountants, has been granted the status of a Peer Reviewed Firm by the Institute of Chartered Accountants of India (ICAI), in accordance with the Peer Review Guidelines 2022.

This recognition reflects our unwavering commitment to uphold the highest standards of professional excellence, integrity, and quality in all our services.

We take this opportunity to express our heartfelt thanks to all our clients, partners, team members, and well-wishers for their continuous support and trust in our firm.

Warm regards,  
CA L. Charles, FCA  
Designated Partner  
Charles & Chandrasekar LLP  
Chartered Accountants  
(A Peer Reviewed Audit Firm)  
Offices in Delhi | Mumbai | Chennai
"""

def send_email_to_clients():
    client_data = pd.read_excel(EXCEL_FILE)
    email_column = 'EMAIL ID'

    server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
    server.starttls()
    server.login(SMTP_USERNAME, SMTP_PASSWORD)

    # Load image once
    with open(IMAGE_PATH, 'rb') as img:
        img_attachment = MIMEImage(img.read())
        img_attachment.add_header('Content-ID', '<image1>')

    # Load PDF once
    with open(PDF_PATH, 'rb') as pdf:
        pdf_attachment = MIMEBase('application', 'octet-stream')
        pdf_attachment.set_payload(pdf.read())
        encoders.encode_base64(pdf_attachment)
        pdf_attachment.add_header('Content-Disposition', f'attachment; filename="{os.path.basename(PDF_PATH)}"')

    sent_count = 0
    fail_count = 0

    for index, row in client_data.iterrows():
        client_email = row[email_column]

        msg = MIMEMultipart()
        msg["From"] = f"Charles and Chandrasekar LLP <{SENDER}>"
        msg["To"] = client_email
        msg["Reply-To"] = REPLY_TO
        msg["Subject"] = subject

        # Attach body
        msg.attach(MIMEText(body, 'plain'))

        # Attach image
        msg.attach(img_attachment)

        # Attach PDF
        msg.attach(pdf_attachment)

        try:
            server.sendmail(SENDER, client_email, msg.as_string())
            sent_count += 1
        except Exception as e:
            print(f"❌ Failed to send to {client_email}: {e}")
            fail_count += 1

    server.quit()

    # Summary
    print("\n📬 Summary:")
    print(f"✅ Emails Sent: {sent_count}")
    print(f"❌ Failed to Send: {fail_count}")

# Run the email sending function
send_email_to_clients()
