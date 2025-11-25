import os
import pandas as pd
import subprocess
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.application import MIMEApplication
from email.mime.image import MIMEImage
from email.mime.text import MIMEText
from docx import Document
from pdf2image import convert_from_path

# ========== CONFIG ==========

EXCEL_FILE = r"C:\Users\THAAGAM\Desktop\Bulk_email_send\karthee.xlsx"
DOCX_TEMPLATE = r"C:\Users\THAAGAM\Desktop\Bulk_email_send\Appreciation mail.docx"
CNC_PROFILE = r"C:\Users\THAAGAM\Desktop\Bulk_email_send\CNC LLP Profile.pdf"
LIBREOFFICE_PATH = r"C:\Program Files\LibreOffice\program\soffice.exe"
POPPLER_PATH = r"C:\Users\THAAGAM\Pictures\Release-24.08.0-0\poppler-24.08.0\Library\bin"

# Amazon SES SMTP Configuration
SENDER_EMAIL = "admin@cncaudits.com"  # Must be verified in SES
SES_SMTP_USERNAME = "AKIAVABIDCPWMGKUXBAK"  # Your SES SMTP username
SES_SMTP_PASSWORD = "BLcGI5aDNR8jGkJbd2NQMyTqcagkcTnwyDmJCjoeLAcC"  # Your SES SMTP password

# SES SMTP Endpoints by Region
# us-east-1: email-smtp.us-east-1.amazonaws.com
# us-west-2: email-smtp.us-west-2.amazonaws.com
# ap-south-1: email-smtp.ap-south-1.amazonaws.com
# eu-west-1: email-smtp.eu-west-1.amazonaws.com
SES_SMTP_HOST = "email-smtp.ap-south-1.amazonaws.com"  # Change to your region
SES_SMTP_PORT = 587  # Use 587 for TLS or 465 for SSL

DOCX_OUTPUT = "output_docs"
PDF_OUTPUT = "pdf_docs"
IMG_OUTPUT = "img_docs"

os.makedirs(DOCX_OUTPUT, exist_ok=True)
os.makedirs(PDF_OUTPUT, exist_ok=True)
os.makedirs(IMG_OUTPUT, exist_ok=True)

# ========== CUSTOMIZE DOCX ==========

def customize_docx(template_path, output_path, company_name):
    doc = Document(template_path)
    for para in doc.paragraphs:
        if "Dear Sir/Madam" in para.text:
            para.text = para.text.replace("Dear Sir/Madam", f"Dear {company_name}")
    doc.save(output_path)

# ========== CONVERT DOCX → PDF ==========

def convert_to_pdf(input_path, output_dir):
    subprocess.run([
        LIBREOFFICE_PATH, "--headless",
        "--convert-to", "pdf", "--outdir", output_dir, input_path
    ], check=True)

# ========== CONVERT PDF → PNG ==========

def convert_pdf_to_image(pdf_path, img_path):
    images = convert_from_path(pdf_path, poppler_path=POPPLER_PATH)
    images[0].save(img_path, 'PNG')

# ========== SEND EMAIL VIA SES SMTP ==========

def send_email(to_email, subject, image_path, profile_path):
    msg = MIMEMultipart("related")
    msg["From"] = f"Charles and Chandrasekar LLP <{SENDER_EMAIL}>"
    msg["To"] = to_email
    msg["Subject"] = subject

    # HTML body with scaled image
    alt = MIMEMultipart("alternative")
    html_body = f"""
    <html>
      <body style="text-align: center;">
        <img src="cid:letterimage" style="max-width: 800px; width: 100%; height: auto;" />
      </body>
    </html>
    """
    alt.attach(MIMEText(html_body, "html"))
    msg.attach(alt)

    # Inline letter image
    with open(image_path, "rb") as img:
        img_part = MIMEImage(img.read())
        img_part.add_header("Content-ID", "<letterimage>")
        img_part.add_header("Content-Disposition", "inline", filename=os.path.basename(image_path))
        msg.attach(img_part)

    # Attach CNC Profile PDF
    with open(profile_path, "rb") as prof:
        prof_part = MIMEApplication(prof.read(), Name=os.path.basename(profile_path))
        prof_part["Content-Disposition"] = f'attachment; filename="{os.path.basename(profile_path)}"'
        msg.attach(prof_part)

    # Send via Amazon SES SMTP
    with smtplib.SMTP(SES_SMTP_HOST, SES_SMTP_PORT) as server:
        server.starttls()  # Secure the connection with TLS
        server.login(SES_SMTP_USERNAME, SES_SMTP_PASSWORD)  # Login with SES SMTP credentials
        server.send_message(msg)  # Send the email

# ========== MAIN ==========

df = pd.read_excel(EXCEL_FILE)
sent_count = 0
fail_count = 0

for _, row in df.iterrows():
    company_name = str(row["COMPANY NAME"]).strip()
    to_email = str(row["EMAIL ID"]).strip()

    safe_name = company_name.replace(" ", "_").replace("/", "_")
    docx_path = os.path.join(DOCX_OUTPUT, f"{safe_name}.docx")
    pdf_path = os.path.join(PDF_OUTPUT, f"{safe_name}.pdf")
    img_path = os.path.join(IMG_OUTPUT, f"{safe_name}.png")

    print(f"📨 Processing: {company_name} → {to_email}")
    try:
        customize_docx(DOCX_TEMPLATE, docx_path, company_name)
        convert_to_pdf(docx_path, PDF_OUTPUT)
        convert_pdf_to_image(pdf_path, img_path)

        subject = f"Appreciation for Completion of Statutory Audit – FY 2024-25"
        send_email(to_email, subject, img_path, CNC_PROFILE)

        print(f"✅ Sent to {to_email}")
        sent_count += 1
    except Exception as e:
        print(f"❌ Failed for {to_email}: {e}")
        fail_count += 1

# ========== SUMMARY ==========

print("\n📬 Summary:")
print(f"✅ Emails Sent: {sent_count}")
print(f"❌ Failed to Send: {fail_count}")