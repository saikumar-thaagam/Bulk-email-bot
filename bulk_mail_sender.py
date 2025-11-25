import os
import re
import traceback
import subprocess
import smtplib
import pandas as pd
from email.mime.multipart import MIMEMultipart
from email.mime.application import MIMEApplication
from email.mime.image import MIMEImage
from email.mime.text import MIMEText
from docx import Document

# --- Prefer PyMuPDF for PDF -> image (robust on Windows) ---
try:
    import fitz  # PyMuPDF
except Exception:
    fitz = None

# ========== CONFIG ==========
EXCEL_FILE     = r"D:\Pycharmprojects\Bulk_email_send\testmail.xlsx"
DOCX_TEMPLATE  = r"D:\Pycharmprojects\Bulk_email_send\Statutory Audit & AGM – Due Dates for FY 2024–25.docx"
CNC_PROFILE    = r"D:\Pycharmprojects\Bulk_email_send\CNC LLP Profile.pdf"

LIBREOFFICE_PATH = r"C:\Program Files\LibreOffice\program\soffice.exe"  # verified

# Email (SES)
SENDER        = "admin@cncaudits.com"
REPLY_TO      = "charles@icai.org"
SMTP_USERNAME = "AKIAQ3EGUD35A2JVSRYA"
SMTP_PASSWORD = "BMLZW2YyaJPlcUIvSdaBZHVwMlCbqT059yMLRU22z0nG"
SMTP_SERVER   = "email-smtp.ap-south-1.amazonaws.com"
SMTP_PORT     = 587

# Output folders (relative to script folder)
DOCX_OUTPUT = "output_docs"
PDF_OUTPUT  = "pdf_docs"
IMG_OUTPUT  = "img_docs"

os.makedirs(DOCX_OUTPUT, exist_ok=True)
os.makedirs(PDF_OUTPUT,  exist_ok=True)
os.makedirs(IMG_OUTPUT,  exist_ok=True)

# ========== HELPERS ==========
SAFE_NAME_RE = re.compile(r"[^A-Za-z0-9._-]+")

def safe_filename(name: str) -> str:
    """Convert company name into a safe base filename."""
    name = name.strip().replace(" ", "_").replace("/", "_")
    name = SAFE_NAME_RE.sub("_", name)
    return name[:200]  # keep it sane

# ========== CUSTOMIZE DOCX ==========
def customize_docx(template_path: str, output_path: str, company_name: str):
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Template DOCX not found: {template_path}")
    doc = Document(template_path)

    # Replace in normal paragraphs
    for para in doc.paragraphs:
        if "Dear Company name" in para.text:
            para.text = para.text.replace("Dear Company name", f"Dear {company_name}")

    # Replace inside tables too (if your template uses tables)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if "Dear Company name" in cell.text:
                    cell.text = cell.text.replace("Dear Company name", f"Dear {company_name}")

    doc.save(output_path)

# ========== DOCX → PDF (LibreOffice) ==========
def convert_to_pdf(input_path: str, output_dir: str) -> str:
    """
    Convert DOCX to PDF with explicit writer filter (more compatible on Windows).
    Returns the absolute path of the created PDF.
    """
    if not os.path.exists(input_path):
        raise FileNotFoundError(f"DOCX not found: {input_path}")

    res = subprocess.run(
        [
            LIBREOFFICE_PATH, "--headless", "--norestore", "--nolockcheck",
            "--convert-to", "pdf:writer_pdf_Export", "--outdir", output_dir, input_path
        ],
        stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True
    )
    if res.returncode != 0:
        raise RuntimeError(
            "LibreOffice failed converting DOCX -> PDF\n"
            f"STDOUT:\n{res.stdout}\n\nSTDERR:\n{res.stderr}"
        )

    base = os.path.splitext(os.path.basename(input_path))[0]
    out_pdf = os.path.abspath(os.path.join(output_dir, f"{base}.pdf"))

    if not os.path.exists(out_pdf):
        raise FileNotFoundError(
            f"Expected PDF not found at: {out_pdf}\n"
            f"LibreOffice logs:\nSTDOUT:\n{res.stdout}\n\nSTDERR:\n{res.stderr}"
        )
    if os.path.getsize(out_pdf) == 0:
        raise RuntimeError(
            f"PDF created but empty: {out_pdf}\n"
            f"LibreOffice logs:\nSTDOUT:\n{res.stdout}\n\nSTDERR:\n{res.stderr}"
        )
    return out_pdf

# ========== PDF → PNG (PyMuPDF) ==========
def convert_pdf_to_image(pdf_path: str, img_path: str, dpi: int = 200) -> str:
    """
    Render the first page of a PDF to PNG using PyMuPDF (no Poppler needed).
    Returns the absolute path to the created PNG.
    """
    if fitz is None:
        raise RuntimeError("PyMuPDF not installed. Run: pip install pymupdf")

    if not os.path.exists(pdf_path):
        raise FileNotFoundError(f"PDF not found: {pdf_path}")

    doc = fitz.open(pdf_path)
    try:
        if doc.page_count == 0:
            raise RuntimeError("PDF has 0 pages.")
        page = doc.load_page(0)
        zoom = dpi / 72.0  # PDF default 72 DPI
        mat = fitz.Matrix(zoom, zoom)
        pix = page.get_pixmap(matrix=mat, alpha=False)
        os.makedirs(os.path.dirname(img_path), exist_ok=True)
        abs_img = os.path.abspath(img_path)
        pix.save(abs_img)
        return abs_img
    finally:
        doc.close()

# ========== SEND EMAIL ==========
def send_email(to_email: str, subject: str, image_path: str, pdf_path: str, profile_path: str):
    if not to_email:
        raise ValueError("Recipient email is empty.")

    msg = MIMEMultipart("related")
    msg["From"] = f"Charles and Chandrasekar LLP <{SENDER}>"
    msg["To"] = to_email
    msg["Subject"] = subject
    msg["Reply-To"] = REPLY_TO

    # HTML with inline image (first page preview)
    alt = MIMEMultipart("alternative")
    html_body = """
    <html>
      <body style="text-align:center; font-family:Arial,Helvetica,sans-serif;">
        <div style="margin:12px 0 16px; color:#222; font-size:14px;">
          Please find the attached letter and our firm profile.
        </div>
        <img src="cid:letterimage" style="max-width: 900px; width: 100%; height: auto; border:1px solid #ddd;"/>
      </body>
    </html>
    """
    alt.attach(MIMEText(html_body, "html"))
    msg.attach(alt)

    # Inline image
    with open(image_path, "rb") as f:
        img_part = MIMEImage(f.read())
        img_part.add_header("Content-ID", "<letterimage>")
        img_part.add_header("Content-Disposition", "inline", filename=os.path.basename(image_path))
        msg.attach(img_part)

    # Attach customized PDF
    with open(pdf_path, "rb") as f:
        att = MIMEApplication(f.read(), Name=os.path.basename(pdf_path))
        att["Content-Disposition"] = f'attachment; filename="{os.path.basename(pdf_path)}"'
        msg.attach(att)

    # Attach CNC profile (optional but in your flow)
    if os.path.exists(profile_path):
        with open(profile_path, "rb") as f:
            prof = MIMEApplication(f.read(), Name=os.path.basename(profile_path))
            prof["Content-Disposition"] = f'attachment; filename="{os.path.basename(profile_path)}"'
            msg.attach(prof)

    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
        server.starttls()
        server.login(SMTP_USERNAME, SMTP_PASSWORD)
        server.send_message(msg)

# ========== MAIN ==========
def main():
    if not os.path.exists(EXCEL_FILE):
        raise FileNotFoundError(f"Excel not found: {EXCEL_FILE}")

    df = pd.read_excel(EXCEL_FILE)
    sent_count = 0
    fail_count = 0

    for _, row in df.iterrows():
        company_name = str(row.get("COMPANY NAME", "")).strip()
        to_email     = str(row.get("EMAIL ID", "")).strip()

        if not company_name or not to_email:
            print(f"⚠️  Skipping row with missing data: COMPANY='{company_name}' EMAIL='{to_email}'")
            fail_count += 1
            continue

        base = safe_filename(company_name)
        docx_path = os.path.join(DOCX_OUTPUT, f"{base}.docx")
        img_path  = os.path.join(IMG_OUTPUT,  f"{base}.png")

        print(f"📨 Processing: {company_name} → {to_email}")
        try:
            # 1) Create customized DOCX
            customize_docx(DOCX_TEMPLATE, docx_path, company_name)

            # 2) Convert DOCX -> PDF (returns exact file path)
            pdf_path = convert_to_pdf(docx_path, PDF_OUTPUT)
            print(f"   PDF OK: {pdf_path} ({os.path.getsize(pdf_path)} bytes)")

            # 3) PDF -> preview PNG (first page) via PyMuPDF
            convert_pdf_to_image(pdf_path, img_path, dpi=200)
            print(f"   Preview image OK: {img_path}")

            # 4) Send email with inline image + attachments
            subject = f"Statutory Audit FY 24-25 – {company_name}"
            send_email(to_email, subject, img_path, pdf_path, CNC_PROFILE)
            print(f"✅ Sent to {to_email}")
            sent_count += 1

        except Exception as e:
            print(f"❌ Failed for {to_email}: {e}")
            # Print short traceback for debugging but keep loop running
            traceback.print_exc(limit=2)
            fail_count += 1

    print("\n📬 Summary:")
    print(f"✅ Emails Sent: {sent_count}")
    print(f"❌ Failed to Send: {fail_count}")

if __name__ == "__main__":
    main()
