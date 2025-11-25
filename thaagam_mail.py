import pandas as pd
import smtplib
import time
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.image import MIMEImage
from datetime import datetime
import os
from urllib.parse import urlencode

# ========== CONFIG ==========

EXCEL_FILE = r"C:\Users\THAAGAM\Desktop\Bulk_email_send\thaagam_test_mail.xlsx"
LOGO_FILE = r"C:\Users\THAAGAM\Desktop\Bulk_email_send\thaagam_logo.jpg"

# Email Configuration
SENDER_EMAIL = "office@thaagam.email"
SENDER_NAME = "Thaagam Foundation"
EMAIL_HOST = "mail.thaagam.email"
EMAIL_HOST_USER = "office@thaagam.email"
EMAIL_HOST_PASSWORD = "DsV3ix_u7&Mv"
EMAIL_PORT = 587
EMAIL_USE_TLS = True

# Email Subject and Body
EMAIL_SUBJECT = "Be the reason someone smiles today 😊 | Thaagam Foundation"
BASE_DONATE_LINK = "https://thaagam.org/"
SOCIAL_HANDLE = "https://www.instagram.com/thaagamfoundation/"

# UTM Parameters for tracking
UTM_PARAMS = {
    'utm_source': 'email',
    'utm_medium': 'email_campaign',
    'utm_campaign': 'donation_drive_nov2025',
    'utm_content': 'donate_button'
}

# Add delay between emails to avoid being flagged as spam
DELAY_BETWEEN_EMAILS = 1  # seconds

def build_utm_link(base_url, utm_params):
    """
    Build URL with UTM parameters
    """
    query_string = urlencode(utm_params)
    return f"{base_url}?{query_string}"

def get_email_body(donor_name, donate_link):
    """
    Customize your email content here
    """
    return f"""
    <!DOCTYPE html>
    <html>
      <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
      </head>
      <body style="margin: 0; padding: 0; background-color: #f4f4f4; font-family: 'Segoe UI', Arial, sans-serif;">
        <table role="presentation" style="width: 100%; border-collapse: collapse;">
          <tr>
            <td style="padding: 40px 20px;">
              <table role="presentation" style="max-width: 600px; margin: 0 auto; background-color: #ffffff; border-radius: 8px; box-shadow: 0 2px 8px rgba(0,0,0,0.1);">
                
                <!-- Header with Logo -->
                <tr>
                  <td style="padding: 40px 40px 30px; text-align: center; background-color: #ffffff; border-radius: 8px 8px 0 0; border-bottom: 3px solid #3498db;">
                    <img src="cid:logo" alt="Thaagam Foundation" style="max-width: 250px; height: auto; display: block; margin: 0 auto;">
                  </td>
                </tr>
                
                <!-- Content -->
                <tr>
                  <td style="padding: 40px;">
                    
                    <h2 style="margin: 0 0 20px; color: #2c3e50; font-size: 22px; font-weight: 600;">
                      Hello {donor_name},
                    </h2>
                    
                    <p style="margin: 0 0 18px; font-size: 16px; color: #34495e; line-height: 1.7;">
                      A hungry child, a homeless family, a student without books — <strong style="color: #e67e22;">your support can change their story.</strong>
                    </p>
                    
                    <p style="margin: 0 0 18px; font-size: 16px; color: #34495e; line-height: 1.7;">
                      Your kindness can bring hope to someone who has been struggling silently.
                    </p>
                    
                    <p style="margin: 0 0 18px; font-size: 16px; color: #34495e; line-height: 1.7;">
                      Even a small contribution can provide food, education, and safety to those who need it most.
                    </p>
                    
                    <p style="margin: 0 0 18px; font-size: 16px; color: #34495e; line-height: 1.7;">
                      Together, we can ensure no one is left behind.
                    </p>
                    
                    
                    <!-- Button -->
                    <table role="presentation" style="margin: 35px auto; border-collapse: collapse;">
                      <tr>
                        <td style="text-align: center;">
                          <a href="{donate_link}" 
                             style="display: inline-block; 
                                    background: blue;
                                    color: #ffffff; 
                                    text-decoration: none; 
                                    padding: 16px 50px; 
                                    border-radius: 50px; 
                                    font-size: 18px;
                                    font-weight: 600;
                                    box-shadow: 0 4px 15px rgba(0, 0, 255, 0.4);
                                    transition: all 0.3s ease;">
                            👉 Donate Now
                          </a>
                        </td>
                      </tr>
                    </table>
                    
                    <!-- Social Media -->
<p style="margin: 30px 0 0; font-size: 16px; color: #34495e; text-align: center; line-height: 1.7;">
  👉 Follow Our Work:
  <a href="{SOCIAL_HANDLE}" style="color: #3498db; font-weight: bold; text-decoration: none;" target="_blank">
    @thaagamfoundation
  </a>
</p>

                    
                    <!-- Footer Message -->
                    <p style="margin: 40px 0 0; font-size: 16px; color: #34495e; line-height: 1.7;">
                      Warm regards,<br>
                      <strong style="color: #2c3e50; font-size: 17px;">Thaagam Foundation</strong>
                    </p>
                    
                  </td>
                </tr>
                
                <!-- Footer -->
                <tr>
                  <td style="padding: 30px 40px; background-color: #f8f9fa; border-radius: 0 0 8px 8px; text-align: center;">
                    <p style="margin: 0; font-size: 13px; color: #7f8c8d; line-height: 1.6;">
                      © 2025 Thaagam Foundation. All rights reserved.<br>
                      Making a difference, one life at a time.
                    </p>
                  </td>
                </tr>
                
              </table>
            </td>
          </tr>
        </table>
      </body>
    </html>
    """

# ========== SEND EMAIL ==========

def send_email(to_email, donor_name, donate_link):
    msg = MIMEMultipart("related")
    msg["From"] = f"{SENDER_NAME} <{SENDER_EMAIL}>"
    msg["To"] = to_email
    msg["Subject"] = EMAIL_SUBJECT
    msg["Reply-To"] = SENDER_EMAIL

    # Create alternative part for text and HTML
    msg_alternative = MIMEMultipart("alternative")
    msg.attach(msg_alternative)

    # Email body
    html_body = get_email_body(donor_name, donate_link)
    
    # Add plain text version as fallback
    plain_text = f"""
    Hello {donor_name},
    
    A hungry child, a homeless family, a student without books — your support can change their story.
    
    Your kindness can bring hope to someone who has been struggling silently.
    
    Even a small contribution can provide food, education, and safety to those who need it most.
    
    Together, we can ensure no one is left behind.
    
    Just ₹30 can bring a smile to a hungry child's face.
    
    Whether it's ₹30, ₹100, or ₹1000 – every rupee makes a real difference. 
    Your support gives hope to those who need it most.
    
    👉 Donate Now: {donate_link}
    
    👉 Follow Our Work: {SOCIAL_HANDLE}
    
    Warm regards,
    Thaagam Foundation
    """
    
    msg_alternative.attach(MIMEText(plain_text, "plain"))
    msg_alternative.attach(MIMEText(html_body, "html"))
    
    # Attach logo image
    try:
        with open(LOGO_FILE, 'rb') as logo:
            logo_image = MIMEImage(logo.read())
            logo_image.add_header('Content-ID', '<logo>')
            logo_image.add_header('Content-Disposition', 'inline', filename='logo.webp')
            msg.attach(logo_image)
    except FileNotFoundError:
        print(f"⚠️ Warning: Logo file not found at {LOGO_FILE}")

    # Send via SMTP with better error handling
    try:
        with smtplib.SMTP(EMAIL_HOST, EMAIL_PORT, timeout=30) as server:
            server.set_debuglevel(0)  # Enable debug output
            server.starttls()
            server.login(EMAIL_HOST_USER, EMAIL_HOST_PASSWORD)
            server.send_message(msg)
    except smtplib.SMTPException as e:
        raise Exception(f"SMTP Error: {str(e)}")
    except Exception as e:
        raise Exception(f"Connection Error: {str(e)}")

# ========== GENERATE REPORT ==========

def generate_report(sent_list, failed_list, total_time, donate_link):
    """
    Generate a detailed email campaign report
    """
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    report_file = f"Email_Campaign_Report_{timestamp}.txt"
    
    with open(report_file, 'w', encoding='utf-8') as f:
        f.write("=" * 70 + "\n")
        f.write("THAAGAM FOUNDATION - EMAIL CAMPAIGN REPORT\n")
        f.write("=" * 70 + "\n\n")
        
        f.write(f"Campaign Date: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write(f"Total Time Elapsed: {total_time:.2f} seconds ({total_time/60:.2f} minutes)\n")
        f.write(f"Subject: {EMAIL_SUBJECT}\n")
        f.write(f"Tracking Link: {donate_link}\n\n")
        
        f.write("-" * 70 + "\n")
        f.write("SUMMARY\n")
        f.write("-" * 70 + "\n")
        total = len(sent_list) + len(failed_list)
        f.write(f"Total Recipients: {total}\n")
        f.write(f"Successfully Sent: {len(sent_list)} ({len(sent_list)/total*100:.1f}%)\n")
        f.write(f"Failed: {len(failed_list)} ({len(failed_list)/total*100:.1f}%)\n\n")
        
        if sent_list:
            f.write("-" * 70 + "\n")
            f.write(f"SUCCESSFULLY SENT ({len(sent_list)})\n")
            f.write("-" * 70 + "\n")
            for idx, (name, email) in enumerate(sent_list, 1):
                f.write(f"{idx}. {name} - {email}\n")
            f.write("\n")
        
        if failed_list:
            f.write("-" * 70 + "\n")
            f.write(f"FAILED TO SEND ({len(failed_list)})\n")
            f.write("-" * 70 + "\n")
            for idx, (name, email, error) in enumerate(failed_list, 1):
                f.write(f"{idx}. {name} - {email}\n")
                f.write(f"   Error: {error}\n\n")
        
        f.write("=" * 70 + "\n")
        f.write("END OF REPORT\n")
        f.write("=" * 70 + "\n")
    
    return report_file

# ========== MAIN ==========

def main():
    print("=" * 70)
    print("THAAGAM FOUNDATION - EMAIL CAMPAIGN WITH UTM TRACKING")
    print("=" * 70)
    print(f"Start Time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
    
    # Build donation link with UTM parameters
    donate_link = build_utm_link(BASE_DONATE_LINK, UTM_PARAMS)
    print(f"📊 Tracking URL: {donate_link}\n")
    
    start_time = time.time()
    
    # Read Excel file
    # Expected columns: "NAME" and "EMAIL ID"
    df = pd.read_excel(EXCEL_FILE)
    
    sent_list = []
    failed_list = []
    
    for idx, row in df.iterrows():
        donor_name = str(row["NAME"]).strip()
        to_email = str(row["EMAIL ID"]).strip()
        
        print(f"[{idx+1}/{len(df)}] 📨 Sending to: {donor_name} → {to_email}")
        
        try:
            send_email(to_email, donor_name, donate_link)
            print(f"✅ Sent successfully\n")
            sent_list.append((donor_name, to_email))
            
            # Add delay between emails
            time.sleep(DELAY_BETWEEN_EMAILS)
        except Exception as e:
            error_msg = str(e)
            print(f"❌ Failed: {error_msg}\n")
            failed_list.append((donor_name, to_email, error_msg))
    
    end_time = time.time()
    total_time = end_time - start_time
    
    # Print Summary
    print("=" * 70)
    print("CAMPAIGN COMPLETED")
    print("=" * 70)
    print(f"✅ Successfully Sent: {len(sent_list)}")
    print(f"❌ Failed to Send: {len(failed_list)}")
    print(f"📊 Total Processed: {len(sent_list) + len(failed_list)}")
    print(f"⏱️  Total Time: {total_time:.2f} seconds ({total_time/60:.2f} minutes)")
    
    # Generate Report
    report_file = generate_report(sent_list, failed_list, total_time, donate_link)
    print(f"\n📄 Detailed report saved: {report_file}")
    print("=" * 70)

if __name__ == "__main__":
    main()