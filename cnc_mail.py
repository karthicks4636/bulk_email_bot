import os
import pandas as pd
import subprocess
import smtplib
import json
from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.image import MIMEImage
from email.mime.text import MIMEText
from docx import Document
from pdf2image import convert_from_path

# ========== CONFIG ==========

EXCEL_FILE = r"C:\Users\THAAGAM\Desktop\Bulk_email_send\non compliant (1).xlsx"
DOCX_TEMPLATE = r"C:\Users\THAAGAM\Desktop\Bulk_email_send\Final Oppurtunity.docx"
LIBREOFFICE_PATH = r"C:\Program Files\LibreOffice\program\soffice.exe"
POPPLER_PATH = r"C:\Users\THAAGAM\Pictures\Release-24.08.0-0\poppler-24.08.0\Library\bin"

# Amazon SES SMTP Configuration
SENDER_EMAIL = "admin@cncaudits.com"  # Must be verified in SES
REPLY_TO_EMAIL = "Charles@icai.org"  # Reply-to address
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
HISTORY_FILE = "email_send_history.json"

os.makedirs(DOCX_OUTPUT, exist_ok=True)
os.makedirs(PDF_OUTPUT, exist_ok=True)
os.makedirs(IMG_OUTPUT, exist_ok=True)

# ========== HISTORY MANAGEMENT ==========

def load_history():
    if os.path.exists(HISTORY_FILE):
        with open(HISTORY_FILE, 'r') as f:
            return json.load(f)
    return {"sent_emails": [], "failed_emails": [], "session_start": None, "last_update": None}

def save_history(history):
    history["last_update"] = datetime.now().isoformat()
    with open(HISTORY_FILE, 'w') as f:
        json.dump(history, f, indent=2)

def log_email_attempt(history, company_name, email, status, error_msg=None):
    timestamp = datetime.now().isoformat()
    entry = {
        "timestamp": timestamp,
        "company_name": company_name,
        "email": email,
        "status": status
    }
    if error_msg:
        entry["error"] = str(error_msg)
    
    if status == "sent":
        history["sent_emails"].append(entry)
    else:
        history["failed_emails"].append(entry)
    
    save_history(history)
    return entry

def is_already_sent(history, email):
    return any(entry["email"] == email for entry in history["sent_emails"])

# ========== EXTRACT SUBJECT FROM DOCX ==========

def extract_subject(template_path):
    doc = Document(template_path)
    for para in doc.paragraphs:
        if "Subject:" in para.text:
            return para.text.replace("Subject:", "").strip()
    return "No Subject"

# ========== CUSTOMIZE DOCX ==========

def customize_docx(template_path, output_path, company_name):
    doc = Document(template_path)
    for para in doc.paragraphs:
        if "Dear Client" in para.text:
            para.text = para.text.replace("Dear Client", f"Dear {company_name}")
    doc.save(output_path)

# ========== CONVERT DOCX → PDF ==========

def convert_to_pdf(input_path, output_dir):
    # Try with color preservation flags
    subprocess.run([
        LIBREOFFICE_PATH, "--headless", "--convert-to", "pdf", 
        "--outdir", output_dir, input_path
    ], check=True)

# ========== CONVERT PDF → PNG ==========

def convert_pdf_to_image(pdf_path, img_path):
    images = convert_from_path(pdf_path, poppler_path=POPPLER_PATH, dpi=300, fmt='PNG')
    images[0].save(img_path, 'PNG', optimize=False)

# ========== SEND EMAIL VIA SES SMTP ==========

def send_email(to_email, subject, image_path):
    msg = MIMEMultipart("related")
    msg["From"] = f"Charles and Chandrasekar LLP <{SENDER_EMAIL}>"
    msg["To"] = to_email
    msg["Reply-To"] = REPLY_TO_EMAIL
    msg["Subject"] = subject

    # HTML body with scaled image only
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

    # Send via Amazon SES SMTP
    with smtplib.SMTP(SES_SMTP_HOST, SES_SMTP_PORT) as server:
        server.starttls()  # Secure the connection with TLS
        server.login(SES_SMTP_USERNAME, SES_SMTP_PASSWORD)  # Login with SES SMTP credentials
        server.send_message(msg)  # Send the email

# ========== MAIN ==========

history = load_history()
if not history["session_start"]:
    history["session_start"] = datetime.now().isoformat()
    save_history(history)

email_subject = extract_subject(DOCX_TEMPLATE)

df = pd.read_excel(EXCEL_FILE)

# Add 2 testing emails at start
test_data = pd.DataFrame({
    "COMPANY NAME": ["Admire Technologies", "CNCLLP"],
    "EMAIL ID": ["karthimad7707@gmail.com", "ragul@cncaudits.com"]
})
df = pd.concat([test_data, df], ignore_index=True)

total_emails = len(df)
sent_count = len(history["sent_emails"])
fail_count = len(history["failed_emails"])
skipped_count = 0

print(f"📊 Email Campaign Status:")
print(f"   Total emails to send: {total_emails}")
print(f"   Already sent: {sent_count}")
print(f"   Previously failed: {fail_count}")
print(f"   Remaining: {total_emails - sent_count}")
print(f"   Session started: {history['session_start']}")
print("-" * 50)

for index, row in df.iterrows():
    company_name = str(row["COMPANY NAME"]).strip()
    to_email = str(row["EMAIL ID"]).strip()

    safe_name = company_name.replace(" ", "_").replace("/", "_")
    docx_path = os.path.join(DOCX_OUTPUT, f"{safe_name}.docx")
    pdf_path = os.path.join(PDF_OUTPUT, f"{safe_name}.pdf")
    img_path = os.path.join(IMG_OUTPUT, f"{safe_name}.png")

    print(f"📨 Processing [{index+1}/{total_emails}]: {company_name} → {to_email}")
    
    try:
        customize_docx(DOCX_TEMPLATE, docx_path, company_name)
        convert_to_pdf(docx_path, PDF_OUTPUT)
        convert_pdf_to_image(pdf_path, img_path)

        send_email(to_email, email_subject, img_path)

        # Log successful send
        log_entry = log_email_attempt(history, company_name, to_email, "sent")
        print(f"✅ Sent to {to_email} at {log_entry['timestamp']}")
        sent_count += 1
        
    except Exception as e:
        # Log failed attempt
        log_entry = log_email_attempt(history, company_name, to_email, "failed", str(e))
        print(f"❌ Failed for {to_email}: {e}")
        print(f"   Error logged at {log_entry['timestamp']}")
        fail_count += 1
    
    # Progress update
    remaining = total_emails - index - 1
    print(f"   Progress: {sent_count} sent, {fail_count} failed, {remaining} remaining\n")

# ========== SUMMARY ==========

print("\n" + "=" * 60)
print("📬 FINAL SUMMARY")
print("=" * 60)
print(f"📊 Total emails in list: {total_emails}")
print(f"✅ Successfully sent: {sent_count}")
print(f"❌ Failed to send: {fail_count}")
print(f"⏭️  Skipped (already sent): {skipped_count}")
print(f"📈 Success rate: {(sent_count/(sent_count+fail_count)*100):.1f}%" if (sent_count+fail_count) > 0 else "📈 Success rate: N/A")
print(f"⏰ Session duration: {datetime.now().isoformat()} - {history['session_start']}")
print(f"💾 History saved to: {HISTORY_FILE}")

if fail_count > 0:
    print(f"\n⚠️  {fail_count} emails failed. Check {HISTORY_FILE} for details.")
    print("   You can re-run this script to retry failed emails.")

if sent_count == total_emails:
    print("\n🎉 All emails sent successfully!")
elif sent_count + skipped_count == total_emails:
    print("\n✨ Campaign completed! All emails were already sent.")
else:
    print(f"\n🔄 Campaign incomplete. {total_emails - sent_count} emails remaining.")
    print("   Re-run the script to continue from where it left off.")