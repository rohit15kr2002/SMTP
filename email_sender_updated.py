import pandas as pd
import smtplib
import time
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders
import os

def send_emails_from_excel(excel_file, sender_email, sender_password, email_subject, email_body_file, attachments=None):
    """
    Send emails to recipients listed in Excel file.
    Subject is specified in code, body is read from a text file.
    
    Excel file should have column: 'email'
    
    Args:
        excel_file: Path to Excel file with email addresses
        sender_email: Your Gmail address
        sender_password: Your Gmail app password (not regular password)
        email_subject: Subject line for all emails
        email_body_file: Path to text file containing email body
        attachments: List of file paths to attach (optional)
    """
    
    # Read email body from file
    try:
        with open(email_body_file, 'r', encoding='utf-8') as f:
            email_body = f.read()
        print(f"Email body loaded from: {email_body_file}\n")
    except Exception as e:
        print(f"Error reading email body file: {e}")
        return
    
    # Read Excel file
    try:
        df = pd.read_excel(excel_file)
    except Exception as e:
        print(f"Error reading Excel file: {e}")
        return
    
    # Verify required column exists
    if 'email' not in df.columns:
        print(f"Error: Excel file must have 'email' column")
        return
    
    # Validate attachments exist
    if attachments:
        print("Checking attachments:")
        for attachment_path in attachments:
            if os.path.exists(attachment_path):
                print(f"  ✓ Found: {attachment_path}")
            else:
                print(f"  ✗ NOT FOUND: {attachment_path}")
        print()
    
    # Set up SMTP server
    smtp_server = "smtp.gmail.com"
    smtp_port = 587
    
    try:
        # Connect to Gmail
        server = smtplib.SMTP(smtp_server, smtp_port)
        server.starttls()
        server.login(sender_email, sender_password)
        print("Successfully logged in to Gmail\n")
        
        # Send emails
        success_count = 0
        fail_count = 0
        
        for index, row in df.iterrows():
            try:
                # Create message
                msg = MIMEMultipart()
                msg['From'] = sender_email
                msg['To'] = row['email']
                msg['Subject'] = email_subject
                
                # Add body
                msg.attach(MIMEText(email_body, 'plain'))
                
                # Add attachments if specified
                if attachments:
                    for attachment_path in attachments:
                        if os.path.exists(attachment_path):
                            try:
                                with open(attachment_path, 'rb') as attachment_file:
                                    part = MIMEBase('application', 'octet-stream')
                                    part.set_payload(attachment_file.read())
                                    encoders.encode_base64(part)
                                    filename = os.path.basename(attachment_path)
                                    part.add_header(
                                        'Content-Disposition',
                                        f'attachment; filename="{filename}"'
                                    )
                                    msg.attach(part)
                                    print(f"  → Attached: {filename}")
                            except Exception as e:
                                print(f"  ✗ Failed to attach {attachment_path}: {e}")
                        else:
                            print(f"  ✗ Attachment not found: {attachment_path}")
                
                # Send email
                server.send_message(msg)
                print(f"✓ Email {index + 1} sent to {row['email']}")
                success_count += 1
                
                # Wait 5 seconds before sending next email
                if index < len(df) - 1:  # Don't wait after last email
                    print("  Waiting 5 seconds...")
                    time.sleep(5)
                
            except Exception as e:
                print(f"✗ Failed to send email {index + 1} to {row['email']}: {e}")
                fail_count += 1
        
        # Close connection
        server.quit()
        
        # Print summary
        print(f"\n{'='*50}")
        print(f"Summary:")
        print(f"  Total emails: {len(df)}")
        print(f"  Successfully sent: {success_count}")
        print(f"  Failed: {fail_count}")
        print(f"{'='*50}")
        
    except Exception as e:
        print(f"Error connecting to Gmail: {e}")
        print("\nTroubleshooting tips:")
        print("1. Make sure you're using an App Password, not your regular Gmail password")
        print("2. Enable 2-factor authentication on your Google account")
        print("3. Generate an App Password at: https://myaccount.google.com/apppasswords")


if __name__ == "__main__":
    # Configuration
    # IMPORTANT: Use raw strings (r"...") for Windows file paths to avoid escape sequence issues
    EXCEL_FILE = r"E:\Brave Downloads\emails.xlsx"  # Excel file with 'email' column only
    SENDER_EMAIL = "rohit15kr2002@gmail.com"
    SENDER_PASSWORD = "rkzd vqza hwzk kokv"
    
    # Email content
    EMAIL_SUBJECT = "Application for Backend Software Engineer | C++ & Low-Latency Systems"
    EMAIL_BODY_FILE = "email_body.txt"  # Text file in the same folder as this script
    
    # Optional attachments (list of file paths)
    # IMPORTANT: Use raw strings (r"...") or double backslashes for Windows paths
    attachments = [
        r"D:\rohit\Rohit_Kumar_Resume.pdf"
        # Alternative syntax: "D:\\rohit\\Rohit_Kumar_Resume.pdf"
        # Add more files: r"C:\path\to\file2.docx",
    ]
    
    # Get the directory where this script is located
    script_dir = os.path.dirname(os.path.abspath(__file__))
    email_body_path = os.path.join(script_dir, EMAIL_BODY_FILE)
    
    # Display configuration
    print("Gmail Automation Script")
    print("=" * 50)
    print(f"Excel file: {EXCEL_FILE}")
    print(f"Sender: {SENDER_EMAIL}")
    print(f"Subject: {EMAIL_SUBJECT}")
    print(f"Body file: {email_body_path}")
    print(f"Attachments: {len(attachments) if attachments else 0}")
    print(f"Delay between emails: 5 seconds")
    print("=" * 50)
    print()
    
    send_emails_from_excel(
        EXCEL_FILE, 
        SENDER_EMAIL, 
        SENDER_PASSWORD, 
        EMAIL_SUBJECT, 
        email_body_path, 
        attachments if attachments else None
    )
