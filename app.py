import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

smtp_server = "intsmtp.firstsource.com"
smtp_port = 25

sender_email = "Vishwajeet.Jagtap1@firstsource.com"
receiver_email = "Vishwajeet.Jagtap1@firstsource.com"

message = MIMEMultipart()
message["From"] = sender_email
message["To"] = receiver_email
message["Subject"] = "Test Email"

body = "This is a test email sent using internal SMTP server."
message.attach(MIMEText(body, "plain"))

with smtplib.SMTP(smtp_server, smtp_port) as server:
    server.sendmail(sender_email, receiver_email, message.as_string())

print("Email sent successfully")