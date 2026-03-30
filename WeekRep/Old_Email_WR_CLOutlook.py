def send_email(attachment_path, to_emails, cc_emails):
    outlook = win32.Dispatch('Outlook.Application')
    mail = outlook.CreateItem(0)  # olMailItem

    subject = "Weekly Report: " + os.path.basename(attachment_path)
    body = f"Please find the Attached Weekly Report with Filename {os.path.basename(attachment_path)}"

    mail.Subject = subject
    mail.Body = body

    # Clear any existing recipients (usually none)
    mail.Recipients.Clear()

    # Add To recipients
    for recipient in to_emails.split(';'):
        recipient = recipient.strip()
        if recipient:
            mail.Recipients.Add(recipient)

    # Add CC recipients
    if cc_emails and cc_emails.strip():
        for recipient in cc_emails.split(';'):
            recipient = recipient.strip()
            if recipient:
                r = mail.Recipients.Add(recipient)
                r.Type = 2  # 2 = CC

    # Important: resolve all recipients
    if not mail.Recipients.ResolveAll():
        print("❌ One or more recipient names could not be resolved.")
        return False

    if not os.path.isfile(attachment_path):
        print(f"Attachment not found: {attachment_path}")
        return False

    mail.Attachments.Add(attachment_path)

    try:
        mail.Display()
        print(f"✅ Sent email to: {to_emails} with attachment: {os.path.basename(attachment_path)}")
        return True
    except Exception as e:
        print(f"❌ Failed to send email to {to_emails}: {e}")
        return False
