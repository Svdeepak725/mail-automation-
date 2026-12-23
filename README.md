# Excel Mail Sender

A simple Windows desktop app that sends one individual email per address in an Excel `.xlsx` file. It supports a subject, plain-text body, comma-separated CC addresses, and one file attachment (including images). No addresses are shown to other recipients.

## Set up

1. Install Python 3.10 or newer from [python.org](https://www.python.org/downloads/) if needed. Select **Add Python to PATH** during setup.
2. Open PowerShell in this folder and run:

   ```powershell
   py -m pip install -r requirements.txt
   py mail_merge_sender.py
   ```

3. Select your workbook, worksheet, and the column with email addresses. The first row must contain headers, for example `Email`.
4. Enter your SMTP details, sender address, subject, message and optional CC/attachment. Review the recipients, then click **Send emails**.

## SMTP examples

| Provider | Server | Port |
|---|---|---:|
| Gmail | `smtp.gmail.com` | `587` |
| Outlook / Microsoft 365 | `smtp.office365.com` | `587` |

For Gmail, create and use a Google **App Password**; your normal account password will usually not work. For Microsoft 365, use an app password or SMTP credentials permitted by your organisation.

Each run creates an `email_send_log_YYYYMMDD_HHMMSS.csv` file in this folder. It records sent and failed addresses.

Use this only for recipients who have consented to receive the message, and respect your provider's daily sending limits.
