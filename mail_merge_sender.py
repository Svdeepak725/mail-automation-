"""A local Excel mail-merge sender for Windows.

Recipient data never leaves this computer except through the SMTP provider you
configure. Use an app password when your provider supports multi-factor auth.
"""

from __future__ import annotations

import csv
import mimetypes
import re
import smtplib
import ssl
import threading
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path
from tkinter import END, BOTH, LEFT, RIGHT, X, Y, Button, Entry, Frame, Label, StringVar, Text, Tk, filedialog, messagebox
from tkinter import ttk

from openpyxl import load_workbook


EMAIL_RE = re.compile(r"^[^\s@]+@[^\s@]+\.[^\s@]+$")


class MailMergeApp:
    def __init__(self, root: Tk) -> None:
        self.root = root
        self.root.title("Excel Mail Sender")
        self.root.geometry("900x760")
        self.root.minsize(760, 620)
        self.excel_path = StringVar()
        self.sheet_name = StringVar()
        self.email_column = StringVar()
        self.attachment_path = StringVar()
        self.smtp_host = StringVar(value="smtp.gmail.com")
        self.smtp_port = StringVar(value="587")
        self.sender = StringVar()
        self.password = StringVar()
        self.cc = StringVar()
        self.subject = StringVar()
        self.headers: list[str] = []
        self.recipients: list[str] = []
        self._build()

    def _build(self) -> None:
        outer = Frame(self.root, padx=14, pady=12)
        outer.pack(fill=BOTH, expand=True)

        Label(outer, text="Excel file (.xlsx)").grid(row=0, column=0, sticky="w")
        Entry(outer, textvariable=self.excel_path, width=74).grid(row=1, column=0, columnspan=3, sticky="ew", pady=(0, 6))
        Button(outer, text="Choose Excel…", command=self.choose_excel).grid(row=1, column=3, padx=(8, 0), sticky="ew")

        Label(outer, text="Worksheet").grid(row=2, column=0, sticky="w")
        self.sheet_combo = ttk.Combobox(outer, textvariable=self.sheet_name, state="readonly", width=28)
        self.sheet_combo.grid(row=3, column=0, sticky="ew", pady=(0, 10))
        self.sheet_combo.bind("<<ComboboxSelected>>", lambda _: self.load_columns())
        Label(outer, text="Email column").grid(row=2, column=1, padx=(12, 0), sticky="w")
        self.column_combo = ttk.Combobox(outer, textvariable=self.email_column, state="readonly", width=28)
        self.column_combo.grid(row=3, column=1, sticky="ew", padx=(12, 0), pady=(0, 10))
        Button(outer, text="Load recipients", command=self.load_recipients).grid(row=3, column=2, padx=(12, 0), sticky="ew")

        Label(outer, text="SMTP server").grid(row=4, column=0, sticky="w")
        Entry(outer, textvariable=self.smtp_host).grid(row=5, column=0, sticky="ew")
        Label(outer, text="Port").grid(row=4, column=1, padx=(12, 0), sticky="w")
        Entry(outer, textvariable=self.smtp_port).grid(row=5, column=1, sticky="ew", padx=(12, 0))
        Label(outer, text="Sender email").grid(row=6, column=0, sticky="w", pady=(8, 0))
        Entry(outer, textvariable=self.sender).grid(row=7, column=0, columnspan=2, sticky="ew")
        Label(outer, text="App password / SMTP password").grid(row=6, column=2, padx=(12, 0), sticky="w", pady=(8, 0))
        Entry(outer, textvariable=self.password, show="•").grid(row=7, column=2, columnspan=2, sticky="ew", padx=(12, 0))

        Label(outer, text="CC (comma-separated, optional)").grid(row=8, column=0, columnspan=2, sticky="w", pady=(10, 0))
        Entry(outer, textvariable=self.cc).grid(row=9, column=0, columnspan=2, sticky="ew")
        Label(outer, text="Subject").grid(row=8, column=2, columnspan=2, padx=(12, 0), sticky="w", pady=(10, 0))
        Entry(outer, textvariable=self.subject).grid(row=9, column=2, columnspan=2, sticky="ew", padx=(12, 0))

        Label(outer, text="Email body (plain text)").grid(row=10, column=0, columnspan=4, sticky="w", pady=(12, 0))
        self.body = Text(outer, height=11, wrap="word")
        self.body.grid(row=11, column=0, columnspan=4, sticky="nsew")

        Label(outer, text="Attachment (image or any file, optional)").grid(row=12, column=0, sticky="w", pady=(10, 0))
        Entry(outer, textvariable=self.attachment_path, width=70).grid(row=13, column=0, columnspan=3, sticky="ew")
        Button(outer, text="Choose file…", command=self.choose_attachment).grid(row=13, column=3, padx=(8, 0), sticky="ew")

        self.status = Label(outer, text="Choose an Excel file to begin.", anchor="w")
        self.status.grid(row=14, column=0, columnspan=4, sticky="ew", pady=(12, 6))
        buttons = Frame(outer)
        buttons.grid(row=15, column=0, columnspan=4, sticky="ew")
        Button(buttons, text="Preview recipients", command=self.preview).pack(side=LEFT)
        self.send_button = Button(buttons, text="Send emails", command=self.confirm_send)
        self.send_button.pack(side=RIGHT)

        for col in range(4):
            outer.columnconfigure(col, weight=1 if col < 3 else 0)
        outer.rowconfigure(11, weight=1)

    def choose_excel(self) -> None:
        path = filedialog.askopenfilename(filetypes=[("Excel workbooks", "*.xlsx")])
        if not path:
            return
        self.excel_path.set(path)
        try:
            workbook = load_workbook(path, read_only=True, data_only=True)
            self.sheet_combo["values"] = workbook.sheetnames
            self.sheet_name.set(workbook.sheetnames[0])
            workbook.close()
            self.load_columns()
        except Exception as exc:
            messagebox.showerror("Could not open Excel file", str(exc))

    def load_columns(self) -> None:
        try:
            workbook = load_workbook(self.excel_path.get(), read_only=True, data_only=True)
            sheet = workbook[self.sheet_name.get()]
            first_row = next(sheet.iter_rows(values_only=True))
            self.headers = [str(item).strip() if item is not None else "" for item in first_row]
            self.column_combo["values"] = self.headers
            matches = [name for name in self.headers if "mail" in name.lower() or "email" in name.lower()]
            self.email_column.set(matches[0] if matches else self.headers[0])
            workbook.close()
        except Exception as exc:
            messagebox.showerror("Could not read headers", str(exc))

    def load_recipients(self) -> bool:
        if not self.excel_path.get() or not self.email_column.get():
            messagebox.showwarning("Missing selection", "Choose an Excel file and email column first.")
            return False
        try:
            column_index = self.headers.index(self.email_column.get())
            workbook = load_workbook(self.excel_path.get(), read_only=True, data_only=True)
            sheet = workbook[self.sheet_name.get()]
            raw = [row[column_index] for row in sheet.iter_rows(min_row=2, values_only=True) if len(row) > column_index]
            workbook.close()
            # Preserve file order, ignore blank/invalid values and duplicate addresses.
            seen: set[str] = set()
            self.recipients = []
            for value in raw:
                address = str(value).strip() if value else ""
                key = address.lower()
                if EMAIL_RE.match(address) and key not in seen:
                    self.recipients.append(address)
                    seen.add(key)
            self.status.config(text=f"Loaded {len(self.recipients)} valid unique recipients.")
            return bool(self.recipients)
        except Exception as exc:
            messagebox.showerror("Could not load recipients", str(exc))
            return False

    def preview(self) -> None:
        if self.load_recipients():
            sample = "\n".join(self.recipients[:15])
            more = "" if len(self.recipients) <= 15 else f"\n… plus {len(self.recipients) - 15} more"
            messagebox.showinfo("Recipient preview", f"{len(self.recipients)} recipients will receive one individual email each:\n\n{sample}{more}")

    def choose_attachment(self) -> None:
        path = filedialog.askopenfilename(title="Choose attachment")
        if path:
            self.attachment_path.set(path)

    def confirm_send(self) -> None:
        if not self.load_recipients():
            return
        required = [self.smtp_host.get().strip(), self.smtp_port.get().strip(), self.sender.get().strip(), self.password.get(), self.subject.get().strip(), self.body.get("1.0", END).strip()]
        if not all(required):
            messagebox.showwarning("Missing information", "Complete SMTP settings, subject, and message body before sending.")
            return
        attachment = self.attachment_path.get().strip()
        if attachment and not Path(attachment).is_file():
            messagebox.showwarning("Attachment not found", "Choose a valid attachment file.")
            return
        if not messagebox.askyesno("Confirm send", f"Send {len(self.recipients)} individual emails from {self.sender.get()}?\n\nThis cannot be undone."):
            return
        self.send_button.config(state="disabled")
        threading.Thread(target=self.send_all, daemon=True).start()

    def make_message(self, recipient: str, cc_list: list[str]) -> EmailMessage:
        msg = EmailMessage()
        msg["From"] = self.sender.get().strip()
        msg["To"] = recipient
        if cc_list:
            msg["Cc"] = ", ".join(cc_list)
        msg["Subject"] = self.subject.get().strip()
        msg.set_content(self.body.get("1.0", END).strip())
        attachment = self.attachment_path.get().strip()
        if attachment:
            path = Path(attachment)
            mime_type, _ = mimetypes.guess_type(path.name)
            maintype, subtype = (mime_type or "application/octet-stream").split("/", 1)
            msg.add_attachment(path.read_bytes(), maintype=maintype, subtype=subtype, filename=path.name)
        return msg

    def send_all(self) -> None:
        cc_list = [item.strip() for item in self.cc.get().split(",") if item.strip() and EMAIL_RE.match(item.strip())]
        logs: list[tuple[str, str, str]] = []
        try:
            context = ssl.create_default_context()
            with smtplib.SMTP(self.smtp_host.get().strip(), int(self.smtp_port.get().strip()), timeout=30) as smtp:
                smtp.starttls(context=context)
                smtp.login(self.sender.get().strip(), self.password.get())
                total = len(self.recipients)
                for index, recipient in enumerate(self.recipients, start=1):
                    try:
                        smtp.send_message(self.make_message(recipient, cc_list))
                        logs.append((recipient, "Sent", ""))
                    except Exception as exc:
                        logs.append((recipient, "Failed", str(exc)))
                    self.root.after(0, lambda i=index, t=total: self.status.config(text=f"Sending {i}/{t}…"))
        except Exception as exc:
            logs.extend((recipient, "Not sent", f"SMTP connection error: {exc}") for recipient in self.recipients[len(logs):])
        log_path = Path.cwd() / f"email_send_log_{datetime.now():%Y%m%d_%H%M%S}.csv"
        with log_path.open("w", newline="", encoding="utf-8-sig") as file:
            writer = csv.writer(file)
            writer.writerow(["Email", "Status", "Details"])
            writer.writerows(logs)
        sent = sum(status == "Sent" for _, status, _ in logs)
        self.root.after(0, lambda: self.finish(sent, len(logs), log_path))

    def finish(self, sent: int, total: int, log_path: Path) -> None:
        self.send_button.config(state="normal")
        self.status.config(text=f"Finished: {sent}/{total} sent. Log: {log_path.name}")
        messagebox.showinfo("Sending complete", f"Sent {sent} of {total} emails.\n\nA delivery log was saved to:\n{log_path}")


if __name__ == "__main__":
    root = Tk()
    MailMergeApp(root)
    root.mainloop()
