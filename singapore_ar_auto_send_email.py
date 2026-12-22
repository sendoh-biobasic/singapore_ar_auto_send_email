import os
import re
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from collections import defaultdict
import openpyxl

EMAIL_REGEX = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")

EMAIL_SUBJECT = "Reminder: Overdue Balance"

EMAIL_BODY_TEMPLATE = (
    "Dear {customer_name},\n\n"
    "I’m following up on the attached AR aging report showing an overdue balance of {amount}.\n"
    "Could you please arrange payment at your earliest convenience, or share the expected payment date if it’s already in queue?\n"
    "If there are any discrepancies, missing documents, or another contact who handles AP, please let me know so we can resolve this quickly.\n"
    "We appreciate your business always.\n\n"
    "Bio Basic Asia Pacific"
)


def extract_emails_from_text(text):
    """Extract all valid email addresses from a cell value and join with '; ' for Outlook."""
    if not text:
        return ""
    found = EMAIL_REGEX.findall(str(text))
    # Preserve order while deduplicating
    seen = set()
    unique = []
    for e in found:
        low = e.lower()
        if low not in seen:
            seen.add(low)
            unique.append(e)
    return "; ".join(unique)


def normalize_bbap(code):
    """Normalize BBAP code for reliable matching (strip spaces, uppercase)."""
    if code is None:
        return ""
    return str(code).strip().upper()


def parse_bbap_and_currency_from_filename(filename):
    """
    Parse AR_Report_BBAP-530_SGD.xlsx -> ('BBAP-530', 'SGD')
    """
    base = os.path.splitext(os.path.basename(filename))[0]
    m = re.match(r"^AR_Report_(.+?)_(USD|SGD|[A-Z]{3})$", base, re.IGNORECASE)
    if m:
        return m.group(1).strip().upper(), m.group(2).strip().upper()
    return "", ""


class AREmailSenderApp:
    def __init__(self, root):
        self.root = root
        self.root.title("AR Reminder Email Sender (Outlook)")
        self.root.geometry("760x560")
        self.root.resizable(False, False)

        self.reports_dir = tk.StringVar()
        self.db_path = tk.StringVar()
        self.ar_v2_path = tk.StringVar()
        self.mode_var = tk.StringVar(value="draft")  # 'draft' or 'send'

        self._build_ui()

    def _build_ui(self):
        pad = {"padx": 12, "pady": 4}
        main_frame = ttk.Frame(self.root, padding=12)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 1. Generated AR Excel Folder
        ttk.Label(main_frame, text="1. Generated AR Reports Folder (containing AR_Report_BBAP-XXX_CUR.xlsx):").grid(
            row=0, column=0, sticky="w", **pad
        )
        ttk.Entry(main_frame, textvariable=self.reports_dir, width=68).grid(row=1, column=0, padx=(12, 5))
        ttk.Button(main_frame, text="Browse...", command=self.select_reports_dir).grid(row=1, column=1, padx=(0, 12))

        # 2. BBAP Database Excel
        ttk.Label(main_frame, text="2. BBAP Database Excel (matches Col A BBAP across all sheets -> Col E Email):").grid(
            row=2, column=0, sticky="w", **pad
        )
        ttk.Entry(main_frame, textvariable=self.db_path, width=68).grid(row=3, column=0, padx=(12, 5))
        ttk.Button(main_frame, text="Browse...", command=self.select_db).grid(row=3, column=1, padx=(0, 12))

        # 3. Outstanding AR Invoice v2 Excel (Optional fallback/verification for Amount L, Currency I, PO# C)
        ttk.Label(main_frame, text="3. Outstanding AR Invoice v2.xlsx (optional: uses Col A BBAP, Col C PO#, Col I Currency, Col L Amount):").grid(
            row=4, column=0, sticky="w", **pad
        )
        ttk.Entry(main_frame, textvariable=self.ar_v2_path, width=68).grid(row=5, column=0, padx=(12, 5))
        ttk.Button(main_frame, text="Browse...", command=self.select_ar_v2).grid(row=5, column=1, padx=(0, 12))

        # 4. Mode selection
        mode_frame = ttk.LabelFrame(main_frame, text="Outlook Action Mode", padding=8)
        mode_frame.grid(row=6, column=0, columnspan=2, sticky="ew", padx=12, pady=10)
        ttk.Radiobutton(
            mode_frame,
            text="Save as Drafts (Silent, no popup window — Recommended)",
            variable=self.mode_var,
            value="draft",
        ).pack(side=tk.LEFT, padx=10)
        ttk.Radiobutton(
            mode_frame,
            text="Send Directly",
            variable=self.mode_var,
            value="send",
        ).pack(side=tk.LEFT, padx=20)

        # 5. Action button
        btn_frame = ttk.Frame(main_frame)
        btn_frame.grid(row=7, column=0, columnspan=2, pady=6, sticky="e", padx=12)
        self.run_btn = ttk.Button(btn_frame, text="Process & Create Emails", command=self.start_thread, width=28)
        self.run_btn.pack()

        # 6. Log Panel
        log_frame = ttk.LabelFrame(main_frame, text="Execution Log", padding=6)
        log_frame.grid(row=8, column=0, columnspan=2, sticky="nsew", padx=12, pady=(6, 4))
        self.log_text = scrolledtext.ScrolledText(log_frame, height=12, width=85, state=tk.DISABLED, font=("Consolas", 9))
        self.log_text.pack(fill=tk.BOTH, expand=True)

        self.status_var = tk.StringVar(value="Ready.")
        ttk.Label(main_frame, textvariable=self.status_var, foreground="#1f4e78").grid(
            row=9, column=0, columnspan=2, sticky="w", padx=12, pady=(2, 0)
        )

    def log(self, msg):
        self.root.after(0, self._append_log, msg)

    def _append_log(self, msg):
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, msg + "\n")
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)

    def set_status(self, msg):
        self.root.after(0, self.status_var.set, msg)

    def select_reports_dir(self):
        folder = filedialog.askdirectory(title="Select Generated AR Reports Folder")
        if folder:
            self.reports_dir.set(folder)

    def select_db(self):
        path = filedialog.askopenfilename(
            title="Select BBAP Database Excel", filetypes=[("Excel Files", "*.xlsx *.xlsm")]
        )
        if path:
            self.db_path.set(path)

    def select_ar_v2(self):
        path = filedialog.askopenfilename(
            title="Select Outstanding AR Invoice v2 Excel", filetypes=[("Excel Files", "*.xlsx *.xlsm")]
        )
        if path:
            self.ar_v2_path.set(path)

    def load_bbap_emails(self, db_file):
        """Scan every sheet of BBAP database: Col A -> BBAP code, Col E -> Email."""
        wb = openpyxl.load_workbook(db_file, data_only=True, read_only=True)
        email_map = {}
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            count_in_sheet = 0
            for row in ws.iter_rows(min_row=1, max_col=5, values_only=True):
                if not row or row[0] is None:
                    continue
                bbap = normalize_bbap(row[0])
                if not bbap.startswith("BBAP"):
                    continue
                email_raw = row[4] if len(row) >= 5 else ""
                cleaned_emails = extract_emails_from_text(email_raw)
                if cleaned_emails:
                    # Prefer first non-empty match across sheets
                    if bbap not in email_map:
                        email_map[bbap] = cleaned_emails
                        count_in_sheet += 1
            self.log(f"[DB] Sheet '{sheet_name}': loaded {count_in_sheet} new BBAP email mappings.")
        wb.close()
        return email_map

    def load_ar_v2_summary(self, ar_file):
        """
        Read Outstanding AR Invoice v2.xlsx (first sheet):
        Col A (idx 0): Debtor Code (BBAP-XXX)
        Col C (idx 2): PO#
        Col D (idx 3): Company Name
        Col I (idx 8): Currency Code
        Col L (idx 11): Amount
        """
        summary = {}
        if not ar_file or not os.path.exists(ar_file):
            return summary

        wb = openpyxl.load_workbook(ar_file, data_only=True, read_only=True)
        ws = wb[wb.sheetnames[0]]
        grouped_amount = defaultdict(float)
        grouped_company = {}
        grouped_currency = {}
        grouped_pos = defaultdict(list)

        for row in ws.iter_rows(min_row=2, max_col=12, values_only=True):
            if not row or row[0] is None:
                continue
            bbap = normalize_bbap(row[0])
            if not bbap.startswith("BBAP"):
                continue
            po = str(row[2]).strip() if len(row) > 2 and row[2] is not None else ""
            company = str(row[3]).strip() if len(row) > 3 and row[3] is not None else ""
            currency = str(row[8]).strip().upper() if len(row) > 8 and row[8] is not None else ""
            amount = row[11] if len(row) > 11 and row[11] is not None else 0

            try:
                grouped_amount[bbap] += float(amount)
            except (TypeError, ValueError):
                pass
            if company and bbap not in grouped_company:
                grouped_company[bbap] = company
            if currency and bbap not in grouped_currency:
                grouped_currency[bbap] = currency
            if po and po not in grouped_pos[bbap]:
                grouped_pos[bbap].append(po)

        wb.close()

        for bbap, amt in grouped_amount.items():
            summary[bbap] = {
                "amount": amt,
                "company": grouped_company.get(bbap, bbap),
                "currency": grouped_currency.get(bbap, ""),
                "pos": grouped_pos.get(bbap, []),
            }
        self.log(f"[AR v2] Loaded summary for {len(summary)} BBAP accounts from '{ws.title}'.")
        return summary

    def read_report_metadata(self, xlsx_path):
        """Read Company Name (Col D, row 10+) and Total Outstanding (Col J) from a generated AR Excel file."""
        company_name = ""
        total_amount = 0.0
        wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
        if "DETAILS" in wb.sheetnames:
            ws = wb["DETAILS"]
            for r_idx, row in enumerate(ws.iter_rows(min_row=10, max_col=10, values_only=True), start=10):
                if not row or all(v is None for v in row):
                    break
                # Stop at footer text
                first_val = str(row[0] or "").strip().upper()
                if first_val.startswith("THIS STATEMENT") or first_val.startswith("PAYMENT"):
                    break
                if not company_name and len(row) >= 4 and row[3]:
                    company_name = str(row[3]).strip()
                if len(row) >= 10 and row[9] is not None:
                    try:
                        total_amount += float(row[9])
                    except (TypeError, ValueError):
                        pass
        wb.close()
        return company_name, total_amount

    def start_thread(self):
        folder = self.reports_dir.get().strip()
        db_file = self.db_path.get().strip()
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning("Missing Folder", "Please select a valid folder containing the generated AR Excel files.")
            return
        if not db_file or not os.path.exists(db_file):
            messagebox.showwarning("Missing Database", "Please select a valid BBAP Database Excel file.")
            return

        self.run_btn.config(state=tk.DISABLED)
        threading.Thread(target=self._run_worker, daemon=True).start()

    def _run_worker(self):
        folder = self.reports_dir.get().strip()
        db_file = self.db_path.get().strip()
        ar_v2_file = self.ar_v2_path.get().strip()
        mode = self.mode_var.get()

        try:
            self.set_status("Loading BBAP database...")
            email_map = self.load_bbap_emails(db_file)
            ar_v2_summary = self.load_ar_v2_summary(ar_v2_file)

            files = [
                f for f in sorted(os.listdir(folder))
                if f.lower().endswith(".xlsx") and not f.startswith("~$")
            ]
            if not files:
                self.log("[WARN] No .xlsx files found in the selected folder.")
                self.set_status("Done: No files found.")
                return

            # Initialize Outlook COM in this thread
            try:
                import pythoncom  # type: ignore
                import win32com.client  # type: ignore
            except ImportError:
                self.log("[ERROR] pywin32 is not installed. Run: pip install pywin32")
                self.root.after(0, lambda: messagebox.showerror("Missing Dependency", "Please install pywin32:\npip install pywin32"))
                return

            pythoncom.CoInitialize()
            outlook = win32com.client.Dispatch("Outlook.Application")

            ok_count = 0
            skip_count = 0
            err_count = 0

            for idx, fname in enumerate(files, start=1):
                fpath = os.path.join(folder, fname)
                bbap, curr_from_name = parse_bbap_and_currency_from_filename(fname)
                if not bbap:
                    self.log(f"[SKIP] Cannot parse BBAP code from filename: {fname}")
                    skip_count += 1
                    continue

                recipient = email_map.get(bbap, "")
                if not recipient:
                    self.log(f"[SKIP] No email found in BBAP database for {bbap} ({fname})")
                    skip_count += 1
                    continue

                # Prefer AR v2 data if provided; otherwise read directly from the generated Excel
                if bbap in ar_v2_summary:
                    info = ar_v2_summary[bbap]
                    customer_name = info["company"] or bbap
                    currency = info["currency"] or curr_from_name
                    total_amt = info["amount"]
                else:
                    customer_name, total_amt = self.read_report_metadata(fpath)
                    customer_name = customer_name or bbap
                    currency = curr_from_name

                amount_str = f"{currency} {total_amt:,.2f}".strip()
                body = EMAIL_BODY_TEMPLATE.format(customer_name=customer_name, amount=amount_str)

                try:
                    mail = outlook.CreateItem(0)  # olMailItem
                    mail.To = recipient
                    mail.Subject = EMAIL_SUBJECT
                    mail.Body = body
                    mail.Attachments.Add(os.path.abspath(fpath))

                    if mode == "send":
                        mail.Send()
                        action_label = "SENT"
                    else:
                        mail.Save()
                        action_label = "DRAFT"

                    ok_count += 1
                    self.log(f"[{action_label}] {bbap} | {customer_name} | {amount_str} -> {recipient}")
                except Exception as mail_err:
                    err_count += 1
                    self.log(f"[ERROR] {bbap} ({fname}): {mail_err}")

                self.set_status(f"Processing {idx}/{len(files)}: {bbap}...")

            pythoncom.CoUninitialize()
            summary = f"Finished! {ok_count} succeeded ({mode.upper()}), {skip_count} skipped, {err_count} errors."
            self.set_status(summary)
            self.log("\n=== " + summary + " ===")
            self.root.after(0, lambda: messagebox.showinfo("Complete", summary))

        except Exception as e:
            self.log(f"[FATAL ERROR] {e}")
            self.set_status("Error occurred.")
            self.root.after(0, lambda: messagebox.showerror("Error", f"An error occurred:\n{e}"))
        finally:
            self.root.after(0, lambda: self.run_btn.config(state=tk.NORMAL))


if __name__ == "__main__":
    root = tk.Tk()
    app = AREmailSenderApp(root)
    root.mainloop()