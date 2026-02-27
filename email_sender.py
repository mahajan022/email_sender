import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext, filedialog
import win32com.client
import pythoncom
import pandas as pd
import openpyxl
from datetime import datetime, timedelta
import os
import re
import threading
import time
import gc
import subprocess


# -----------------------------
# TABLE EDITOR
# -----------------------------
class TableEditor:
    def __init__(self, parent, table_data, on_delete, on_move_up, on_move_down):
        self.frame = tk.Frame(parent, bg='white', relief='solid', borderwidth=1)
        self.table_data = table_data
        self.on_delete = on_delete
        self.on_move_up = on_move_up
        self.on_move_down = on_move_down
        self.entries = []
        self.create_ui()

    def create_ui(self):
        # Header with controls
        header = tk.Frame(self.frame, bg='#e8f4f8', pady=5)
        header.pack(fill='x')

        tk.Label(
            header, text=self.table_data['title'], font=('Arial', 11, 'bold'),
            bg='#e8f4f8', fg='#2d5f5d'
        ).pack(side='left', padx=10)

        btn_frame = tk.Frame(header, bg='#e8f4f8')
        btn_frame.pack(side='right', padx=5)

        tk.Button(btn_frame, text="↑", command=self.on_move_up,
                  font=('Arial', 10, 'bold'), width=2, bg='#3498db', fg='white').pack(side='left', padx=2)
        tk.Button(btn_frame, text="↓", command=self.on_move_down,
                  font=('Arial', 10, 'bold'), width=2, bg='#3498db', fg='white').pack(side='left', padx=2)
        tk.Button(btn_frame, text="📋", command=self.paste_column,
                  font=('Arial', 10, 'bold'), width=2, bg='#9b59b6', fg='white',
                  cursor='hand2').pack(side='left', padx=2)
        tk.Button(btn_frame, text="✎", command=self.toggle_edit,
                  font=('Arial', 10, 'bold'), width=2, bg='#f39c12', fg='white').pack(side='left', padx=2)
        tk.Button(btn_frame, text="×", command=self.on_delete,
                  font=('Arial', 10, 'bold'), width=2, bg='#e74c3c', fg='white').pack(side='left', padx=2)

        # Table title editor
        title_frame = tk.Frame(self.frame, bg='white', pady=5)
        title_frame.pack(fill='x', padx=10)

        tk.Label(title_frame, text="Table Title:", font=('Arial', 9),
                 bg='white').pack(side='left')
        self.title_entry = tk.Entry(title_frame, font=('Arial', 9, 'bold'), width=40)
        self.title_entry.insert(0, self.table_data['title'])
        self.title_entry.pack(side='left', padx=5, fill='x', expand=True)

        # Table content
        self.content_frame = tk.Frame(self.frame, bg='white')
        self.content_frame.pack(fill='both', expand=True, padx=10, pady=5)

        self.build_table()

    def paste_column(self):
        """Paste a copied column from Excel directly into the table"""
        try:
            clipboard_data = self.frame.clipboard_get()

            if not clipboard_data.strip():
                messagebox.showwarning(
                    "Empty Clipboard",
                    "No data in clipboard!\n\nCopy a column from Excel first (Ctrl+C)."
                )
                return

            lines = clipboard_data.strip().split('\n')
            values = [line.strip() for line in lines if line.strip()]

            if not values:
                messagebox.showwarning("No Data", "Could not parse clipboard data!")
                return

            paste_window = tk.Toplevel(self.frame)
            paste_window.title("Paste Column")
            paste_window.geometry("400x200")
            paste_window.configure(bg='white')
            paste_window.transient(self.frame)
            paste_window.grab_set()

            tk.Label(paste_window, text=f"📋 Found {len(values)} values to paste",
                     font=('Arial', 11, 'bold'), bg='white', fg='#27ae60').pack(pady=10)

            tk.Label(paste_window, text="Select column to paste into:",
                     font=('Arial', 10), bg='white').pack(pady=5)

            headers = self.table_data.get('headers', [])
            col_var = tk.StringVar()
            col_dropdown = ttk.Combobox(
                paste_window, textvariable=col_var,
                font=('Arial', 10), width=30, state='readonly'
            )
            col_dropdown['values'] = headers
            if headers:
                col_dropdown.current(0)
            col_dropdown.pack(pady=5)

            def do_paste():
                selected_col = col_var.get()
                if not selected_col:
                    messagebox.showerror("Error", "Please select a column!")
                    return

                col_idx = headers.index(selected_col)
                rows = self.table_data.get('rows', [])

                for i, value in enumerate(values):
                    if i < len(rows):
                        if col_idx < len(rows[i]):
                            rows[i][col_idx] = value
                        else:
                            while len(rows[i]) <= col_idx:
                                rows[i].append('')
                            rows[i][col_idx] = value
                    else:
                        new_row = [''] * len(headers)
                        new_row[col_idx] = value
                        rows.append(new_row)

                self.table_data['rows'] = rows
                self.build_table()
                paste_window.destroy()

                messagebox.showinfo("✅ Success",
                                    f"Pasted {len(values)} values into column '{selected_col}'!")

            tk.Button(paste_window, text="✅ Paste Column", command=do_paste,
                      font=('Arial', 10, 'bold'), bg='#27ae60', fg='white',
                      padx=20, pady=8).pack(pady=10)

        except Exception as e:
            messagebox.showerror(
                "Error",
                f"Failed to paste:\n\n{str(e)}\n\nMake sure you copied data from Excel!"
            )

    def build_table(self):
        for widget in self.content_frame.winfo_children():
            widget.destroy()
        self.entries = []

        headers = self.table_data.get('headers', [])
        for col, header in enumerate(headers):
            lbl = tk.Label(self.content_frame, text=header, font=('Arial', 9, 'bold'),
                           bg='#3d7f7d', fg='white', relief='solid', borderwidth=1)
            lbl.grid(row=0, column=col, sticky='ew', padx=1, pady=1, ipady=5)

        for row_idx, row in enumerate(self.table_data.get('rows', []), 1):
            row_entries = []
            for col_idx, cell in enumerate(row):
                entry = tk.Entry(self.content_frame, font=('Arial', 9), width=15)
                entry.insert(0, str(cell))
                entry.grid(row=row_idx, column=col_idx, sticky='ew', padx=1, pady=1)
                row_entries.append(entry)
            self.entries.append(row_entries)

        for col in range(len(headers)):
            self.content_frame.columnconfigure(col, weight=1)

        btn_frame = tk.Frame(self.content_frame, bg='white')
        btn_frame.grid(row=len(self.table_data.get('rows', [])) + 1, column=0,
                       columnspan=len(headers), pady=5)

        tk.Button(btn_frame, text="➕ Add Row", command=self.add_row,
                  font=('Arial', 8), bg='#27ae60', fg='white').pack(side='left', padx=3)
        tk.Button(btn_frame, text="➖ Remove Last Row", command=self.remove_row,
                  font=('Arial', 8), bg='#e74c3c', fg='white').pack(side='left', padx=3)

    def add_row(self):
        headers = self.table_data.get('headers', [])
        self.table_data['rows'].append([''] * len(headers))
        self.build_table()

    def remove_row(self):
        if self.table_data.get('rows'):
            self.table_data['rows'].pop()
            self.build_table()

    def toggle_edit(self):
        messagebox.showinfo(
            "Edit Mode",
            "✏️ You can edit any cell directly!\n\n📋 Use the purple button to paste Excel columns!\n\n➕➖ Use buttons to add/remove rows!"
        )

    def get_data(self):
        self.table_data['title'] = self.title_entry.get()
        rows = []
        for row_entries in self.entries:
            rows.append([entry.get() for entry in row_entries])
        self.table_data['rows'] = rows
        return self.table_data


# -----------------------------
# MAIN APP
# -----------------------------
class DynamicEmailBuilder:
    def __init__(self, root):
        self.root = root
        self.root.title("🚀 Dynamic Email Builder - Healthysure (ULTRA FAST)")
        self.root.geometry("1400x900")
        self.root.configure(bg='#5b6ce8')

        self.insurers = {
            'Go Digit': {
                'to': 'digitgmc@godigit.com',
                'cc': 'Nagaraj.Nagashetty@godigit.com; pooja.deshwali@godigit.com; dingalaswami.h@godigit.com',
                'bcc': ''
            },
            'ICICI Lombard': {
                'to': 'quotes@icicilombard.com',
                'cc': 'shubhank.singhai@icicilombard.com',
                'bcc': ''
            },
            'Anurag': {
                'to': 'anurag@bharatsure.com',
                'cc': 'arrov@bharatsure.com',
                'bcc': ''
            },
            'Magma General': {
                'to': 'vijitha.bolar@magmainsurance.com',
                'cc': 'rahul.salodkar@magmainsurance.com',
                'bcc': ''
            },
            'Care Health': {
                'to': 'quotes@careinsurance.com',
                'cc': 'jha.shiv@careinsurance.com; amit9@careinsurance.com; gaurisha1@careinsurance.com; praful.ghildiyal@careinsurance.com; aman.kalra@careinsurance.com',
                'bcc': ''
            },
            'Tata AIG': {
                'to': 'mihir2.shah@tataaig.com',
                'cc': 'amlanl.chakraborty@tataaig.com',
                'bcc': ''
            },
            'ABHI': {
                'to': 'shubham.dhandharia@adityabirlacapital.com',
                'cc': 'anuj.saboo@adityabirlacapital.com',
                'bcc': ''
            },
            'Manipal Cigna': {
                'to': 'Deepika.Paradkar@manipalcigna.com',
                'cc': 'Ashwin.Wasnikar@manipalcigna.com; sheldon.ferns2@manipalcigna.com',
                'bcc': ''
            },
            'Bajaj General': {
                'to': 'Tapaswini.Panda@BajajGeneral.com',
                'cc': 'Akash.Gupta11@BajajGeneral.com; aditi.chafle@bajajgeneral.com; neha.singh06@bajajgeneral.com; keshav.gupta@bajajgeneral.com; ruchit.butala@bajajgeneral.com',
                'bcc': ''
            },
            'Niva Bupa Mumbai': {
                'to': 'Renuka.Kulkarni@nivabupa.com',
                'cc': 'ritu.gawade@nivabupa.com',
                'bcc': ''
            },
            'Niva Bupa Bangalore': {
                'to': 'Manikant.Shekhar@nivabupa.com',
                'cc': 'Smitha.Dsouza@nivabupa.com',
                'bcc': ''
            },
        }

        self.tables = []
        self.table_editors = []
        self.excel_file_path = None
        self.attachments = []

        self.create_ui()

    # -----------------------------
    # ✅ SIGNATURE HELPER (SIMPLIFIED FOR NEW OUTLOOK)
    # -----------------------------
    def apply_signature_to_html(self, mail_item, html_content: str, mode: str = "auto") -> str:
        """
        For auto-send: Skip signature to avoid opening Outlook
        For preview: Will get signature when Outlook opens
        """
        # ✅ For auto-send, don't fetch signature - just return content
        # Outlook will add signature automatically when sending
        if mode == "auto":
            return html_content
        
        # ✅ For preview, also just return content
        # Signature will be added when user opens the draft in Outlook
        return html_content

    # -----------------------------
    # FORMAT HELPERS
    # -----------------------------
    def format_date(self, date_value):
        try:
            if pd.isna(date_value):
                return '-'
            if isinstance(date_value, datetime):
                return date_value.strftime('%d-%b-%y')
            if hasattr(date_value, 'to_pydatetime'):
                return date_value.to_pydatetime().strftime('%d-%b-%y')
            if isinstance(date_value, str):
                date_str = date_value.split(' ')[0] if ' ' in date_value else date_value
                if re.match(r'\d{1,2}-[A-Za-z]{3}-\d{2}', date_str):
                    return date_str
                for fmt in ['%Y-%m-%d', '%d/%m/%Y', '%m/%d/%Y', '%Y/%m/%d', '%d-%m-%Y']:
                    try:
                        dt = datetime.strptime(date_str, fmt)
                        return dt.strftime('%d-%b-%y')
                    except ValueError:
                        continue
                return date_value
            if isinstance(date_value, (int, float)):
                try:
                    excel_epoch = datetime(1899, 12, 30)
                    dt = excel_epoch + timedelta(days=float(date_value))
                    return dt.strftime('%d-%b-%y')
                except:
                    return str(date_value)
            return str(date_value)
        except:
            return str(date_value)

    def format_percentage(self, value):
        try:
            if pd.isna(value):
                return '-'
            str_val = str(value)
            if '%' in str_val:
                return str_val
            try:
                num_val = float(value)
            except:
                return str_val
            if abs(num_val) < 10:
                percentage = int(round(num_val * 100))
            else:
                percentage = int(round(num_val))
            return f"{percentage}%"
        except:
            return str(value)

    def format_number(self, value):
        try:
            if pd.isna(value):
                return '-'
            str_val = str(value).replace(',', '').strip()
            if 'not' in str_val.lower() or str_val == '-':
                return str_val
            try:
                num_val = float(str_val)
                if num_val != int(num_val):
                    return f"{num_val:,.2f}"
                return f"{int(num_val):,}"
            except ValueError:
                return str_val
        except:
            return str(value)

    # -----------------------------
    # UI
    # -----------------------------
    def create_ui(self):
        header = tk.Frame(self.root, bg='#5b6ce8', height=80)
        header.pack(fill='x')

        tk.Label(header, text="📧 Dynamic Email Builder ⚡ ULTRA FAST",
                 font=('Arial', 22, 'bold'), bg='#5b6ce8', fg='white').pack(pady=10)

        tk.Label(header, text="Upload Excel → Auto-Fill → Paste Columns → Attach Files → Send INSTANTLY!",
                 font=('Arial', 12), bg='#5b6ce8', fg='white').pack()

        main_container = tk.Frame(self.root, bg='white')
        main_container.pack(fill='both', expand=True, padx=2, pady=2)

        canvas = tk.Canvas(main_container, bg='white')
        scrollbar = ttk.Scrollbar(main_container, orient="vertical", command=canvas.yview)
        self.scrollable_frame = tk.Frame(canvas, bg='white')

        self.scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

        content = tk.Frame(self.scrollable_frame, bg='white', padx=20, pady=15)
        content.pack(fill='both', expand=True)

        excel_frame = tk.LabelFrame(content, text="📂 Excel Auto-Fetch",
                                    font=('Arial', 12, 'bold'), bg='#f0f8ff',
                                    fg='#2d5f5d', padx=15, pady=12)
        excel_frame.pack(fill='x', pady=(0, 15))

        upload_btn_frame = tk.Frame(excel_frame, bg='#f0f8ff')
        upload_btn_frame.pack(fill='x')

        tk.Button(upload_btn_frame, text="📤 Upload Excel (GHI RFQ)",
                  command=self.upload_excel,
                  font=('Arial', 11, 'bold'), bg='#27ae60', fg='white',
                  padx=20, pady=10, cursor='hand2').pack(side='left', padx=5)

        self.excel_status_label = tk.Label(upload_btn_frame, text="No file uploaded",
                                           font=('Arial', 10), bg='#f0f8ff', fg='#888')
        self.excel_status_label.pack(side='left', padx=10)

        tk.Label(excel_frame,
                 text="ℹ️ Upload your Excel file with 'GHI RFQ' sheet to auto-populate Claims & Employee tables",
                 font=('Arial', 9, 'italic'), bg='#f0f8ff', fg='#666').pack(pady=(8, 0))

        attachments_frame = tk.LabelFrame(content, text="📎 File Attachments",
                                          font=('Arial', 12, 'bold'), bg='#fff3cd',
                                          fg='#856404', padx=15, pady=12)
        attachments_frame.pack(fill='x', pady=(0, 15))

        attach_btn_frame = tk.Frame(attachments_frame, bg='#fff3cd')
        attach_btn_frame.pack(fill='x')

        tk.Button(attach_btn_frame, text="📎 Add Attachments",
                  command=self.add_attachments,
                  font=('Arial', 11, 'bold'), bg='#f39c12', fg='white',
                  padx=20, pady=10, cursor='hand2').pack(side='left', padx=5)

        tk.Button(attach_btn_frame, text="🗑️ Clear All Attachments",
                  command=self.clear_attachments,
                  font=('Arial', 11, 'bold'), bg='#e74c3c', fg='white',
                  padx=20, pady=10, cursor='hand2').pack(side='left', padx=5)

        self.attachments_listbox = tk.Listbox(attachments_frame, font=('Arial', 9), height=4, bg='white')
        self.attachments_listbox.pack(fill='x', pady=(10, 0))

        tk.Label(attachments_frame, text="ℹ️ You can attach RFQ documents, policy copies, data sheets, etc.",
                 font=('Arial', 9, 'italic'), bg='#fff3cd', fg='#856404').pack(pady=(5, 0))

        tk.Label(content, text="📧 Email Subject Template:", font=('Arial', 11, 'bold'),
                 bg='white').pack(anchor='w', pady=(5, 3))

        subject_frame = tk.Frame(content, bg='white')
        subject_frame.pack(fill='x', pady=(0, 5))

        tk.Label(subject_frame, text="Healthysure<>", font=('Arial', 10, 'bold'),
                 bg='white', fg='#5b6ce8').pack(side='left')

        tk.Label(subject_frame, text=" {INSURER} ", font=('Arial', 10, 'bold'),
                 bg='#fff3cd', fg='#856404', relief='solid', borderwidth=1, padx=5).pack(side='left', padx=3)

        self.client_type_var = tk.StringVar(value="GHI")
        client_type_dropdown = ttk.Combobox(
            subject_frame, textvariable=self.client_type_var,
            font=('Arial', 10, 'bold'), width=8, state='readonly'
        )
        client_type_dropdown['values'] = ('GHI', 'GMC', 'GPA', 'GTL', 'Retail')
        client_type_dropdown.pack(side='left', padx=3)

        tk.Label(subject_frame, text="Quote Request | ", font=('Arial', 10),
                 bg='white').pack(side='left')

        self.client_name_entry = tk.Entry(subject_frame, font=('Arial', 10, 'bold'), width=30)
        self.client_name_entry.insert(0, "Stellapps")
        self.client_name_entry.pack(side='left', padx=3)

        tk.Label(content,
                 text="ℹ️ Subject auto-generates: Healthysure<> {INSURER} {CLIENT TYPE} Quote Request | {CLIENT NAME}",
                 font=('Arial', 8, 'italic'), bg='white', fg='#888').pack(anchor='w', pady=(0, 10))

        body_frame = tk.LabelFrame(content, text="✍️ Email Body (Write your message here)",
                                  font=('Arial', 11, 'bold'), bg='white', padx=10, pady=10)
        body_frame.pack(fill='both', expand=True, pady=(0, 10))

        self.body_text = scrolledtext.ScrolledText(body_frame, font=('Arial', 10), height=12, wrap='word')
        self.body_text.pack(fill='both', expand=True)

        default_body = """Dear team,

We have a GHI quote request for a client as per the RFQ document attached.

- Brand Name: Stellapps
- Company Legal Name: Stellapps
- Nature of Industry: ITES
- City: Bangalore
- Plan Type: GHI
- Expiry Date: 11th Feb, 26

Previous Year's Policy Details:
- Insurer Name – Niva Bupa
- Broker Name – Plum Benefits

In addition, please find below the Active lives count and Claims Information for your ready reference:"""
        self.body_text.insert('1.0', default_body)

        tables_section = tk.Frame(content, bg='white')
        tables_section.pack(fill='both', expand=True, pady=10)

        tk.Label(tables_section, text="📊 Tables (Add & Edit)",
                 font=('Arial', 11, 'bold'), bg='white', fg='#2d5f5d').pack(anchor='w', pady=5)

        template_frame = tk.Frame(tables_section, bg='white')
        template_frame.pack(fill='x', pady=5)

        tk.Button(template_frame, text="➕ Claims Info Table",
                  command=lambda: self.add_table_template('claims'),
                  font=('Arial', 9, 'bold'), bg='#27ae60', fg='white', padx=10, pady=5).pack(side='left', padx=3)

        tk.Button(template_frame, text="➕ Employee Count Table",
                  command=lambda: self.add_table_template('employee'),
                  font=('Arial', 9, 'bold'), bg='#27ae60', fg='white', padx=10, pady=5).pack(side='left', padx=3)

        tk.Button(template_frame, text="➕ Coverage Requirements Table",
                  command=lambda: self.add_table_template('coverage'),
                  font=('Arial', 9, 'bold'), bg='#27ae60', fg='white', padx=10, pady=5).pack(side='left', padx=3)

        tk.Button(template_frame, text="➕ Documents Table",
                  command=lambda: self.add_table_template('documents'),
                  font=('Arial', 9, 'bold'), bg='#27ae60', fg='white', padx=10, pady=5).pack(side='left', padx=3)

        tk.Button(template_frame, text="➕ Custom Blank Table",
                  command=lambda: self.add_table_template('custom'),
                  font=('Arial', 9, 'bold'), bg='#3498db', fg='white', padx=10, pady=5).pack(side='left', padx=3)

        tk.Button(template_frame, text="📋 NEW TABLE from Clipboard",
                  command=self.paste_table_from_clipboard,
                  font=('Arial', 9, 'bold'), bg='#e74c3c', fg='white', padx=15, pady=5).pack(side='left', padx=3)

        help_frame = tk.Frame(tables_section, bg='#f0f8ff', relief='solid', borderwidth=1)
        help_frame.pack(fill='x', pady=5, padx=2)

        tk.Label(help_frame, text="💡 PRO TIP: Use the purple 📋 button on each table to paste Excel columns directly!",
                 font=('Arial', 9, 'bold'), bg='#f0f8ff', fg='#9b59b6', wraplength=1300).pack(pady=10, padx=10)

        self.tables_container = tk.Frame(tables_section, bg='white')
        self.tables_container.pack(fill='both', expand=True, pady=10)

        closing_frame = tk.LabelFrame(content, text="👋 Email Closing",
                                      font=('Arial', 10, 'bold'), bg='white', padx=10, pady=8)
        closing_frame.pack(fill='x', pady=(10, 10))

        self.closing_text = scrolledtext.ScrolledText(closing_frame, font=('Arial', 10), height=3, wrap='word')
        self.closing_text.pack(fill='x')
        self.closing_text.insert('1.0', "We look forward to receiving the most competitive quote from your end!\n\nWarm Regards,\nHealthysure Team")

        control_frame = tk.Frame(content, bg='white')
        control_frame.pack(fill='x', pady=10)

        self.auto_send_var = tk.BooleanVar(value=False)
        tk.Checkbutton(control_frame, text="✅ Auto-Send (Send directly without opening Outlook)",
                       variable=self.auto_send_var, font=('Arial', 10, 'bold'),
                       bg='white', fg='#27ae60', selectcolor='white').pack(side='left')

        self.send_buttons_frame = tk.Frame(content, bg='white')
        self.send_buttons_frame.pack(fill='x', pady=10)
        self.create_send_buttons()

        self.status_label = tk.Label(content, text="", font=('Arial', 10, 'bold'), bg='white', fg='#28a745')
        self.status_label.pack(pady=5)

    def create_send_buttons(self):
        for widget in self.send_buttons_frame.winfo_children():
            widget.destroy()

        insurer_names = sorted(self.insurers.keys())
        colors = ['#5b6ce8', '#e74c3c', '#27ae60', '#f39c12', '#9b59b6', '#3498db', '#e67e22', '#1abc9c']

        row, col, max_cols = 0, 0, 3
        for idx, insurer in enumerate(insurer_names):
            color = colors[idx % len(colors)]
            btn = tk.Button(
                self.send_buttons_frame,
                text=f"⚡ {insurer}",
                command=lambda ins=insurer: self.send_email(ins),
                font=('Arial', 10, 'bold'),
                bg=color, fg='white',
                padx=10, pady=10,
                cursor='hand2',
                wraplength=200
            )
            btn.grid(row=row, column=col, padx=5, pady=5, sticky='nsew')

            col += 1
            if col >= max_cols:
                col = 0
                row += 1

        preview_btn = tk.Button(
            self.send_buttons_frame,
            text="👁️ Preview Email",
            command=self.preview_email,
            font=('Arial', 10, 'bold'),
            bg='#34495e', fg='white',
            padx=10, pady=10,
            cursor='hand2'
        )
        preview_btn.grid(row=row, column=col, padx=5, pady=5, sticky='nsew')

        for c in range(max_cols):
            self.send_buttons_frame.columnconfigure(c, weight=1, minsize=180)

    # -----------------------------
    # ATTACHMENTS
    # -----------------------------
    def add_attachments(self):
        files = filedialog.askopenfilenames(
            title="Select Files to Attach",
            filetypes=[
                ("All files", "*.*"),
                ("PDF files", "*.pdf"),
                ("Excel files", "*.xlsx *.xls"),
                ("Word files", "*.docx *.doc"),
                ("Images", "*.png *.jpg *.jpeg")
            ]
        )
        if files:
            for file_path in files:
                if file_path not in self.attachments:
                    self.attachments.append(file_path)
                    self.attachments_listbox.insert(tk.END, os.path.basename(file_path))
            messagebox.showinfo("✅ Success", f"Added {len(files)} file(s) to attachments!")

    def clear_attachments(self):
        if self.attachments:
            if messagebox.askyesno("Clear Attachments", "Remove all attachments?"):
                self.attachments.clear()
                self.attachments_listbox.delete(0, tk.END)
                messagebox.showinfo("✅ Cleared", "All attachments removed!")
        else:
            messagebox.showinfo("Info", "No attachments to clear!")

    # -----------------------------
    # TABLE PASTE (NEW TABLE)
    # -----------------------------
    def paste_table_from_clipboard(self):
        try:
            clipboard_data = self.root.clipboard_get()
            if not clipboard_data.strip():
                messagebox.showwarning("Empty Clipboard", "No data found in clipboard!\n\nCopy a table from Excel/Sheets first.")
                return

            lines = clipboard_data.strip().split('\n')
            if len(lines) < 2:
                messagebox.showerror("Invalid Data", "Need at least 2 rows (1 header + 1 data row)")
                return

            delimiter = '\t' if '\t' in lines[0] else ','
            all_rows = []
            for line in lines:
                cells = [cell.strip().strip('"').strip("'") for cell in line.split(delimiter)]
                while cells and not cells[-1]:
                    cells.pop()
                if cells:
                    all_rows.append(cells)

            if len(all_rows) < 2:
                messagebox.showerror("Invalid Data", "Need at least 2 rows (headers + data)")
                return

            headers = all_rows[0]
            rows = all_rows[1:]
            max_cols = len(headers)

            normalized_rows = []
            for row in rows:
                while len(row) < max_cols:
                    row.append('')
                normalized_rows.append(row[:max_cols])

            title_window = tk.Toplevel(self.root)
            title_window.title("New Table Title")
            title_window.geometry("400x150")
            title_window.configure(bg='white')
            title_window.transient(self.root)
            title_window.grab_set()

            tk.Label(title_window, text="Enter Table Title:", font=('Arial', 11, 'bold'), bg='white').pack(pady=10)

            title_entry = tk.Entry(title_window, font=('Arial', 10), width=40)
            title_entry.insert(0, "NEW TABLE")
            title_entry.pack(pady=5)
            title_entry.focus()
            title_entry.select_range(0, 'end')

            def create_table():
                table_title = title_entry.get().strip() or "NEW TABLE"
                table_data = {'title': table_title, 'headers': headers, 'rows': normalized_rows}
                self.add_table(table_data)
                title_window.destroy()
                messagebox.showinfo("✅ Success", f"Table created!\n\n• Columns: {len(headers)}\n• Rows: {len(normalized_rows)}")

            tk.Button(title_window, text="✅ Create Table", command=create_table,
                      font=('Arial', 10, 'bold'), bg='#27ae60', fg='white',
                      padx=20, pady=8).pack(pady=10)

            title_entry.bind('<Return>', lambda _evt: create_table())

        except tk.TclError:
            messagebox.showerror("Clipboard Error", "Could not access clipboard!\n\nMake sure you copied data from Excel/Sheets.")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to paste table:\n\n{str(e)}\n\nMake sure you copied valid table data.")

    # -----------------------------
    # EXCEL LOADER
    # -----------------------------
    def upload_excel(self):
        try:
            file_path = filedialog.askopenfilename(
                title="Select Excel File",
                filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
            )
            if not file_path:
                return

            self.excel_file_path = file_path
            self.excel_status_label.config(text=f"✅ Loaded: {os.path.basename(file_path)}", fg='#27ae60')

            try:
                df_claims = pd.read_excel(file_path, sheet_name='GHI RFQ', header=None)
            except Exception as e:
                messagebox.showerror("Sheet Error", f"Could not find 'GHI RFQ' sheet!\n\n{str(e)}")
                return

            claims_data = self.parse_claims_info(df_claims)
            if claims_data:
                self.add_table(claims_data)

            employee_data = self.parse_employee_count(df_claims)
            if employee_data:
                self.add_table(employee_data)

            messagebox.showinfo("✅ Success",
                                "Excel data loaded successfully!\n\n✓ Claims Information\n✓ Employee Count\n\nTables added below!")

        except Exception as e:
            messagebox.showerror("Error", f"Failed to load Excel:\n\n{str(e)}")

    def parse_claims_info(self, df):
        try:
            claims_start = None
            for idx, row in df.iterrows():
                if 'CLAIMS INFORMATION' in str(row.values).upper():
                    claims_start = idx
                    break
            if claims_start is None:
                return None

            header_row_idx = claims_start + 1
            years = []
            for col_idx in range(1, min(4, len(df.columns))):
                cell_value = df.iloc[header_row_idx, col_idx]
                if pd.notna(cell_value):
                    years.append(str(cell_value))

            rows_data = []
            row_configs = [
                ('Premium at Inception', 'number'),
                ('Premium at Expiry', 'number'),
                ('Claims (Paid + Outstanding)', 'number'),
                ('Annualised claims', 'number'),
                ('Loss Ratio on annualised claims', 'percentage'),
                ('Claims MIS Date', 'date'),
                ('Insurer', 'text'),
                ('Inception NOL', 'number'),
                ('Expiring NOL', 'number')
            ]

            current_row = claims_start + 2
            for label, format_type in row_configs:
                if current_row >= len(df):
                    break

                row_data = [label]
                for col_idx in range(1, min(4, len(df.columns))):
                    cell_value = df.iloc[current_row, col_idx]
                    if format_type == 'date':
                        formatted_value = self.format_date(cell_value)
                    elif format_type == 'percentage':
                        formatted_value = self.format_percentage(cell_value)
                    elif format_type == 'number':
                                        formatted_value = self.format_number(cell_value)
                    else:
                        formatted_value = str(cell_value) if pd.notna(cell_value) else '-'
                    row_data.append(formatted_value)

                rows_data.append(row_data)
                current_row += 1

            return {'title': 'CLAIMS INFORMATION', 'headers': [''] + years, 'rows': rows_data}
        except:
            return None

    def parse_employee_count(self, df):
        try:
            emp_start = None
            for idx, row in df.iterrows():
                if 'EMPLOYEE COUNT' in str(row.values).upper():
                    emp_start = idx
                    break
            if emp_start is None:
                return None

            header_row_idx = emp_start + 1
            headers = ['']
            for col_idx in range(1, min(4, len(df.columns))):
                cell_value = df.iloc[header_row_idx, col_idx]
                if pd.notna(cell_value):
                    headers.append(str(cell_value))

            rows_data = []
            row_labels = [
                'Total Employees',
                'Total Spouse',
                'Total Children',
                'Total Parents/Parents-in-law',
                'Total Members'
            ]

            current_row = emp_start + 2
            for label in row_labels:
                if current_row >= len(df):
                    break

                row_data = [label]
                for col_idx in range(1, min(4, len(df.columns))):
                    cell_value = df.iloc[current_row, col_idx]
                    row_data.append(self.format_number(cell_value))
                rows_data.append(row_data)
                current_row += 1

            return {'title': 'EMPLOYEE COUNT', 'headers': headers, 'rows': rows_data}
        except:
            return None

    # -----------------------------
    # TABLE MANAGEMENT
    # -----------------------------
    def add_table_template(self, template_type):
        templates = {
            'claims': {
                'title': 'CLAIMS INFORMATION',
                'headers': ['', '2023-24', '2024-25', '2025-26'],
                'rows': [
                    ['Premium at Inception', '27,56,856', '39,96,880', '23,59,863'],
                    ['Premium at Expiry', '36,31,719', '32,17,692', '24,57,000'],
                    ['Claims (Paid + Outstanding)', '36,94,508', '26,93,010', '12,60,754'],
                    ['Annualised claims', '40,53,281', '29,03,873', '14,90,910'],
                    ['Loss Ratio', '112%', '90%', '61%'],
                ]
            },
            'employee': {
                'title': 'EMPLOYEE COUNT',
                'headers': ['', 'At Inception', 'At Expiry', 'For Renewal'],
                'rows': [
                    ['Total Employees', '271', '323', '323'],
                    ['Total Spouse', '-', '43', '43'],
                    ['Total Children', '142', '55', '55'],
                    ['Total Parents', '-', '26', '26'],
                    ['Total Members', '413', '447', '447'],
                ]
            },
            'coverage': {
                'title': 'GHI COVERAGE REQUIREMENTS',
                'headers': ['Requirement', 'Details'],
                'rows': [
                    ['Plan Type', 'ESCP'],
                    ['Parents selection', 'Defined selection'],
                    ['Quote Required', 'All Terms as Per Expiry'],
                    ['Client Remarks', '-'],
                ]
            },
            'documents': {
                'title': 'DOCUMENTS ATTACHED',
                'headers': ['Document', 'Status'],
                'rows': [
                    ['PY Policy Copy', 'Yes'],
                    ['Active Member Data', 'Yes'],
                    ['Claims Dump & Date', 'Yes (29th Dec 2025)'],
                    ['Claims Summary', 'Yes (29th Dec 2025)'],
                    ['Other Documents', '-'],
                ]
            },
            'custom': {
                'title': 'CUSTOM TABLE',
                'headers': ['Column 1', 'Column 2', 'Column 3'],
                'rows': [
                    ['Data 1', 'Data 2', 'Data 3'],
                    ['Data 4', 'Data 5', 'Data 6'],
                ]
            }
        }
        self.add_table(templates.get(template_type, templates['custom']))

    def add_table(self, table_data):
        idx = len(self.tables)
        self.tables.append(table_data)

        editor = TableEditor(
            self.tables_container,
            table_data,
            lambda i=idx: self.delete_table(i),
            lambda i=idx: self.move_table(i, -1),
            lambda i=idx: self.move_table(i, 1)
        )
        editor.frame.pack(fill='x', pady=5)
        self.table_editors.append(editor)

    def delete_table(self, idx):
        if messagebox.askyesno("Delete Table", "Are you sure you want to delete this table?"):
            self.tables.pop(idx)
            self.table_editors[idx].frame.destroy()
            self.table_editors.pop(idx)
            self.refresh_tables()

    def move_table(self, idx, direction):
        new_idx = idx + direction
        if 0 <= new_idx < len(self.tables):
            self.tables[idx], self.tables[new_idx] = self.tables[new_idx], self.tables[idx]
            self.refresh_tables()

    def refresh_tables(self):
        for editor in self.table_editors:
            editor.frame.destroy()
        self.table_editors.clear()

        for i, table_data in enumerate(self.tables):
            editor = TableEditor(
                self.tables_container,
                table_data,
                lambda idx=i: self.delete_table(idx),
                lambda idx=i: self.move_table(idx, -1),
                lambda idx=i: self.move_table(idx, 1)
            )
            editor.frame.pack(fill='x', pady=5)
            self.table_editors.append(editor)

    # -----------------------------
    # HTML BUILD
    # -----------------------------
    def generate_html_tables(self):
        html = ""
        for editor in self.table_editors:
            table_data = editor.get_data()

            html += f"""
<table class="hs-table">
<tr><td colspan="{len(table_data['headers'])}" class="table-title">{table_data['title']}</td></tr>
<tr class="header-row">"""

            for header in table_data['headers']:
                html += f"<th>{header}</th>"
            html += "</tr>"

            for row in table_data['rows']:
                html += "<tr>"
                for i, cell in enumerate(row):
                    if i == 0:
                        html += f"<td><b>{cell}</b></td>"
                    else:
                        html += f"<td>{cell}</td>"
                html += "</tr>"

            html += "</table>"
        return html

    def generate_full_html(self):
        body = self.body_text.get('1.0', 'end-1c').strip()
        body_html = body.replace('\n', '<br/>')

        tables_html = self.generate_html_tables()

        closing = self.closing_text.get('1.0', 'end-1c').strip()
        closing_html = closing.replace('\n', '<br/>')

        return f"""<html>
<head>
<style>
body {{font-family:Arial;font-size:11pt;}}

/* ✅ apply styles ONLY to our tables */
table.hs-table {{border-collapse:collapse;width:100%;margin:20px 0;}}
table.hs-table th {{background-color:#2d5f5d;color:white;padding:10px;border:1px solid #1a3a38;text-align:center;}}
table.hs-table td {{padding:8px;border:1px solid #2d5f5d;}}
table.hs-table .table-title {{background-color:#2d5f5d;color:white;padding:12px;text-align:center;font-weight:bold;font-size:13pt;}}
table.hs-table .header-row {{background-color:#3d7f7d;color:white;font-weight:bold;}}
</style>
</head>
<body>
<p>{body_html}</p>
{tables_html}
<p>{closing_html}</p>
</body>
</html>"""

    def preview_email(self):
        try:
            html_body = self.generate_full_html()
            preview_win = tk.Toplevel(self.root)
            preview_win.title("📄 Email Preview")
            preview_win.geometry("900x700")

            text_widget = scrolledtext.ScrolledText(preview_win, font=('Arial', 9), wrap='word')
            text_widget.pack(fill='both', expand=True, padx=10, pady=10)
            text_widget.insert('1.0', html_body)
            text_widget.config(state='disabled')

            if self.attachments:
                tk.Label(preview_win,
                         text=f"📎 {len(self.attachments)} file(s) will be attached",
                         font=('Arial', 10, 'bold'), fg='#f39c12').pack(pady=5)

            tk.Button(preview_win, text="✅ Close Preview", command=preview_win.destroy,
                      font=('Arial', 11, 'bold'), bg='#5b6ce8', fg='white',
                      padx=20, pady=10).pack(pady=10)
        except Exception as e:
            messagebox.showerror("Error", f"Preview failed:\n{str(e)}")

    # -----------------------------
    # ✅ OUTLOOK SEND (COMPLETELY FIXED)
    # -----------------------------
    def send_email_threaded(self, insurer, subject, html_body, config, auto_send):
        """✅ SIMPLIFIED - Works with New Outlook, no signature fetch issues"""
        pythoncom.CoInitialize()
        outlook = None
        mail = None
        
        try:
            # ✅ Get Outlook instance
            try:
                outlook = win32com.client.GetActiveObject("Outlook.Application")
            except:
                outlook = win32com.client.Dispatch("Outlook.Application")
                time.sleep(1.5)

            # Create mail item
            mail = outlook.CreateItem(0)

            # Set recipients
            mail.To = config.get('to', '')
            if config.get('cc'):
                mail.CC = config['cc']
            if config.get('bcc'):
                mail.BCC = config['bcc']

            # Set subject
            mail.Subject = subject

            # ✅ Set HTML directly - New Outlook adds signature automatically
            mail.HTMLBody = html_body

            # Attach files
            for file_path in self.attachments:
                if os.path.exists(file_path):
                    try:
                        mail.Attachments.Add(file_path)
                    except Exception as attach_error:
                        self.root.after(0, lambda: messagebox.showwarning(
                            "Attachment Warning",
                            f"Could not attach {os.path.basename(file_path)}:\n{str(attach_error)}"
                        ))

            # ✅ AUTO-SEND or PREVIEW
            if auto_send:
                # ✅ Send directly WITHOUT opening Outlook
                mail.Send()
                time.sleep(0.5)
                self.root.after(0, lambda ins=insurer: self.show_success(ins, True))
            
            else:
                # ✅ PREVIEW MODE - Open in Outlook
                try:
                    # Display will open Outlook with your draft
                    # Outlook will add signature when window opens
                    mail.Display(False)
                    self.root.after(0, lambda ins=insurer: self.show_success(ins, False))
                    
                except Exception as display_err:
                    # Fallback: Save to drafts
                    try:
                        mail.Save()
                        self.root.after(0, lambda: messagebox.showinfo(
                            "📝 Draft Saved",
                            f"Draft saved to Outlook Drafts folder!\n\nOpen Outlook to view and send."
                        ))
                        self.root.after(0, lambda ins=insurer: self.show_success(ins, False))
                    except:
                        raise display_err

        except Exception as e:
            error_msg = str(e)
            self.root.after(0, lambda ins=insurer, msg=error_msg: self.show_error(ins, msg))
        
        finally:
            # ✅ Cleanup
            try:
                if auto_send and mail is not None:
                    del mail
            except:
                pass
            
            try:
                pythoncom.CoUninitialize()
            except:
                pass
            
            gc.collect()

    def show_success(self, insurer, was_sent):
        attach_msg = f" with {len(self.attachments)} attachment(s)" if self.attachments else ""
        if was_sent:
            self.status_label.config(text=f"✅ SENT TO {insurer.upper()}{attach_msg}!", fg='#28a745')
            messagebox.showinfo("✅ Email Sent!",
                                f"Email successfully sent to {insurer}!\n\n📎 Attachments: {len(self.attachments)}\n\nCheck your Sent Items in Outlook.")
        else:
            self.status_label.config(text=f"✅ Email ready for {insurer}{attach_msg}!", fg='#5b6ce8')
            # NO messagebox for preview mode - just status update

    def show_error(self, insurer, error_msg):
        self.status_label.config(text="❌ ERROR!", fg='#d63031')
        messagebox.showerror(
            "❌ Error",
            f"Failed to send to {insurer}!\n\n{error_msg}"
        )

    def send_email(self, insurer):
        try:
            # ✅ Validate inputs
            client_name = self.client_name_entry.get().strip()
            client_type = self.client_type_var.get().strip()

            if not client_name:
                messagebox.showerror("Error", "Client name cannot be empty!")
                return
            if not client_type:
                messagebox.showerror("Error", "Please select a client type!")
                return
            if insurer not in self.insurers:
                messagebox.showerror("Error", f"No contact information found for {insurer}!")
                return

            # Generate email content
            subject = f"Healthysure<> {insurer} {client_type} Quote Request | {client_name}"
            config = self.insurers[insurer]
            html_body = self.generate_full_html()
            
            # ✅ Get auto-send setting
            auto_send = self.auto_send_var.get()

            # Update status
            if auto_send:
                self.status_label.config(text=f"📤 Sending to {insurer}...", fg='#f39c12')
            else:
                self.status_label.config(text=f"📝 Opening draft for {insurer}...", fg='#f39c12')
            self.root.update_idletasks()

            # ✅ Send email in background thread with auto_send parameter
            thread = threading.Thread(
                target=self.send_email_threaded,
                args=(insurer, subject, html_body, config, auto_send),
                daemon=True
            )
            thread.start()

        except Exception as e:
            self.status_label.config(text="❌ ERROR!", fg='#d63031')
            messagebox.showerror("❌ Error", f"Failed:\n{str(e)}")


if __name__ == "__main__":
    root = tk.Tk()
    app = DynamicEmailBuilder(root)
    root.mainloop()