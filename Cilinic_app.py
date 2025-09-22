import sqlite3
import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
import arabic_reshaper
from bidi.algorithm import get_display
import openpyxl

class ClinicApp:
    def __init__(self, root):
        self.root = root
        self.root.title("برنامج إدارة العيادة")
        self.conn = sqlite3.connect("clinic.db")
        self.cur = self.conn.cursor()
        self.create_tables()

        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill="both", expand=True)

        # التبويب الأول: المرضى
        patient_headers = ["ID", "الاسم", "العمر", "الهاتف", "الخدمة", "المبلغ"]
        self.patient_tab = self.create_tab(
            "patients", patient_headers,
            ["name", "age", "phone", "service", "amount"]
        )

        # التبويب الثاني: المواعيد
        appointment_headers = ["ID", "الاسم", "الهاتف", "التاريخ", "الوقت"]
        self.appointment_tab = self.create_tab(
            "appointments", appointment_headers,
            ["name", "phone", "date", "time"]
        )

    # إنشاء الجداول
    def create_tables(self):
        self.cur.execute("""CREATE TABLE IF NOT EXISTS patients(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT, age INTEGER, phone TEXT, service TEXT, amount REAL)""")
        self.cur.execute("""CREATE TABLE IF NOT EXISTS appointments(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT, phone TEXT, date TEXT, time TEXT)""")
        self.conn.commit()

    # إنشاء تبويب عام
    def create_tab(self, table, headers, fields):
        frame = ttk.Frame(self.notebook)
        self.notebook.add(frame, text=table)

        entries = {}
        for i, field in enumerate(fields):
            ttk.Label(frame, text=field).grid(row=i, column=0, padx=5, pady=5)
            ent = ttk.Entry(frame)
            ent.grid(row=i, column=1, padx=5, pady=5)
            entries[field] = ent

        btn_frame = ttk.Frame(frame)
        btn_frame.grid(row=len(fields), column=0, columnspan=2, pady=10)

        ttk.Button(btn_frame, text="حفظ",
                command=lambda: self.save_data(table, fields, entries)).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="حذف",
                command=lambda: self.delete_selected(table, tree)).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="PDF",
                command=lambda: self.export_to_pdf(table, headers, f"تقرير {table}")).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="Excel",
                command=lambda: self.export_to_excel(table, headers, table)).pack(side="left", padx=5)

        tree = ttk.Treeview(frame, columns=headers, show="headings")
        for h in headers:
            tree.heading(h, text=h)
        tree.grid(row=len(fields)+1, column=0, columnspan=2, sticky="nsew")
        frame.grid_rowconfigure(len(fields)+1, weight=1)
        frame.grid_columnconfigure(1, weight=1)

        self.load_data(table, headers, tree)
        return {"entries": entries, "tree": tree}

    # حفظ البيانات
    def save_data(self, table, fields, entries):
        values = [entries[f].get() for f in fields]
        if "" in values:
            messagebox.showerror("خطأ", "يرجى ملء جميع الحقول")
            return
        self.cur.execute(f"INSERT INTO {table} ({','.join(fields)}) VALUES ({','.join(['?']*len(fields))})", values)
        self.conn.commit()
        self.load_data(table, list(self.get_headers(table)), self.get_tab(table)["tree"])
        for e in entries.values(): e.delete(0, tk.END)

    # تحميل البيانات
    def load_data(self, table, headers, tree):
        for i in tree.get_children(): tree.delete(i)
        for row in self.cur.execute(f"SELECT * FROM {table}"):
            tree.insert("", "end", values=row)

    # حذف
    def delete_selected(self, table, tree):
        sel = tree.selection()
        if not sel: return
        item = tree.item(sel[0])["values"]
        self.cur.execute(f"DELETE FROM {table} WHERE id=?", (item[0],))
        self.conn.commit()
        self.load_data(table, list(self.get_headers(table)), tree)

    # ====== التصدير إلى PDF عام ======
    def export_to_pdf(self, table, headers, title):
        file_name = f"{table}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
        c = canvas.Canvas(file_name, pagesize=A4)
        width, height = A4

        title_text = get_display(arabic_reshaper.reshape(title))
        c.setFont("Helvetica-Bold", 14)
        c.drawString(200, height-50, title_text)

        y = height - 100
        c.setFont("Helvetica", 10)
        for i, h in enumerate(headers):
            c.drawString(60 + i*80, y, get_display(arabic_reshaper.reshape(h)))
        y -= 20

        for row in self.cur.execute(f"SELECT * FROM {table}"):
            for i, val in enumerate(row):
                c.drawString(60 + i*80, y, get_display(arabic_reshaper.reshape(str(val))))
            y -= 20
            if y < 50:
                c.showPage()
                y = height - 100

        c.save()
        messagebox.showinfo("نجاح", f"تم حفظ البيانات في PDF: {file_name}")

    # ====== التصدير إلى Excel عام ======
    def export_to_excel(self, table, headers, prefix):
        file_name = f"{prefix}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(headers)
        for row in self.cur.execute(f"SELECT * FROM {table}"):
            ws.append(row)
        wb.save(file_name)
        messagebox.showinfo("نجاح", f"تم حفظ البيانات في Excel: {file_name}")

    # مساعدات
    def get_tab(self, table):
        return self.patient_tab if table == "patients" else self.appointment_tab

    def get_headers(self, table):
        return ["ID", "الاسم", "العمر", "الهاتف", "الخدمة", "المبلغ"] if table == "patients" else \
            ["ID", "الاسم", "الهاتف", "التاريخ", "الوقت"]

# ===== تشغيل البرنامج =====
if __name__=="__main__":
    root = tk.Tk()
    app = ClinicApp(root)
    root.mainloop()
