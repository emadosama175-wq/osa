import os
import queue
import subprocess
import tempfile
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import win32print
from pypdf import PdfReader

SUMATRA = r"C:\Program Files\SumatraPDF\SumatraPDF.exe"
PDF_EXTS = (".pdf",)
WORD_EXTS = (".doc", ".docx", ".rtf")
DONE = "__DONE__"

DUPLEX_OPTIONS = {
    "وجه واحد": "simplex",
    "وجهين - حافة طويلة": "duplexlong",
    "وجهين - حافة قصيرة": "duplexshort",
    "تلقائي": None,
}
COLOR_OPTIONS = {"ألوان": "color", "أبيض وأسود": "monochrome", "تلقائي": None}
FIT_OPTIONS = {
    "ملاءمة مع هامش الطابعة": "fit",
    "تصغير فقط": "shrink",
    "بدون تغيير الحجم": "noscale",
    "تلقائي": None,
}
ORIENT_OPTIONS = {"عمودي": "portrait", "أفقي": "landscape", "تلقائي": None}
PAPER_OPTIONS = {"A4": "paper=A4", "A3": "paper=A3", "Letter": "paper=Letter", "تلقائي": None}

SETTING_ROWS = [
    ("الوجه", "duplex", DUPLEX_OPTIONS),
    ("الألوان", "color", COLOR_OPTIONS),
    ("الملاءمة", "fit", FIT_OPTIONS),
    ("الاتجاه", "orient", ORIENT_OPTIONS),
    ("حجم الورق", "paper", PAPER_OPTIONS),
]


def get_printers():
    flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
    return [p[2] for p in win32print.EnumPrinters(flags, None, 1)]


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("توزيع الطباعة على عدة طابعات")
        self.geometry("950x720")
        self.files = []
        self.log_q = queue.Queue()
        self.copies = tk.StringVar(value="1")
        self.tab_vars = {}

        top = ttk.Frame(self, padding=10)
        top.pack(fill="x")
        ttk.Button(top, text="إضافة ملفات", command=self.add_files).pack(side="right", padx=4)
        ttk.Button(top, text="مسح القائمة", command=self.clear_files).pack(side="right", padx=4)
        ttk.Label(top, text="عدد النسخ لكل ملف:").pack(side="left", padx=4)
        tk.Spinbox(top, from_=1, to=100, width=5, textvariable=self.copies).pack(side="left")

        self.listbox = tk.Listbox(self, height=7)
        self.listbox.pack(fill="x", padx=10)

        ttk.Label(self, text="إعدادات كل طابعة (فعّل الطابعات اللي هتستخدمها):").pack(
            anchor="w", padx=10, pady=(10, 0)
        )
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=10, pady=5)
        self.build_printer_tabs()

        self.start_btn = ttk.Button(self, text="ابدأ الطباعة", command=self.start)
        self.start_btn.pack(pady=5)

        self.log_text = tk.Text(self, height=10, state="disabled")
        self.log_text.pack(fill="both", padx=10, pady=(0, 10))

        self.after(100, self.poll_log)

    def build_printer_tabs(self):
        printers = get_printers()
        if not printers:
            ttk.Label(self.notebook, text="لم يتم العثور على طابعات").pack(padx=20, pady=20)
            return
        for name in printers:
            frame = ttk.Frame(self.notebook, padding=15)
            use = tk.BooleanVar(value=True)
            ttk.Checkbutton(frame, text="استخدم هذه الطابعة", variable=use).grid(
                row=0, column=0, columnspan=2, sticky="w", pady=(0, 10)
            )
            combos = {}
            for i, (label, key, opts) in enumerate(SETTING_ROWS, start=1):
                ttk.Label(frame, text=label).grid(row=i, column=0, sticky="e", padx=5, pady=4)
                cb = ttk.Combobox(frame, values=list(opts), state="readonly", width=30)
                cb.set("تلقائي")
                cb.grid(row=i, column=1, sticky="w", pady=4)
                combos[key] = cb
            self.notebook.add(frame, text=name)
            self.tab_vars[name] = (use, combos)

    def settings_for(self, name):
        _, combos = self.tab_vars[name]
        args = []
        for _, key, opts in SETTING_ROWS:
            value = opts[combos[key].get()]
            if value:
                args.append(value)
        return args

    def add_files(self):
        paths = filedialog.askopenfilenames(
            title="اختر الملفات",
            filetypes=[("ملفات مدعومة", "*.pdf *.doc *.docx *.rtf")],
        )
        for p in paths:
            if p not in self.files:
                self.files.append(p)
                self.listbox.insert("end", os.path.basename(p))

    def clear_files(self):
        self.files.clear()
        self.listbox.delete(0, "end")

    def log(self, msg):
        self.log_q.put(msg)

    def poll_log(self):
        try:
            while True:
                msg = self.log_q.get_nowait()
                if msg == DONE:
                    self.start_btn.config(state="normal")
                    messagebox.showinfo("انتهى", "انتهت كل مهام الطباعة")
                else:
                    self.log_text.config(state="normal")
                    self.log_text.insert("end", msg + "\n")
                    self.log_text.see("end")
                    self.log_text.config(state="disabled")
        except queue.Empty:
            pass
        self.after(100, self.poll_log)

    def start(self):
        if not self.files:
            messagebox.showwarning("تنبيه", "اختر ملفات أولاً")
            return
        active = [n for n in self.tab_vars if self.tab_vars[n][0].get()]
        if not active:
            messagebox.showwarning("تنبيه", "فعّل طابعة واحدة على الأقل")
            return
        try:
            copies = int(self.copies.get())
            if copies < 1:
                raise ValueError
        except ValueError:
            messagebox.showwarning("تنبيه", "عدد النسخ لازم يكون رقم صحيح أكبر من صفر")
            return

        # إعدادات الطابعات تُقرأ من الواجهة هنا (في الثريد الرئيسي) وليس داخل الثريد
        settings = {n: self.settings_for(n) for n in active}
        self.start_btn.config(state="disabled")
        threading.Thread(
            target=self.worker,
            args=(list(self.files), active, settings, copies),
            daemon=True,
        ).start()

    def worker(self, files, active, settings, copies):
        try:
            tmpdir = tempfile.mkdtemp(prefix="printjobs_")
            ready = self.prepare_files(files, tmpdir)
            if not ready:
                self.log("لا توجد ملفات صالحة للطباعة")
                return

            queues = {n: [] for n in active}
            loads = {n: 0 for n in active}
            for name, pdf, pages in ready:
                target = min(active, key=lambda n: loads[n])
                loads[target] += pages * copies
                queues[target].append((name, pdf))
                self.log(f"{name} ({pages} صفحة) ← {target}")

            threads = [
                threading.Thread(target=self.print_queue, args=(n, queues[n], settings[n], copies))
                for n in active
                if queues[n]
            ]
            for t in threads:
                t.start()
            for t in threads:
                t.join()
            self.log("انتهت كل المهام")
        except Exception as e:
            self.log(f"حصل خطأ: {e}")
        finally:
            self.log_q.put(DONE)

    def prepare_files(self, files, tmpdir):
        pdf_items = []
        word_items = []
        for f in files:
            if f.lower().endswith(PDF_EXTS):
                pdf_items.append((os.path.basename(f), f))
            elif f.lower().endswith(WORD_EXTS):
                word_items.append(f)

        if word_items:
            pdf_items.extend(self.convert_word_files(word_items, tmpdir))

        ready = []
        for name, pdf in pdf_items:
            try:
                pages = len(PdfReader(pdf).pages)
                ready.append((name, pdf, pages))
            except Exception as e:
                self.log(f"تعذر قراءة {name}: {e}")
        return ready

    def convert_word_files(self, paths, tmpdir):
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        out = []
        word = None
        try:
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            for i, p in enumerate(paths):
                pdf = os.path.join(tmpdir, f"doc_{i}.pdf")
                try:
                    doc = word.Documents.Open(os.path.abspath(p), ReadOnly=True)
                    doc.SaveAs(pdf, FileFormat=17)  # 17 = wdFormatPDF
                    doc.Close(False)
                    out.append((os.path.basename(p), pdf))
                except Exception as e:
                    self.log(f"تعذر تحويل {os.path.basename(p)} إلى PDF: {e}")
        except Exception as e:
            self.log(f"تعذر تشغيل Microsoft Word: {e}")
        finally:
            if word is not None:
                word.Quit()
            pythoncom.CoUninitialize()
        return out

    def print_queue(self, printer, jobs, settings, copies):
        for name, pdf in jobs:
            cmd = [
                SUMATRA,
                "-print-to", printer,
                "-print-settings", ",".join(settings + [f"{copies}x"]),
                "-silent",
                "-exit-on-print",
                pdf,
            ]
            try:
                r = subprocess.run(
                    cmd,
                    creationflags=subprocess.CREATE_NO_WINDOW,
                    timeout=900,
                )
                if r.returncode == 0:
                    self.log(f"تمت طباعة {name} على {printer}")
                else:
                    self.log(f"فشلت طباعة {name} على {printer} (كود {r.returncode})")
            except Exception as e:
                self.log(f"خطأ في الطباعة على {printer}: {e}")


if __name__ == "__main__":
    App().mainloop()
