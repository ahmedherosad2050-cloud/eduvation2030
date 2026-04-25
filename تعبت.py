import os
import sys
import tkinter as tk
import tkinter.messagebox as messagebox
import tkinter.filedialog as filedialog
from tkinter import ttk
from datetime import datetime

# مكتبات خارجية مطلوبة
try:
    import customtkinter as ctk
except ImportError:
    print("تحذير: customtkinter غير مثبت. قم بتشغيل: pip install customtkinter")
    import tkinter as ctk

try:
    import pandas as pd
except ImportError:
    print("تحذير: pandas غير مثبت. قم بتشغيل: pip install pandas")
    pd = None

try:
    import qrcode
except ImportError:
    print("تحذير: qrcode غير مثبت. قم بتشغيل: pip install qrcode")
    qrcode = None

try:
    from PIL import Image, ImageTk
except ImportError:
    print("تحذير: Pillow (PIL) غير مثبت. قم بتشغيل: pip install pillow")
    Image = None
    ImageTk = None

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.pdfgen import canvas
except ImportError:
    print("تحذير: reportlab غير مثبت. قم بتشغيل: pip install reportlab")
    A4 = None
    pdfmetrics = None
    TTFont = None
    canvas = None

try:
    import arabic_reshaper
    from bidi.algorithm import get_display
except ImportError:
    print("تحذير: arabic-reshaper أو python-bidi غير مثبتة")
    print("قم بتشغيل: pip install arabic-reshaper python-bidi")
    arabic_reshaper = None
    get_display = None

# Configuration
APP_NAME = "نظام رؤية التعليم للإدارة الموارد البشرية 2026"
PRIMARY_COLOR = "#1e3a8a"
SECONDARY_COLOR = "#f8fafc"
BUTTON_COLOR = "#21618c"
WORK_DIR = os.path.join(os.getcwd(), "ملفات العمل")
EXCEL_FILES = {
    "employee": "employee_data.xlsx",
    "leaves": "الأجازات.xlsx",
    "promotions": "الترقيات.xlsx",
    "military": "الشئون العسكرية.xlsx",
    "transfer": "النقل او الندب.xlsx",
    "penalties": "العقوبات.xlsx",
    "annual": "التقارير.xlsx",
}
LOGIN_USERNAME = "noha"
LOGIN_PASSWORD = "81118"
LEAVE_TYPES = [
    "رعاية اسرة",
    "تعاقد خارجى",
    "تعاقد داخلى",
    "رعاية طفل",
    "تحسين معيشة",
    "مرض بقرار",
    "أخرى",
]
STATUS_OPTIONS = ["جدد", "لم يجدد"]


def reshape_arabic(text: str) -> str:
    """تحويل النصوص العربية إلى الصيغة الصحيحة للعرض"""
    try:
        if get_display and arabic_reshaper:
            return get_display(arabic_reshaper.reshape(text))
        else:
            return text
    except Exception:
        return text


def ensure_work_files():
    """إنشء المجلد ملفات العمل وملفات اكسل المطلوبة"""
    if not pd:
        print("خطأ: pandas غير مثبت. لا يمكن إنشاء ملفات العمل")
        return

    os.makedirs(WORK_DIR, exist_ok=True)

    employee_path = os.path.join(WORK_DIR, EXCEL_FILES["employee"])
    if not os.path.exists(employee_path):
        df = pd.DataFrame(
            columns=["الرقم القومى", "الاسم", "الوظيفة", "القسم", "المرتب"]
        )
        df.to_excel(employee_path, index=False)

    leaves_path = os.path.join(WORK_DIR, EXCEL_FILES["leaves"])
    if not os.path.exists(leaves_path):
        df = pd.DataFrame(
            columns=[
                "الرقم القومى",
                "الاسم",
                "الوظيفة",
                "نوع الاجازة",
                "تاريخ الاجازة",
                "بداية الاجازة",
                "نهاية الاجازة",
                "الحالة",
            ]
        )
        df.to_excel(leaves_path, index=False)

    for key in ["promotions", "military", "transfer", "penalties", "annual"]:
        path = os.path.join(WORK_DIR, EXCEL_FILES[key])
        if not os.path.exists(path):
            pd.DataFrame(columns=["الرقم القومى", "الاسم", "الوظيفة"]).to_excel(path, index=False)


class EduVisionApp:
    def __init__(self):
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")

        self.root = ctk.CTk()
        self.root.title(APP_NAME)
        self.root.geometry("1280x800")
        self.root.protocol("WM_DELETE_WINDOW", self.exit_program)

        ensure_work_files()
        self.load_data()
        self.current_results = []

        self.splash_frame = None
        self.login_dialog = None
        self.main_frame = None
        self.leave_frame = None
        self.result_text = None
        self.notice_label = None
        self.current_hr_report_data = {}
        self.current_hr_nat_id = ""
        self.header_font = ("Times New Roman", 22, "bold")
        self.main_view = None

        self.build_splash_screen()

    def load_data(self):
        self.employee_path = os.path.join(WORK_DIR, EXCEL_FILES["employee"])
        self.leaves_path = os.path.join(WORK_DIR, EXCEL_FILES["leaves"])
        self.employee_df = pd.read_excel(self.employee_path, dtype=str).fillna("")
        self.leaves_df = pd.read_excel(self.leaves_path, dtype=str).fillna("")

    def save_leaves(self):
        self.leaves_df.to_excel(self.leaves_path, index=False)

    def open_excel_file(self, key: str):
        path = os.path.join(WORK_DIR, EXCEL_FILES[key])
        if os.path.exists(path):
            try:
                if sys.platform.startswith("win"):
                    os.startfile(path)
                else:
                    import subprocess

                    subprocess.Popen(["xdg-open", path])
            except Exception as e:
                messagebox.showerror("خطأ", f"تعذر فتح الملف: {e}")
        else:
            messagebox.showerror("خطأ", "ملف الإكسل غير موجود")

    def build_splash_screen(self):
        self.splash_frame = ctk.CTkFrame(self.root, fg_color=PRIMARY_COLOR)
        self.splash_frame.pack(fill="both", expand=True)

        # محاولة تحميل صورة الخلفية
        try:
            img_path = os.path.join(os.getcwd(), "photo_2026-04-11_16-20-21.jpg")
            if os.path.exists(img_path):
                img = Image.open(img_path).resize((1280, 800))
                bg_img = ctk.CTkImage(light_image=img, dark_image=img)
                bg_label = ctk.CTkLabel(self.splash_frame, image=bg_img, text="")
                bg_label.image = bg_img
                bg_label.place(x=0, y=0, relwidth=1, relheight=1)
        except Exception:
            pass

        # إطار شفاف للنصوص والأزرار
        content_frame = ctk.CTkFrame(self.splash_frame, fg_color="#2a2a2a", corner_radius=20)
        content_frame.pack(pady=100, padx=50)

        title = ctk.CTkLabel(
            content_frame,
            text="EduVision AI",
            font=("Times New Roman", 60, "bold"),
            text_color="white",
        )
        title.pack(pady=30)

        subtitle = ctk.CTkLabel(
            content_frame,
            text="نظام رؤية التعليم لإدارة الموظفين 2026",
            font=("Times New Roman", 28),
            text_color="white",
        )
        subtitle.pack(pady=15)

        line = ctk.CTkLabel(
            content_frame,
            text="المدرسة الذكية للتوثيق الإداري وربط Excel بواجهة حديثة",
            font=("Times New Roman", 20),
            text_color="#e0e0e0",
        )
        line.pack(pady=20)

        start_button = ctk.CTkButton(
            content_frame,
            text="اضغط هنا لبدء البرنامج",
            width=300,
            height=70,
            fg_color="#f8c471",
            hover_color="#f5b041",
            text_color="#1a237e",
            font=("Times New Roman", 18, "bold"),
            command=self.show_login_dialog,
        )
        start_button.pack(pady=40)

        self.root.after(1000, self.show_splash_enter_animation)

    def show_splash_enter_animation(self, *args):
        # simple animation for splash: expand the button after short delay
        pass

    def show_login_dialog(self):
        if self.login_dialog is not None:
            return

        self.login_dialog = ctk.CTkToplevel(self.root)
        self.login_dialog.title("الدخول الذكي")
        self.login_dialog.geometry("860x520")
        self.login_dialog.resizable(False, False)
        self.login_dialog.attributes("-topmost", True)

        # Background photo of developer if available
        try:
            img_path = os.path.join(os.getcwd(), "photo_٢٠٢٦-٠٤-١٦_٠١-١٧-١٣.jpg")
            if os.path.exists(img_path):
                img = Image.open(img_path).resize((860, 520))
                bg_img = ctk.CTkImage(light_image=img)
                ctk.CTkLabel(self.login_dialog, image=bg_img, text="").place(x=0, y=0, relwidth=1, relheight=1)
        except Exception:
            pass

        login_panel = ctk.CTkFrame(self.login_dialog, fg_color="white", corner_radius=20, width=320, height=420)
        login_panel.place(relx=0.75, rely=0.5, anchor="center")

        # إضافة صورة إدارة الموارد البشرية على اليسار
        try:
            hr_img_path = os.path.join(os.getcwd(), "photo_2026-04-11_16-20-21.jpg")
            if os.path.exists(hr_img_path):
                hr_img = Image.open(hr_img_path).resize((300, 400))
                hr_ctk_img = ctk.CTkImage(light_image=hr_img)
                hr_label = ctk.CTkLabel(self.login_dialog, image=hr_ctk_img, text="")
                hr_label.place(relx=0.2, rely=0.5, anchor="center")
        except Exception:
            pass

        qr_img = self.create_qr_code(LOGIN_PASSWORD)
        qr_label = ctk.CTkLabel(login_panel, image=qr_img, text="")
        qr_label.image = qr_img
        qr_label.pack(pady=15)

        ctk.CTkLabel(
            login_panel,
            text="مديرية التربية و التعليم ببورسعيد",
            font=("Times New Roman", 14, "bold"),
            text_color="black",
        ).pack(pady=2)

        ctk.CTkLabel(
            login_panel,
            text="نظام رؤية التعليم للإدارة الموارد البشرية",
            font=("Times New Roman", 12),
            text_color="black",
        ).pack(pady=2)

        ctk.CTkLabel(
            login_panel,
            text="EDU VISION AI \"Leave Department program\"",
            font=("Times New Roman", 10),
            text_color="black",
        ).pack(pady=2)

        self.username_entry = ctk.CTkEntry(
            login_panel,
            placeholder_text="اسم المستخدم",
            width=260,
            justify="center",
        )
        self.username_entry.pack(pady=10)

        self.password_entry = ctk.CTkEntry(
            login_panel,
            placeholder_text="الرقم السري",
            width=260,
            show="*",
            justify="center",
        )
        self.password_entry.pack(pady=10)
        self.password_entry.bind("<KeyRelease>", self.auto_login_check)

        self.login_message = ctk.CTkLabel(
            login_panel,
            text="أدخل اسم المستخدم وكلمة المرور أو امسح رمز QR.",
            font=("Times New Roman", 12),
            text_color="#34495e",
            wraplength=260,
            justify="center",
        )
        self.login_message.pack(pady=10)

        login_button = ctk.CTkButton(
            login_panel,
            text="دخول",
            width=240,
            command=self.login_check,
            fg_color="#27ae60",
        )
        login_button.pack(pady=10)

        self.login_dialog.protocol("WM_DELETE_WINDOW", self.exit_program)

    def create_qr_code(self, text: str):
        if qrcode is None:
            raise ImportError("qrcode package is not installed")
        if Image is None:
            raise ImportError("Pillow is required to create QR code images")

        qr = qrcode.QRCode(box_size=8, border=1)
        qr.add_data(text)
        qr.make(fit=True)
        img = qr.make_image(fill_color="black", back_color="white").convert("RGB")

        resample_filter = None
        resampling = getattr(Image, "Resampling", None)
        if resampling is not None:
            resample_filter = getattr(resampling, "LANCZOS", None)
        if resample_filter is None:
            resample_filter = getattr(Image, "BICUBIC", None)
        if resample_filter is None:
            resample_filter = getattr(Image, "NEAREST", 0)

        img = img.resize((160, 160), resample_filter)
        return ctk.CTkImage(light_image=img)

    def auto_login_check(self, event=None):
        if self.password_entry.get() == LOGIN_PASSWORD and self.username_entry.get().strip() == LOGIN_USERNAME:
            self.login_check()

    def login_check(self):
        username = self.username_entry.get().strip()
        password = self.password_entry.get().strip()
        if username == LOGIN_USERNAME and password == LOGIN_PASSWORD:
            if self.splash_frame is not None:
                self.splash_frame.destroy()
                self.splash_frame = None
            if self.login_dialog is not None:
                self.login_dialog.destroy()
                self.login_dialog = None
            self.build_main_dashboard()
        else:
            messagebox.showerror("خطأ", "اسم المستخدم أو كلمة المرور غير صحيحة")

    def build_main_dashboard(self):
        self.main_frame = ctk.CTkFrame(self.root, fg_color=SECONDARY_COLOR)
        self.main_frame.pack(fill="both", expand=True)

        header = ctk.CTkFrame(self.main_frame, fg_color=PRIMARY_COLOR, height=120)
        header.pack(fill="x")
        ctk.CTkLabel(
            header,
            text="مديرية التربية والتعليم ببورسعيد",
            font=("Times New Roman", 26, "bold"),
            text_color="white",
        ).pack(pady=8)
        ctk.CTkLabel(
            header,
            text="نظام رؤية التعليم للإدارة الموارد البشرية - Edu Vision AI",
            font=("Times New Roman", 18),
            text_color="white",
        ).pack()

        content = ctk.CTkFrame(self.main_frame, fg_color=SECONDARY_COLOR)
        content.pack(fill="both", expand=True, padx=20, pady=20)
        self.main_view = content

        top_frame = ctk.CTkFrame(content, fg_color="transparent")
        top_frame.pack(fill="x", pady=10)

        ctk.CTkLabel(
            top_frame,
            text="لوحة التحكم الرئيسية",
            font=("Times New Roman", 24, "bold"),
            text_color=PRIMARY_COLOR,
        ).pack(side="left")

        exit_button = ctk.CTkButton(
            top_frame,
            text="خروج",
            fg_color="#c0392b",
            hover_color="#e74c3c",
            command=self.exit_program,
            width=120,
        )
        exit_button.pack(side="right")

        quick_frame = ctk.CTkFrame(content, fg_color="#d6eaf8", corner_radius=12)
        quick_frame.pack(fill="x", pady=15)

        ctk.CTkLabel(
            quick_frame,
            text="الوصول السريع إلى ملفات الإكسل:",
            font=("Times New Roman", 18, "bold"),
            text_color=PRIMARY_COLOR,
        ).pack(anchor="w", padx=15, pady=(10, 5))

        files_buttons = ctk.CTkFrame(quick_frame, fg_color="transparent")
        files_buttons.pack(fill="x", padx=15, pady=10)

        for key, label in [
            ("employee", "ملف بيانات الموظفين"),
            ("leaves", "ملف الأجازات"),
            ("promotions", "ملف الترقيات"),
            ("military", "ملف الشئون العسكرية"),
        ]:
            ctk.CTkButton(
                files_buttons,
                text=label,
                width=220,
                command=lambda k=key: self.open_excel_file(k),
            ).pack(side="left", padx=10, pady=5)

        reports_frame = ctk.CTkFrame(content, fg_color="#ebedef", corner_radius=12)
        reports_frame.pack(fill="x", pady=15)

        ctk.CTkLabel(
            reports_frame,
            text="التقارير المتخصصة:",
            font=("Times New Roman", 18, "bold"),
            text_color=PRIMARY_COLOR,
        ).pack(anchor="w", padx=15, pady=(10, 5))

        report_grid = ctk.CTkFrame(reports_frame, fg_color="transparent")
        report_grid.pack(fill="x", padx=15, pady=10)

        buttons = [
            ("قسم الأجازات", self.open_leave_department, "#3498db"),
            ("قسم الترقيات", lambda: self.open_department("promotions", "قسم الترقيات"), "#2ecc71"),
            ("قسم الشئون العسكرية", lambda: self.open_department("military", "قسم الشئون العسكرية"), "#9b59b6"),
            ("قسم النقل / الندب", lambda: self.open_department("transfer", "قسم النقل / الندب"), "#f39c12"),
            ("قسم العقوبات", lambda: self.open_department("penalties", "قسم العقوبات"), "#e74c3c"),
            ("التقارير السنوية", lambda: self.open_department("annual", "التقارير السنوية"), "#16a085"),
        ]

        for text, callback, color in buttons:
            ctk.CTkButton(
                report_grid,
                text=text,
                fg_color=color,
                hover_color="#2980b9",
                width=200,
                command=callback,
            ).pack(side="left", padx=8, pady=5)

        # زر التقرير الشامل
        ctk.CTkButton(
            report_grid,
            text="تقرير شامل عن الموظف",
            fg_color="#9b59b6",
            hover_color="#2980b9",
            width=200,
            command=self.print_comprehensive_report,
        ).pack(side="left", padx=8, pady=5)

        # زر تقرير إدارة الموارد البشرية
        ctk.CTkButton(
            report_grid,
            text="تقرير إدارة الموارد البشرية",
            fg_color="#8e44ad",
            hover_color="#2980b9",
            width=200,
            command=self.open_hr_management_report,
        ).pack(side="left", padx=8, pady=5)

        alert_frame = ctk.CTkFrame(content, fg_color="#f9e79f", corner_radius=12)
        alert_frame.pack(fill="x", pady=15)

        self.notice_label = ctk.CTkLabel(
            alert_frame,
            text="جارِ التحقق من الإشعارات...",
            font=("Times New Roman", 16),
            text_color="#7d6608",
        )
        self.notice_label.pack(padx=15, pady=12)
        self.check_expirations()

    def print_comprehensive_report(self):
        # نافذة إدخال الرقم القومي
        form = ctk.CTkToplevel(self.root)
        form.title("تقرير شامل عن الموظف")
        form.geometry("400x200")
        form.attributes("-topmost", True)

        ctk.CTkLabel(form, text="أدخل الرقم القومي للموظف:", font=("Times New Roman", 16)).pack(pady=20)

        nat_id_entry = ctk.CTkEntry(form, width=300, justify="right")
        nat_id_entry.pack(pady=10)

        def generate_report():
            nat_id = nat_id_entry.get().strip()
            if not nat_id:
                messagebox.showwarning("تنبيه", "يرجى إدخال الرقم القومي")
                return

            # جمع البيانات من جميع الأقسام
            report_data = {}
            for key, title in [
                ("leaves", "الأجازات"),
                ("promotions", "الترقيات"),
                ("military", "الشئون العسكرية"),
                ("transfer", "النقل / الندب"),
                ("penalties", "العقوبات"),
                ("annual", "التقارير السنوية"),
            ]:
                path = os.path.join(WORK_DIR, EXCEL_FILES[key])
                try:
                    df = pd.read_excel(path, dtype=str).fillna("")
                    employee_data = df[df["الرقم القومى"].astype(str).str.contains(nat_id)]
                    if not employee_data.empty:
                        report_data[title] = employee_data.to_dict('records')
                except Exception:
                    continue

            if not report_data:
                messagebox.showwarning("تنبيه", "لا توجد بيانات لهذا الموظف في أي قسم")
                return

            # حفظ التقرير
            file_path = filedialog.asksaveasfilename(
                defaultextension=".pdf",
                filetypes=[("PDF files", "*.pdf")],
                title="حفظ التقرير الشامل",
            )
            if not file_path:
                return

            try:
                self.generate_comprehensive_pdf(file_path, report_data, nat_id)
                messagebox.showinfo("نجاح", f"تم حفظ التقرير بنجاح: {file_path}")
                if sys.platform.startswith("win"):
                    os.startfile(file_path)
                else:
                    import subprocess
                    subprocess.Popen(["xdg-open", file_path])
                form.destroy()
            except Exception as e:
                messagebox.showerror("خطأ", f"تعذر إنشاء ملف PDF: {e}")

        ctk.CTkButton(form, text="إنشاء التقرير", fg_color="#27ae60", command=generate_report).pack(pady=20)

    def clear_main_view(self):
        if self.main_view is None:
            self.main_view = ctk.CTkFrame(self.main_frame, fg_color=SECONDARY_COLOR)
            self.main_view.pack(fill="both", expand=True, padx=20, pady=20)
            return

        for child in self.main_view.winfo_children():
            child.destroy()

    def show_employee_mgmt(self):
        self.clear_main_view()
        ctk.CTkLabel(self.main_view, text="إدارة بيانات الموظفين", font=self.header_font).pack(pady=10, anchor="e")

        tool_bar = ctk.CTkFrame(self.main_view)
        tool_bar.pack(fill="x", pady=10)

        self.emp_search_var = tk.StringVar()
        self.emp_search_var.trace_add(
            "write",
            lambda name, index, mode: self.refresh_employee_table(),
        )
        ctk.CTkEntry(
            tool_bar,
            textvariable=self.emp_search_var,
            placeholder_text="بحث بالرقم القومى أو الاسم",
            width=360,
            justify="right",
        ).pack(side="right", padx=10)

        ctk.CTkButton(
            tool_bar,
            text="إضافة موظف",
            fg_color="#28a745",
            width=140,
            command=self.open_add_employee_form,
        ).pack(side="left", padx=8)
        ctk.CTkButton(
            tool_bar,
            text="حذف موظف",
            fg_color="#c0392b",
            width=140,
            command=self.delete_employee_record,
        ).pack(side="left", padx=8)
        ctk.CTkButton(
            tool_bar,
            text="فتح ملف الإكسل",
            fg_color="#2980b9",
            width=160,
            command=lambda: self.open_excel_file("employee"),
        ).pack(side="left", padx=8)

        self.employee_table_frame = ctk.CTkFrame(self.main_view)
        self.employee_table_frame.pack(fill="both", expand=True, pady=10)

        columns = ["الاسم", "الرقم القومى", "القسم", "الوظيفة", "تاريخ البدء", "الحالة"]
        self.employee_tree = ttk.Treeview(
            self.employee_table_frame,
            columns=columns,
            show="headings",
            height=18,
        )
        for col in columns:
            self.employee_tree.heading(col, text=col)
            self.employee_tree.column(col, width=160, anchor="center")
        self.employee_tree.pack(fill="both", expand=True)

        self.refresh_employee_table()

    def refresh_employee_table(self):
        for item in self.employee_tree.get_children():
            self.employee_tree.delete(item)

        try:
            df = pd.read_excel(self.employee_path, dtype=str).fillna("")
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر قراءة بيانات الموظفين: {e}")
            return

        query = self.emp_search_var.get().strip()
        if query:
            mask = (
                    df["الرقم القومى"].astype(str).str.contains(query, na=False)
                    | df["الاسم"].astype(str).str.contains(query, na=False)
            )
            df = df[mask]

        for _, row in df.iterrows():
            self.employee_tree.insert("", "end", values=list(
                row[["الاسم", "الرقم القومى", "القسم", "الوظيفة", "تاريخ البدء", "الحالة"]]))

    def open_add_employee_form(self):
        form = ctk.CTkToplevel(self.root)
        form.title("إضافة موظف جديد")
        form.geometry("480x520")
        form.attributes("-topmost", True)

        fields = ["الاسم", "الرقم القومى", "القسم", "الوظيفة", "تاريخ البدء", "الحالة"]
        entries = {}
        for field in fields:
            frame = ctk.CTkFrame(form, fg_color="transparent")
            frame.pack(fill="x", padx=30, pady=8)
            ctk.CTkLabel(frame, text=field, width=110, anchor="e").pack(side="right")
            entry = ctk.CTkEntry(frame, width=260, justify="right")
            entry.pack(side="left", fill="x", expand=True)
            entries[field] = entry

        def save_employee():
            values = {field: entries[field].get().strip() for field in fields}
            if not values["الاسم"] or not values["الرقم القومى"]:
                messagebox.showwarning("تنبيه", "الاسم والرقم القومى مطلوبان")
                return
            try:
                df = pd.read_excel(self.employee_path, dtype=str).fillna("")
                if df["الرقم القومى"].astype(str).eq(values["الرقم القومى"]).any():
                    messagebox.showwarning("تنبيه", "يوجد موظف بنفس الرقم القومى بالفعل")
                    return
                df = pd.concat([df, pd.DataFrame([values])], ignore_index=True)
                df.to_excel(self.employee_path, index=False)
                self.load_data()
                self.refresh_employee_table()
                messagebox.showinfo("نجاح", "تم إضافة الموظف بنجاح")
                form.destroy()
            except Exception as e:
                messagebox.showerror("خطأ", f"تعذر حفظ بيانات الموظف: {e}")

        ctk.CTkButton(form, text="حفظ الموظف", fg_color="#27ae60", width=200, command=save_employee).pack(pady=20)

    def delete_employee_record(self):
        selected = self.employee_tree.selection()
        if not selected:
            messagebox.showwarning("تنبيه", "يرجى اختيار موظف للحذف")
            return
        if not messagebox.askyesno("تأكيد", "هل تريد حذف الموظف المحدد؟"):
            return
        item = selected[0]
        values = self.employee_tree.item(item, "values")
        emp_id = str(values[1])
        try:
            df = pd.read_excel(self.employee_path, dtype=str).fillna("")
            df = df[df["الرقم القومى"].astype(str) != emp_id]
            df.to_excel(self.employee_path, index=False)
            self.load_data()
            self.refresh_employee_table()
            messagebox.showinfo("تم", "تم حذف الموظف بنجاح")
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر حذف الموظف: {e}")

    def open_leave_department(self):
        if self.leave_frame is not None:
            self.leave_frame.lift()
            return

        self.leave_frame = ctk.CTkToplevel(self.root)
        self.leave_frame.title("قسم الأجازات")
        self.leave_frame.geometry("1100x680")
        self.leave_frame.protocol("WM_DELETE_WINDOW", self.close_leave_window)

        header = ctk.CTkFrame(self.leave_frame, fg_color=PRIMARY_COLOR, height=100)
        header.pack(fill="x")
        ctk.CTkLabel(
            header,
            text="مديرية التربية والتعليم ببورسعيد / قسم الأجازات",
            font=("Times New Roman", 24, "bold"),
            text_color="white",
        ).pack(pady=10)
        ctk.CTkLabel(
            header,
            text="نظام رؤية التعليم للإدارة الموارد البشرية Edu Vision AI",
            font=("Times New Roman", 16),
            text_color="white",
        ).pack()

        content = ctk.CTkFrame(self.leave_frame, fg_color=SECONDARY_COLOR)
        content.pack(fill="both", expand=True, padx=15, pady=15)

        top_panel = ctk.CTkFrame(content, fg_color="#d6eaf8", height=140)
        top_panel.pack(fill="x", pady=(0, 12))

        left_panel = ctk.CTkFrame(top_panel, fg_color="transparent")
        left_panel.pack(side="left", fill="both", expand=True, padx=(15, 10), pady=10)
        right_panel = ctk.CTkFrame(top_panel, fg_color="transparent")
        right_panel.pack(side="right", fill="both", expand=True, padx=(10, 15), pady=10)

        ctk.CTkLabel(left_panel, text="بحث الموظف بالرقم القومى", font=("Times New Roman", 18, "bold"),
                     text_color=PRIMARY_COLOR).pack(anchor="w")
        self.search_id_entry = ctk.CTkEntry(left_panel, placeholder_text="أدخل الرقم القومى", width=320,
                                            justify="right")
        self.search_id_entry.pack(pady=8)
        self.search_id_entry.bind("<KeyRelease>", self.search_employee)

        self.employee_name_var = tk.StringVar()
        self.employee_job_var = tk.StringVar()
        self.employee_section_var = tk.StringVar()

        ctk.CTkLabel(left_panel, text="الاسم:", font=("Times New Roman", 14), text_color="#34495e").pack(anchor="w",
                                                                                                         pady=(10, 0))
        ctk.CTkEntry(left_panel, textvariable=self.employee_name_var, width=320, state="readonly",
                     justify="right").pack(pady=4)
        ctk.CTkLabel(left_panel, text="الوظيفة:", font=("Times New Roman", 14), text_color="#34495e").pack(anchor="w",
                                                                                                           pady=(10, 0))
        ctk.CTkEntry(left_panel, textvariable=self.employee_job_var, width=320, state="readonly", justify="right").pack(
            pady=4)

        ctk.CTkLabel(right_panel, text="إدخال بيانات الإجازة", font=("Times New Roman", 18, "bold"),
                     text_color=PRIMARY_COLOR).pack(anchor="w")
        self.leave_type_box = ctk.CTkComboBox(right_panel, values=LEAVE_TYPES, width=320, justify="right")
        self.leave_type_box.set(LEAVE_TYPES[0])
        self.leave_type_box.pack(pady=8)

        self.leave_date_entry = ctk.CTkEntry(right_panel, placeholder_text="تاريخ الإجازة (YYYY-MM-DD)", width=320,
                                             justify="right")
        self.leave_date_entry.pack(pady=4)
        self.leave_start_entry = ctk.CTkEntry(right_panel, placeholder_text="بداية الإجازة (YYYY-MM-DD)", width=320,
                                              justify="right")
        self.leave_start_entry.pack(pady=4)
        self.leave_end_entry = ctk.CTkEntry(right_panel, placeholder_text="نهاية الإجازة (YYYY-MM-DD)", width=320,
                                            justify="right")
        self.leave_end_entry.pack(pady=4)
        self.leave_status_box = ctk.CTkComboBox(right_panel, values=STATUS_OPTIONS, width=320, justify="right")
        self.leave_status_box.set(STATUS_OPTIONS[0])
        self.leave_status_box.pack(pady=8)

        button_row = ctk.CTkFrame(content, fg_color="transparent")
        button_row.pack(fill="x", pady=5)

        ctk.CTkButton(button_row, text="إضافة بيان جديد", fg_color="#1abc9c", command=self.add_leave_record,
                      width=190).pack(side="right", padx=8)
        ctk.CTkButton(button_row, text="استعلام حالة الموظف", fg_color="#3498db", command=self.query_leave_status,
                      width=190).pack(side="right", padx=8)
        ctk.CTkButton(button_row, text="تنبيه الإجازات القريبة", fg_color="#f39c12", command=self.show_expiration_alert,
                      width=190).pack(side="right", padx=8)
        ctk.CTkButton(button_row, text="طباعة تقرير", fg_color="#8e44ad", command=self.print_leave_report,
                      width=190).pack(side="right", padx=8)

        result_frame = ctk.CTkFrame(content, fg_color="#ffffff", corner_radius=12)
        result_frame.pack(fill="both", expand=True, pady=(10, 0))

        self.result_text = ctk.CTkTextbox(result_frame, width=1040, corner_radius=10, activate_scrollbars=True)
        self.result_text.pack(fill="both", expand=True, padx=10, pady=10)
        self.result_text.configure(state="disabled")

        self.leave_frame.after(1000, self.check_expirations)

    def close_leave_window(self):
        if self.leave_frame is not None:
            self.leave_frame.destroy()
            self.leave_frame = None

    def open_department(self, dept_key, title):
        frame_attr = f"{dept_key}_frame"
        if hasattr(self, frame_attr) and getattr(self, frame_attr) is not None:
            getattr(self, frame_attr).lift()
            return

        setattr(self, frame_attr, ctk.CTkToplevel(self.root))
        frame = getattr(self, frame_attr)
        frame.title(title)
        frame.geometry("1200x800")
        frame.protocol("WM_DELETE_WINDOW", lambda: self.close_department_window(dept_key))

        # قراءة الملف و الحصول على الأعمدة
        path = os.path.join(WORK_DIR, EXCEL_FILES[dept_key])
        try:
            df = pd.read_excel(path, dtype=str).fillna("")
            columns = df.columns.tolist()
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر قراءة ملف {dept_key}: {e}")
            return

        # إنشاء الواجهة
        header = ctk.CTkFrame(frame, fg_color=PRIMARY_COLOR, height=100)
        header.pack(fill="x")
        ctk.CTkLabel(header, text=f"مديرية التربية والتعليم ببورسعيد / {title}", font=("Times New Roman", 24, "bold"),
                     text_color="white").pack(pady=10)
        ctk.CTkLabel(header, text="نظام رؤية التعليم للإدارة الموارد البشرية Edu Vision AI",
                     font=("Times New Roman", 16), text_color="white").pack()

        content = ctk.CTkFrame(frame, fg_color=SECONDARY_COLOR)
        content.pack(fill="both", expand=True, padx=15, pady=15)

        # لوحة البحث
        search_panel = ctk.CTkFrame(content, fg_color="#d6eaf8", height=120)
        search_panel.pack(fill="x", pady=(0, 12))

        ctk.CTkLabel(search_panel, text="البحث عن الموظف", font=("Times New Roman", 18, "bold"),
                     text_color=PRIMARY_COLOR).pack(anchor="w", padx=15, pady=10)

        search_frame = ctk.CTkFrame(search_panel, fg_color="transparent")
        search_frame.pack(fill="x", padx=15, pady=5)

        if "الرقم القومى" in columns:
            ctk.CTkLabel(search_frame, text="الرقم القومى:", width=120, anchor="e").pack(side="right")
            search_entry = ctk.CTkEntry(search_frame, width=200, justify="right")
            search_entry.pack(side="right", padx=10)
            search_entry.bind("<KeyRelease>",
                              lambda e: self.search_employee_general(search_entry.get().strip(), columns, name_var,
                                                                     job_var))

            name_var = tk.StringVar()
            job_var = tk.StringVar()

            ctk.CTkLabel(search_frame, text="الاسم:", width=80, anchor="e").pack(side="right")
            ctk.CTkEntry(search_frame, textvariable=name_var, width=200, state="readonly", justify="right").pack(
                side="right", padx=10)

            ctk.CTkLabel(search_frame, text="الوظيفة:", width=80, anchor="e").pack(side="right")
            ctk.CTkEntry(search_frame, textvariable=job_var, width=200, state="readonly", justify="right").pack(
                side="right", padx=10)

        # لوحة الإدخال
        input_panel = ctk.CTkFrame(content, fg_color="#e8f4f8", height=250)
        input_panel.pack(fill="x", pady=(0, 12))

        ctk.CTkLabel(input_panel, text="إدخال البيانات", font=("Times New Roman", 18, "bold"),
                     text_color=PRIMARY_COLOR).pack(anchor="w", padx=15, pady=10)

        entries = {}
        entry_frame = ctk.CTkFrame(input_panel, fg_color="transparent")
        entry_frame.pack(fill="x", padx=15, pady=5)

        for i, col in enumerate(columns):
            frame_col = ctk.CTkFrame(entry_frame, fg_color="transparent")
            frame_col.grid(row=i // 3, column=i % 3, padx=10, pady=5, sticky="ew")
            ctk.CTkLabel(frame_col, text=col, width=120, anchor="e").pack(side="right")
            entry = ctk.CTkEntry(frame_col, width=200, justify="right")
            entry.pack(side="left", fill="x", expand=True)
            entries[col] = entry

        def save_record():
            values = {col: entries[col].get().strip() for col in columns}
            if not any(values.values()):
                messagebox.showwarning("تنبيه", "يرجى إدخال بعض البيانات")
                return
            try:
                df = pd.read_excel(path, dtype=str).fillna("")
                df = pd.concat([df, pd.DataFrame([values])], ignore_index=True)
                df.to_excel(path, index=False)
                messagebox.showinfo("نجاح", "تم حفظ البيانات بنجاح")
                for entry in entries.values():
                    entry.delete(0, "end")
                refresh_table()
            except Exception as e:
                messagebox.showerror("خطأ", f"تعذر حفظ البيانات: {e}")

        button_frame = ctk.CTkFrame(input_panel, fg_color="transparent")
        button_frame.pack(fill="x", padx=15, pady=10)
        ctk.CTkButton(button_frame, text="حفظ البيانات", fg_color="#27ae60", command=save_record).pack(side="right",
                                                                                                       padx=10)
        ctk.CTkButton(button_frame, text="تحديث الجدول", fg_color="#3498db", command=lambda: refresh_table()).pack(
            side="right", padx=10)
        ctk.CTkButton(button_frame, text="طباعة تقرير", fg_color="#8e44ad",
                      command=lambda: self.print_department_report(dept_key, title, path)).pack(side="right", padx=10)

        # جدول العرض
        table_frame = ctk.CTkFrame(content, fg_color="#ffffff", corner_radius=12)
        table_frame.pack(fill="both", expand=True, pady=(10, 0))

        tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=15)
        for col in columns:
            tree.heading(col, text=col)
            tree.column(col, width=150, anchor="center")
        tree.pack(fill="both", expand=True, padx=10, pady=10)

        def refresh_table():
            for item in tree.get_children():
                tree.delete(item)
            try:
                df = pd.read_excel(path, dtype=str).fillna("")
                for _, row in df.iterrows():
                    tree.insert("", "end", values=list(row))
            except Exception as e:
                messagebox.showerror("خطأ", f"تعذر تحديث الجدول: {e}")

        refresh_table()

    def close_department_window(self, dept_key):
        frame_attr = f"{dept_key}_frame"
        if hasattr(self, frame_attr):
            frame = getattr(self, frame_attr)
            if frame is not None:
                frame.destroy()
                setattr(self, frame_attr, None)

    def print_department_report(self, dept_key, title, path):
        try:
            df = pd.read_excel(path, dtype=str).fillna("")
            if df.empty:
                messagebox.showwarning("تنبيه", "لا توجد بيانات للطباعة")
                return
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر قراءة البيانات: {e}")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")],
            title=f"حفظ تقرير {title}",
        )
        if not file_path:
            return

        try:
            self.generate_pdf_general(file_path, df.to_dict('records'), title)
            messagebox.showinfo("نجاح", f"تم حفظ التقرير بنجاح: {file_path}")
            if sys.platform.startswith("win"):
                os.startfile(file_path)
            else:
                import subprocess
                subprocess.Popen(["xdg-open", file_path])
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر إنشاء ملف PDF: {e}")

    def generate_comprehensive_pdf(self, path, report_data, nat_id):
        pdfmetrics.registerFont(TTFont("ArabicFont", "arial.ttf"))
        c = canvas.Canvas(path, pagesize=A4)
        width, height = A4

        header_title = "مديرية التربية و التعليم ببورسعيد"
        header_center = "نظام رؤية التعليم للإدارة الموارد البشرية Edu Vision AI"
        subtitle = f"تقرير شامل عن الموظف - الرقم القومي: {nat_id}"
        printed_at = datetime.now().strftime("%Y-%m-%d %H:%M")

        c.setFont("ArabicFont", 14)
        c.drawRightString(width - 40, height - 50, reshape_arabic(header_title))
        c.drawCentredString(width / 2, height - 80, reshape_arabic(header_center))
        c.drawRightString(width - 40, height - 110, reshape_arabic(subtitle))
        c.drawString(40, height - 50, reshape_arabic(f"تاريخ ووقت الطباعة: {printed_at}"))

        c.line(40, height - 120, width - 40, height - 120)
        y = height - 150

        for section, records in report_data.items():
            if y < 200:
                c.showPage()
                y = height - 80
                c.setFont("ArabicFont", 14)
            c.drawRightString(width - 40, y, reshape_arabic(f"قسم: {section}"))
            y -= 30
            for item in records:
                for key, value in item.items():
                    c.drawRightString(width - 40, y, reshape_arabic(f"{key}: {value}"))
                    y -= 20
                y -= 10
                c.line(40, y, width - 40, y)
                y -= 20
            y -= 30

        footer = "نظام رؤية التعليم للإدارة الموارد البشرية"
        signature = "توقيع الموظف المختص:"
        c.drawCentredString(width / 2, 60, reshape_arabic(footer))
        c.drawString(40, 40, reshape_arabic(signature))
        c.save()

    def search_employee_general(self, nat_id, columns, name_var, job_var):
        if not nat_id:
            name_var.set("")
            job_var.set("")
            return

        employee = self.employee_df[self.employee_df["الرقم القومى"].astype(str).str.contains(nat_id)]
        if not employee.empty:
            name_var.set(employee.iloc[0]["الاسم"])
            job_var.set(employee.iloc[0]["الوظيفة"])
        else:
            name_var.set("")
            job_var.set("")

    def search_employee(self, event=None):
        nat_id = self.search_id_entry.get().strip()
        if not nat_id:
            self.employee_name_var.set("")
            self.employee_job_var.set("")
            return

        employee = self.employee_df[self.employee_df["الرقم القومى"].astype(str).str.contains(nat_id)]
        if not employee.empty:
            self.employee_name_var.set(employee.iloc[0]["الاسم"])
            self.employee_job_var.set(employee.iloc[0]["الوظيفة"])
        else:
            self.employee_name_var.set("")
            self.employee_job_var.set("")

    def add_leave_record(self):
        nat_id = self.search_id_entry.get().strip()
        name = self.employee_name_var.get().strip()
        job = self.employee_job_var.get().strip()
        leave_type = self.leave_type_box.get()
        leave_date = self.leave_date_entry.get().strip()
        start_date = self.leave_start_entry.get().strip()
        end_date = self.leave_end_entry.get().strip()
        status = self.leave_status_box.get()

        if not nat_id or not name or not job:
            messagebox.showwarning("تنبيه", "يجب البحث عن الموظف بالرقم القومى أولاً")
            return

        if not leave_date or not start_date or not end_date:
            messagebox.showwarning("تنبيه", "يرجى تعبئة جميع بيانات الإجازة")
            return

        try:
            datetime.strptime(leave_date, "%Y-%m-%d")
            datetime.strptime(start_date, "%Y-%m-%d")
            datetime.strptime(end_date, "%Y-%m-%d")
        except ValueError:
            messagebox.showerror("خطأ", "تنسيق التواريخ يجب أن يكون YYYY-MM-DD")
            return

        new_row = {
            "الرقم القومى": nat_id,
            "الاسم": name,
            "الوظيفة": job,
            "نوع الاجازة": leave_type,
            "تاريخ الاجازة": leave_date,
            "بداية الاجازة": start_date,
            "نهاية الاجازة": end_date,
            "الحالة": status,
        }
        self.leaves_df = pd.concat([self.leaves_df, pd.DataFrame([new_row])], ignore_index=True)
        self.save_leaves()
        messagebox.showinfo("نجاح", "تم إضافة بيان الإجازة إلى ملف الأجازات بنجاح")
        self.query_leave_status()

    def query_leave_status(self):
        nat_id = self.search_id_entry.get().strip()
        if not nat_id:
            messagebox.showwarning("تنبيه", "يرجى إدخال الرقم القومى للاستعلام")
            return

        results = self.leaves_df[self.leaves_df["الرقم القومى"].astype(str).str.contains(nat_id)]
        self.current_results = []
        self.result_text.configure(state="normal")
        self.result_text.delete("1.0", "end")

        if results.empty:
            self.result_text.insert("end", "لا توجد نتائج مطابقة للموظف.")
        else:
            self.result_text.insert("end", f"نتائج استعلام حالة الموظف - {nat_id}\n")
            self.result_text.insert("end", "=" * 80 + "\n")
            for _, row in results.iterrows():
                self.current_results.append(row.to_dict())
                self.result_text.insert("end", f"الاسم: {row['الاسم']}\n")
                self.result_text.insert("end", f"الوظيفة: {row['الوظيفة']}\n")
                self.result_text.insert("end", f"نوع الاجازة: {row['نوع الاجازة']}\n")
                self.result_text.insert("end", f"تاريخ الإجازة: {row['تاريخ الاجازة']}\n")
                self.result_text.insert("end", f"بداية الإجازة: {row['بداية الاجازة']}\n")
                self.result_text.insert("end", f"نهاية الإجازة: {row['نهاية الاجازة']}\n")
                self.result_text.insert("end", f"الحالة: {row['الحالة']}\n")
                self.result_text.insert("end", "-" * 80 + "\n")

        self.result_text.configure(state="disabled")

    def show_expiration_alert(self):
        soon = self.get_soon_expirations()
        if not soon:
            messagebox.showinfo("تنبيه", "لا توجد إجازات تنتهي خلال 30 يومًا")
            return

        message = "الاجازات التي ستنتهي خلال 30 يومًا:\n"
        for item in soon:
            message += f"{item['الاسم']} - {item['الوظيفة']} - ينتهي {item['نهاية الاجازة']}\n"
        messagebox.showwarning("تنبيه إجازات", message)

    def get_soon_expirations(self):
        soon_list = []
        today = datetime.today()
        for _, row in self.leaves_df.iterrows():
            try:
                end_date = datetime.strptime(row["نهاية الاجازة"], "%Y-%m-%d")
            except Exception:
                continue
            if 0 <= (end_date - today).days <= 30:
                soon_list.append(row.to_dict())
        return soon_list

    def check_expirations(self, *args):
        soon = self.get_soon_expirations()
        if soon:
            self.notice_label.configure(
                text=f"تنبيه: هناك {len(soon)} إجازة/إجازات تنتهي خلال 30 يومًا"
            )
        else:
            self.notice_label.configure(text="لا توجد إشعارات إجازة قريبة في الوقت الحالي")
        if self.notice_label is not None:
            self.root.after(60000, self.check_expirations)

    def print_leave_report(self):
        if not self.current_results:
            messagebox.showwarning("تنبيه", "يرجى عرض نتائج الاستعلام أولاً قبل الطباعة")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")],
            title="حفظ تقرير الإجازة",
        )
        if not file_path:
            return

        try:
            self.generate_pdf(file_path, self.current_results)
            messagebox.showinfo("نجاح", f"تم حفظ التقرير بنجاح: {file_path}")
            if sys.platform.startswith("win"):
                os.startfile(file_path)
            else:
                import subprocess

                subprocess.Popen(["xdg-open", file_path])
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر إنشاء ملف PDF: {e}")

    def generate_pdf(self, path: str, results: list[dict]):
        pdfmetrics.registerFont(TTFont("ArabicFont", "arial.ttf"))
        c = canvas.Canvas(path, pagesize=A4)
        width, height = A4

        header_title = "مديرية التربية و التعليم ببورسعيد"
        header_center = "نظام رؤية التعليم للإدارة الموارد البشرية Edu Vision AI"
        subtitle = "قسم الأجازات"
        printed_at = datetime.now().strftime("%Y-%m-%d %H:%M")

        c.setFont("ArabicFont", 14)
        c.drawRightString(width - 40, height - 50, reshape_arabic(header_title))
        c.drawCentredString(width / 2, height - 80, reshape_arabic(header_center))
        c.drawRightString(width - 40, height - 110, reshape_arabic(subtitle))
        c.drawString(40, height - 50, reshape_arabic(f"تاريخ ووقت الطباعة: {printed_at}"))

        c.line(40, height - 120, width - 40, height - 120)
        y = height - 150

        for item in results:
            if y < 140:
                c.showPage()
                y = height - 80
                c.setFont("ArabicFont", 14)
            c.drawRightString(width - 40, y, reshape_arabic(f"الاسم: {item['الاسم']}"))
            y -= 20
            c.drawRightString(width - 40, y, reshape_arabic(f"الوظيفة: {item['الوظيفة']}"))
            y -= 20
            c.drawRightString(width - 40, y, reshape_arabic(f"الرقم القومى: {item['الرقم القومى']}"))
            y -= 20
            c.drawRightString(width - 40, y, reshape_arabic(f"نوع الاجازة: {item['نوع الاجازة']}"))
            y -= 20
            c.drawRightString(width - 40, y, reshape_arabic(f"تاريخ الاجازة: {item['تاريخ الاجازة']}"))
            y -= 20
            c.drawRightString(width - 40, y, reshape_arabic(f"بداية الاجازة: {item['بداية الاجازة']}"))
            y -= 20
            c.drawRightString(width - 40, y, reshape_arabic(f"نهاية الاجازة: {item['نهاية الاجازة']}"))
            y -= 20
            c.drawRightString(width - 40, y, reshape_arabic(f"الحالة: {item['الحالة']}"))
            y -= 30
            c.line(40, y, width - 40, y)
            y -= 30

        footer = "نظام رؤية التعليم للإدارة الموارد البشرية"
        signature = "توقيع الموظف المختص:"
        c.drawCentredString(width / 2, 60, reshape_arabic(footer))
        c.drawString(40, 40, reshape_arabic(signature))
        c.save()

    def open_hr_management_report(self):
        form = ctk.CTkToplevel(self.root)
        form.title("تقرير إدارة الموارد البشرية")
        form.geometry("800x600")
        form.attributes("-topmost", True)

        ctk.CTkLabel(form, text="أدخل الرقم القومي للموظف:", font=("Times New Roman", 16)).pack(pady=20)

        nat_id_entry = ctk.CTkEntry(form, width=300, justify="right")
        nat_id_entry.pack(pady=10)

        result_text = ctk.CTkTextbox(form, wrap="word")
        result_text.pack(fill="both", expand=True, padx=20, pady=20)

        def search_and_display():
            nat_id = nat_id_entry.get().strip()
            if not nat_id:
                messagebox.showwarning("تنبيه", "يرجى إدخال الرقم القومي")
                return

            self.current_hr_nat_id = nat_id

            report_data = {}
            for key, title in [
                ("leaves", "الأجازات"),
                ("promotions", "الترقيات"),
                ("military", "الشئون العسكرية"),
                ("transfer", "النقل / الندب"),
                ("penalties", "العقوبات"),
                ("annual", "التقارير السنوية"),
            ]:
                path = os.path.join(WORK_DIR, EXCEL_FILES[key])
                try:
                    df = pd.read_excel(path, dtype=str).fillna("")
                    employee_data = df[df["الرقم القومى"].astype(str).str.contains(nat_id)]
                    if not employee_data.empty:
                        report_data[title] = employee_data.to_dict('records')
                except Exception:
                    continue

            self.current_hr_report_data = report_data

            result_text.delete("1.0", "end")
            if not report_data:
                result_text.insert("end", "لا توجد بيانات لهذا الموظف في أي قسم")
            else:
                for section, records in report_data.items():
                    result_text.insert("end", f"قسم: {section}\n")
                    result_text.insert("end", "=" * 50 + "\n")
                    for record in records:
                        for key, value in record.items():
                            result_text.insert("end", f"{key}: {value}\n")
                        result_text.insert("end", "-" * 50 + "\n")
                    result_text.insert("end", "\n")

        button_frame = ctk.CTkFrame(form, fg_color="transparent")
        button_frame.pack(pady=10)

        ctk.CTkButton(button_frame, text="بحث وعرض", fg_color="#27ae60", command=search_and_display).pack(side="left",
                                                                                                          padx=10)
        ctk.CTkButton(button_frame, text="تصدير التقرير", fg_color="#8e44ad", command=self.export_hr_report).pack(
            side="left", padx=10)

    def export_hr_report(self):
        if not self.current_hr_report_data:
            messagebox.showwarning("تنبيه", "يرجى البحث عن موظف أولاً قبل التصدير")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")],
            title="حفظ تقرير إدارة الموارد البشرية",
        )
        if not file_path:
            return

        try:
            self.generate_comprehensive_pdf(file_path, self.current_hr_report_data, self.current_hr_nat_id)
            messagebox.showinfo("نجاح", f"تم تصدير التقرير بنجاح: {file_path}")
            if sys.platform.startswith("win"):
                os.startfile(file_path)
            else:
                import subprocess
                subprocess.Popen(["xdg-open", file_path])
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر تصدير التقرير: {e}")

    def exit_program(self):
        if messagebox.askyesno("خروج", "هل تريد الخروج من البرنامج؟"):
            self.save_leaves()
            self.root.destroy()
            sys.exit()

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    app = EduVisionApp()
    app.run()
