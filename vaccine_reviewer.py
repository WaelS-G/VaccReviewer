import os
import sys
import sqlite3
import datetime
import json
import re
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Border, Side, Font, Alignment
import customtkinter as ctk
from tkinter import filedialog, ttk
from PIL import Image

# Set appearance and theme
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

# ==========================================================================
# BILINGUAL TRANSLATION DICTIONARY (Arabic and English)
# ==========================================================================
I18N = {
    "ar": {
        "app_title": "🛡️ VaxGuard Suite",
        "nav_dashboard": "لوحة التحكم والتحليل",
        "nav_stock_reviewer": "مراجعة وفحص المخزون",
        "nav_averages": "حدود معدل الاستهلاك",
        "nav_ties": "روابط مطابقة الأسماء",
        "nav_batch_verifier": "التحقق من التشغيلات",
        "nav_batch_db": "قاعدة التشغيلات المعتمدة",
        "nav_history": "سجل الفحوصات والتقارير",
        "nav_utilities": "الأدوات والخدمات المساعدة",
        "nav_settings": "إعدادات الفحص والنظام",
        "nav_guide": "دليل المستخدم المساعد",
        "nav_about": "حول المطور (About)",
        "stat_offices": "الوحدات والمكاتب المشمولة",
        "stat_doses": "إجمالي جرعات اللقاحات",
        "stat_batches": "التشغيلات المعتمدة بالدليل",
        "stat_issues": "المكاتب ذات المشاكل",
        "totals_title": "إجماليات اللقاحات",
        "btn_add_avg": "إضافة استهلاك يدوي",
        "btn_import_sheet": "استيراد شيت الاستهلاك السنوي",
        "btn_undo": "تراجع عن آخر استيراد",
        "btn_browse": "تصفح ملفات الإكسيل...",
        "btn_download_temp": "تحميل نموذج شيت الجرد القياسي",
        "btn_check_another": "فحص ملف آخر",
        "btn_export_xlsx": "تصدير كشيت إكسيل (RTL)",
        "btn_export_png": "تصدير كتقرير مصور (PNG)",
        "btn_add_tie": "إضافة رابط اسم مخصص",
        "btn_clear_ties": "حذف جميع روابط الأسماء",
        "btn_save_batch": "حفظ بيانات التشغيلة",
        "btn_clear_db": "مسح قاعدة البيانات بالكامل",
        "btn_close_util": "إغلاق الأداة المساعدة",
        "btn_save_settings": "حفظ إعدادات الفحص",
        "btn_save_capacity": "إضافة / تحديث السعة",
        "btn_save_package": "حفظ باقة الجرعة",
        "btn_add_exception": "إضافة استثناء",
        "btn_export_backup": "تصدير نسخة احتياطية (JSON)",
        "btn_import_backup": "استيراد نسخة احتياطية (JSON)",
        "lbl_ref_date": "مرجع تقييم تاريخ انتهاء الصلاحية:",
        "lbl_excessive": "معامل التخزين الزائد بالمكاتب:",
        "option_current_date": "تاريخ اليوم الحالي للكمبيوتر (تلقائي)",
        "option_custom_date": "تحديد تاريخ مرجعي مخصص للفحص",
        "no_averages": "لا توجد معدلات استهلاك مسجلة حالياً.",
        "no_ties": "لا توجد روابط مطابقة مسجلة حالياً.",
        "no_batches": "لا توجد تشغيلات معتمدة مسجلة حالياً.",
        "no_history": "لا توجد تقارير في السجل حالياً.",
        "no_capacities": "لا توجد سعات مخصصة مسجلة حالياً.",
        "no_packages": "لا توجد باقات جرعات مسجلة حالياً.",
        "col_row": "الصف",
        "col_office": "مكتب الصحة",
        "col_vaccine": "الطعم / اللقاح",
        "col_batch": "التشغيلة",
        "col_expiry": "تاريخ الانتهاء",
        "col_remaining": "الرصيد المتبقي",
        "col_days_left": "الأيام المتبقية",
        "col_status": "حالة الفحص",
        "col_issues": "الملاحظات والتنبيهات المكتشفة",
        "col_avg_consump": "متوسط الاستهلاك الشهري (جرعة)",
        "col_excessive_limit": "حد التخزين الزائد المعتمد",
        "col_category": "الفئة",
        "col_source": "الاسم بالملف المستورد",
        "col_target": "المسمى المقابل المعتمد",
        "col_batch_num": "رقم التشغيلة",
        "col_vaccine_type": "نوع اللقاح",
        "col_expiry_date": "تاريخ الصلاحية",
        "col_verification_status": "حالة التحقق",
        "col_notes": "ملاحظات ونتائج المطابقة",
        "col_manufacturer": "الشركة المصنعة",
        "col_rule": "القاعدة المستثناة",
        "col_vial_doses": "سعة العبوة (جرعة بالزجاجة)",
        "col_target_dose": "مستوى الجرعة",
        "col_missing_vaccines": "الطعوم المتأخرة والناقصة",
        "col_received_vaccines": "الطعوم المتلقاة بالملف",
        "col_vacc_location": "مكان التطعيم",
        "col_birth_date": "تاريخ الميلاد",
        "col_actions": "العمليات",
        "col_total_remaining": "إجمالي المتبقي (جرعة)",
        "col_total_vaccinated": "إجمالي عدد المتطعمين",
        "col_total_wastage": "إجمالي الهادر",
        "col_total_destroyed": "إجمالي التالف المعدم",
        "btn_reexport": "تصدير التقرير مجدداً",
        "btn_close": "إغلاق",
        "confirm_action_lbl": "تأكيد الإجراء",
        "btn_confirm": "تأكيد الإجراء",
        "btn_cancel": "إلغاء",
        "btn_launch_utility": "تشغيل أداة الفحص",
        "btn_close_utility": "إغلاق الأداة",
        "missing_checker_title": "فاحص التطعيمات المتأخرة للأطفال",
        "missing_checker_desc": "مراجعة ملف جرد لقاحات وتطعيمات الأطفال والتحقق من اكتمال الطعوم المقررة لكل جرعة والوقوف على أي تأخيرات.",
    },
    "en": {
        "app_title": "🛡️ VaxGuard Suite",
        "nav_dashboard": "Dashboard & Analytics",
        "nav_stock_reviewer": "Stock Reviewer",
        "nav_averages": "Consumption Averages",
        "nav_ties": "Name Spelling Ties",
        "nav_batch_verifier": "Batch Safety Verifier",
        "nav_batch_db": "Approved Batches DB",
        "nav_history": "Audit & History Log",
        "nav_utilities": "Utilities & Services",
        "nav_settings": "System Settings",
        "nav_guide": "Interactive User Guide",
        "nav_about": "About Developer",
        "stat_offices": "Covered Offices",
        "stat_doses": "Total Vaccine Doses",
        "stat_batches": "Approved Batches",
        "stat_issues": "Offices with Issues",
        "totals_title": "Vaccine Stock Totals",
        "btn_add_avg": "Add Manual Consumption",
        "btn_import_sheet": "Import Annual Consumption Sheet",
        "btn_undo": "Undo Last Import",
        "btn_browse": "Browse Excel Files...",
        "btn_download_temp": "Download Standard Template",
        "btn_check_another": "Verify Another File",
        "btn_export_xlsx": "Export to Excel (RTL)",
        "btn_export_png": "Export to Graphic Card (PNG)",
        "btn_add_tie": "Add Custom Name Tie",
        "btn_clear_ties": "Clear All Spelling Ties",
        "btn_save_batch": "Save Approved Batch",
        "btn_clear_db": "Wipe Approved Batches Database",
        "btn_close_util": "Close Utility Checker",
        "btn_save_settings": "Save Expiry Reference Settings",
        "btn_save_capacity": "Save Vial Capacity",
        "btn_save_package": "Save Package Round Doses",
        "btn_add_exception": "Add Exception Bypass",
        "btn_export_backup": "Export Settings Backup (JSON)",
        "btn_import_backup": "Import Settings Backup (JSON)",
        "lbl_ref_date": "Reference Expiry Evaluation Date:",
        "lbl_excessive": "Excessive Monthly Margin Threshold:",
        "option_current_date": "Current Computer Live Date (Today)",
        "option_custom_date": "Specify Custom Reference Expiry Date",
        "no_averages": "No consumption averages registered currently.",
        "no_ties": "No spelling ties registered currently.",
        "no_batches": "No approved batches registered in guide.",
        "no_history": "No past audit history records found.",
        "no_capacities": "No custom vial capacities registered.",
        "no_packages": "No dose packages registered.",
        "col_row": "Row",
        "col_office": "Office",
        "col_vaccine": "Vaccine",
        "col_batch": "Batch",
        "col_expiry": "Expiry",
        "col_remaining": "Remaining Doses",
        "col_days_left": "Days Left",
        "col_status": "Status",
        "col_issues": "Detected Issues / Alerts",
        "col_avg_consump": "Avg Monthly Consumption (Doses)",
        "col_excessive_limit": "Max Stock Limit",
        "col_category": "Category",
        "col_source": "Original Name in File",
        "col_target": "Approved System Name",
        "col_batch_num": "Batch Number",
        "col_vaccine_type": "Vaccine Type",
        "col_expiry_date": "Expiry Date",
        "col_verification_status": "Verification Result",
        "col_notes": "Matching Notes / Discrepancies",
        "col_manufacturer": "Manufacturer",
        "col_rule": "Exception Rule",
        "col_vial_doses": "Vial Doses Capacity",
        "col_target_dose": "Target Dose Round",
        "col_missing_vaccines": "Overdue & Missing Vaccines",
        "col_received_vaccines": "Received Vaccines in File",
        "col_vacc_location": "Center Location",
        "col_birth_date": "Date of Birth",
        "col_actions": "Actions",
        "col_total_remaining": "Total Remaining (Doses)",
        "col_total_vaccinated": "Total Vaccinated Children",
        "col_total_wastage": "Total Wasted Doses",
        "col_total_destroyed": "Total Destroyed Doses",
        "btn_reexport": "Re-Export Report",
        "btn_close": "Close",
        "confirm_action_lbl": "Confirm Action",
        "btn_confirm": "Confirm Action",
        "btn_cancel": "Cancel",
        "btn_launch_utility": "Launch Checker Utility",
        "btn_close_utility": "Close Utility",
        "missing_checker_title": "Children Overdue Vaccinations Checker",
        "missing_checker_desc": "Audit child vaccination ledgers and check for overdue doses against immunization schedules.",
    }
}


DB_FILE = "vaxguard.db"

ARABIC_FONT = "IBM Plex Sans Arabic"
ENGLISH_FONT = "Outfit"

# Arabic month names mapping
ARABIC_MONTHS = {
    'يناير': 1, 'فبراير': 2, 'مارس': 3, 'أبريل': 4, 'مايو': 5, 'يونيو': 6, 'يونية': 6,
    'يوليو': 7, 'يولية': 7, 'أغسطس': 8, 'سبتمبر': 9, 'أكتوبر': 10, 'نوفمبر': 11, 'ديسمبر': 12
}

def clean_arabic_numbers(val):
    if pd.isna(val):
        return ""
    val_str = str(val).strip()
    # Remove any floating point tail if it ends with .0
    if val_str.endswith(".0"):
        val_str = val_str[:-2]
    arabic_digits = "٠١٢٣٤٥٦٧٨٩"
    translation_table = str.maketrans(arabic_digits, "0123456789")
    return val_str.translate(translation_table)

# ==========================================================================
# DATABASE PERSISTENCE SETUP (SQLite)
# ==========================================================================
def init_db():
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    
    # Batches table
    c.execute('''
        CREATE TABLE IF NOT EXISTS batches (
            batchId TEXT PRIMARY KEY,
            type TEXT,
            manufacturer TEXT,
            expiry TEXT,
            notes TEXT
        )
    ''')
    
    # Monthly averages table
    c.execute('''
        CREATE TABLE IF NOT EXISTS monthly_averages (
            office TEXT,
            vaccine TEXT,
            average INTEGER,
            PRIMARY KEY (office, vaccine)
        )
    ''')
    
    # History tables
    c.execute('''
        CREATE TABLE IF NOT EXISTS stock_history (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            date TEXT,
            filename TEXT,
            totalRows INTEGER,
            totalIssues INTEGER,
            expiredCount INTEGER,
            limitCount INTEGER,
            details TEXT
        )
    ''')
    c.execute('''
        CREATE TABLE IF NOT EXISTS batch_history (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            date TEXT,
            filename TEXT,
            total INTEGER,
            valid INTEGER,
            mismatch INTEGER,
            invalid INTEGER
        )
    ''')
    
    # Settings table
    c.execute('''
        CREATE TABLE IF NOT EXISTS settings (
            key TEXT PRIMARY KEY,
            value TEXT
        )
    ''')
    
    # Rules Config table
    c.execute('''
        CREATE TABLE IF NOT EXISTS rules_config (
            ruleKey TEXT PRIMARY KEY,
            enabled INTEGER
        )
    ''')
    
    # Exceptions table
    c.execute('''
        CREATE TABLE IF NOT EXISTS exceptions (
            office TEXT,
            vaccine TEXT,
            ruleKey TEXT,
            PRIMARY KEY (office, vaccine, ruleKey)
        )
    ''')
    
    # Ties table
    c.execute('''
        CREATE TABLE IF NOT EXISTS ties (
            category TEXT,
            sourceName TEXT,
            targetName TEXT,
            PRIMARY KEY (category, sourceName)
        )
    ''')
    
    # Transactions log table
    c.execute('''
        CREATE TABLE IF NOT EXISTS transactions_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            date TEXT,
            action TEXT,
            payload TEXT
        )
    ''')
    
    # Vaccine capacities table
    c.execute('''
        CREATE TABLE IF NOT EXISTS vaccine_capacities (
            vaccine TEXT PRIMARY KEY,
            dosesPerVial INTEGER
        )
    ''')
    
    # Insert default settings if not exists
    c.execute("INSERT OR IGNORE INTO settings (key, value) VALUES ('refDateType', 'current')")
    c.execute("INSERT OR IGNORE INTO settings (key, value) VALUES ('customRefDate', '')")
    c.execute("INSERT OR IGNORE INTO settings (key, value) VALUES ('excessiveFactor', '1.5')")
    
    # Seed default vaccine capacities
    c.execute("SELECT dosesPerVial FROM vaccine_capacities WHERE vaccine='الثلاثى'")
    row = c.fetchone()
    if not row or row[0] != 1:
        c.execute("DELETE FROM vaccine_capacities")
        defaults = [
            ('MMR', 10),
            ('الثلاثى', 1),
            ('الخماسى', 1),
            ('بى سى جى', 20),
            ('شلل أطفال سابين', 1),
            ('شلل أطفال سولك', 1),
            ('ثنائى', 1),
            ('فيتامين أ 100.000 وحدة دولية', 1),
            ('كبدى B', 1),
            ('فيتامين أ 200.000 وحدة دولية', 1)
        ]
        c.executemany("INSERT INTO vaccine_capacities (vaccine, dosesPerVial) VALUES (?, ?)", defaults)
    
    # Vaccine packages table
    c.execute('''
        CREATE TABLE IF NOT EXISTS vaccine_packages (
            doseLevel TEXT PRIMARY KEY,
            vaccines TEXT
        )
    ''')
    
    c.execute("SELECT COUNT(*) FROM vaccine_packages")
    if c.fetchone()[0] == 0:
        defaults_pkgs = [
            ("صفرية", "شلل أطفال سابين"),
            ("بى سى جى", "بى سى جى"),
            ("الأولى", "الخماسى، شلل أطفال سابين، شلل أطفال سولك"),
            ("الثانية", "الخماسى، شلل أطفال سابين، شلل أطفال سولك"),
            ("الثالثة", "الخماسى، شلل أطفال سابين، شلل أطفال سولك"),
            ("الرابعة", "شلل أطفال سابين"),
            ("الخامسة", "MMR، شلل أطفال سابين"),
            ("المنشطة", "MMR، الثلاثى، شلل أطفال سابين"),
            ("جرعة الميلاد", "كبدى B")
        ]
        c.executemany("INSERT INTO vaccine_packages (doseLevel, vaccines) VALUES (?, ?)", defaults_pkgs)
    
    # Seed rules config
    default_rules = [
        ('expiry', 1),
        ('vial_capacity_match', 1),
        ('wastage_bounds', 1),
        ('zero_usage_mismatch', 1),
        ('excessive_stock', 1),
        ('duplicate_entries', 1)
    ]
    for key, enabled in default_rules:
        c.execute("INSERT OR IGNORE INTO rules_config (ruleKey, enabled) VALUES (?, ?)", (key, enabled))
        
    conn.commit()
    conn.close()

# Helper: DB operations
def get_setting(key, default):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("SELECT value FROM settings WHERE key=?", (key,))
    row = c.fetchone()
    conn.close()
    return row[0] if row else default

def set_setting(key, value):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)", (key, str(value)))
    conn.commit()
    conn.close()

def is_rule_enabled(ruleKey):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("SELECT enabled FROM rules_config WHERE ruleKey=?", (ruleKey,))
    row = c.fetchone()
    conn.close()
    return row[0] == 1 if row else True

def has_exception(office, vaccine, ruleKey):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("SELECT 1 FROM exceptions WHERE office=? AND vaccine=? AND ruleKey=?", (office, vaccine, ruleKey))
    row = c.fetchone()
    conn.close()
    return row is not None

def translate_name(category, name):
    if not name:
        return ""
    clean = str(name).strip()
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("SELECT targetName FROM ties WHERE category=? AND sourceName=?", (category, clean))
    row = c.fetchone()
    conn.close()
    return row[0] if row else clean

# ==========================================================================
# DATE PARSING UTILITIES
# ==========================================================================
def parse_arabic_date(date_val):
    if pd.isna(date_val):
        return None
    if isinstance(date_val, (datetime.date, datetime.datetime)):
        return date_val.date() if isinstance(date_val, datetime.datetime) else date_val
        
    if isinstance(date_val, (int, float)):
        try:
            return pd.to_datetime(date_val, unit='D', origin='1899-12-30').date()
        except:
            return None

    date_str = clean_arabic_numbers(date_val)
    if not date_str:
        return None
        
    date_str = date_str.replace(',', ' ').replace('  ', ' ')
    tokens = date_str.split(' ')
    day, month, year = None, None, None
    
    for t in tokens:
        if t in ['السبت', 'الأحد', 'الاثنين', 'الإثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة']:
            continue
        if t.isdigit():
            num = int(t)
            if 1900 < num < 2100:
                year = num
            elif 1 <= num <= 31:
                day = num
        else:
            for arMonth, idx in ARABIC_MONTHS.items():
                if arMonth in t:
                    month = idx
                    break
                    
    if year is not None and month is not None and day is not None:
        try:
            return datetime.date(year, month, day)
        except ValueError:
            pass
            
    try:
        return pd.to_datetime(date_str).date()
    except:
        return None

def format_date_to_arabic(dt):
    if not dt:
        return '—'
    months = list(ARABIC_MONTHS.keys())
    m_name = months[dt.month - 1]
    return f"{dt.day} , {m_name}, {dt.year}"


# ==========================================================================
# CUSTOM NOTIFICATION / POPUP WINDOWS
# ==========================================================================
class CustomToast(ctk.CTkToplevel):
    def __init__(self, parent, message, is_success=True):
        super().__init__(parent)
        self.title("إشعار")
        self.geometry("340x80")
        self.resizable(False, False)
        self.attributes("-topmost", True)
        self.overrideredirect(True)
        
        # Position toast in bottom right
        parent_x = parent.winfo_x()
        parent_y = parent.winfo_y()
        parent_w = parent.winfo_width()
        parent_h = parent.winfo_height()
        
        x = parent_x + parent_w - 360
        y = parent_y + parent_h - 100
        self.geometry(f"+{x}+{y}")

        color = "#10b981" if is_success else "#f43f5e"
        bg = "#18181b"
        
        self.configure(fg_color=bg)
        
        frame = ctk.CTkFrame(self, fg_color=bg, border_color=color, border_width=1.5, corner_radius=12)
        frame.pack(fill="both", expand=True, padx=4, pady=4)
        
        lbl_icon = ctk.CTkLabel(frame, text="🛡️" if is_success else "⚠️", font=(ENGLISH_FONT, 24), text_color=color)
        lbl_icon.pack(side="right", padx=12)
        
        lbl_text = ctk.CTkLabel(frame, text=message, font=(ARABIC_FONT, 11, "bold"), text_color="#f4f4f5", justify="right")
        lbl_text.pack(side="right", fill="both", expand=True, padx=4)
        
        self.bind("<Button-1>", lambda e: self.destroy())
        frame.bind("<Button-1>", lambda e: self.destroy())
        lbl_text.bind("<Button-1>", lambda e: self.destroy())
        
        self.after(3000, self.destroy)

class CustomConfirm(ctk.CTkToplevel):
    def __init__(self, parent, title, message, on_confirm):
        super().__init__(parent)
        self.title(title)
        self.geometry("380x180")
        self.resizable(False, False)
        self.attributes("-topmost", True)
        self.transient(parent)
        self.grab_set()
        
        x = parent.winfo_x() + (parent.winfo_width() // 2) - 190
        y = parent.winfo_y() + (parent.winfo_height() // 2) - 90
        self.geometry(f"+{x}+{y}")
        
        self.on_confirm = on_confirm
        self.configure(fg_color="#18181b")
        
        lbl_title = ctk.CTkLabel(self, text=title, font=(ARABIC_FONT, 15, "bold"), text_color="#f43f5e")
        lbl_title.pack(pady=(16, 8), padx=20, anchor="ne")
        
        lbl_msg = ctk.CTkLabel(self, text=message, font=(ARABIC_FONT, 12), text_color="#a1a1aa", wraplength=340, justify="right")
        lbl_msg.pack(pady=8, padx=20, anchor="ne")
        
        btn_frame = ctk.CTkFrame(self, fg_color="transparent")
        btn_frame.pack(fill="x", side="bottom", pady=16, padx=20)
        
        btn_cancel = ctk.CTkButton(btn_frame, text="إلغاء", font=(ARABIC_FONT, 12, "bold"), fg_color="#27272a", hover_color="#3f3f46", text_color="#e4e4e7", width=100, command=self.destroy)
        btn_cancel.pack(side="left")
        
        btn_ok = ctk.CTkButton(btn_frame, text="تأكيد", font=(ARABIC_FONT, 12, "bold"), fg_color="#f43f5e", hover_color="#e11d48", text_color="#ffffff", width=100, command=self.confirm_click)
        btn_ok.pack(side="right")
        
    def confirm_click(self):
        self.destroy()
        if self.on_confirm:
            self.on_confirm()

class CustomTieDialog(ctk.CTkToplevel):
    def __init__(self, parent, category, source_name, suggestions, on_submit):
        super().__init__(parent)
        self.title("روابط مطابقة الأسماء الذكية")
        self.geometry("450x260")
        self.resizable(False, False)
        self.attributes("-topmost", True)
        self.transient(parent)
        self.grab_set()
        
        x = parent.winfo_x() + (parent.winfo_width() // 2) - 225
        y = parent.winfo_y() + (parent.winfo_height() // 2) - 130
        self.geometry(f"+{x}+{y}")
        
        self.on_submit = on_submit
        self.configure(fg_color="#18181b")
        
        cat_label = "مكتب الصحة" if category == "office" else "طعم اللقاح"
        
        lbl_title = ctk.CTkLabel(self, text="مساعد مطابقة وربط الأسماء المجهولة", font=(ARABIC_FONT, 14, "bold"), text_color="#fb7185")
        lbl_title.pack(pady=(16, 4), padx=20, anchor="ne")
        
        lbl_msg = ctk.CTkLabel(self, text=f"الاسم المجهول بالملف ({cat_label}):\n\"{source_name}\"", font=(ARABIC_FONT, 12, "bold"), text_color="#ffffff", justify="right")
        lbl_msg.pack(pady=8, padx=20, anchor="ne")
        
        lbl_desc = ctk.CTkLabel(self, text="اختر المسمى المطابق بنظامك لربطه بشكل دائم، أو اتركه فارغاً لإضافته كاسم معتمد:", font=(ARABIC_FONT, 11), text_color="#a1a1aa", wraplength=400, justify="right")
        lbl_desc.pack(pady=4, padx=20, anchor="ne")
        
        options = ["— إضافة كاسم جديد معتمد بالنظام —"] + suggestions
        self.combo = ctk.CTkComboBox(self, values=options, font=(ARABIC_FONT, 12), fg_color="#09090b", border_color="#3f3f46", text_color="#f3f4f6", width=360, state="readonly")
        self.combo.pack(pady=12, padx=20, anchor="ne")
        self.combo.set(options[0])
        
        btn_frame = ctk.CTkFrame(self, fg_color="transparent")
        btn_frame.pack(fill="x", side="bottom", pady=16, padx=20)
        
        btn_cancel = ctk.CTkButton(btn_frame, text="تجاهل", font=(ARABIC_FONT, 12, "bold"), fg_color="#27272a", hover_color="#3f3f46", text_color="#e4e4e7", width=100, command=self.cancel_click)
        btn_cancel.pack(side="left")
        
        btn_ok = ctk.CTkButton(btn_frame, text="حفظ الرابط والربط", font=(ARABIC_FONT, 12, "bold"), fg_color="#10b981", hover_color="#059669", text_color="#ffffff", width=160, command=self.save_click)
        btn_ok.pack(side="right")
        
    def cancel_click(self):
        self.destroy()
        if self.on_submit: self.on_submit(None)
            
    def save_click(self):
        val = self.combo.get()
        res = "" if val == "— إضافة كاسم جديد معتمد بالنظام —" else val
        self.destroy()
        if self.on_submit: self.on_submit(res)


SYSTEM_VACCINES = [
    "فيتامين أ 100.000 وحدة دولية",
    "فيتامين أ 200.000 وحدة دولية",
    "شلل أطفال سولك",
    "الخماسى",
    "MMR",
    "الثلاثى",
    "شلل أطفال سابين",
    "كبدى B",
    "بى سى جى"
]

# ==========================================================================
# MAIN APP CLASS
# ==========================================================================
class VaxGuardSuiteApp(ctk.CTk):
    def t(self, key):
        lang = getattr(self, "language", "ar")
        if lang in I18N and key in I18N[lang]:
            return I18N[lang][key]
        return key

    def __init__(self):
        super().__init__()
        
        # Dynamic font override based on system capabilities
        import tkinter.font as tkfont
        available = tkfont.families()
        global ARABIC_FONT, ENGLISH_FONT
        if ARABIC_FONT not in available:
            ARABIC_FONT = "Segoe UI"
        if ENGLISH_FONT not in available:
            ENGLISH_FONT = "Segoe UI"
            
        self.title("VaxGuard Suite • المنظومة المتكاملة لفحص اللقاحات وتتبع التطعيمات")
        self.geometry("1100x720")
        self.minsize(980, 600)
        
        init_db()
        
        # App Variables
        self.stock_df = None
        self.stock_file_path = ""
        self.stock_mappings = {}
        self.stock_results = []
        
        self.batch_df = None
        self.batch_file_path = ""
        self.batch_mappings = {}
        self.batch_results = []
        
        # Load configs
        self.load_settings()
        
        # Apply custom Treeview style to look modern
        self.style_treeview()
        
        # Create Layout
        self.create_layout()
        
        # Display Dashboard data
        self.refresh_dashboard()

    def style_treeview(self):
        style = ttk.Style()
        style.theme_use("clam")
        
        style.configure("Treeview",
            background="#0a0a0f",
            foreground="#f4f4f9",
            rowheight=36,
            fieldbackground="#0a0a0f",
            borderwidth=0,
            font=(ARABIC_FONT, 10)
        )
        style.map("Treeview",
            background=[("selected", "#8b5cf6")],
            foreground=[("selected", "#ffffff")]
        )
        style.configure("Treeview.Heading",
            background="#1e1b4b",
            foreground="#a78bfa",
            font=(ARABIC_FONT, 10, "bold"),
            borderwidth=0,
            relief="flat",
            padding=8
        )
        style.map("Treeview.Heading",
            background=[("active", "#312e81")],
            foreground=[("active", "#c4b5fd")]
        )

    def recreate_layout(self):
        # Destroy current frames
        if hasattr(self, "sidebar_frame"):
            self.sidebar_frame.destroy()
        if hasattr(self, "main_container"):
            self.main_container.destroy()
            
        # Clear variables
        self.nav_buttons = {}
        self.tab_frames = {}
        
        # Build layout
        self.create_layout()
        self.select_tab("settings")

    def on_lang_changed(self, val):
        lang_code = "ar" if "العربية" in val else "en"
        if lang_code != self.language:
            set_setting("language", lang_code)
            self.language = lang_code
            self.load_settings()
            self.recreate_layout()
    def load_settings(self):
        self.ref_date_type = get_setting('refDateType', 'current')
        self.custom_ref_date_str = get_setting('customRefDate', '')
        self.excessive_factor = float(get_setting('excessiveFactor', '1.5'))
        self.language = get_setting('language', 'ar')
        
        # Apply language alignments
        if self.language == 'ar':
            self.align_side = "right"
            self.opposite_side = "left"
            self.anchor_dir = "ne"
            self.side_anchor = "e"
            self.table_anchor = "e"
        else:
            self.align_side = "left"
            self.opposite_side = "right"
            self.anchor_dir = "nw"
            self.side_anchor = "w"
            self.table_anchor = "w" 

    def create_layout(self):
        self.grid_rowconfigure(0, weight=1)
        
        # Grid column configuration based on layout direction
        if self.language == 'ar':
            self.grid_columnconfigure(0, weight=1)
            self.grid_columnconfigure(1, weight=0)
            sidebar_col = 1
            main_col = 0
        else:
            self.grid_columnconfigure(0, weight=0)
            self.grid_columnconfigure(1, weight=1)
            sidebar_col = 0
            main_col = 1
            
        # Sidebar Navigation
        self.sidebar_frame = ctk.CTkFrame(self, width=240, corner_radius=0, fg_color="#0f111a")
        self.sidebar_frame.grid(row=0, column=sidebar_col, sticky="nsew")
        self.sidebar_frame.grid_propagate(False)
        
        lbl_logo = ctk.CTkLabel(self.sidebar_frame, text="🛡️ VaxGuard Suite", font=(ENGLISH_FONT, 20, "bold"), text_color="#a78bfa")
        lbl_logo.pack(pady=24, padx=16)
        
        self.nav_buttons = {}
        nav_items = [
            ("dashboard", self.t("nav_dashboard"), "chart-line"),
            ("stock_reviewer", self.t("nav_stock_reviewer"), "file-invoice"),
            ("monthly_averages", self.t("nav_averages"), "sliders"),
            ("name_ties", self.t("nav_ties"), "link"),
            ("batch_verifier", self.t("nav_batch_verifier"), "shield-halved"),
            ("batch_db", self.t("nav_batch_db"), "database"),
            ("history", self.t("nav_history"), "clock-rotate-left"),
            ("utilities", self.t("nav_utilities"), "laptop-medical"),
            ("settings", self.t("nav_settings"), "gear"),
            ("user_guide", self.t("nav_guide"), "book"),
            ("about", self.t("nav_about"), "circle-user")
        ]
        
        for key, name, icon in nav_items:
            btn = ctk.CTkButton(
                self.sidebar_frame,
                text=name,
                font=(ARABIC_FONT, 12, "bold"),
                anchor=self.side_anchor,
                height=40,
                corner_radius=12,
                fg_color="transparent",
                text_color="#a1a1aa",
                hover_color="#1e293b",
                command=lambda k=key: self.select_tab(k)
            )
            btn.pack(fill="x", padx=12, pady=3)
            self.nav_buttons[key] = btn
            
        lbl_sub = ctk.CTkLabel(self.sidebar_frame, text="VaxGuard persistent database", font=(ENGLISH_FONT, 10), text_color="#64748b")
        lbl_sub.pack(side="bottom", pady=20)
        
        # Main Workspace
        self.main_container = ctk.CTkFrame(self, fg_color="#07070a", corner_radius=0)
        self.main_container.grid(row=0, column=main_col, sticky="nsew")
        self.main_container.grid_rowconfigure(0, weight=1)
        self.main_container.grid_columnconfigure(0, weight=1)
        
        # Create Tab Frames
        self.tab_frames = {}
        self.tab_frames["dashboard"] = self.create_dashboard_tab()
        self.tab_frames["stock_reviewer"] = self.create_stock_reviewer_tab()
        self.tab_frames["monthly_averages"] = self.create_monthly_averages_tab()
        self.tab_frames["name_ties"] = self.create_name_ties_tab()
        self.tab_frames["batch_verifier"] = self.create_batch_verifier_tab()
        self.tab_frames["batch_db"] = self.create_batch_db_tab()
        self.tab_frames["history"] = self.create_history_tab()
        self.tab_frames["utilities"] = self.create_utilities_tab()
        self.tab_frames["settings"] = self.create_settings_tab()
        self.tab_frames["user_guide"] = self.create_user_guide_tab()
        self.tab_frames["about"] = self.create_about_tab()
        
        self.select_tab("dashboard")

    def select_tab(self, tab_key):
        for key, frame in self.tab_frames.items():
            if key == tab_key:
                frame.grid(row=0, column=0, sticky="nsew")
                self.nav_buttons[key].configure(fg_color="#2d1f4d", text_color="#a78bfa")
            else:
                frame.grid_forget()
                self.nav_buttons[key].configure(fg_color="transparent", text_color="#a1a1aa")
                
        # Load tables data when tabs selected
        if tab_key == "monthly_averages":
            self.load_monthly_averages_table()
        elif tab_key == "name_ties":
            self.load_ties_table()
        elif tab_key == "batch_db":
            self.load_batch_db_table()
        elif tab_key == "history":
            self.load_history_list()
        elif tab_key == "dashboard":
            self.refresh_dashboard()

    def get_evaluation_date(self):
        if self.ref_date_type == "custom" and self.custom_ref_date_str:
            try:
                return datetime.datetime.strptime(self.custom_ref_date_str, "%Y-%m-%d").date()
            except:
                pass
        return datetime.date.today()

    # ==========================================================================
    # TAB CREATION: DASHBOARD
    # ==========================================================================
    def create_dashboard_tab(self):
        frame = ctk.CTkFrame(self.main_container, fg_color="transparent")
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(2, weight=1)
        
        lbl_head = ctk.CTkLabel(frame, text="لوحة التحكم والتحليل الإحصائي للمخزون", font=(ARABIC_FONT, 18, "bold"), text_color="#f4f4f5")
        lbl_head.grid(row=0, column=0, sticky="ne", padx=32, pady=(24, 8))
        
        # Stats Row
        stats_frame = ctk.CTkFrame(frame, fg_color="transparent")
        stats_frame.grid(row=1, column=0, sticky="nwe", padx=32, pady=12)
        stats_frame.grid_columnconfigure((0, 1, 2, 3), weight=1)
        
        self.dash_cards = {}
        cards_data = [
            ("offices", "المكاتب المسجلة", "#8b5cf6"),
            ("doses", "إجمالي الجرعات", "#10b981"),
            ("batches", "التشغيلات المعتمدة", "#f59e0b"),
            ("issues", "المخالفات المكتشفة", "#f43f5e")
        ]
        
        for idx, (key, title, color) in enumerate(cards_data):
            card = ctk.CTkFrame(stats_frame, fg_color="#111322", border_color=color, border_width=1, corner_radius=16)
            card.grid(row=0, column=idx, padx=6, pady=6, sticky="nsew")
            
            lbl_title = ctk.CTkLabel(card, text=title, font=(ARABIC_FONT, 10), text_color="#94a3b8")
            lbl_title.pack(pady=(12, 2), padx=12, anchor="ne")
            
            lbl_val = ctk.CTkLabel(card, text="0", font=(ENGLISH_FONT, 20, "bold"), text_color=color)
            lbl_val.pack(pady=(2, 12), padx=12, anchor="ne")
            self.dash_cards[key] = lbl_val
            
        # Analysis bottom list
        bot_frame = ctk.CTkFrame(frame, fg_color="#111827", corner_radius=16)
        bot_frame.grid(row=2, column=0, sticky="nsew", padx=32, pady=(12, 24))
        
        lbl_exp = ctk.CTkLabel(bot_frame, text="لقاحات تقترب من تاريخ انتهاء الصلاحية بالمخازن", font=(ARABIC_FONT, 13, "bold"), text_color="#a78bfa")
        lbl_exp.pack(pady=12, padx=16, anchor="ne")
        
        self.dash_tree = ttk.Treeview(bot_frame, columns=("office", "vaccine", "batch", "expiry", "remaining", "threat"), show="headings", height=8)
        self.dash_tree.heading("office", text="مكتب الصحة", anchor="e")
        self.dash_tree.heading("vaccine", text="الطعم / اللقاح", anchor="e")
        self.dash_tree.heading("batch", text="التشغيلة", anchor="center")
        self.dash_tree.heading("expiry", text="تاريخ الانتهاء", anchor="center")
        self.dash_tree.heading("remaining", text="الرصيد", anchor="center")
        self.dash_tree.heading("threat", text="الخطورة", anchor="center")
        
        self.dash_tree.pack(side="right", fill="both", expand=True, padx=(0, 16), pady=(4, 16))
        dash_scroll = ctk.CTkScrollbar(bot_frame, command=self.dash_tree.yview)
        dash_scroll.pack(side="left", fill="y", pady=(4, 16), padx=(16, 0))
        self.dash_tree.configure(yscrollcommand=dash_scroll.set)
        
        return frame

    def refresh_dashboard(self):
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        
        # 1. Total active offices in averages
        c.execute("SELECT COUNT(DISTINCT office) FROM monthly_averages")
        self.dash_cards["offices"].configure(text=str(c.fetchone()[0]))
        
        # 2. Total batches
        c.execute("SELECT COUNT(*) FROM batches")
        self.dash_cards["batches"].configure(text=str(c.fetchone()[0]))
        
        # 3. Sum of doses & last issues count from last history item
        c.execute("SELECT totalIssues, totalRows FROM stock_history ORDER BY id DESC LIMIT 1")
        row = c.fetchone()
        issues_count = row[0] if row else 0
        self.dash_cards["issues"].configure(text=str(issues_count))
        
        # Check total doses in sqlite (averages sum as approximation if no review done)
        c.execute("SELECT SUM(average) FROM monthly_averages")
        sum_avg = c.fetchone()[0] or 0
        self.dash_cards["doses"].configure(text=f"{sum_avg:,}")
        
        # Populate dashboard closest expiry dates
        for row in self.dash_tree.get_children():
            self.dash_tree.delete(row)
            
        c.execute("SELECT batchId, type, expiry FROM batches")
        all_batches = c.fetchall()
        conn.close()
        
        parsed_batches = []
        for b_id, b_type, exp_str in all_batches:
            dt = parse_arabic_date(exp_str)
            if dt:
                parsed_batches.append((b_id, b_type, dt))
                
        parsed_batches.sort(key=lambda x: x[2])
        
        for b_id, b_type, dt in parsed_batches[:5]:
            today = datetime.date.today()
            days = (dt - today).days
            threat = "انتهاء قريب" if days <= 90 else "صالح وآمن"
            if days < 0: threat = "منتهي الصلاحية"
            
            self.dash_tree.insert("", "end", values=(
                "الوحدات المشتركة",
                b_type,
                b_id,
                format_date_to_arabic(dt),
                "—",
                threat
            ))

    # ==========================================================================
    # TAB CREATION: STOCK REVIEWER
    # ==========================================================================
    def create_stock_reviewer_tab(self):
        frame = ctk.CTkFrame(self.main_container, fg_color="transparent")
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(0, weight=1)
        
        self.stock_work_area = ctk.CTkFrame(frame, fg_color="transparent")
        self.stock_work_area.grid(row=0, column=0, sticky="nsew")
        
        self.load_stock_file_layout()
        return frame

    def load_stock_file_layout(self):
        for widget in self.stock_work_area.winfo_children():
            widget.destroy()
            
        box = ctk.CTkFrame(self.stock_work_area, fg_color="#111827", corner_radius=20, width=500, height=280)
        box.pack(pady=100, padx=50)
        box.pack_propagate(False)
        
        lbl_icon = ctk.CTkLabel(box, text="📊", font=(ENGLISH_FONT, 48))
        lbl_icon.pack(pady=(32, 8))
        
        lbl_title = ctk.CTkLabel(box, text="اختر ملف إكسيل لجرد المخزون والتحقق منه", font=(ARABIC_FONT, 14, "bold"), text_color="#f3f4f6")
        lbl_title.pack(pady=4)
        
        btn_browse = ctk.CTkButton(box, text="تصفح ملفات الجهاز (.xlsx)", font=(ARABIC_FONT, 12, "bold"), fg_color="#8b5cf6", hover_color="#7c3aed", command=self.load_stock_file)
        btn_browse.pack(pady=(20, 6))

        btn_tmpl = ctk.CTkButton(box, text="تحميل نموذج جرد معتمد (.xlsx)", font=(ARABIC_FONT, 11), fg_color="transparent", text_color="#10b981", hover_color="#1e293b", command=self.download_stock_template)
        btn_tmpl.pack(pady=4)

    def load_stock_file(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx;*.xls")])
        if not file_path:
            return
            
        self.stock_file_path = file_path
        
        try:
            self.stock_df = pd.read_excel(file_path)
            self.render_stock_mapping_ui()
        except Exception as e:
            CustomToast(self, f"فشل تحميل الملف: {str(e)}", is_success=False)

    def render_stock_mapping_ui(self):
        for widget in self.stock_work_area.winfo_children():
            widget.destroy()
            
        lbl_head = ctk.CTkLabel(self.stock_work_area, text="تطابق وتعيين أعمدة فحص المخزون", font=(ARABIC_FONT, 16, "bold"), text_color="#a78bfa")
        lbl_head.pack(pady=(20, 4), anchor="ne", padx=32)
        
        lbl_file = ctk.CTkLabel(self.stock_work_area, text=f"الملف المستهدف: {os.path.basename(self.stock_file_path)}", font=(ARABIC_FONT, 11), text_color="#94a3b8")
        lbl_file.pack(pady=2, anchor="ne", padx=32)
        
        # Scrollable mapping frame
        scroll = ctk.CTkScrollableFrame(self.stock_work_area, fg_color="#111827", corner_radius=16)
        scroll.pack(fill="both", expand=True, padx=32, pady=(12, 16))
        
        system_fields = [
            ("office", "مكتب الصحة / الوحدة الصحية *"),
            ("vaccine", "نوع الطعم / اللقاح المذكور *"),
            ("remaining", "الرصيد المتبقي (جرعة) *"),
            ("vaccinated", "عدد المتطعمين الموثق *"),
            ("wastage", "كمية الفاقد الهادر"),
            ("destroyed", "كمية التالف المعدم"),
            ("batchId", "رقم التشغيلة بالملف"),
            ("entryDate", "تاريخ الدخول / التسجيل"),
            ("expiry", "تاريخ انتهاء صلاحية اللقاح *")
        ]
        
        self.stock_mapping_combos = {}
        headers = ["— تجاهل هذا الحقل —"] + list(self.stock_df.columns)
        
        for key, name in system_fields:
            item_frame = ctk.CTkFrame(scroll, fg_color="transparent")
            item_frame.pack(fill="x", pady=6, padx=8)
            
            lbl_f = ctk.CTkLabel(item_frame, text=name, font=(ARABIC_FONT, 12), text_color="#f3f4f6", width=220, anchor="e")
            lbl_f.pack(side="right", padx=12)
            
            combo = ctk.CTkComboBox(item_frame, values=headers, font=(ARABIC_FONT, 11), fg_color="#09090b", border_color="#3f3f46", text_color="#e4e4e7", width=260, state="readonly")
            combo.pack(side="left", padx=12)
            
            # Smart Guess
            guess = "— تجاهل هذا الحقل —"
            h_lows = [str(h).lower() for h in self.stock_df.columns]
            for h in self.stock_df.columns:
                hl = str(h).lower()
                if key == 'office' and ('مكتب' in hl or 'office' in hl or 'جهة' in hl): guess = h
                elif key == 'vaccine' and ('طعم' in hl or 'لقاح' in hl or 'vacc' in hl or 'اسم' in hl): guess = h
                elif key == 'remaining' and ('متبق' in hl or 'رصيد' in hl or 'remain' in hl): guess = h
                elif key == 'vaccinated' and ('متطعم' in hl or 'تطعيم' in hl or 'vac_count' in hl or 'جرعات معطاة' in hl): guess = h
                elif key == 'wastage' and ('هادر' in hl or 'waste' in hl): guess = h
                elif key == 'destroyed' and ('معدم' in hl or 'عدم' in hl or 'destroy' in hl): guess = h
                elif key == 'batchId' and ('تشغيل' in hl or 'batch' in hl or 'lot' in hl): guess = h
                elif key == 'entryDate' and ('دخول' in hl or 'entry' in hl or 'reg_date' in hl or 'تاريخ الدخول' in hl): guess = h
                elif key == 'expiry' and ('انتهاء' in hl or 'صلاحية' in hl or 'exp' in hl): guess = h
                
            combo.set(guess)
            self.stock_mapping_combos[key] = combo
            
        btn_run = ctk.CTkButton(self.stock_work_area, text="بدء مراجعة وفحص مخزون الوحدات المكتمل", font=(ARABIC_FONT, 14, "bold"), fg_color="#10b981", hover_color="#059669", height=42, command=self.run_stock_review)
        btn_run.pack(fill="x", padx=32, pady=(8, 20))

    def run_stock_review(self):
        office_col = self.stock_mapping_combos["office"].get()
        vaccine_col = self.stock_mapping_combos["vaccine"].get()
        remaining_col = self.stock_mapping_combos["remaining"].get()
        vaccinated_col = self.stock_mapping_combos["vaccinated"].get()
        expiry_col = self.stock_mapping_combos["expiry"].get()
        
        wastage_col = self.stock_mapping_combos["wastage"].get()
        destroyed_col = self.stock_mapping_combos["destroyed"].get()
        batch_col = self.stock_mapping_combos["batchId"].get()
        entry_date_col = self.stock_mapping_combos["entryDate"].get()
        
        ignore_val = "— تجاهل هذا الحقل —"
        if office_col == ignore_val or vaccine_col == ignore_val or remaining_col == ignore_val or vaccinated_col == ignore_val or expiry_col == ignore_val:
            CustomToast(self, "يرجى ربط كافة الأعمدة الإجبارية للبدء بالفحص", is_success=False)
            return

        evaluation_date = self.get_evaluation_date()
        self.stock_results = []
        offenders = set()
        total_issues = 0
        expired_count = 0
        limit_count = 0
        
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("SELECT office, vaccine, average FROM monthly_averages")
        averages_list = {(row[0], row[1]): row[2] for row in c.fetchall()}
        
        c.execute("SELECT vaccine, dosesPerVial FROM vaccine_capacities")
        capacities_map = {row[0].lower(): row[1] for row in c.fetchall()}
        conn.close()
        
        newly_found_combos = []

        # Pre-calculate duplicate entries counts
        dup_counts = {}
        if is_rule_enabled('duplicate_entries'):
            for idx, row in self.stock_df.iterrows():
                raw_office = str(row[office_col]).strip() if pd.notna(row[office_col]) else ""
                raw_vaccine = str(row[vaccine_col]).strip() if pd.notna(row[vaccine_col]) else ""
                if not raw_office or not raw_vaccine:
                    continue
                office = translate_name("office", raw_office)
                vaccine = translate_name("vaccine", raw_vaccine)
                batch_id = str(row[batch_col]).strip() if batch_col != ignore_val and pd.notna(row[batch_col]) else ""
                entry_date_raw = row[entry_date_col] if entry_date_col != ignore_val and pd.notna(row[entry_date_col]) else ""
                entry_date = str(entry_date_raw).strip()
                
                dup_key = (office.lower(), vaccine.lower(), batch_id.lower(), entry_date.lower())
                dup_counts[dup_key] = dup_counts.get(dup_key, 0) + 1

        for idx, row in self.stock_df.iterrows():
            raw_office = str(row[office_col]).strip() if pd.notna(row[office_col]) else ""
            raw_vaccine = str(row[vaccine_col]).strip() if pd.notna(row[vaccine_col]) else ""
            
            if not raw_office or not raw_vaccine:
                continue
                
            # Apply ties name connection
            office = translate_name("office", raw_office)
            vaccine = translate_name("vaccine", raw_vaccine)
            
            remaining_str = clean_arabic_numbers(row[remaining_col])
            remaining = int(remaining_str) if remaining_str else 0
            
            vaccinated_str = clean_arabic_numbers(row[vaccinated_col])
            vaccinated = int(vaccinated_str) if vaccinated_str else 0
            
            expiry_raw = row[expiry_col]
            
            wastage_str = clean_arabic_numbers(row[wastage_col]) if wastage_col != ignore_val else ""
            wastage = int(wastage_str) if wastage_str else 0
            
            destroyed_str = clean_arabic_numbers(row[destroyed_col]) if destroyed_col != ignore_val else ""
            destroyed = int(destroyed_str) if destroyed_str else 0
            batch_id = str(row[batch_col]).strip() if batch_col != ignore_val and pd.notna(row[batch_col]) else ""
            entry_date_raw = row[entry_date_col] if entry_date_col != ignore_val and pd.notna(row[entry_date_col]) else ""
            entry_date = str(entry_date_raw).strip()
            
            row_issues = []
            issue_types = [] # 'expired', 'capacity', 'wastage', 'excessive', 'duplicate'
            is_expired = False
            
            # Exception Rule Check
            def is_excepted(rule_key):
                return has_exception(office, vaccine, rule_key)

            # 1. Expiration check
            if is_rule_enabled('expiry') and not is_excepted('expiry'):
                expiry_date = parse_arabic_date(expiry_raw)
                if expiry_date is None:
                    row_issues.append("صيغة تاريخ انتهاء الصلاحية فارغة أو غير صالحة")
                    issue_types.append('expired')
                else:
                    if expiry_date < evaluation_date:
                        row_issues.append(f"لقاح منتهي الصلاحية ({format_date_to_arabic(expiry_date)})")
                        is_expired = True
                        expired_count += 1
                        issue_types.append('expired')
            else:
                expiry_date = parse_arabic_date(expiry_raw)
                        
            # 2. Dynamic Vial Capacity Match Check (replaces hardcoded MMR and BCG rules)
            if is_rule_enabled('vial_capacity_match') and not is_excepted('vial_capacity_match'):
                matched_cap = 1
                for c_name, doses in capacities_map.items():
                    if c_name in vaccine.lower() or vaccine.lower() in c_name:
                        matched_cap = doses
                        break
                if matched_cap > 1:
                    if remaining % matched_cap != 0:
                        row_issues.append(f"رصيد طعم {vaccine} المتبقي ({remaining}) ليس مضاعفاً لسعة العبوة ({matched_cap} جرعة)")
                        issue_types.append('capacity')
                
            # 3. Wastage & Destroyed bounds
            vacc_lower = vaccine.lower()
            is_mmr = "mmr" in vacc_lower
            is_bcg = "بى سى جى" in vacc_lower or "bcg" in vacc_lower
            is_sabin = "سبي" in vacc_lower or "سابين" in vacc_lower or "sabin" in vacc_lower or "شلل أطفال سابين" in vacc_lower
            
            if is_rule_enabled('wastage_bounds') and not is_excepted('wastage_bounds'):
                if not is_mmr and not is_bcg:
                    if destroyed > 0:
                        row_issues.append(f"غير مسموح بوجود كميات معدمة تالفة ({destroyed}) لطعم {vaccine}")
                        issue_types.append('wastage')
                    if not is_sabin and wastage > 0:
                        row_issues.append(f"غير مسموح بوجود فاقد هادر ({wastage}) لطعم {vaccine}")
                        issue_types.append('wastage')
                        
            # 4. Zero usage check
            if is_rule_enabled('zero_usage_mismatch') and not is_excepted('zero_usage_mismatch'):
                if vaccinated == 0 and (wastage > 0 or destroyed > 0):
                    row_issues.append(f"لا يمكن وجود فاقد/تالف (هادر: {wastage}، معدم: {destroyed}) مع عدم وجود متطعمين")
                    issue_types.append('wastage')
                
            # 5. Excessive stock check
            if is_rule_enabled('excessive_stock') and not is_excepted('excessive_stock'):
                combo_key = (office, vaccine)
                if combo_key in averages_list:
                    limit = averages_list[combo_key] * self.excessive_factor
                    if remaining > limit:
                        row_issues.append(f"رصيد زائد ({remaining}) يتجاوز الحد المسموح ({round(limit)}) لمتوسط استهلاك {averages_list[combo_key]}")
                        limit_count += 1
                        issue_types.append('excessive')
                else:
                    newly_found_combos.append((office, vaccine, 0))

            # 6. Duplicate check (Preventing distribution mistakes)
            if is_rule_enabled('duplicate_entries') and not is_excepted('duplicate_entries'):
                dup_key = (office.lower(), vaccine.lower(), batch_id.lower(), entry_date.lower())
                if dup_counts.get(dup_key, 0) > 1:
                    row_issues.append("تكرار إدخال البيانات: يوجد سجل مكرر مسبقاً بنفس رقم التشغيلة وتاريخ الدخول للوحدة")
                    issue_types.append('duplicate')

            if len(row_issues) > 0:
                offenders.add(office)
                total_issues += len(row_issues)
                
            original_row_dict = {h: row[h] for h in self.stock_df.columns}
            
            self.stock_results.append({
                "rowNum": idx + 2,
                "office": office,
                "vaccine": vaccine,
                "batchId": batch_id,
                "expiryText": str(expiry_raw),
                "expiryDate": expiry_date,
                "remaining": remaining,
                "vaccinated": vaccinated,
                "wastage": wastage,
                "destroyed": destroyed,
                "issues": row_issues,
                "issueTypes": issue_types,
                "isExpired": is_expired,
                "originalRow": original_row_dict
            })
            
        # Save newly discovered offices & vaccines
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        if newly_found_combos:
            c.executemany("INSERT OR IGNORE INTO monthly_averages (office, vaccine, average) VALUES (?, ?, ?)", newly_found_combos)
            conn.commit()
            
        # Log this stock review in history database
        history_details_json = json.dumps([{
            "office": r["office"], "vaccine": r["vaccine"], "issues": r["issues"]
        } for r in self.stock_results if len(r["issues"]) > 0], ensure_ascii=False)
        
        c.execute('''
            INSERT INTO stock_history (date, filename, totalRows, totalIssues, expiredCount, limitCount, details)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        ''', (
            datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            os.path.basename(self.stock_file_path),
            len(self.stock_results),
            total_issues,
            expired_count,
            limit_count,
            history_details_json
        ))
        
        conn.commit()
        conn.close()
        
        # Display Results
        self.render_stock_results_ui(total_issues, len(offenders), expired_count)

    def render_stock_results_ui(self, total_issues, offices_cnt, expired_cnt):
        for widget in self.stock_work_area.winfo_children():
            widget.destroy()
            
        scroll = ctk.CTkScrollableFrame(self.stock_work_area, fg_color="transparent")
        scroll.pack(fill="both", expand=True)
            
        lbl_head = ctk.CTkLabel(scroll, text="نتائج مراجعة مخزون المكاتب والوحدات", font=(ARABIC_FONT, 15, "bold"), text_color="#a78bfa")
        lbl_head.pack(pady=12, anchor="ne", padx=20)
        
        summary_text = f"تم فحص {len(self.stock_results)} سجل. العثور على {total_issues} مخالفة عبر {offices_cnt} مكتب صحي."
        lbl_sum = ctk.CTkLabel(scroll, text=summary_text, font=(ARABIC_FONT, 12), text_color="#d1d5db")
        lbl_sum.pack(pady=4, anchor="ne", padx=20)
        
        # Actions bar
        actions_bar = ctk.CTkFrame(scroll, fg_color="transparent")
        actions_bar.pack(fill="x", padx=20, pady=10)
        
        btn_export_all = ctk.CTkButton(actions_bar, text="تصدير التقرير بالكامل (RTL)", font=(ARABIC_FONT, 12, "bold"), fg_color="#10b981", hover_color="#059669", command=lambda: self.export_stock_reviewer_excel(True))
        btn_export_all.pack(side="right", padx=6)
        
        btn_export_issues = ctk.CTkButton(actions_bar, text="تصدير المخالفات فقط", font=(ARABIC_FONT, 12, "bold"), fg_color="#f59e0b", hover_color="#d97706", command=lambda: self.export_stock_reviewer_excel(False))
        btn_export_issues.pack(side="right", padx=6)

        btn_export_png = ctk.CTkButton(actions_bar, text="تصدير كصورة (PNG)", font=(ARABIC_FONT, 12, "bold"), fg_color="#ec4899", hover_color="#db2777", command=self.export_results_png)
        btn_export_png.pack(side="right", padx=6)
        
        btn_new_check = ctk.CTkButton(actions_bar, text="فحص ملف آخر", font=(ARABIC_FONT, 12, "bold"), fg_color="#4b5563", hover_color="#374151", command=self.load_stock_file)
        btn_new_check.pack(side="left", padx=6)
        
        res_frame = ctk.CTkFrame(scroll, fg_color="transparent")
        res_frame.pack(fill="both", expand=True, padx=20, pady=10)
        
        self.results_tree = ttk.Treeview(res_frame, columns=("row", "office", "vaccine", "remaining", "status", "issues"), show="headings", height=12)
        self.results_tree.heading("row", text="الصف", anchor="center")
        self.results_tree.heading("office", text="مكتب الصحة", anchor="e")
        self.results_tree.heading("vaccine", text="الطعم", anchor="e")
        self.results_tree.heading("remaining", text="المتبقي", anchor="center")
        self.results_tree.heading("status", text="حالة الفحص", anchor="center")
        self.results_tree.heading("issues", text="الملاحظات والتنبيهات المكتشفة", anchor="e")
        
        self.results_tree.column("row", width=60, anchor="center")
        self.results_tree.column("remaining", width=80, anchor="center")
        self.results_tree.column("status", width=100, anchor="center")
        self.results_tree.column("issues", width=380, anchor="e")
        
        for r in self.stock_results:
            status = "سليم"
            tag = "clean"
            if r["isExpired"]:
                status = "منتهي الصلاحية"
                tag = "expired"
            elif len(r["issues"]) > 0:
                status = "به مخالفات"
                tag = "issue"
                
            self.results_tree.insert("", "end", values=(
                r["rowNum"],
                r["office"],
                r["vaccine"],
                r["remaining"],
                status,
                " | ".join(r["issues"]) if len(r["issues"]) > 0 else "مطابق للمواصفات"
            ), tags=(tag,))
            
        self.results_tree.tag_configure("expired", background="#451a21", foreground="#f87171")
        self.results_tree.tag_configure("issue", background="#453115", foreground="#fbbf24")
        self.results_tree.tag_configure("clean", background="#111827", foreground="#f3f4f6")
        
        self.results_tree.pack(side="right", fill="both", expand=True)
        results_scroll = ctk.CTkScrollbar(res_frame, command=self.results_tree.yview)
        results_scroll.pack(side="left", fill="y")
        self.results_tree.configure(yscrollcommand=results_scroll.set)

        # Totals / Aggregations Box
        totals_box = ctk.CTkFrame(scroll, fg_color="#111827", corner_radius=16)
        totals_box.pack(fill="both", expand=True, padx=20, pady=20)
        
        lbl_tot_title = ctk.CTkLabel(totals_box, text="كشوف إجماليات اللقاحات والطعوم", font=(ARABIC_FONT, 13, "bold"), text_color="#a78bfa")
        lbl_tot_title.pack(anchor="ne", padx=24, pady=(16, 6))
        
        tot_actions = ctk.CTkFrame(totals_box, fg_color="transparent")
        tot_actions.pack(fill="x", padx=24, pady=6)
        
        lbl_office_filter = ctk.CTkLabel(tot_actions, text="تصفية حسب المكتب الصحي:", font=(ARABIC_FONT, 11), text_color="#a1a1aa")
        lbl_office_filter.pack(side="right", padx=6)
        
        offices = ["كافة المكاتب الصحية (الكل)"] + sorted(list(set([r["office"] for r in self.stock_results if r.get("office")])))
        
        self.combo_totals_office = ctk.CTkComboBox(tot_actions, values=offices, font=(ARABIC_FONT, 11), fg_color="#09090b", border_color="#3f3f46", text_color="#e4e4e7", width=220, state="readonly", command=lambda v: self.update_python_totals())
        self.combo_totals_office.pack(side="right", padx=12)
        self.combo_totals_office.set(offices[0])
        
        btn_tot_excel = ctk.CTkButton(tot_actions, text="تصدير الإجماليات (XLSX)", font=(ARABIC_FONT, 11, "bold"), fg_color="#10b981", hover_color="#059669", width=140, command=self.export_totals_excel_click)
        btn_tot_excel.pack(side="left", padx=6)
        
        btn_tot_png = ctk.CTkButton(tot_actions, text="تصدير كصورة (PNG)", font=(ARABIC_FONT, 11, "bold"), fg_color="#f43f5e", hover_color="#e11d48", width=120, command=self.export_totals_png_click)
        btn_tot_png.pack(side="left", padx=6)
        
        tot_tbl_frame = ctk.CTkFrame(totals_box, fg_color="#0a0a0f", corner_radius=12)
        tot_tbl_frame.pack(fill="both", expand=True, padx=24, pady=(8, 16))
        
        self.tot_tree = ttk.Treeview(tot_tbl_frame, columns=("vaccine", "remaining", "vaccinated", "wastage", "destroyed"), show="headings", height=6)
        self.tot_tree.heading("vaccine", text="الطعم / اللقاح", anchor="e")
        self.tot_tree.heading("remaining", text="إجمالي المتبقي (جرعة)", anchor="center")
        self.tot_tree.heading("vaccinated", text="إجمالي المتطعمين", anchor="center")
        self.tot_tree.heading("wastage", text="إجمالي الهادر", anchor="center")
        self.tot_tree.heading("destroyed", text="إجمالي المعدم", anchor="center")
        
        self.tot_tree.column("vaccine", width=180, anchor="e")
        self.tot_tree.column("remaining", width=140, anchor="center")
        self.tot_tree.column("vaccinated", width=140, anchor="center")
        self.tot_tree.column("wastage", width=120, anchor="center")
        self.tot_tree.column("destroyed", width=120, anchor="center")
        self.tot_tree.pack(side="right", fill="both", expand=True, padx=(0, 8), pady=8)
        tot_scroll = ctk.CTkScrollbar(tot_tbl_frame, command=self.tot_tree.yview)
        tot_scroll.pack(side="left", fill="y", pady=8, padx=(8, 0))
        self.tot_tree.configure(yscrollcommand=tot_scroll.set)
        
        self.update_python_totals()

    def export_stock_reviewer_excel(self, all_rows=True):
        if not self.stock_results:
            CustomToast(self, "لا توجد نتائج لحفظها", is_success=False)
            return
            
        file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Files", "*.xlsx")])
        if not file_path:
            return
            
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Vaccine Review Report"
            
            # Setup RTL & Grid lines
            ws.views.sheetView[0].showGridLines = True
            ws.sheet_view.rightToLeft = True
            
            headers = self.stock_df.columns.tolist() + ["حالة الفحص والمراجعة", "تفاصيل المخالفات والمشاكل المكتشفة"]
            ws.append(headers)
            
            header_fill = PatternFill(start_color="4F46E5", end_color="4F46E5", fill_type="solid")
            header_font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
            header_align = Alignment(horizontal="center", vertical="center")
            
            for col_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=1, column=col_idx)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = header_align
                
            # Issue fills definitions based on issue nature
            expired_fill = PatternFill(start_color="FFCDD2", end_color="FFCDD2", fill_type="solid") # Soft red
            capacity_fill = PatternFill(start_color="FFE0B2", end_color="FFE0B2", fill_type="solid") # Soft orange
            wastage_fill = PatternFill(start_color="FFF9C4", end_color="FFF9C4", fill_type="solid") # Soft yellow
            excessive_fill = PatternFill(start_color="E0F7FA", end_color="E0F7FA", fill_type="solid") # Soft blue
            duplicate_fill = PatternFill(start_color="E1BEE7", end_color="E1BEE7", fill_type="solid") # Soft magenta/lavender

            expired_border = Border(left=Side(style='thin', color='EF5350'), right=Side(style='thin', color='EF5350'), top=Side(style='thin', color='EF5350'), bottom=Side(style='thin', color='EF5350'))
            capacity_border = Border(left=Side(style='thin', color='FFA726'), right=Side(style='thin', color='FFA726'), top=Side(style='thin', color='FFA726'), bottom=Side(style='thin', color='FFA726'))
            wastage_border = Border(left=Side(style='thin', color='FBC02D'), right=Side(style='thin', color='FBC02D'), top=Side(style='thin', color='FBC02D'), bottom=Side(style='thin', color='FBC02D'))
            excessive_border = Border(left=Side(style='thin', color='26C6DA'), right=Side(style='thin', color='26C6DA'), top=Side(style='thin', color='26C6DA'), bottom=Side(style='thin', color='26C6DA'))
            duplicate_border = Border(left=Side(style='thin', color='AB47BC'), right=Side(style='thin', color='AB47BC'), top=Side(style='thin', color='AB47BC'), bottom=Side(style='thin', color='AB47BC'))

            records = self.stock_results if all_rows else [r for r in self.stock_results if len(r["issues"]) > 0]
            
            for r in records:
                row_vals = [r["originalRow"].get(h, "") for h in self.stock_df.columns]
                row_vals.append("به مخالفات" if len(r["issues"]) > 0 else "سليم")
                row_vals.append(" | ".join(r["issues"]))
                
                ws.append(row_vals)
                row_num = ws.max_row
                
                if len(r["issues"]) > 0:
                    active_fill = wastage_fill
                    active_border = wastage_border
                    
                    if 'expired' in r['issueTypes']:
                        active_fill = expired_fill
                        active_border = expired_border
                    elif 'duplicate' in r['issueTypes']:
                        active_fill = duplicate_fill
                        active_border = duplicate_border
                    elif 'capacity' in r['issueTypes']:
                        active_fill = capacity_fill
                        active_border = capacity_border
                    elif 'excessive' in r['issueTypes']:
                        active_fill = excessive_fill
                        active_border = excessive_border

                    for col_idx in range(1, len(headers) + 1):
                        cell = ws.cell(row=row_num, column=col_idx)
                        cell.fill = active_fill
                        cell.border = active_border
                        
            # Auto width adjustment
            for col in ws.columns:
                max_len = max(len(str(cell.value or '')) for cell in col)
                col_letter = openpyxl.utils.get_column_letter(col[0].column)
                ws.column_dimensions[col_letter].width = max(max_len + 3, 14)
                
            wb.save(file_path)
            CustomToast(self, "تم تصدير ملف الإكسيل المنسق بنجاح للوحدة", is_success=True)
            
        except Exception as e:
            CustomToast(self, f"فشل في كتابة وتصدير الملف: {str(e)}", is_success=False)

    # ==========================================================================
    # TAB CREATION: MONTHLY AVERAGES
    # ==========================================================================
    def create_monthly_averages_tab(self):
        frame = ctk.CTkFrame(self.main_container, fg_color="transparent")
        frame.grid_rowconfigure(2, weight=1)
        frame.grid_columnconfigure(0, weight=1)
        
        lbl_head = ctk.CTkLabel(frame, text="إدارة حدود الاستهلاك ومعدل الصرف الشهري", font=(ARABIC_FONT, 18, "bold"), text_color="#f4f4f5")
        lbl_head.grid(row=0, column=0, sticky="ne", padx=32, pady=(24, 8))
        
        ctrl_bar = ctk.CTkFrame(frame, fg_color="transparent")
        ctrl_bar.grid(row=1, column=0, sticky="nwe", padx=32, pady=8)
        
        self.txt_avg_search = ctk.CTkEntry(ctrl_bar, placeholder_text="ابحث باسم مكتب الصحة أو الطعم...", font=(ARABIC_FONT, 12), fg_color="#18181b", border_color="#3f3f46", text_color="#e4e4e7", width=260)
        self.txt_avg_search.pack(side="right", padx=6)
        self.txt_avg_search.bind("<KeyRelease>", lambda e: self.load_monthly_averages_table())
        
        btn_add = ctk.CTkButton(ctrl_bar, text="إدارة استهلاك مكتب", font=(ARABIC_FONT, 12, "bold"), fg_color="#8b5cf6", hover_color="#7c3aed", width=140, command=self.show_add_average_dialog)
        btn_add.pack(side="left", padx=4)
        
        btn_import_excel = ctk.CTkButton(ctrl_bar, text="استيراد شيت الاستهلاك الشهري", font=(ARABIC_FONT, 12, "bold"), fg_color="#fbbf24", hover_color="#f59e0b", text_color="#07070a", width=180, command=self.import_consumption_excel)
        btn_import_excel.pack(side="left", padx=4)

        self.btn_undo_transaction = ctk.CTkButton(ctrl_bar, text="تراجع عن آخر استيراد ↩️", font=(ARABIC_FONT, 11, "bold"), fg_color="#3f3f46", hover_color="#52525b", width=120, command=self.undo_last_transaction)
        self.btn_undo_transaction.pack(side="left", padx=4)
        self.check_undo_button_state()
        
        tree_frame = ctk.CTkFrame(frame, fg_color="#111827", corner_radius=16)
        tree_frame.grid(row=2, column=0, sticky="nsew", padx=32, pady=(8, 24))
        
        self.avg_tree = ttk.Treeview(tree_frame, columns=("office", "vaccine", "average", "limit"), show="headings", height=15)
        self.avg_tree.heading("office", text="مكتب الصحة", anchor="e")
        self.avg_tree.heading("vaccine", text="الطعم / اللقاح", anchor="e")
        self.avg_tree.heading("average", text="متوسط الاستهلاك الشهري (جرعة)", anchor="center")
        self.avg_tree.heading("limit", text="الحد الأقصى للمخزون المسموح به", anchor="center")
        
        self.avg_tree.pack(side="right", fill="both", expand=True, padx=(0, 16), pady=16)
        avg_scroll = ctk.CTkScrollbar(tree_frame, command=self.avg_tree.yview)
        avg_scroll.pack(side="left", fill="y", pady=16, padx=(16, 0))
        self.avg_tree.configure(yscrollcommand=avg_scroll.set)
        
        self.avg_tree.bind("<Double-1>", lambda e: self.edit_average_dialog())
        self.avg_tree.bind("<Delete>", lambda e: self.delete_average_click())
        
        return frame

    def check_undo_button_state(self):
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("SELECT id FROM transactions_log ORDER BY id DESC LIMIT 1")
        row = c.fetchone()
        conn.close()
        if row and hasattr(self, 'btn_undo_transaction'):
            self.btn_undo_transaction.pack(side="left", padx=4)
        elif hasattr(self, 'btn_undo_transaction'):
            self.btn_undo_transaction.pack_forget()

    def load_monthly_averages_table(self):
        for row in self.avg_tree.get_children():
            self.avg_tree.delete(row)
            
        term = self.txt_avg_search.get().strip().lower() if hasattr(self, 'txt_avg_search') else ''
        
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        
        if term:
            c.execute("SELECT office, vaccine, average FROM monthly_averages WHERE office LIKE ? OR vaccine LIKE ?", (f"%{term}%", f"%{term}%"))
        else:
            c.execute("SELECT office, vaccine, average FROM monthly_averages ORDER BY office ASC")
            
        rows = c.fetchall()
        for office, vaccine, val in rows:
            limit = round(val * self.excessive_factor)
            self.avg_tree.insert("", "end", values=(office, vaccine, val, limit))
            
        conn.close()

    def show_add_average_dialog(self, edit_office=None):
        dialog = ctk.CTkToplevel(self)
        dialog.title("إدارة حدود استهلاك المكتب")
        dialog.geometry("460x520")
        dialog.resizable(False, False)
        dialog.attributes("-topmost", True)
        dialog.transient(self)
        dialog.grab_set()
        
        x = self.winfo_x() + (self.winfo_width() // 2) - 230
        y = self.winfo_y() + (self.winfo_height() // 2) - 260
        dialog.geometry(f"+{x}+{y}")
        dialog.configure(fg_color="#18181b")
        
        lbl_t = ctk.CTkLabel(dialog, text="إدارة حدود استهلاك المكتب الصحي", font=(ARABIC_FONT, 14, "bold"), text_color="#8b5cf6")
        lbl_t.pack(pady=12, padx=20, anchor="ne")
        
        lbl_o = ctk.CTkLabel(dialog, text="مكتب الصحة / الوحدة الصحية", font=(ARABIC_FONT, 11), text_color="#a1a1aa")
        lbl_o.pack(padx=20, anchor="ne")
        entry_o = ctk.CTkEntry(dialog, font=(ARABIC_FONT, 12), fg_color="#09090b", border_color="#3f3f46", text_color="#e4e4e7")
        entry_o.pack(fill="x", padx=20, pady=(2, 12))
        
        if edit_office:
            entry_o.insert(0, edit_office)
            entry_o.configure(state="disabled")
            
        # Scroll area
        scroll = ctk.CTkScrollableFrame(dialog, fg_color="#111827", corner_radius=12, height=280)
        scroll.pack(fill="both", expand=True, padx=20, pady=8)
        
        # Load unique vaccines
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("SELECT DISTINCT vaccine FROM monthly_averages")
        db_vaccines = [r[0] for r in c.fetchall()]
        conn.close()
        
        vaccines = sorted(list(set(SYSTEM_VACCINES + db_vaccines)))
        
        existing_vals = {}
        if edit_office:
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("SELECT vaccine, average FROM monthly_averages WHERE office=?", (edit_office,))
            existing_vals = {r[0]: r[1] for r in c.fetchall()}
            conn.close()
            
        inputs = {}
        for v in vaccines:
            row_frame = ctk.CTkFrame(scroll, fg_color="transparent")
            row_frame.pack(fill="x", pady=4, padx=4)
            
            lbl_v = ctk.CTkLabel(row_frame, text=v, font=(ARABIC_FONT, 11), text_color="#e4e4e7", width=180, anchor="e")
            lbl_v.pack(side="right", padx=6)
            
            val = existing_vals.get(v, 0)
            entry_val = ctk.CTkEntry(row_frame, font=("JetBrains Mono", 11), fg_color="#09090b", border_color="#3f3f46", text_color="#ffffff", width=80, justify="center")
            entry_val.pack(side="left", padx=6)
            entry_val.insert(0, str(val))
            
            inputs[v] = entry_val
            
        def save():
            o = entry_o.get().strip()
            if not o:
                CustomToast(dialog, "يرجى كتابة اسم مكتب الصحة", is_success=False)
                return
                
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            
            for v, entry in inputs.items():
                val_str = entry.get().strip()
                val = int(val_str) if val_str.isdigit() else 0
                c.execute("INSERT OR REPLACE INTO monthly_averages (office, vaccine, average) VALUES (?, ?, ?)", (o, v, val))
                
            conn.commit()
            conn.close()
            
            dialog.destroy()
            self.load_monthly_averages_table()
            CustomToast(self, "تم حفظ معدلات استهلاك المكتب بنجاح", is_success=True)
            
        btn_s = ctk.CTkButton(dialog, text="حفظ كافة البيانات للمكتب", font=(ARABIC_FONT, 12, "bold"), fg_color="#10b981", hover_color="#059669", height=38, command=save)
        btn_s.pack(pady=12, padx=20, fill="x")

    def edit_average_dialog(self):
        sel = self.avg_tree.selection()
        if not sel: return
        item = self.avg_tree.item(sel[0], "values")
        self.show_add_average_dialog(item[0])

    def delete_average_click(self):
        sel = self.avg_tree.selection()
        if not sel: return
        item = self.avg_tree.item(sel[0], "values")
        
        def do_delete():
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("DELETE FROM monthly_averages WHERE office=? AND vaccine=?", (item[0], item[1]))
            conn.commit()
            conn.close()
            self.load_monthly_averages_table()
            CustomToast(self, "تم إزالة حد الاستهلاك بنجاح", is_success=True)
            
        CustomConfirm(self, "حذف متوسط الاستهلاك", f"هل ترغب في حذف حد استهلاك {item[0]} لطعم {item[1]}؟", do_delete)

    # Consumption importer with tie mapping assistant in Python CustomTkinter
    def import_consumption_excel(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx;*.xls")])
        if not file_path: return
        
        try:
            xl = pd.ExcelFile(file_path)
            
            # Select sheet from input dialog
            sheet_options = xl.sheet_names
            # Let's search for المتوسط بالجرعة or المتوسط بالزجاجة
            default_sheet = sheet_options[0]
            for s in sheet_options:
                if "الجرعة" in s:
                    default_sheet = s
                    break
            
            # Show CTk input dialog to select sheet
            dialog = ctk.CTkInputDialog(text=f"اكتب اسم الجدول المراد استيراده من:\n{', '.join(sheet_options)}", title="اسم الجدول")
            chosen_sheet = dialog.get_input()
            if not chosen_sheet: chosen_sheet = default_sheet
            if chosen_sheet not in sheet_options:
                CustomToast(self, "الجدول المختار غير موجود بالملف", is_success=False)
                return
                
            df = pd.read_excel(file_path, sheet_name=chosen_sheet)
            
            office_col = 'الوحدة/ الطعم'
            if office_col not in df.columns:
                CustomToast(self, f"لم يتم العثور على عمود المكتب الرئيسي باسم '{office_col}'", is_success=False)
                return
                
            # Scan unmatched names
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("SELECT DISTINCT office FROM monthly_averages")
            existing_offices = [r[0] for r in c.fetchall()]
            conn.close()
            
            excel_offices = []
            for idx, r in df.iterrows():
                o = str(r[office_col]).strip()
                if o and o != 'الكود' and o != 'المجموع' and o != 'nan':
                    excel_offices.append(o)
                    
            excel_vaccines = []
            for col in df.columns:
                if col != office_col and col != 'الكود' and 'Unnamed' not in col and 'ادخال الشهور' not in col:
                    excel_vaccines.append(col)
                    
            # Resolve name ties
            pending_ties = []
            for o in excel_offices:
                trans = translate_name("office", o)
                if trans not in existing_offices:
                    pending_ties.append(("office", o, existing_offices))
                    
            for v in excel_vaccines:
                trans = translate_name("vaccine", v)
                if trans not in SYSTEM_VACCINES:
                    pending_ties.append(("vaccine", v, SYSTEM_VACCINES))
                    
            def process_import_rows():
                conn = sqlite3.connect(DB_FILE)
                c = conn.cursor()
                
                backup_averages = []
                
                for idx, row in df.iterrows():
                    raw_o = str(row[office_col]).strip()
                    if not raw_o or raw_o == 'الكود' or raw_o == 'المجموع' or raw_o == 'nan':
                        continue
                        
                    o_name = translate_name("office", raw_o)
                    
                    for v in excel_vaccines:
                        v_name = translate_name("vaccine", v)
                        val = row[v]
                        val_num = int(val) if pd.notna(val) and str(val).replace('.','').isdigit() else 0
                        
                        c.execute("INSERT OR REPLACE INTO monthly_averages (office, vaccine, average) VALUES (?, ?, ?)", (o_name, v_name, val_num))
                        backup_averages.append((o_name, v_name, val_num))
                        
                # Log transaction
                c.execute("INSERT INTO transactions_log (date, action, payload) VALUES (?, 'import_averages', ?)", 
                          (datetime.datetime.now().isoformat(), json.dumps(backup_averages)))
                
                conn.commit()
                conn.close()
                self.load_monthly_averages_table()
                self.check_undo_button_state()
                CustomToast(self, "تم استيراد معدلات الاستهلاك والربط الذكي بنجاح", is_success=True)

            # Loop over pending ties to map them
            def ask_tie(index):
                if index >= len(pending_ties):
                    process_import_rows()
                    return
                    
                cat, src, sugg = pending_ties[index]
                
                def on_submit(target):
                    if target is not None:
                        conn = sqlite3.connect(DB_FILE)
                        c = conn.cursor()
                        c.execute("INSERT OR REPLACE INTO ties (category, sourceName, targetName) VALUES (?, ?, ?)", (cat, src, target if target else src))
                        conn.commit()
                        conn.close()
                    # Ask next
                    ask_tie(index + 1)
                    
                CustomTieDialog(self, cat, src, sugg, on_submit)
                
            ask_tie(0)
            
        except Exception as e:
            CustomToast(self, f"خطأ في قراءة ملف الاستهلاك: {str(e)}", is_success=False)

    def undo_last_transaction(self):
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("SELECT id, action, payload FROM transactions_log ORDER BY id DESC LIMIT 1")
        row = c.fetchone()
        conn.close()
        
        if not row: return
        t_id, action, payload = row
        
        def do_undo():
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            
            data = json.loads(payload)
            if action == 'import_averages':
                for o_name, v_name, val in data:
                    c.execute("DELETE FROM monthly_averages WHERE office=? AND vaccine=?", (o_name, v_name))
                c.execute("DELETE FROM transactions_log WHERE id=?", (t_id,))
                
            conn.commit()
            conn.close()
            
            self.load_monthly_averages_table()
            self.check_undo_button_state()
            CustomToast(self, "تم التراجع وإلغاء الاستيراد بنجاح", is_success=True)
            
        CustomConfirm(self, "تأكيد التراجع", "هل أنت متأكد من التراجع عن آخر استيراد لمعدلات الاستهلاك؟", do_undo)

    # ==========================================================================
    # TAB CREATION: NAME TIES MANAGER (روابط مطابقة الأسماء)
    # ==========================================================================
    def create_name_ties_tab(self):
        frame = ctk.CTkFrame(self.main_container, fg_color="transparent")
        frame.grid_rowconfigure(2, weight=1)
        frame.grid_columnconfigure(0, weight=1)
        
        lbl_head = ctk.CTkLabel(frame, text="روابط مطابقة الأسماء الذكية (Name Ties)", font=(ARABIC_FONT, 18, "bold"), text_color="#f4f4f5")
        lbl_head.grid(row=0, column=0, sticky="ne", padx=32, pady=(24, 8))
        
        ctrl = ctk.CTkFrame(frame, fg_color="transparent")
        ctrl.grid(row=1, column=0, sticky="nwe", padx=32, pady=8)
        
        btn_add = ctk.CTkButton(ctrl, text="إضافة رابط مخصص", font=(ARABIC_FONT, 12, "bold"), fg_color="#8b5cf6", hover_color="#7c3aed", width=140, command=self.show_add_tie_dialog)
        btn_add.pack(side="right", padx=6)
        
        self.txt_ties_search = ctk.CTkEntry(ctrl, placeholder_text="ابحث في الروابط...", font=(ARABIC_FONT, 11), fg_color="#09090b", border_color="#3f3f46", text_color="#e4e4e7", width=200)
        self.txt_ties_search.pack(side="right", padx=12)
        self.txt_ties_search.bind("<KeyRelease>", lambda e: self.filter_ties_table())
        
        btn_clear = ctk.CTkButton(ctrl, text="حذف كافة الروابط", font=(ARABIC_FONT, 12, "bold"), fg_color="#ef4444", hover_color="#dc2626", width=120, command=self.clear_all_ties)
        btn_clear.pack(side="left", padx=6)
        
        tree_frame = ctk.CTkFrame(frame, fg_color="#111827", corner_radius=16)
        tree_frame.grid(row=2, column=0, sticky="nsew", padx=32, pady=(8, 24))
        
        self.ties_tree = ttk.Treeview(tree_frame, columns=("category", "source", "target"), show="headings", height=15)
        self.ties_tree.heading("category", text="النوع", anchor="center")
        self.ties_tree.heading("source", text="الاسم الأصلي (في الإكسيل)", anchor="e")
        self.ties_tree.heading("target", text="الاسم المستهدف (في النظام)", anchor="e")
        
        self.ties_tree.pack(side="right", fill="both", expand=True, padx=(0, 16), pady=16)
        ties_scroll = ctk.CTkScrollbar(tree_frame, command=self.ties_tree.yview)
        ties_scroll.pack(side="left", fill="y", pady=16, padx=(16, 0))
        self.ties_tree.configure(yscrollcommand=ties_scroll.set)
        self.ties_tree.bind("<Delete>", lambda e: self.delete_tie_click())
        
        return frame

    def load_ties_table(self):
        for row in self.ties_tree.get_children():
            self.ties_tree.delete(row)
            
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("SELECT category, sourceName, targetName FROM ties")
        rows = c.fetchall()
        for cat, src, trg in rows:
            label = "مكتب صحة" if cat == "office" else "طعم اللقاح"
            self.ties_tree.insert("", "end", values=(label, src, trg))
        conn.close()

    def filter_ties_table(self):
        term = self.txt_ties_search.get().strip().lower()
        for row in self.ties_tree.get_children():
            self.ties_tree.delete(row)
            
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("SELECT category, sourceName, targetName FROM ties")
        rows = c.fetchall()
        for cat, src, trg in rows:
            label = "مكتب صحة" if cat == "office" else "طعم اللقاح"
            if term in label.lower() or term in src.lower() or term in trg.lower():
                self.ties_tree.insert("", "end", values=(label, src, trg))
        conn.close()

    def show_add_tie_dialog(self):
        dialog = ctk.CTkToplevel(self)
        dialog.title("إضافة رابط اسم مخصص")
        dialog.geometry("380x280")
        dialog.resizable(False, False)
        dialog.attributes("-topmost", True)
        dialog.transient(self)
        dialog.grab_set()
        
        x = self.winfo_x() + (self.winfo_width() // 2) - 190
        y = self.winfo_y() + (self.winfo_height() // 2) - 140
        dialog.geometry(f"+{x}+{y}")
        dialog.configure(fg_color="#18181b")
        
        lbl_t = ctk.CTkLabel(dialog, text="رابط مطابقة أسماء مخصص", font=(ARABIC_FONT, 14, "bold"), text_color="#8b5cf6")
        lbl_t.pack(pady=12, padx=20, anchor="ne")
        
        lbl_c = ctk.CTkLabel(dialog, text="الفئة", font=(ARABIC_FONT, 11), text_color="#a1a1aa")
        lbl_c.pack(padx=20, anchor="ne")
        combo_c = ctk.CTkComboBox(dialog, values=["مكتب صحة", "طعم اللقاح"], font=(ARABIC_FONT, 12), state="readonly")
        combo_c.pack(fill="x", padx=20, pady=(2, 8))
        combo_c.set("مكتب صحة")
        
        lbl_s = ctk.CTkLabel(dialog, text="الاسم الوارد بالملف الأصلي *", font=(ARABIC_FONT, 11), text_color="#a1a1aa")
        lbl_s.pack(padx=20, anchor="ne")
        entry_s = ctk.CTkEntry(dialog, font=(ARABIC_FONT, 12))
        entry_s.pack(fill="x", padx=20, pady=(2, 8))
        
        lbl_tr = ctk.CTkLabel(dialog, text="الاسم المعتمد في نظامك *", font=(ARABIC_FONT, 11), text_color="#a1a1aa")
        lbl_tr.pack(padx=20, anchor="ne")
        entry_tr = ctk.CTkEntry(dialog, font=(ARABIC_FONT, 12))
        entry_tr.pack(fill="x", padx=20, pady=(2, 12))
        
        def save():
            cat = "office" if combo_c.get() == "مكتب صحة" else "vaccine"
            src = entry_s.get().strip()
            trg = entry_tr.get().strip()
            
            if not src or not trg:
                CustomToast(dialog, "يرجى تعبئة كافة الحقول الإلزامية", is_success=False)
                return
                
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("INSERT OR REPLACE INTO ties (category, sourceName, targetName) VALUES (?, ?, ?)", (cat, src, trg))
            conn.commit()
            conn.close()
            
            dialog.destroy()
            self.load_ties_table()
            CustomToast(self, "تم حفظ الرابط بنجاح", is_success=True)
            
        btn_s = ctk.CTkButton(dialog, text="حفظ الرابط", font=(ARABIC_FONT, 12, "bold"), fg_color="#10b981", hover_color="#059669", command=save)
        btn_s.pack(pady=12, padx=20, fill="x")

    def delete_tie_click(self):
        sel = self.ties_tree.selection()
        if not sel: return
        item = self.ties_tree.item(sel[0], "values")
        cat = "office" if item[0] == "مكتب صحة" else "vaccine"
        
        def do_delete():
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("DELETE FROM ties WHERE category=? AND sourceName=?", (cat, item[1]))
            conn.commit()
            conn.close()
            self.load_ties_table()
            CustomToast(self, "تم إزالة رابط الاسم بنجاح", is_success=True)
            
        CustomConfirm(self, "حذف الرابط", f"هل ترغب في حذف رابط الاسم لـ \"{item[1]}\"؟", do_delete)

    def clear_all_ties(self):
        def do_clear():
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("DELETE FROM ties")
            conn.commit()
            conn.close()
            self.load_ties_table()
            CustomToast(self, "تم حذف كافة الروابط بنجاح", is_success=True)
        CustomConfirm(self, "مسح كافة الروابط", "هل أنت متأكد من مسح كافة روابط مطابقة الأسماء الذكية؟", do_clear)


    # ==========================================================================
    # TAB CREATION: BATCH VERIFIER
    # ==========================================================================
    def create_batch_verifier_tab(self):
        frame = ctk.CTkFrame(self.main_container, fg_color="transparent")
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(0, weight=1)
        
        self.batch_work_area = ctk.CTkFrame(frame, fg_color="transparent")
        self.batch_work_area.grid(row=0, column=0, sticky="nsew")
        
        self.load_batch_file_layout()
        return frame

    def load_batch_file_layout(self):
        for widget in self.batch_work_area.winfo_children():
            widget.destroy()
            
        box = ctk.CTkFrame(self.batch_work_area, fg_color="#111827", corner_radius=20, width=500, height=280)
        box.pack(pady=100, padx=50)
        box.pack_propagate(False)
        
        lbl_icon = ctk.CTkLabel(box, text="🛡️", font=(ENGLISH_FONT, 48))
        lbl_icon.pack(pady=(32, 8))
        
        lbl_title = ctk.CTkLabel(box, text="اختر ملف إكسيل للتحقق من أرقام التشغيلات وصلاحيتها", font=(ARABIC_FONT, 14, "bold"), text_color="#f3f4f6")
        lbl_title.pack(pady=4)
        
        btn_browse = ctk.CTkButton(box, text="تصفح ملفات الجهاز (.xlsx)", font=(ARABIC_FONT, 12, "bold"), fg_color="#8b5cf6", hover_color="#7c3aed", command=self.load_batch_file)
        btn_browse.pack(pady=20)

    def load_batch_file(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx;*.xls")])
        if not file_path:
            return
            
        self.batch_file_path = file_path
        
        try:
            self.batch_df = pd.read_excel(file_path)
            self.render_batch_mapping_ui()
        except Exception as e:
            CustomToast(self, f"فشل تحميل الملف: {str(e)}", is_success=False)

    def render_batch_mapping_ui(self):
        for widget in self.batch_work_area.winfo_children():
            widget.destroy()
            
        lbl_head = ctk.CTkLabel(self.batch_work_area, text="تطابق وتعيين أعمدة التحقق من التشغيلات", font=(ARABIC_FONT, 16, "bold"), text_color="#a78bfa")
        lbl_head.pack(pady=(20, 4), anchor="ne", padx=32)
        
        lbl_file = ctk.CTkLabel(self.batch_work_area, text=f"الملف المستهدف: {os.path.basename(self.batch_file_path)}", font=(ARABIC_FONT, 11), text_color="#94a3b8")
        lbl_file.pack(pady=2, anchor="ne", padx=32)
        
        scroll = ctk.CTkScrollableFrame(self.batch_work_area, fg_color="#111827", corner_radius=16)
        scroll.pack(fill="both", expand=True, padx=32, pady=(12, 16))
        
        system_fields = [
            ("batchId", "رقم التشغيلة بالملف *"),
            ("type", "نوع اللقاح بالملف"),
            ("expiry", "تاريخ انتهاء الصلاحية بالملف")
        ]
        
        self.batch_mapping_combos = {}
        headers = ["— تجاهل هذا الحقل —"] + list(self.batch_df.columns)
        
        for key, name in system_fields:
            item_frame = ctk.CTkFrame(scroll, fg_color="transparent")
            item_frame.pack(fill="x", pady=6, padx=8)
            
            lbl_f = ctk.CTkLabel(item_frame, text=name, font=(ARABIC_FONT, 12), text_color="#f3f4f6", width=220, anchor="e")
            lbl_f.pack(side="right", padx=12)
            
            combo = ctk.CTkComboBox(item_frame, values=headers, font=(ARABIC_FONT, 11), fg_color="#09090b", border_color="#3f3f46", text_color="#e4e4e7", width=260, state="readonly")
            combo.pack(side="left", padx=12)
            
            # Guess
            guess = "— تجاهل هذا الحقل —"
            h_lows = [str(h).lower() for h in self.batch_df.columns]
            for h in self.batch_df.columns:
                hl = str(h).lower()
                if key == 'batchId' and ('تشغيل' in hl or 'batch' in hl or 'lot' in hl or 'رقم' in hl): guess = h
                elif key == 'type' and ('طعم' in hl or 'نوع' in hl or 'vacc' in hl or 'اسم' in hl): guess = h
                elif key == 'expiry' and ('انتهاء' in hl or 'exp' in hl or 'تاريخ' in hl): guess = h
                
            combo.set(guess)
            self.batch_mapping_combos[key] = combo
            
        btn_run = ctk.CTkButton(self.batch_work_area, text="بدء مراجعة وفحص أرقام التشغيلات الطبية", font=(ARABIC_FONT, 14, "bold"), fg_color="#10b981", hover_color="#059669", height=42, command=self.run_batch_matching)
        btn_run.pack(fill="x", padx=32, pady=(8, 20))

    def run_batch_matching(self):
        batch_col = self.batch_mapping_combos["batchId"].get()
        type_col = self.batch_mapping_combos["type"].get()
        expiry_col = self.batch_mapping_combos["expiry"].get()
        
        ignore_val = "— تجاهل هذا الحقل —"
        if batch_col == ignore_val:
            CustomToast(self, "يرجى تحديد عمود رقم التشغيلة بالملف للبدء", is_success=False)
            return

        self.batch_results = []
        valid_cnt, mismatch_cnt, unregistered_cnt = 0, 0, 0
        
        # Load batches from SQLite
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("SELECT batchId, type, manufacturer, expiry, notes FROM batches")
        db_batches = {row[0].lower(): {"batchId": row[0], "type": row[1], "manuf": row[2], "expiry": row[3], "notes": row[4]} for row in c.fetchall()}
        conn.close()

        for idx, row in self.batch_df.iterrows():
            batch_id = str(row[batch_col]).strip() if pd.notna(row[batch_col]) else ""
            if not batch_id:
                continue
                
            raw_type = str(row[type_col]).strip() if type_col != ignore_val and pd.notna(row[type_col]) else ""
            type_val = translate_name("vaccine", raw_type)
            
            expiry_raw = row[expiry_col] if expiry_col != ignore_val and pd.notna(row[expiry_col]) else None
            
            key = batch_id.lower()
            status = "valid"
            notes = ""
            found = None
            
            if key not in db_batches:
                status = "unregistered"
                notes = "رقم تشغيلة غير مسجل ومعتمد بالدليل حالياً"
                unregistered_cnt += 1
            else:
                found = db_batches[key]
                mismatches = []
                
                if expiry_raw:
                    sheet_exp = parse_arabic_date(expiry_raw)
                    db_exp = parse_arabic_date(found["expiry"])
                    if sheet_exp and db_exp and sheet_exp != db_exp:
                        mismatches.append(f"اختلاف الصلاحية (الملف: {format_date_to_arabic(sheet_exp)} • الدليل: {format_date_to_arabic(db_exp)})")
                        
                if type_val and found["type"]:
                    t1 = type_val.lower().replace(" ", "")
                    t2 = found["type"].lower().replace(" ", "")
                    if t1 not in t2 and t2 not in t1:
                        mismatches.append(f"اختلاف نوع الطعم (الملف: {type_val} • الدليل: {found['type']})")
                        
                if mismatches:
                    status = "mismatch"
                    notes = " | ".join(mismatches)
                    mismatch_cnt += 1
                else:
                    notes = "مطابق ومعتمد"
                    valid_cnt += 1

            original_row = {h: row[h] for h in self.batch_df.columns}

            self.batch_results.append({
                "rowNum": idx + 2,
                "batchId": batch_id,
                "type": type_val,
                "expiryRaw": str(expiry_raw) if expiry_raw else "",
                "status": status,
                "notes": notes,
                "originalRow": original_row
            })

        # Save to DB log
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute('''
            INSERT INTO batch_history (date, filename, total, valid, mismatch, invalid)
            VALUES (?, ?, ?, ?, ?, ?)
        ''', (
            datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            os.path.basename(self.batch_file_path),
            len(self.batch_results),
            valid_cnt,
            mismatch_cnt,
            unregistered_cnt
        ))
        conn.commit()
        conn.close()

        self.render_batch_results_ui(valid_cnt, mismatch_cnt, unregistered_cnt)

    def render_batch_results_ui(self, valid, mismatch, unregistered):
        for widget in self.batch_work_area.winfo_children():
            widget.destroy()
            
        lbl_head = ctk.CTkLabel(self.batch_work_area, text="نتائج مطابقة وفحص أرقام التشغيلات الطبية", font=(ARABIC_FONT, 15, "bold"), text_color="#a78bfa")
        lbl_head.pack(pady=12, anchor="ne", padx=20)
        
        sum_text = f"إجمالي المفحوص: {len(self.batch_results)} • السليمة: {valid} • غير المتطابقة: {mismatch} • غير المسجلة: {unregistered}"
        lbl_sum = ctk.CTkLabel(self.batch_work_area, text=sum_text, font=(ARABIC_FONT, 12), text_color="#d1d5db")
        lbl_sum.pack(pady=4, anchor="ne", padx=20)
        
        actions_bar = ctk.CTkFrame(self.batch_work_area, fg_color="transparent")
        actions_bar.pack(fill="x", padx=20, pady=10)
        
        btn_exp_full = ctk.CTkButton(actions_bar, text="تصدير التقرير الكامل", font=(ARABIC_FONT, 12, "bold"), fg_color="#10b981", hover_color="#059669", command=lambda: self.export_batch_verifier_excel('full'))
        btn_exp_full.pack(side="right", padx=4)
        
        btn_exp_unreg = ctk.CTkButton(actions_bar, text="تصدير غير المسجل فقط", font=(ARABIC_FONT, 12, "bold"), fg_color="#ef4444", hover_color="#dc2626", command=lambda: self.export_batch_verifier_excel('unregistered'))
        btn_exp_unreg.pack(side="right", padx=4)
        
        btn_add_unreg = ctk.CTkButton(actions_bar, text="إضافة غير المسجل للدليل 🛡️", font=(ARABIC_FONT, 12, "bold"), fg_color="#8b5cf6", hover_color="#7c3aed", command=self.add_unregs_to_db)
        btn_add_unreg.pack(side="right", padx=4)

        btn_new = ctk.CTkButton(actions_bar, text="فحص ملف جديد", font=(ARABIC_FONT, 12, "bold"), fg_color="#4b5563", hover_color="#374151", command=self.load_batch_file_layout)
        btn_new.pack(side="left", padx=4)
        
        res_frame = ctk.CTkFrame(self.batch_work_area, fg_color="transparent")
        res_frame.pack(fill="both", expand=True, padx=20, pady=10)
        
        self.b_res_tree = ttk.Treeview(res_frame, columns=("row", "batch", "type", "expiry", "status", "notes"), show="headings", height=12)
        self.b_res_tree.heading("row", text="الصف", anchor="center")
        self.b_res_tree.heading("batch", text="رقم التشغيلة", anchor="center")
        self.b_res_tree.heading("type", text="طعم اللقاح", anchor="e")
        self.b_res_tree.heading("expiry", text="تاريخ الصلاحية بالملف", anchor="center")
        self.b_res_tree.heading("status", text="حالة الاعتماد", anchor="center")
        self.b_res_tree.heading("notes", text="ملاحظات التحقق من التطابق", anchor="e")
        
        self.b_res_tree.column("row", width=60, anchor="center")
        self.b_res_tree.column("batch", width=120, anchor="center")
        self.b_res_tree.column("type", width=120, anchor="e")
        self.b_res_tree.column("expiry", width=120, anchor="center")
        self.b_res_tree.column("status", width=120, anchor="center")
        self.b_res_tree.column("notes", width=340, anchor="e")
        
        for r in self.batch_results:
            status_text = "مطابق"
            tag = "valid"
            if r["status"] == "mismatch":
                status_text = "بيانات مختلفة"
                tag = "mismatch"
            elif r["status"] == "unregistered":
                status_text = "غير مسجل بالدليل"
                tag = "unregistered"
                
            self.b_res_tree.insert("", "end", values=(
                r["rowNum"],
                r["batchId"],
                r["type"] or "—",
                r["expiryRaw"] or "—",
                status_text,
                r["notes"]
            ), tags=(tag,))
            
        self.b_res_tree.tag_configure("valid", background="#111827", foreground="#f3f4f6")
        self.b_res_tree.tag_configure("mismatch", background="#453115", foreground="#fbbf24")
        self.b_res_tree.tag_configure("unregistered", background="#451a21", foreground="#f87171")
        
        self.b_res_tree.pack(side="right", fill="both", expand=True)
        b_res_scroll = ctk.CTkScrollbar(res_frame, command=self.b_res_tree.yview)
        b_res_scroll.pack(side="left", fill="y")
        self.b_res_tree.configure(yscrollcommand=b_res_scroll.set)

    def export_batch_verifier_excel(self, mode='full'):
        file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Files", "*.xlsx")])
        if not file_path: return
        
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Batches Verification Report"
            
            ws.views.sheetView[0].showGridLines = True
            ws.sheet_view.rightToLeft = True
            
            headers = self.batch_df.columns.tolist() + ["حالة الاعتماد بالدليل", "ملاحظات التحقق والمخالفات"]
            ws.append(headers)
            
            # Style header
            header_fill = PatternFill(start_color="6D28D9", end_color="6D28D9", fill_type="solid")
            header_font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
            
            for col_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=1, column=col_idx)
                cell.fill = header_fill
                cell.font = header_font
                
            records = self.batch_results
            if mode == 'unregistered': records = [r for r in self.batch_results if r["status"] == 'unregistered']
            elif mode == 'mismatch': records = [r for r in self.batch_results if r["status"] == 'mismatch']
            
            unreg_fill = PatternFill(start_color="FFCDD2", end_color="FFCDD2", fill_type="solid")
            mismatch_fill = PatternFill(start_color="FFF9C4", end_color="FFF9C4", fill_type="solid")
            
            for r in records:
                row_vals = [r["originalRow"].get(h, "") for h in self.batch_df.columns]
                row_vals.append("معتمد" if r["status"] == "valid" else ("مختلف" if r["status"] == "mismatch" else "غير مسجل"))
                row_vals.append(r["notes"])
                
                ws.append(row_vals)
                row_num = ws.max_row
                
                if r["status"] == "unregistered":
                    for col_idx in range(1, len(headers) + 1):
                        cell = ws.cell(row=row_num, column=col_idx)
                        cell.fill = unreg_fill
                elif r["status"] == "mismatch":
                    for col_idx in range(1, len(headers) + 1):
                        cell = ws.cell(row=row_num, column=col_idx)
                        cell.fill = mismatch_fill
                        
            # Auto width
            for col in ws.columns:
                max_len = max(len(str(cell.value or '')) for cell in col)
                col_letter = openpyxl.utils.get_column_letter(col[0].column)
                ws.column_dimensions[col_letter].width = max(max_len + 3, 14)
                
            wb.save(file_path)
            CustomToast(self, "تم تصدير تقرير التشغيلات المعتمد بنجاح", is_success=True)
        except Exception as e:
            CustomToast(self, f"فشل تصدير التقرير: {str(e)}", is_success=False)

    # Added confirmation for bulk adding batches
    def add_unregs_to_db(self):
        unregs = [r for r in self.batch_results if r["status"] == "unregistered"]
        if not unregs:
            CustomToast(self, "لا توجد تشغيلات غير مسجلة لإضافتها", is_success=False)
            return
            
        def do_add():
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            added = 0
            
            backup_added = []
            
            for r in unregs:
                exp_date_iso = ""
                if r["expiryRaw"]:
                    p = parse_arabic_date(r["expiryRaw"])
                    if p: exp_date_iso = p.isoformat()
                    
                item = (
                    r["batchId"],
                    r["type"] if r["type"] else "Pfizer",
                    "مستورد تلقائي",
                    exp_date_iso,
                    "أُضيف تلقائياً من ملف الفحص"
                )
                
                try:
                    c.execute("INSERT INTO batches (batchId, type, manufacturer, expiry, notes) VALUES (?, ?, ?, ?, ?)", item)
                    backup_added.append(item)
                    added += 1
                except sqlite3.IntegrityError:
                    pass
                    
            # Log bulk action to rollback
            c.execute("INSERT INTO transactions_log (date, action, payload) VALUES (?, 'add_batches', ?)",
                      (datetime.datetime.now().isoformat(), json.dumps(backup_added)))
                      
            conn.commit()
            conn.close()
            
            self.load_batch_db_table()
            CustomToast(self, f"تم إضافة {added} تشغيلة معتمدة جديدة للدليل", is_success=True)
            self.run_batch_matching()
            
        CustomConfirm(self, "إضافة التشغيلات غير المدرجة للدليل", 
                      f"هل ترغب في إضافة عدد ({len(unregs)}) تشغيلة جديدة غير مسجلة حالياً تلقائياً لدليل المعتمد؟", do_add)


    # ==========================================================================
    # TAB CREATION: BATCH DATABASE
    # ==========================================================================
    def create_batch_db_tab(self):
        frame = ctk.CTkFrame(self.main_container, fg_color="transparent")
        frame.grid_rowconfigure(2, weight=1)
        frame.grid_columnconfigure(0, weight=1)
        
        lbl_head = ctk.CTkLabel(frame, text="دليل أرقام التشغيلات الصالحة المعتمدة", font=(ARABIC_FONT, 18, "bold"), text_color="#f4f4f5")
        lbl_head.grid(row=0, column=0, sticky="ne", padx=32, pady=(24, 8))
        
        ctrl_bar = ctk.CTkFrame(frame, fg_color="transparent")
        ctrl_bar.grid(row=1, column=0, sticky="nwe", padx=32, pady=8)
        
        self.txt_batch_search = ctk.CTkEntry(ctrl_bar, placeholder_text="ابحث برقم التشغيلة أو نوع اللقاح...", font=(ARABIC_FONT, 12), fg_color="#18181b", border_color="#3f3f46", text_color="#e4e4e7", width=260)
        self.txt_batch_search.pack(side="right", padx=6)
        self.txt_batch_search.bind("<KeyRelease>", lambda e: self.load_batch_db_table())
        
        btn_add = ctk.CTkButton(ctrl_bar, text="إضافة تشغيلة معتمدة", font=(ARABIC_FONT, 12, "bold"), fg_color="#8b5cf6", hover_color="#7c3aed", width=140, command=self.show_add_batch_db_dialog)
        btn_add.pack(side="left", padx=4)
        
        btn_import = ctk.CTkButton(ctrl_bar, text="استيراد الدليل (.json)", font=(ARABIC_FONT, 12, "bold"), fg_color="#27272a", hover_color="#3f3f46", width=130, command=self.import_batch_db)
        btn_import.pack(side="left", padx=4)

        btn_export = ctk.CTkButton(ctrl_bar, text="تصدير الدليل (.json)", font=(ARABIC_FONT, 12, "bold"), fg_color="#27272a", hover_color="#3f3f46", width=130, command=self.export_batch_db)
        btn_export.pack(side="left", padx=4)
        
        tree_frame = ctk.CTkFrame(frame, fg_color="#111827", corner_radius=16)
        tree_frame.grid(row=2, column=0, sticky="nsew", padx=32, pady=(8, 24))
        
        self.batch_tree = ttk.Treeview(tree_frame, columns=("batchId", "type", "manufacturer", "expiry", "notes"), show="headings", height=15)
        self.batch_tree.heading("batchId", text="رقم التشغيلة المعتمد", anchor="center")
        self.batch_tree.heading("type", text="نوع اللقاح المعتمد", anchor="e")
        self.batch_tree.heading("manufacturer", text="الشركة المصنعة", anchor="e")
        self.batch_tree.heading("expiry", text="تاريخ صلاحية التشغيلة المعتمد", anchor="center")
        self.batch_tree.heading("notes", text="ملاحظات الدعم الفني", anchor="e")
        
        self.batch_tree.column("batchId", width=120, anchor="center")
        self.batch_tree.column("type", width=120, anchor="e")
        self.batch_tree.column("manufacturer", width=120, anchor="e")
        self.batch_tree.column("expiry", width=140, anchor="center")
        self.batch_tree.column("notes", width=260, anchor="e")
        
        self.batch_tree.pack(side="right", fill="both", expand=True, padx=(0, 16), pady=16)
        batch_scroll = ctk.CTkScrollbar(tree_frame, command=self.batch_tree.yview)
        batch_scroll.pack(side="left", fill="y", pady=16, padx=(16, 0))
        self.batch_tree.configure(yscrollcommand=batch_scroll.set)
        
        self.batch_tree.bind("<Double-1>", lambda e: self.edit_batch_db_dialog())
        self.batch_tree.bind("<Delete>", lambda e: self.delete_batch_db_click())
        
        return frame

    def load_batch_db_table(self):
        for row in self.batch_tree.get_children():
            self.batch_tree.delete(row)
            
        term = self.txt_batch_search.get().strip().lower() if hasattr(self, 'txt_batch_search') else ''
        
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        
        if term:
            c.execute("SELECT batchId, type, manufacturer, expiry, notes FROM batches WHERE batchId LIKE ? OR type LIKE ?", (f"%{term}%", f"%{term}%"))
        else:
            c.execute("SELECT batchId, type, manufacturer, expiry, notes FROM batches ORDER BY type ASC")
            
        rows = c.fetchall()
        for b_id, b_type, manuf, exp, notes in rows:
            self.batch_tree.insert("", "end", values=(b_id, b_type, manuf, exp, notes))
            
        conn.close()

    def show_add_batch_db_dialog(self, edit_vals=None):
        dialog = ctk.CTkToplevel(self)
        dialog.title("تعديل / إضافة تشغيلة معتمدة")
        dialog.geometry("380x360")
        dialog.resizable(False, False)
        dialog.attributes("-topmost", True)
        dialog.transient(self)
        dialog.grab_set()
        
        x = self.winfo_x() + (self.winfo_width() // 2) - 190
        y = self.winfo_y() + (self.winfo_height() // 2) - 180
        dialog.geometry(f"+{x}+{y}")
        dialog.configure(fg_color="#18181b")
        
        lbl_t = ctk.CTkLabel(dialog, text="تشغيلة لقاح معتمدة بالدليل", font=(ARABIC_FONT, 14, "bold"), text_color="#8b5cf6")
        lbl_t.pack(pady=12, padx=20, anchor="ne")
        
        # Form
        lbl_b = ctk.CTkLabel(dialog, text="رقم التشغيلة المعتمد *", font=(ARABIC_FONT, 11), text_color="#a1a1aa")
        lbl_b.pack(padx=20, anchor="ne")
        entry_b = ctk.CTkEntry(dialog, font=("JetBrains Mono", 12))
        entry_b.pack(fill="x", padx=20, pady=(2, 6))
        
        lbl_tp = ctk.CTkLabel(dialog, text="نوع اللقاح / الطعم", font=(ARABIC_FONT, 11), text_color="#a1a1aa")
        lbl_tp.pack(padx=20, anchor="ne")
        entry_tp = ctk.CTkEntry(dialog, font=(ARABIC_FONT, 12))
        entry_tp.pack(fill="x", padx=20, pady=(2, 6))
        
        lbl_m = ctk.CTkLabel(dialog, text="الشركة المصنعة", font=(ARABIC_FONT, 11), text_color="#a1a1aa")
        lbl_m.pack(padx=20, anchor="ne")
        entry_m = ctk.CTkEntry(dialog, font=(ARABIC_FONT, 12))
        entry_m.pack(fill="x", padx=20, pady=(2, 6))
        
        lbl_ex = ctk.CTkLabel(dialog, text="تاريخ انتهاء الصلاحية المعتمد (YYYY-MM-DD)", font=(ARABIC_FONT, 11), text_color="#a1a1aa")
        lbl_ex.pack(padx=20, anchor="ne")
        entry_ex = ctk.CTkEntry(dialog, font=("JetBrains Mono", 12))
        entry_ex.pack(fill="x", padx=20, pady=(2, 12))
        
        if edit_vals:
            entry_b.insert(0, edit_vals[0])
            entry_b.configure(state="disabled")
            entry_tp.insert(0, edit_vals[1])
            entry_m.insert(0, edit_vals[2])
            entry_ex.insert(0, edit_vals[3])
            
        def save():
            b_id = entry_b.get().strip()
            t_val = entry_tp.get().strip() or "Pfizer"
            m_val = entry_m.get().strip()
            e_val = entry_ex.get().strip()
            
            if not b_id:
                CustomToast(dialog, "يرجى كتابة رقم التشغيلة للتعريف", is_success=False)
                return
                
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("INSERT OR REPLACE INTO batches (batchId, type, manufacturer, expiry, notes) VALUES (?, ?, ?, ?, 'إدخال يدوي')", 
                      (b_id, t_val, m_val, e_val))
            conn.commit()
            conn.close()
            
            dialog.destroy()
            self.load_batch_db_table()
            CustomToast(self, "تم حفظ بيانات التشغيلة المعتمدة بالدليل بنجاح", is_success=True)
            
        btn_s = ctk.CTkButton(dialog, text="حفظ التشغيلة", font=(ARABIC_FONT, 12, "bold"), fg_color="#10b981", hover_color="#059669", command=save)
        btn_s.pack(pady=12, padx=20, fill="x")

    def edit_batch_db_dialog(self):
        sel = self.batch_tree.selection()
        if not sel: return
        item = self.batch_tree.item(sel[0], "values")
        self.show_add_batch_db_dialog((item[0], item[1], item[2], item[3]))

    def delete_batch_db_click(self):
        sel = self.batch_tree.selection()
        if not sel: return
        item = self.batch_tree.item(sel[0], "values")
        
        def do_delete():
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("DELETE FROM batches WHERE batchId=?", (item[0],))
            conn.commit()
            conn.close()
            self.load_batch_db_table()
            CustomToast(self, "تم إزالة التشغيلة المعتمدة بنجاح", is_success=True)
            
        CustomConfirm(self, "حذف تشغيلة معتمدة", f"هل ترغب في مسح التشغيلة {item[0]} نهائياً من قاعدة بيانات الاعتماد؟", do_delete)

    def import_batch_db(self):
        file_path = filedialog.askopenfilename(filetypes=[("JSON Files", "*.json")])
        if not file_path: return
        try:
            with open(file_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("DELETE FROM batches")
            for r in data:
                c.execute("INSERT OR REPLACE INTO batches (batchId, type, manufacturer, expiry, notes) VALUES (?, ?, ?, ?, ?)", 
                          (r["batchId"], r["type"], r.get("manufacturer", ""), r.get("expiry", ""), r.get("notes", "")))
            conn.commit()
            conn.close()
            self.load_batch_db_table()
            CustomToast(self, "تم استيراد الدليل المعتمد بنجاح للمطابقة", is_success=True)
        except Exception as e:
            CustomToast(self, f"فشل الاستيراد: {str(e)}", is_success=False)

    def export_batch_db(self):
        file_path = filedialog.asksaveasfilename(defaultextension=".json", filetypes=[("JSON Files", "*.json")])
        if not file_path: return
        
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("SELECT batchId, type, manufacturer, expiry, notes FROM batches")
        data = [{"batchId": r[0], "type": r[1], "manufacturer": r[2], "expiry": r[3], "notes": r[4]} for r in c.fetchall()]
        conn.close()
        
        with open(file_path, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        CustomToast(self, "تم تصدير الدليل المعتمد بنجاح", is_success=True)

    # ==========================================================================
    # TAB CREATION: HISTORY
    # ==========================================================================
    def create_history_tab(self):
        frame = ctk.CTkFrame(self.main_container, fg_color="transparent")
        frame.grid_rowconfigure(1, weight=1)
        frame.grid_columnconfigure(0, weight=1)
        
        lbl_head = ctk.CTkLabel(frame, text="سجل الفحوصات والتقارير التاريخية المنجزة", font=(ARABIC_FONT, 18, "bold"), text_color="#f4f4f5")
        lbl_head.grid(row=0, column=0, sticky="ne", padx=32, pady=(24, 8))
        
        self.hist_scroll = ctk.CTkScrollableFrame(frame, fg_color="#111827", corner_radius=16)
        self.hist_scroll.grid(row=1, column=0, sticky="nsew", padx=32, pady=(8, 24))
        
        return frame

    def load_history_list(self):
        for widget in self.hist_scroll.winfo_children():
            widget.destroy()
            
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("SELECT id, date, filename, totalRows, totalIssues FROM stock_history ORDER BY date DESC")
        rows = c.fetchall()
        
        if not rows:
            lbl_empty = ctk.CTkLabel(self.hist_scroll, text="لا تتوفر تقارير مخزنة حالياً بسجلاتك المحلية.", font=(ARABIC_FONT, 12), text_color="#9ca3af")
            lbl_empty.pack(pady=100)
        else:
            for h_id, dt, fname, total_r, total_i in rows:
                item_card = ctk.CTkFrame(self.hist_scroll, fg_color="#1f2937", corner_radius=12, border_color="#374151", border_width=1)
                item_card.pack(fill="x", padx=16, pady=6)
                
                lbl_info = ctk.CTkLabel(item_card, text=f"الملف: {fname}\nوقت الفحص: {dt}", font=(ARABIC_FONT, 11, "bold"), justify="right", text_color="#f3f4f6")
                lbl_info.pack(side="right", padx=16, pady=12)
                
                lbl_stats = ctk.CTkLabel(item_card, text=f"السجلات: {total_r} • المخالفات: {total_i}", font=(ARABIC_FONT, 11), text_color="#f43f5e" if total_i > 0 else "#10b981")
                lbl_stats.pack(side="left", padx=16, pady=12)
                
                # BUG FIX: Added re-export button to historical items
                btn_export_again = ctk.CTkButton(item_card, text="تصدير مجدداً 📥", font=(ARABIC_FONT, 10, "bold"), fg_color="#10b981", hover_color="#059669", width=100, command=lambda hid=h_id: self.export_history_report(hid))
                btn_export_again.pack(side="left", padx=16, pady=12)
                
        conn.close()

    def export_history_report(self, hid):
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("SELECT filename, details FROM stock_history WHERE id=?", (hid,))
        row = c.fetchone()
        conn.close()
        
        if not row: return
        fname, details_json = row
        details = json.loads(details_json)
        
        file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Files", "*.xlsx")], initialfile=f"ReExport_{fname}")
        if not file_path: return
        
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "History Report"
            
            ws.views.sheetView[0].showGridLines = True
            ws.sheet_view.rightToLeft = True
            
            headers = ["مكتب الصحة", "طعم اللقاح", "المخالفات والملاحظات المرصودة"]
            ws.append(headers)
            
            header_fill = PatternFill(start_color="A78BFA", end_color="A78BFA", fill_type="solid")
            for col_idx in range(1, 4):
                ws.cell(row=1, column=col_idx).fill = header_fill
                
            issue_fill = PatternFill(start_color="FFCDD2", end_color="FFCDD2", fill_type="solid")
            for d in details:
                ws.append([d["office"], d["vaccine"], " | ".join(d["issues"])])
                row_num = ws.max_row
                for col_idx in range(1, 4):
                    ws.cell(row=row_num, column=col_idx).fill = issue_fill
                    
            for col in ws.columns:
                max_len = max(len(str(cell.value or '')) for cell in col)
                col_letter = openpyxl.utils.get_column_letter(col[0].column)
                ws.column_dimensions[col_letter].width = max(max_len + 3, 14)
                
            wb.save(file_path)
            CustomToast(self, "تم تصدير تقرير المخالفات التاريخي بنجاح", is_success=True)
        except Exception as e:
            CustomToast(self, f"فشل تصدير التقرير: {str(e)}", is_success=False)

    # ==========================================================================
    # TAB CREATION: SETTINGS & RULES MANAGER
    # ==========================================================================
    def create_settings_tab(self):
        frame = ctk.CTkFrame(self.main_container, fg_color="transparent")
        frame.grid_columnconfigure(0, weight=1)
        
        # We need a scrollable settings viewport to fit all advanced rules panels
        scroll = ctk.CTkScrollableFrame(frame, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=32, pady=16)
        
        lbl_head = ctk.CTkLabel(scroll, text="إعدادات ومعايير فحص مخزون اللقاحات", font=(ARABIC_FONT, 18, "bold"), text_color="#f4f4f5")
        lbl_head.pack(anchor="ne", pady=(12, 16))
        
        # 1. Date & Excessive multiplier card
        box = ctk.CTkFrame(scroll, fg_color="#111827", corner_radius=16)
        box.pack(pady=8, fill="x")
        
        lbl_grp1 = ctk.CTkLabel(box, text="مرجع تاريخ انتهاء الصلاحية المعتمد", font=(ARABIC_FONT, 13, "bold"), text_color="#a78bfa")
        lbl_grp1.pack(anchor="ne", padx=24, pady=(16, 4))
        
        self.ref_date_var = ctk.StringVar(value=self.ref_date_type)
        
        radio_curr = ctk.CTkRadioButton(box, text="تاريخ الكمبيوتر الحالي اليوم (تلقائي)", font=(ARABIC_FONT, 12), variable=self.ref_date_var, value="current", command=self.toggle_settings_date_entry)
        radio_curr.pack(anchor="ne", padx=32, pady=6)
        
        radio_cust = ctk.CTkRadioButton(box, text="تحديد تاريخ مرجعي مخصص للفحص والمقارنة", font=(ARABIC_FONT, 12), variable=self.ref_date_var, value="custom", command=self.toggle_settings_date_entry)
        radio_cust.pack(anchor="ne", padx=32, pady=6)
        
        self.txt_cust_date = ctk.CTkEntry(box, placeholder_text="YYYY-MM-DD", font=(ENGLISH_FONT, 12), fg_color="#09090b", border_color="#3f3f46", text_color="#e4e4e7", width=180)
        self.txt_cust_date.pack(anchor="ne", padx=52, pady=(4, 12))
        self.txt_cust_date.insert(0, self.custom_ref_date_str)
        
        if self.ref_date_type == "current":
            self.txt_cust_date.pack_forget()

        lbl_grp2 = ctk.CTkLabel(box, text="حد مؤشر تخزين اللقاحات الزائد بالمكتب", font=(ARABIC_FONT, 13, "bold"), text_color="#a78bfa")
        lbl_grp2.pack(anchor="ne", padx=24, pady=(16, 4))
        
        factors = ["تجاوز الاستهلاك الشهري (> 1.0x)", "تجاوز بمقدار 20% (> 1.2x)", "تجاوز بمقدار 50% (> 1.5x)", "ضعف الاستهلاك (> 2.0x)", "ثلاثة أضعاف الاستهلاك (> 3.0x)"]
        self.combo_factor = ctk.CTkComboBox(box, values=factors, font=(ARABIC_FONT, 12), fg_color="#09090b", border_color="#3f3f46", text_color="#f3f4f6", width=320, state="readonly")
        self.combo_factor.pack(anchor="ne", padx=32, pady=(4, 16))
        f_map = {1.0: factors[0], 1.2: factors[1], 1.5: factors[2], 2.0: factors[3], 3.0: factors[4]}
        self.combo_factor.set(f_map.get(self.excessive_factor, factors[2]))
        
        lbl_lang = ctk.CTkLabel(box, text="لغة واجهة البرنامج / Interface Language", font=(ARABIC_FONT, 13, "bold"), text_color="#a78bfa")
        lbl_lang.pack(anchor=self.anchor_dir, padx=24, pady=(16, 4))
        
        self.combo_lang = ctk.CTkComboBox(box, values=["العربية (Arabic)", "English"], font=(ARABIC_FONT, 12), fg_color="#09090b", border_color="#3f3f46", text_color="#f3f4f6", width=220, state="readonly", command=self.on_lang_changed)
        self.combo_lang.pack(anchor=self.anchor_dir, padx=32, pady=(4, 16))
        self.combo_lang.set("العربية (Arabic)" if self.language == "ar" else "English")

        # 2. Rules configuration card
        rules_box = ctk.CTkFrame(scroll, fg_color="#111827", corner_radius=16)
        rules_box.pack(pady=8, fill="x")
        
        lbl_rules_title = ctk.CTkLabel(rules_box, text="إدارة تفعيل وتعطيل قواعد الفحص المطبقة", font=(ARABIC_FONT, 13, "bold"), text_color="#a78bfa")
        lbl_rules_title.pack(anchor="ne", padx=24, pady=(16, 12))
        
        rules_labels = {
            'expiry': 'تاريخ انتهاء الصلاحية: يمنع صرف اللقاحات المنتهية',
            'vial_capacity_match': 'مطابقة سعة عبوات اللقاحات: يفرض أن يكون رصيد اللقاحات مضاعفاً لسعة العبوة بالدليل',
            'wastage_bounds': 'الفاقد والهادر والتالف: مسموح بهما فقط لـ MMR و BCG وسابين',
            'zero_usage_mismatch': 'مخالفة الصرف الصفري: يمنع الهادر والتالف إذا غاب المتطعمون',
            'excessive_stock': 'التخزين الزائد: تنبيه عند تجاوز الرصيد المتبقي للمعدلات بمقدار المعامل',
            'duplicate_entries': 'منع تكرار البيانات: رصد تكرار تسجيل السجلات للتشغيلة للوحدة بنفس تاريخ الدخول'
        }
        
        self.rules_toggles = {}
        for key, text in rules_labels.items():
            state = is_rule_enabled(key)
            var = ctk.BooleanVar(value=state)
            chk = ctk.CTkCheckBox(rules_box, text=text, variable=var, font=(ARABIC_FONT, 12), text_color="#e4e4e7")
            chk.pack(anchor="ne", padx=32, pady=6)
            self.rules_toggles[key] = var

        # 3. Exceptions configuration card
        except_box = ctk.CTkFrame(scroll, fg_color="#111827", corner_radius=16)
        except_box.pack(pady=8, fill="x")
        
        lbl_ex_title = ctk.CTkLabel(except_box, text="استثناءات الوحدات الصحية (Bypass Exceptions)", font=(ARABIC_FONT, 13, "bold"), text_color="#a78bfa")
        lbl_ex_title.pack(anchor="ne", padx=24, pady=(16, 6))
        
        lbl_ex_desc = ctk.CTkLabel(except_box, text="أدخل اسم المكتب واسم اللقاح ثم اختر القاعدة لتعيين استثناء تجاوز الفحص:", font=(ARABIC_FONT, 11), text_color="#a1a1aa")
        lbl_ex_desc.pack(anchor="ne", padx=24, pady=2)
        
        # Controls row
        row_c = ctk.CTkFrame(except_box, fg_color="transparent")
        row_c.pack(fill="x", padx=24, pady=8)
        
        self.txt_ex_office = ctk.CTkEntry(row_c, placeholder_text="مكتب الصحة (مثال: بندر اهناسيا)", font=(ARABIC_FONT, 11), fg_color="#09090b", border_color="#3f3f46", text_color="#e4e4e7", width=160)
        self.txt_ex_office.pack(side="right", padx=4)
        
        self.txt_ex_vacc = ctk.CTkEntry(row_c, placeholder_text="اسم اللقاح (مثال: MMR)", font=(ARABIC_FONT, 11), fg_color="#09090b", border_color="#3f3f46", text_color="#e4e4e7", width=120)
        self.txt_ex_vacc.pack(side="right", padx=4)
        
        self.combo_ex_rule = ctk.CTkComboBox(row_c, values=["expiry", "vial_capacity_match", "wastage_bounds", "zero_usage_mismatch", "excessive_stock", "duplicate_entries"], font=("JetBrains Mono", 11), fg_color="#09090b", border_color="#3f3f46", text_color="#f3f4f6", width=140, state="readonly")
        self.combo_ex_rule.pack(side="right", padx=4)
        self.combo_ex_rule.set("expiry")
        
        btn_add_ex = ctk.CTkButton(row_c, text="إضافة استثناء", font=(ARABIC_FONT, 11, "bold"), fg_color="#8b5cf6", hover_color="#7c3aed", width=100, command=self.add_exception_click)
        btn_add_ex.pack(side="left", padx=4)
        
        # Exception Table (Treeview)
        tbl_frame = ctk.CTkFrame(except_box, fg_color="#0a0a0f", corner_radius=12)
        tbl_frame.pack(fill="both", expand=True, padx=24, pady=(8, 16))
        
        self.ex_tree = ttk.Treeview(tbl_frame, columns=("office", "vaccine", "rule"), show="headings", height=5)
        self.ex_tree.heading("office", text="مكتب الصحة", anchor="e")
        self.ex_tree.heading("vaccine", text="الطعم / اللقاح", anchor="e")
        self.ex_tree.heading("rule", text="القاعدة المستثناة", anchor="center")
        
        self.ex_tree.column("office", width=140, anchor="e")
        self.ex_tree.column("vaccine", width=120, anchor="e")
        self.ex_tree.column("rule", width=140, anchor="center")
        self.ex_tree.pack(side="right", fill="both", expand=True, padx=(0, 8), pady=8)
        ex_scroll = ctk.CTkScrollbar(tbl_frame, command=self.ex_tree.yview)
        ex_scroll.pack(side="left", fill="y", pady=8, padx=(8, 0))
        self.ex_tree.configure(yscrollcommand=ex_scroll.set)
        self.ex_tree.bind("<Delete>", lambda e: self.delete_exception_click())
        self.load_exceptions_table()

        # 4. Vaccine capacities card
        caps_box = ctk.CTkFrame(scroll, fg_color="#111827", corner_radius=16)
        caps_box.pack(pady=8, fill="x")
        
        lbl_cap_title = ctk.CTkLabel(caps_box, text="إدارة سعات عبوات اللقاحات (Vial Capacities)", font=(ARABIC_FONT, 13, "bold"), text_color="#a78bfa")
        lbl_cap_title.pack(anchor="ne", padx=24, pady=(16, 6))
        
        lbl_cap_desc = ctk.CTkLabel(caps_box, text="أدخل اسم اللقاح وعدد الجرعات لكل عبوة (زجاجة) لحفظها وتطبيقها تلقائياً:", font=(ARABIC_FONT, 11), text_color="#a1a1aa")
        lbl_cap_desc.pack(anchor="ne", padx=24, pady=2)
        
        # Controls row
        row_cap = ctk.CTkFrame(caps_box, fg_color="transparent")
        row_cap.pack(fill="x", padx=24, pady=8)
        
        self.txt_cap_vacc = ctk.CTkEntry(row_cap, placeholder_text="اسم اللقاح (مثال: MMR)", font=(ARABIC_FONT, 11), fg_color="#09090b", border_color="#3f3f46", text_color="#e4e4e7", width=180)
        self.txt_cap_vacc.pack(side="right", padx=4)
        
        self.txt_cap_doses = ctk.CTkEntry(row_cap, placeholder_text="سعة العبوة بالجرعة (مثلاً 10)", font=(ARABIC_FONT, 11), fg_color="#09090b", border_color="#3f3f46", text_color="#e4e4e7", width=180)
        self.txt_cap_doses.pack(side="right", padx=4)
        
        btn_add_cap = ctk.CTkButton(row_cap, text="إضافة / تحديث السعة", font=(ARABIC_FONT, 11, "bold"), fg_color="#8b5cf6", hover_color="#7c3aed", width=120, command=self.add_vaccine_capacity_click)
        btn_add_cap.pack(side="left", padx=4)
        
        # Capacities Table (Treeview)
        cap_tbl_frame = ctk.CTkFrame(caps_box, fg_color="#0a0a0f", corner_radius=12)
        cap_tbl_frame.pack(fill="both", expand=True, padx=24, pady=(8, 16))
        
        self.cap_tree = ttk.Treeview(cap_tbl_frame, columns=("vaccine", "doses"), show="headings", height=5)
        self.cap_tree.heading("vaccine", text="الطعم / اللقاح", anchor="e")
        self.cap_tree.heading("doses", text="سعة العبوة بالجرعات", anchor="center")
        
        self.cap_tree.column("vaccine", width=200, anchor="e")
        self.cap_tree.column("doses", width=200, anchor="center")
        self.cap_tree.pack(side="right", fill="both", expand=True, padx=(0, 8), pady=8)
        cap_scroll = ctk.CTkScrollbar(cap_tbl_frame, command=self.cap_tree.yview)
        cap_scroll.pack(side="left", fill="y", pady=8, padx=(8, 0))
        self.cap_tree.configure(yscrollcommand=cap_scroll.set)
        self.cap_tree.bind("<Delete>", lambda e: self.delete_vaccine_capacity_click())
        self.load_vaccine_capacities_table()

        # 5. Vaccine Packages Manager card
        pkg_box = ctk.CTkFrame(scroll, fg_color="#111827", corner_radius=16)
        pkg_box.pack(pady=8, fill="x")
        
        lbl_pkg_title = ctk.CTkLabel(pkg_box, text="إدارة باقات وجرعات التطعيمات الإلزامية للأطفال", font=(ARABIC_FONT, 13, "bold"), text_color="#a78bfa")
        lbl_pkg_title.pack(anchor="ne", padx=24, pady=(16, 6))
        
        lbl_pkg_desc = ctk.CTkLabel(pkg_box, text="اختر الجرعة وأدخل الطعوم المطلوبة بالباقة مفصولة بـ (،) لحفظها وتطبيقها تلقائياً:", font=(ARABIC_FONT, 11), text_color="#a1a1aa")
        lbl_pkg_desc.pack(anchor="ne", padx=24, pady=2)
        
        row_pkg = ctk.CTkFrame(pkg_box, fg_color="transparent")
        row_pkg.pack(fill="x", padx=24, pady=8)
        
        self.combo_pkg_dose = ctk.CTkComboBox(row_pkg, values=["جرعة الميلاد", "صفرية", "بى سى جى", "الأولى", "الثانية", "الثالثة", "الرابعة", "الخامسة", "المنشطة"], font=(ARABIC_FONT, 11), fg_color="#09090b", border_color="#3f3f46", text_color="#e4e4e7", width=180, state="readonly")
        self.combo_pkg_dose.pack(side="right", padx=4)
        self.combo_pkg_dose.set("جرعة الميلاد")
        
        self.txt_pkg_vaccines = ctk.CTkEntry(row_pkg, placeholder_text="اللقاحات المطلوبة (مثال: الخماسى، سابين)", font=(ARABIC_FONT, 11), fg_color="#09090b", border_color="#3f3f46", text_color="#e4e4e7", width=220)
        self.txt_pkg_vaccines.pack(side="right", padx=4)
        
        btn_save_pkg = ctk.CTkButton(row_pkg, text="حفظ باقة الجرعة", font=(ARABIC_FONT, 11, "bold"), fg_color="#8b5cf6", hover_color="#7c3aed", width=120, command=self.save_vaccine_package_click)
        btn_save_pkg.pack(side="left", padx=4)
        
        # Packages Table (Treeview)
        pkg_tbl_frame = ctk.CTkFrame(pkg_box, fg_color="#0a0a0f", corner_radius=12)
        pkg_tbl_frame.pack(fill="both", expand=True, padx=24, pady=(8, 16))
        
        self.pkg_tree = ttk.Treeview(pkg_tbl_frame, columns=("dose", "vaccines"), show="headings", height=5)
        self.pkg_tree.heading("dose", text="مستوى الجرعة", anchor="e")
        self.pkg_tree.heading("vaccines", text="اللقاحات والطعوم الإلزامية المطلوبة بالباقة", anchor="e")
        
        self.pkg_tree.column("dose", width=150, anchor="e")
        self.pkg_tree.column("vaccines", width=350, anchor="e")
        self.pkg_tree.pack(side="right", fill="both", expand=True, padx=(0, 8), pady=8)
        pkg_scroll = ctk.CTkScrollbar(pkg_tbl_frame, command=self.pkg_tree.yview)
        pkg_scroll.pack(side="left", fill="y", pady=8, padx=(8, 0))
        self.pkg_tree.configure(yscrollcommand=pkg_scroll.set)
        self.load_vaccine_packages_table()

        btn_save = ctk.CTkButton(scroll, text="حفظ وحفظ إعدادات النظام", font=(ARABIC_FONT, 13, "bold"), fg_color="#10b981", hover_color="#059669", height=40, command=self.save_settings_to_db)
        btn_save.pack(pady=24, fill="x")
        
        return frame

    def toggle_settings_date_entry(self):
        val = self.ref_date_var.get()
        if val == "custom":
            self.txt_cust_date.pack(anchor="ne", padx=52, pady=(4, 12))
            if not self.txt_cust_date.get():
                self.txt_cust_date.insert(0, datetime.date.today().isoformat())
        else:
            self.txt_cust_date.pack_forget()

    def save_settings_to_db(self):
        ref_type = self.ref_date_var.get()
        cust_date = self.txt_cust_date.get().strip()
        
        factor_str = self.combo_factor.get()
        factor_val = 1.5
        if "1.0x" in factor_str: factor_val = 1.0
        elif "1.2x" in factor_str: factor_val = 1.2
        elif "1.5x" in factor_str: factor_val = 1.5
        elif "2.0x" in factor_str: factor_val = 2.0
        elif "3.0x" in factor_str: factor_val = 3.0
        
        set_setting('refDateType', ref_type)
        set_setting('customRefDate', cust_date)
        set_setting('excessiveFactor', str(factor_val))
        
        # Save rules switches config
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        for key, var in self.rules_toggles.items():
            val = 1 if var.get() else 0
            c.execute("INSERT OR REPLACE INTO rules_config (ruleKey, enabled) VALUES (?, ?)", (key, val))
        conn.commit()
        conn.close()
        
        self.load_settings()
        CustomToast(self, "تم حفظ الإعدادات وتطبيقها بنجاح بالنظام", is_success=True)

    def load_exceptions_table(self):
        for row in self.ex_tree.get_children():
            self.ex_tree.delete(row)
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("SELECT office, vaccine, ruleKey FROM exceptions")
        rows = c.fetchall()
        for office, vaccine, rule in rows:
            self.ex_tree.insert("", "end", values=(office, vaccine, rule))
        conn.close()

    def add_exception_click(self):
        office = self.txt_ex_office.get().strip()
        vacc = self.txt_ex_vacc.get().strip()
        rule = self.combo_ex_rule.get()
        
        if not office or not vacc or not rule:
            CustomToast(self, "يرجى كتابة اسم المكتب واللقاح لإضافة استثناء", is_success=False)
            return
            
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        try:
            c.execute("INSERT INTO exceptions (office, vaccine, ruleKey) VALUES (?, ?, ?)", (office, vacc, rule))
            conn.commit()
            self.load_exceptions_table()
            CustomToast(self, "تم إضافة الاستثناء للوحدة بنجاح", is_success=True)
            self.txt_ex_office.delete(0, 'end')
            self.txt_ex_vacc.delete(0, 'end')
        except sqlite3.IntegrityError:
            CustomToast(self, "هذا الاستثناء مسجل بالفعل سابقاً للوحدة", is_success=False)
        conn.close()

    def delete_exception_click(self):
        sel = self.ex_tree.selection()
        if not sel: return
        item = self.ex_tree.item(sel[0], "values")
        
        def do_del():
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("DELETE FROM exceptions WHERE office=? AND vaccine=? AND ruleKey=?", (item[0], item[1], item[2]))
            conn.commit()
            conn.close()
            self.load_exceptions_table()
            CustomToast(self, "تم إزالة استثناء الوحدة بنجاح", is_success=True)
            
        CustomConfirm(self, "إزالة الاستثناء", f"هل ترغب في حذف الاستثناء لمكتب {item[0]} وطعم {item[1]}؟", do_del)

    def load_vaccine_capacities_table(self):
        for row in self.cap_tree.get_children():
            self.cap_tree.delete(row)
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("SELECT vaccine, dosesPerVial FROM vaccine_capacities")
        rows = c.fetchall()
        for vaccine, doses in rows:
            self.cap_tree.insert("", "end", values=(vaccine, f"{doses} جرعة"))
        conn.close()

    def add_vaccine_capacity_click(self):
        vacc = self.txt_cap_vacc.get().strip()
        doses_str = self.txt_cap_doses.get().strip()
        
        if not vacc or not doses_str:
            CustomToast(self, "يرجى كتابة اسم اللقاح وعدد الجرعات", is_success=False)
            return
            
        try:
            doses = int(doses_str)
            if doses < 1: raise ValueError
        except ValueError:
            CustomToast(self, "يرجى إدخال عدد جرعات صحيح (>= 1)", is_success=False)
            return
            
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("INSERT OR REPLACE INTO vaccine_capacities (vaccine, dosesPerVial) VALUES (?, ?)", (vacc, doses))
        conn.commit()
        conn.close()
        self.load_vaccine_capacities_table()
        CustomToast(self, "تم إضافة/تحديث سعة العبوة بنجاح", is_success=True)
        self.txt_cap_vacc.delete(0, 'end')
        self.txt_cap_doses.delete(0, 'end')

    def delete_vaccine_capacity_click(self):
        sel = self.cap_tree.selection()
        if not sel: return
        item = self.cap_tree.item(sel[0], "values")
        
        def do_del():
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("DELETE FROM vaccine_capacities WHERE vaccine=?", (item[0],))
            conn.commit()
            conn.close()
            self.load_vaccine_capacities_table()
            CustomToast(self, "تم حذف سعة العبوة بنجاح", is_success=True)
            
        CustomConfirm(self, "حذف سعة اللقاح", f"هل ترغب في حذف سعة العبوة المخصصة لطعم ({item[0]})؟", do_del)

    # ==========================================================================
    # TAB CREATION: USER GUIDE
    # ==========================================================================
    def create_user_guide_tab(self):
        frame = ctk.CTkFrame(self.main_container, fg_color="transparent")
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(1, weight=1)
        
        lbl_head = ctk.CTkLabel(frame, text="دليل مستخدم نظام VaxGuard Pro المساعد", font=(ARABIC_FONT, 18, "bold"), text_color="#f4f4f5")
        lbl_head.grid(row=0, column=0, sticky="ne", padx=32, pady=(24, 8))
        
        scroll = ctk.CTkScrollableFrame(frame, fg_color="#111827", corner_radius=16)
        scroll.grid(row=1, column=0, sticky="nsew", padx=32, pady=(8, 24))
        
        guide_text = """
مرحباً بك في دليل التشغيل لنظام VaxGuard Pro المطور.

أولاً: لوحة التحكم والتحليل
تعرض إحصائيات الجرعات الإجمالية ونسبة المشاكل وأقرب التواريخ للانتهاء.

ثانياً: قواعد فحص مخزون اللقاحات
1. تاريخ انتهاء الصلاحية: يتم احتساب اللقاحات المنتهية مقارنة باليوم.
2. عبوات MMR: يجب أن يكون الرصيد من مضاعفات الـ 10.
3. عبوات BCG: يجب أن يكون الرصيد من مضاعفات الـ 20.
4. الهادر والمعدم: مسموح بهما لـ MMR و BCG فقط، والهادر مسموح لسابين فقط.
5. الصرف الصفري: يمنع تسجيل هادر/معدم عند غياب المتطعمين.
6. التخزين الزائد: تنبيه إذا تجاوز الرصيد متوسط الاستهلاك بمقدار عامل الفحص (مثلاً 1.5 ضعف).

ثالثاً: خطوات الفحص
1. اختر ملف الإكسيل في تبويب فحص المخزون.
2. طابق الأعمدة بالربط الذكي.
3. اضغط زر الفحص وعاين المشاكل الملونة.
4. صدر تقرير RTL منسق بالألوان (صفوف صفراء للمخالفات).

رابعاً: روابط الأسماء الذكية (Name Ties)
تتيح لك ربط المسميات المختلفة ببعضها لمرة واحدة، ليقوم البرنامج بترجمتها تلقائياً عبر كل أقسام وفحوصات النظام.

خامساً: النسخ الاحتياطي ومزامنة البيانات
يمكنك تصدير النسخة الاحتياطية كملف JSON لتبادل البيانات مع تطبيق الويب بكل سهولة وسرعة.
        """
        
        lbl_content = ctk.CTkLabel(scroll, text=guide_text, font=(ARABIC_FONT, 12), text_color="#d1d5db", justify="right", wraplength=550)
        lbl_content.pack(pady=16, padx=16, anchor="ne")
        
        return frame

    def switch_to_issues(self):
        self.select_tab("stock_reviewer")
        # Go to reviewer tab
        
    def download_stock_template(self):
        file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Files", "*.xlsx")], initialfile="VaxGuard_Stock_Template.xlsx")
        if not file_path:
            return
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "نموذج الجرد المعتمد"
            ws.views.sheetView[0].showGridLines = True
            ws.sheet_view.rightToLeft = True
            
            headers = [
                'مكتب الصحة',
                'الطعم',
                'الرصيد المتبقي',
                'عدد المتطعمين',
                'الهادر',
                'المعدم',
                'رقم التشغيلة',
                'تاريخ الدخول',
                'تاريخ الانتهاء'
            ]
            ws.append(headers)
            
            # Style header
            for cell in ws[1]:
                cell.font = openpyxl.styles.Font(name='Arial', size=11, bold=True, color='FFFFFF')
                cell.fill = openpyxl.styles.PatternFill(patternType='solid', fgColor='10B981')
                cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')
                
            # Add dummy rows
            ws.append(['بندر اهناسيا', 'MMR', 30, 150, 10, 0, '0164W049', '2026-07-01', '31 الجمعة , ديسمبر, 2027'])
            ws.append(['مكتب قاي', 'بى سى جى', 40, 200, 20, 0, '0164W050', '2026-07-02', '30 الثلاثاء , يونيو, 2028'])
            
            # Format rows
            for row in range(2, 4):
                for cell in ws[row]:
                    cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')
                    
            wb.save(file_path)
            CustomToast(self, "تم تحميل نموذج شيت جرد اللقاحات بنجاح", is_success=True)
        except Exception as e:
            CustomToast(self, f"فشل التصدير: {str(e)}", is_success=False)

    def update_python_totals(self):
        # Clear tot_tree
        for row in self.tot_tree.get_children():
            self.tot_tree.delete(row)
            
        selected_office = self.combo_totals_office.get()
        
        # Filter stock_results
        if selected_office == "كافة المكاتب الصحية (الكل)":
            records = self.stock_results
        else:
            records = [r for r in self.stock_results if r["office"] == selected_office]
            
        # Aggregate by vaccine
        totals = {}
        for r in records:
            vac = r["vaccine"]
            if vac not in totals:
                totals[vac] = {"remaining": 0, "vaccinated": 0, "wastage": 0, "destroyed": 0}
            t = totals[vac]
            t["remaining"] += r["remaining"]
            t["vaccinated"] += r["vaccinated"]
            t["wastage"] += r["wastage"]
            t["destroyed"] += r["destroyed"]
            
        self.python_stock_totals = []
        for vac, t in totals.items():
            self.python_stock_totals.append({
                "vaccine": vac,
                "remaining": t["remaining"],
                "vaccinated": t["vaccinated"],
                "wastage": t["wastage"],
                "destroyed": t["destroyed"]
            })
            self.tot_tree.insert("", "end", values=(
                vac,
                f"{t['remaining']:,} جرعة",
                f"{t['vaccinated']:,} جرعة",
                f"{t['wastage']:,} جرعة",
                f"{t['destroyed']:,} جرعة"
            ))

    def export_totals_excel_click(self):
        if not hasattr(self, "python_stock_totals") or not self.python_stock_totals:
            CustomToast(self, "لا توجد بيانات إجماليات للتصدير", is_success=False)
            return
            
        file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Files", "*.xlsx")], initialfile="VaxGuard_Totals.xlsx")
        if not file_path:
            return
            
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Totals Summary"
            ws.views.sheetView[0].showGridLines = True
            ws.sheet_view.rightToLeft = True
            
            ws.merge_cells('A1:E1')
            title_cell = ws.cell(row=1, column=1)
            selected_office = self.combo_totals_office.get()
            title_cell.value = f"تقرير إجماليات مخزون اللقاحات - مكتب: {selected_office}"
            title_cell.font = openpyxl.styles.Font(name='Arial', size=14, bold=True, color='FFFFFF')
            title_cell.fill = openpyxl.styles.PatternFill(patternType='solid', fgColor='7C3AED')
            title_cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')
            ws.row_dimensions[1].height = 40
            
            headers = ['اسم اللقاح / الطعم', 'إجمالي الرصيد المتبقي (جرعة)', 'إجمالي عدد المتطعمين', 'إجمالي الفاقد الهادر', 'إجمالي التالف المعدم']
            ws.append(headers)
            
            for cell in ws[2]:
                cell.font = openpyxl.styles.Font(name='Arial', size=11, bold=True, color='FFFFFF')
                cell.fill = openpyxl.styles.PatternFill(patternType='solid', fgColor='4F46E5')
                cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')
                
            for t in self.python_stock_totals:
                ws.append([
                    t["vaccine"],
                    t["remaining"],
                    t["vaccinated"],
                    t["wastage"],
                    t["destroyed"]
                ])
                
            border_style = openpyxl.styles.Border(
                top=openpyxl.styles.Side(style='thin', color='E4E4E7'),
                bottom=openpyxl.styles.Side(style='thin', color='E4E4E7'),
                left=openpyxl.styles.Side(style='thin', color='E4E4E7'),
                right=openpyxl.styles.Side(style='thin', color='E4E4E7')
            )
            
            for row in range(3, len(self.python_stock_totals) + 3):
                ws.row_dimensions[row].height = 25
                for cell in ws[row]:
                    cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')
                    cell.border = border_style
                    
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = 25
                
            wb.save(file_path)
            CustomToast(self, "تم تصدير ملف إجماليات اللقاحات بنجاح", is_success=True)
        except Exception as e:
            CustomToast(self, f"فشل التصدير: {str(e)}", is_success=False)

    def export_totals_png_click(self):
        if not hasattr(self, "python_stock_totals") or not self.python_stock_totals:
            CustomToast(self, "لا توجد بيانات إجماليات للتصدير", is_success=False)
            return
            
        file_path = filedialog.asksaveasfilename(defaultextension=".png", filetypes=[("PNG Image", "*.png")], initialfile="VaxGuard_Totals.png")
        if not file_path:
            return
            
        from PIL import ImageDraw, ImageFont
        
        w, h = 920, 150 + len(self.python_stock_totals) * 45 + 50
        img = Image.new("RGB", (w, h), "#090a10")
        draw = ImageDraw.Draw(img)
        
        try:
            font_title = ImageFont.truetype("arial.ttf", 22)
            font_headers = ImageFont.truetype("arial.ttf", 14)
            font_rows = ImageFont.truetype("arial.ttf", 12)
        except:
            font_title = font_headers = font_rows = ImageFont.load_default()
            
        selected_office = self.combo_totals_office.get()
        draw.text((w/2, 40), f"كشف إجماليات مخزون اللقاحات - {selected_office}", font=font_title, fill="#a78bfa", anchor="mm")
        draw.text((w/2, 68), "تطبيق VaxGuard Pro للتحقق والمطابقة الذكية للمخزون والتشغيلات الطبية", font=font_rows, fill="#64748b", anchor="mm")
        
        draw.rectangle([20, 100, w-20, 140], fill="#1e1b4b", outline="#312e81")
        
        headers = ['اسم اللقاح / الطعم', 'إجمالي المتبقي (جرعة)', 'إجمالي عدد المتطعمين', 'إجمالي الهادر', 'إجمالي التالف المعدم']
        col_xs = [800, 620, 440, 260, 80]
        
        for idx, h_text in enumerate(headers):
            draw.text((col_xs[idx] + 50, 120), h_text, font=font_headers, fill="#f4f4f5", anchor="mm")
            
        y = 140
        for idx, t in enumerate(self.python_stock_totals):
            fill_color = "#111827" if idx % 2 == 0 else "#090a10"
            draw.rectangle([20, y, w-20, y+40], fill=fill_color)
            draw.line([20, y+40, w-20, y+40], fill="#1e293b", width=1)
            
            row_data = [
                t["vaccine"],
                f"{t['remaining']:,}",
                f"{t['vaccinated']:,}",
                f"{t['wastage']:,}",
                f"{t['destroyed']:,}"
            ]
            
            for c_idx, val in enumerate(row_data):
                color = "#34d399" if c_idx == 1 else ("#e4e4e7" if c_idx == 0 else "#a1a1aa")
                draw.text((col_xs[c_idx] + 50, y + 20), str(val), font=font_rows, fill=color, anchor="mm")
                
            y += 40
            
        draw.text((w - 30, h - 25), "مصمم بواسطة المهندس وائل سيد - VaxGuard Pro Engine", font=font_rows, fill="#475569", anchor="rm")
        
        try:
            img.save(file_path)
            CustomToast(self, "تم حفظ كشف الإجماليات كصورة بنجاح", is_success=True)
        except Exception as e:
            CustomToast(self, f"فشل حفظ الصورة: {str(e)}", is_success=False)

    def export_results_png(self):
        if not self.stock_results:
            CustomToast(self, "لا توجد نتائج لتصديرها كصورة", is_success=False)
            return
            
        file_path = filedialog.asksaveasfilename(defaultextension=".png", filetypes=[("PNG Image", "*.png")], initialfile="VaxGuard_Stock_Report.png")
        if not file_path:
            return
            
        from PIL import ImageDraw, ImageFont
        
        max_rows = min(len(self.stock_results), 30)
        
        w, h = 980, 150 + max_rows * 40 + 50
        img = Image.new("RGB", (w, h), "#090a10")
        draw = ImageDraw.Draw(img)
        
        try:
            font_title = ImageFont.truetype("arial.ttf", 22)
            font_headers = ImageFont.truetype("arial.ttf", 14)
            font_rows = ImageFont.truetype("arial.ttf", 11)
        except:
            font_title = font_headers = font_rows = ImageFont.load_default()
            
        draw.text((w/2, 40), "كشف نتائج فحص مخزون الوحدات والمكاتب الصحية", font=font_title, fill="#a78bfa", anchor="mm")
        draw.text((w/2, 68), "تطبيق VaxGuard Pro للتحقق والمطابقة الذكية للمخزون والتشغيلات الطبية", font=font_rows, fill="#64748b", anchor="mm")
        
        draw.rectangle([20, 100, w-20, 140], fill="#1e1b4b", outline="#312e81")
        
        headers = ['الصف', 'مكتب الصحة', 'الطعم', 'رقم التشغيلة', 'الرصيد المتبقي', 'الحالة المكتشفة', 'تفاصيل المخالفات والملاحظات']
        col_xs = [900, 720, 580, 460, 340, 220, 30]
        
        for idx, h_text in enumerate(headers):
            draw.text((col_xs[idx] + 40, 120), h_text, font=font_headers, fill="#f4f4f5", anchor="mm")
            
        y = 140
        for idx in range(max_rows):
            r = self.stock_results[idx]
            
            fill_color = "#111827" if idx % 2 == 0 else "#090a10"
            if r["isExpired"]:
                fill_color = "#451a21"
            elif len(r["issues"]) > 0:
                fill_color = "#453115"
                
            draw.rectangle([20, y, w-20, y+38], fill=fill_color)
            draw.line([20, y+38, w-20, y+38], fill="#1e293b", width=1)
            
            status_str = "منتهي الصلاحية" if r["isExpired"] else ("به مخالفات" if len(r["issues"]) > 0 else "سليم")
            issues_str = " | ".join(r["issues"]) if len(r["issues"]) > 0 else "مطابق للمواصفات"
            
            row_data = [
                f"#{r['rowNum']}",
                r["office"],
                r["vaccine"],
                r["batchId"] or "—",
                str(r["remaining"]),
                status_str,
                issues_str if len(issues_str) < 40 else issues_str[:38] + "..."
            ]
            
            for c_idx, val in enumerate(row_data):
                color = "#f87171" if r["isExpired"] else ("#fbbf24" if len(r["issues"]) > 0 else "#d1d5db")
                draw.text((col_xs[c_idx] + 40, y + 19), str(val), font=font_rows, fill=color, anchor="mm")
                
            y += 38
            
        draw.text((w - 30, h - 25), "مصمم بواسطة المهندس وائل سيد - VaxGuard Pro Engine", font=font_rows, fill="#475569", anchor="rm")
        
        try:
            img.save(file_path)
            CustomToast(self, "تم تصدير نتائج التقرير كصورة بنجاح", is_success=True)
        except Exception as e:
            CustomToast(self, f"فشل تصدير الصورة: {str(e)}", is_success=False)

    def create_about_tab(self):
        frame = ctk.CTkFrame(self.main_container, fg_color="transparent")
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(1, weight=1)
        
        lbl_head = ctk.CTkLabel(frame, text="حول المطور (About Developer)", font=(ARABIC_FONT, 18, "bold"), text_color="#f4f4f5")
        lbl_head.grid(row=0, column=0, sticky="ne", padx=32, pady=(24, 8))
        
        scroll = ctk.CTkScrollableFrame(frame, fg_color="#111827", corner_radius=16)
        scroll.grid(row=1, column=0, sticky="nsew", padx=32, pady=(8, 24))
        
        # Profile Image
        img_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "about-me.jpg")
        if os.path.exists(img_path):
            try:
                pil_img = Image.open(img_path)
                ctk_img = ctk.CTkImage(light_image=pil_img, dark_image=pil_img, size=(120, 120))
                lbl_img = ctk.CTkLabel(scroll, image=ctk_img, text="")
                lbl_img.pack(pady=16)
            except Exception as e:
                pass
                
        lbl_name = ctk.CTkLabel(scroll, text="Designed by Wael Sayed", font=(ARABIC_FONT, 16, "bold"), text_color="#a78bfa")
        lbl_name.pack(pady=4)
        
        lbl_title = ctk.CTkLabel(scroll, text="Software Developer & Language Enthusiast", font=(ENGLISH_FONT, 12), text_color="#94a3b8")
        lbl_title.pack(pady=2)
        
        desc_text = (
            "Hello! I'm Wael, a passionate developer and language enthusiast. "
            "I built DeutschMeister Pro and VaxGuard Pro to provide seamless learning, assessment, "
            "and stock validation tools. This system helps public health offices check vaccine stocks, "
            "track batch details, and manage databases efficiently with dynamic customization."
        )
        lbl_desc = ctk.CTkLabel(scroll, text=desc_text, font=(ARABIC_FONT, 12), text_color="#d1d5db", justify="center", wraplength=500)
        lbl_desc.pack(pady=16, padx=20)
        
        # Social links / buttons
        social_frame = ctk.CTkFrame(scroll, fg_color="transparent")
        social_frame.pack(pady=12)
        
        btn_li = ctk.CTkButton(social_frame, text="💼 LinkedIn", font=(ARABIC_FONT, 11, "bold"), fg_color="#1e293b", hover_color="#334155", width=120)
        btn_li.pack(side="right", padx=6)
        
        btn_gh = ctk.CTkButton(social_frame, text="💻 GitHub", font=(ARABIC_FONT, 11, "bold"), fg_color="#1e293b", hover_color="#334155", width=120)
        btn_gh.pack(side="right", padx=6)
        
        btn_tw = ctk.CTkButton(social_frame, text="🐦 Twitter / X", font=(ARABIC_FONT, 11, "bold"), fg_color="#1e293b", hover_color="#334155", width=120)
        btn_tw.pack(side="right", padx=6)
        
        btn_mail = ctk.CTkButton(social_frame, text="✉️ Email", font=(ARABIC_FONT, 11, "bold"), fg_color="#1e293b", hover_color="#334155", width=120)
        btn_mail.pack(side="right", padx=6)
        
        return frame

    # ==========================================================================
    # TAB CREATION: UTILITIES & SERVICES (الأدوات والخدمات المساعدة)
    # ==========================================================================
    def create_utilities_tab(self):
        frame = ctk.CTkFrame(self.main_container, fg_color="transparent")
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(1, weight=1)
        
        lbl_head = ctk.CTkLabel(frame, text="الأدوات والخدمات المساعدة الإضافية", font=(ARABIC_FONT, 18, "bold"), text_color="#f4f4f5")
        lbl_head.grid(row=0, column=0, sticky="ne", padx=32, pady=(24, 8))
        
        self.utilities_main_scroll = ctk.CTkScrollableFrame(frame, fg_color="transparent")
        self.utilities_main_scroll.grid(row=1, column=0, sticky="nsew", padx=32, pady=(8, 24))
        
        # Grid menu of utilities
        self.util_menu_box = ctk.CTkFrame(self.utilities_main_scroll, fg_color="#111827", corner_radius=16)
        self.util_menu_box.pack(pady=12, fill="x", padx=10)
        
        lbl_util_title = ctk.CTkLabel(self.util_menu_box, text="فاحص التطعيمات المتأخرة للأطفال (Missing Vaccinations Checker)", font=(ARABIC_FONT, 14, "bold"), text_color="#a78bfa")
        lbl_util_title.pack(anchor="ne", padx=24, pady=(16, 6))
        
        lbl_util_desc = ctk.CTkLabel(self.util_menu_box, text="مراجعة ملف جرد لقاحات وتطعيمات الأطفال والتحقق من اكتمال الطعوم المقررة لكل جرعة والوقوف على أي تأخيرات.", font=(ARABIC_FONT, 11), text_color="#94a3b8", justify="right", wraplength=600)
        lbl_util_desc.pack(anchor="ne", padx=24, pady=4)
        
        btn_launch = ctk.CTkButton(self.util_menu_box, text="تشغيل أداة الفحص", font=(ARABIC_FONT, 12, "bold"), fg_color="#8b5cf6", hover_color="#7c3aed", command=self.show_missing_vacc_checker_workspace)
        btn_launch.pack(anchor="ne", padx=24, pady=(12, 16))
        
        # Workspace area for active utility (initially hidden)
        self.missing_work_area = ctk.CTkFrame(self.utilities_main_scroll, fg_color="#111827", corner_radius=16)
        
        self.missing_vaccine_records = []
        return frame

    def show_missing_vacc_checker_workspace(self):
        self.util_menu_box.pack_forget()
        self.missing_work_area.pack(pady=12, fill="both", expand=True, padx=10)
        self.reset_missing_checker_python()

    def hide_missing_vacc_checker_workspace(self):
        self.missing_work_area.pack_forget()
        self.util_menu_box.pack(pady=12, fill="x", padx=10)

    def reset_missing_checker_python(self):
        for w in self.missing_work_area.winfo_children():
            w.destroy()
            
        lbl_title = ctk.CTkLabel(self.missing_work_area, text="فحص ومستكشف التطعيمات المتأخرة والناقصة للأطفال", font=(ARABIC_FONT, 13, "bold"), text_color="#f43f5e")
        lbl_title.pack(anchor="ne", padx=24, pady=(16, 6))
        
        btn_close = ctk.CTkButton(self.missing_work_area, text="إغلاق الأداة", font=(ARABIC_FONT, 11, "bold"), fg_color="#ef4444", hover_color="#dc2626", width=100, command=self.hide_missing_vacc_checker_workspace)
        btn_close.pack(anchor="ne", padx=24, pady=4)
        
        # Upload zone card
        upload_box = ctk.CTkFrame(self.missing_work_area, fg_color="#0a0a0f", border_color="#312e81", border_width=1, corner_radius=16, height=180)
        upload_box.pack(pady=20, padx=24, fill="x")
        upload_box.pack_propagate(False)
        
        lbl_up_icon = ctk.CTkLabel(upload_box, text="👶", font=(ENGLISH_FONT, 36))
        lbl_up_icon.pack(pady=(20, 4))
        
        lbl_up_text = ctk.CTkLabel(upload_box, text="اختر ملف إكسيل لجرد وتطعيمات الأطفال المتأخرة", font=(ARABIC_FONT, 12, "bold"), text_color="#f3f4f6")
        lbl_up_text.pack(pady=2)
        
        btn_browse = ctk.CTkButton(upload_box, text="تصفح ملفات الجهاز (.xlsx)", font=(ARABIC_FONT, 11, "bold"), fg_color="#10b981", hover_color="#059669", command=self.load_missing_vaccinations_file)
        btn_browse.pack(pady=(12, 16))

    def load_missing_vaccinations_file(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx;*.xls")])
        if not file_path:
            return
            
        try:
            df = pd.read_excel(file_path, skiprows=3)
            df.columns = df.columns.map(str)
            
            self.missing_vaccine_records = []
            current_child = None
            current_vaccines = []
            
            for _, row in df.iterrows():
                name = row.get("الاسم")
                dose = row.get("الجرعة")
                vaccine = row.get("نوع الطعم")
                
                if pd.notna(name) and str(name).strip() != "":
                    if current_child:
                        self.add_missing_record_python(current_child, current_vaccines)
                        
                    dir_val = str(row.get("المديرية") or "")
                    adm_val = str(row.get("الادارة الصحية") or "")
                    unit_val = str(row.get("الوحدة الصحية") or "")
                    
                    if not dir_val:
                        dir_val = str(row.get("مكان التطعيم - المديرية") or "")
                    if not adm_val:
                        adm_val = str(row.get("مكان التطعيم - الادارة الصحية") or "")
                    if not unit_val:
                        unit_val = str(row.get("مكان التطعيم - الوحدة الصحية") or "")
                        
                    loc = ' - '.join(filter(None, [dir_val, adm_val, unit_val]))
                    
                    birth_date_raw = row.get("تاريخ الميلاد")
                    birth_date_str = ""
                    if pd.notna(birth_date_raw):
                        if isinstance(birth_date_raw, datetime.datetime):
                            birth_date_str = birth_date_raw.strftime("%Y-%m-%d")
                        else:
                            birth_date_str = str(birth_date_raw).split()[0]
                            
                    current_child = {
                        "serial": row.get("م"),
                        "name": str(name).strip(),
                        "birth_date": birth_date_str,
                        "dose": str(dose).strip() if pd.notna(dose) else "",
                        "location": loc,
                        "reg_num": str(row.get("رقم القيد") or "—")
                    }
                    current_vaccines = []
                    
                if pd.notna(vaccine):
                    cleaned_v = str(vaccine).strip().replace('"', '').replace('\n', '').replace('\r', '').strip()
                    if cleaned_v:
                        current_vaccines.append(cleaned_v)
                        
            if current_child:
                self.add_missing_record_python(current_child, current_vaccines)
                
            self.render_missing_results_python()
            CustomToast(self, f"اكتمل الفحص: تم العثور على {len(self.missing_vaccine_records)} أطفال متأخرين", is_success=len(self.missing_vaccine_records) == 0)
            
        except Exception as e:
            CustomToast(self, f"فشل قراءة الملف: {str(e)}", is_success=False)

    def add_missing_record_python(self, child, received):
        dose = child["dose"]
        
        vaccine_packages = {}
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("SELECT doseLevel, vaccines FROM vaccine_packages")
        rows = c.fetchall()
        conn.close()
        
        for dose_lvl, v_str in rows:
            vaccine_packages[dose_lvl] = [x.strip() for x in v_str.split('،') if x.strip()]
            
        if not dose or dose not in vaccine_packages:
            return
            
        required = vaccine_packages[dose]
        missing = [v for v in required if v not in received]
        
        if missing:
            self.missing_vaccine_records.append({
                "serial": child["serial"],
                "name": child["name"],
                "birth_date": child["birth_date"],
                "dose": dose,
                "missing": '، '.join(missing),
                "received": '، '.join(received) if received else "لم يتلقَ أي طعم بالملف",
                "location": child["location"],
                "reg_num": child["reg_num"]
            })

    def render_missing_results_python(self):
        for w in self.missing_work_area.winfo_children():
            w.destroy()
            
        top_bar = ctk.CTkFrame(self.missing_work_area, fg_color="transparent")
        top_bar.pack(fill="x", pady=(0, 10))
        
        lbl_sum = ctk.CTkLabel(top_bar, text=f"تم العثور على {len(self.missing_vaccine_records)} أطفال لديهم تطعيمات متأخرة أو ناقصة", font=(ARABIC_FONT, 12), text_color="#f43f5e")
        lbl_sum.pack(side="right", padx=10)
        
        btn_excel = ctk.CTkButton(top_bar, text="تصدير كشيت إكسيل (RTL)", font=(ARABIC_FONT, 11, "bold"), fg_color="#10b981", hover_color="#059669", width=160, command=self.export_missing_excel_python)
        btn_excel.pack(side="left", padx=6)
        
        btn_png = ctk.CTkButton(top_bar, text="تصدير كصورة (PNG)", font=(ARABIC_FONT, 11, "bold"), fg_color="#ec4899", hover_color="#db2777", width=140, command=self.export_missing_png_python)
        btn_png.pack(side="left", padx=6)
        
        btn_reset = ctk.CTkButton(top_bar, text="فحص ملف آخر", font=(ARABIC_FONT, 11, "bold"), fg_color="#4b5563", hover_color="#374151", width=120, command=self.reset_missing_checker_python)
        btn_reset.pack(side="left", padx=6)
        
        tree_frame = ctk.CTkFrame(self.missing_work_area, fg_color="#0a0a0f", corner_radius=12)
        tree_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        self.missing_tree = ttk.Treeview(tree_frame, columns=("serial", "name", "dose", "missing", "received", "location", "expiry"), show="headings", height=15)
        self.missing_tree.heading("serial", text="م", anchor="center")
        self.missing_tree.heading("name", text="اسم الطفل", anchor="e")
        self.missing_tree.heading("dose", text="الجرعة", anchor="center")
        self.missing_tree.heading("missing", text="الطعوم المتأخرة والناقصة", anchor="e")
        self.missing_tree.heading("received", text="الطعوم المتلقاة", anchor="e")
        self.missing_tree.heading("location", text="مكان التطعيم", anchor="e")
        self.missing_tree.heading("expiry", text="تاريخ الميلاد", anchor="center")
        
        self.missing_tree.column("serial", width=50, anchor="center")
        self.missing_tree.column("name", width=180, anchor="e")
        self.missing_tree.column("dose", width=100, anchor="center")
        self.missing_tree.column("missing", width=220, anchor="e")
        self.missing_tree.column("received", width=220, anchor="e")
        self.missing_tree.column("location", width=200, anchor="e")
        self.missing_tree.column("expiry", width=100, anchor="center")
        self.missing_tree.pack(side="right", fill="both", expand=True, padx=(0, 8), pady=8)
        missing_scroll = ctk.CTkScrollbar(tree_frame, command=self.missing_tree.yview)
        missing_scroll.pack(side="left", fill="y", pady=8, padx=(8, 0))
        self.missing_tree.configure(yscrollcommand=missing_scroll.set)
        
        for r in self.missing_vaccine_records:
            self.missing_tree.insert("", "end", values=(
                r["serial"] or "—",
                r["name"],
                r["dose"],
                r["missing"],
                r["received"],
                r["location"],
                r["birth_date"] or "—"
            ))

    def export_missing_excel_python(self):
        if not self.missing_vaccine_records:
            CustomToast(self, "لا توجد سجلات للتصدير", is_success=False)
            return
            
        file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Files", "*.xlsx")], initialfile="Missing_Vaccinations_Report.xlsx")
        if not file_path:
            return
            
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Missing Doses"
            ws.views.sheetView[0].showGridLines = True
            ws.sheet_view.rightToLeft = True
            
            ws.merge_cells('A1:H1')
            title_cell = ws.cell(row=1, column=1)
            title_cell.value = "تقرير الأطفال المتأخرين والناقصين عن تطعيماتهم المستهدفة"
            title_cell.font = openpyxl.styles.Font(name='Arial', size=14, bold=True, color='FFFFFF')
            title_cell.fill = openpyxl.styles.PatternFill(patternType='solid', fgColor='E11D48')
            title_cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')
            ws.row_dimensions[1].height = 40
            
            headers = [
                'م',
                'اسم الطفل',
                'الجرعة المستهدفة',
                'الطعوم المتأخرة / الناقصة',
                'الطعوم التي تلقاها بالملف',
                'مكان التطعيم (الوحدة/الإدارة)',
                'تاريخ الميلاد',
                'رقم القيد'
            ]
            ws.append(headers)
            
            for cell in ws[2]:
                cell.font = openpyxl.styles.Font(name='Arial', size=11, bold=True, color='FFFFFF')
                cell.fill = openpyxl.styles.PatternFill(patternType='solid', fgColor='1E1B4B')
                cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')
                
            for r in self.missing_vaccine_records:
                ws.append([
                    r["serial"],
                    r["name"],
                    r["dose"],
                    r["missing"],
                    r["received"],
                    r["location"],
                    r["birth_date"],
                    r["reg_num"]
                ])
                
            border_style = openpyxl.styles.Border(
                top=openpyxl.styles.Side(style='thin', color='E4E4E7'),
                bottom=openpyxl.styles.Side(style='thin', color='E4E4E7'),
                left=openpyxl.styles.Side(style='thin', color='E4E4E7'),
                right=openpyxl.styles.Side(style='thin', color='E4E4E7')
            )
            
            for row in range(3, len(self.missing_vaccine_records) + 3):
                ws.row_dimensions[row].height = 25
                for col_idx, cell in enumerate(ws[row], 1):
                    cell.alignment = openpyxl.styles.Alignment(
                        horizontal='right' if col_idx in (2, 4, 5, 6) else 'center',
                        vertical='center'
                    )
                    cell.border = border_style
                    cell.font = openpyxl.styles.Font(name='Arial', size=10)
                    
                    if col_idx == 4:
                        cell.fill = openpyxl.styles.PatternFill(patternType='solid', fgColor='FFCDD2')
                        cell.font = openpyxl.styles.Font(name='Arial', size=10, bold=True, color='B71C1C')
                        
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = 25
                
            wb.save(file_path)
            CustomToast(self, "تم تصدير تقرير التطعيمات المتأخرة بنجاح", is_success=True)
        except Exception as e:
            CustomToast(self, f"فشل التصدير: {str(e)}", is_success=False)

    def export_missing_png_python(self):
        if not self.missing_vaccine_records:
            CustomToast(self, "لا توجد سجلات للتصدير كصورة", is_success=False)
            return
            
        file_path = filedialog.asksaveasfilename(defaultextension=".png", filetypes=[("PNG Image", "*.png")], initialfile="Missing_Vaccinations_Report.png")
        if not file_path:
            return
            
        from PIL import ImageDraw, ImageFont
        
        max_rows = min(len(self.missing_vaccine_records), 30)
        w, h = 980, 150 + max_rows * 40 + 50
        img = Image.new("RGB", (w, h), "#090a10")
        draw = ImageDraw.Draw(img)
        
        try:
            font_title = ImageFont.truetype("arial.ttf", 22)
            font_headers = ImageFont.truetype("arial.ttf", 14)
            font_rows = ImageFont.truetype("arial.ttf", 11)
        except:
            font_title = font_headers = font_rows = ImageFont.load_default()
            
        draw.text((w/2, 45), "كشف الأطفال المتأخرين والناقصين عن تطعيماتهم المستهدفة", font=font_title, fill="#f43f5e", anchor="mm")
        draw.text((w/2, 72), "منظومة VaxGuard Suite للتحقق والمطابقة والخدمات الإضافية", font=font_rows, fill="#64748b", anchor="mm")
        
        draw.rectangle([20, 100, w-20, 140], fill="#1e1b4b", outline="#312e81")
        
        headers = ['م', 'اسم الطفل', 'الجرعة', 'الطعوم المتأخرة والناقصة', 'الطعوم المتلقاة', 'مكان التطعيم', 'تاريخ الميلاد']
        col_xs = [910, 760, 620, 440, 260, 100, 30]
        
        for idx, h_text in enumerate(headers):
            draw.text((col_xs[idx] + 35, 120), h_text, font=font_headers, fill="#f4f4f5", anchor="mm")
            
        y = 140
        for idx in range(max_rows):
            r = self.missing_vaccine_records[idx]
            fill_color = "#111827" if idx % 2 == 0 else "#090a10"
            draw.rectangle([20, y, w-20, y+38], fill=fill_color)
            draw.line([20, y+38, w-20, y+38], fill="#1e293b", width=1)
            
            missing_txt = r["missing"]
            if len(missing_txt) > 25: missing_txt = missing_txt[:23] + "..."
            rec_txt = r["received"]
            if len(rec_txt) > 25: rec_txt = rec_txt[:23] + "..."
            loc_txt = r["location"]
            if len(loc_txt) > 20: loc_txt = loc_txt[:18] + "..."
            
            row_data = [
                str(r["serial"] or idx + 1),
                r["name"],
                r["dose"],
                missing_txt,
                rec_txt,
                loc_txt,
                r["birth_date"] or "—"
            ]
            
            for c_idx, val in enumerate(row_data):
                color = "#f87171" if c_idx == 3 else ("#ffffff" if c_idx == 1 else "#d1d5db")
                draw.text((col_xs[c_idx] + 35, y + 19), str(val), font=font_rows, fill=color, anchor="mm")
                
            y += 38
            
        draw.text((w - 30, h - 25), "مصمم بواسطة المهندس وائل سيد - VaxGuard Suite Engine", font=font_rows, fill="#475569", anchor="rm")
        
        try:
            img.save(file_path)
            CustomToast(self, "تم تصدير التقرير كصورة بنجاح", is_success=True)
        except Exception as e:
            CustomToast(self, f"فشل تصدير الصورة: {str(e)}", is_success=False)

    def load_vaccine_packages_table(self):
        for row in self.pkg_tree.get_children():
            self.pkg_tree.delete(row)
            
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("SELECT doseLevel, vaccines FROM vaccine_packages")
        rows = c.fetchall()
        conn.close()
        
        for dose, vacs in rows:
            self.pkg_tree.insert("", "end", values=(dose, vacs))

    def save_vaccine_package_click(self):
        dose = self.combo_pkg_dose.get()
        vacs = self.txt_pkg_vaccines.get().strip()
        
        if not vacs:
            CustomToast(self, "يرجى إدخال اللقاحات المطلوبة بالباقة", is_success=False)
            return
            
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("INSERT OR REPLACE INTO vaccine_packages (doseLevel, vaccines) VALUES (?, ?)", (dose, vacs))
        conn.commit()
        conn.close()
        
        self.load_vaccine_packages_table()
        self.txt_pkg_vaccines.delete(0, 'end')
        CustomToast(self, "تم تحديث باقة الجرعة بنجاح", is_success=True)





if __name__ == "__main__":
    app = VaxGuardSuiteApp()
    app.mainloop()