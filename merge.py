import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pypdf import PdfWriter, PdfReader
import fitz  # PyMuPDF
from PIL import Image, ImageTk
import pytesseract
import docx
import os
import io
import sys

# --- مسار Tesseract (للويندوز) ---
if os.name == 'nt':
    pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'

# --- دوال المساعدة للواجهة ---
def get_resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

def browse_file(entry_widget, file_types):
    filename = filedialog.askopenfilename(title="اختر ملفاً", filetypes=file_types)
    if filename:
        entry_widget.delete(0, tk.END)
        entry_widget.insert(0, filename)

def browse_multiple_files(entry_widget, file_types):
    filenames = filedialog.askopenfilenames(title="اختر الملفات", filetypes=file_types)
    if filenames:
        entry_widget.delete(0, tk.END)
        entry_widget.insert(0, ";".join(filenames))

def browse_save(entry_widget, default_ext, file_types):
    filename = filedialog.asksaveasfilename(title="حفظ باسم", defaultextension=default_ext, filetypes=file_types)
    if filename:
        entry_widget.delete(0, tk.END)
        entry_widget.insert(0, filename)

def browse_folder(entry_widget):
    folder = filedialog.askdirectory(title="اختر مجلد الحفظ")
    if folder:
        entry_widget.delete(0, tk.END)
        entry_widget.insert(0, folder)


# ==========================================
# --- الدوال الأساسية (10 أدوات) ---
# ==========================================

def merge_pdfs():
    pdf1, pdf2, output = entry_pdf1.get(), entry_pdf2.get(), entry_merge_output.get()
    if not pdf1 or not pdf2 or not output: return messagebox.showerror("خطأ", "يرجى تعبئة جميع الحقول.")
    try:
        merger = PdfWriter()
        merger.append(pdf1); merger.append(pdf2)
        with open(output, "wb") as f: merger.write(f)
        messagebox.showinfo("نجاح", f"تم الدمج بنجاح في:\n{output}")
    except Exception as e: messagebox.showerror("خطأ", str(e))

def split_pdf():
    input_pdf, pages_text, output = entry_split_input.get(), entry_pages.get().strip(), entry_split_output.get()
    if not input_pdf or not pages_text or not output: return messagebox.showerror("خطأ", "يرجى تعبئة جميع الحقول.")
    try:
        reader, writer = PdfReader(input_pdf), PdfWriter()
        start, end = (int(x) for x in pages_text.split("-")) if "-" in pages_text else (int(pages_text), int(pages_text))
        for i in range(start - 1, end): writer.add_page(reader.pages[i])
        with open(output, "wb") as f: writer.write(f)
        messagebox.showinfo("نجاح", f"تم التقسيم بنجاح في:\n{output}")
    except Exception as e: messagebox.showerror("خطأ", str(e))

def pdf_to_images():
    input_pdf, output_folder = entry_p2i_input.get(), entry_p2i_output.get()
    if not input_pdf or not output_folder: return messagebox.showerror("خطأ", "يرجى تعبئة جميع الحقول.")
    try:
        doc = fitz.open(input_pdf)
        base_name = os.path.splitext(os.path.basename(input_pdf))[0]
        for page_num in range(len(doc)):
            doc.load_page(page_num).get_pixmap(dpi=300).save(os.path.join(output_folder, f"{base_name}_page_{page_num + 1}.jpg"))
        messagebox.showinfo("نجاح", f"تم تحويل {len(doc)} صفحة لصور.")
    except Exception as e: messagebox.showerror("خطأ", str(e))

def images_to_pdf():
    images, output_pdf = entry_i2p_input.get().split(";"), entry_i2p_output.get()
    if not images or images == [""] or not output_pdf: return messagebox.showerror("خطأ", "يرجى تعبئة جميع الحقول.")
    try:
        img_list = [Image.open(img).convert('RGB') for img in images if img]
        if img_list:
            img_list[0].save(output_pdf, save_all=True, append_images=img_list[1:])
            messagebox.showinfo("نجاح", f"تم تجميع الصور بنجاح.")
    except Exception as e: messagebox.showerror("خطأ", str(e))

def pdf_to_word_ocr():
    input_pdf, output_word, selected_lang = entry_p2w_input.get(), entry_p2w_output.get(), lang_var.get()
    if not input_pdf or not output_word: return messagebox.showerror("خطأ", "يرجى تعبئة جميع الحقول.")
    lang_code = 'ara' if selected_lang == "العربية" else 'ara+eng' if selected_lang == "العربية + الإنجليزية" else 'eng'
    try:
        doc, word_doc = fitz.open(input_pdf), docx.Document()
        entry_p2w_output.delete(0, tk.END); entry_p2w_output.insert(0, "جاري المعالجة... يرجى الانتظار.")
        root.update()
        for page_num in range(len(doc)):
            img = Image.open(io.BytesIO(doc.load_page(page_num).get_pixmap(dpi=300).tobytes("png")))
            word_doc.add_paragraph(pytesseract.image_to_string(img, lang=lang_code))
            if page_num < len(doc) - 1: word_doc.add_page_break()
        word_doc.save(output_word)
        entry_p2w_output.delete(0, tk.END); entry_p2w_output.insert(0, output_word)
        messagebox.showinfo("نجاح", "تم استخراج النصوص بنجاح!")
    except Exception as e: messagebox.showerror("خطأ", str(e))

def protect_pdf():
    input_pdf, password, output = entry_prot_input.get(), entry_prot_pass.get(), entry_prot_output.get()
    if not input_pdf or not password or not output: return messagebox.showerror("خطأ", "يرجى إدخال الملف وكلمة المرور ومسار الحفظ.")
    try:
        reader, writer = PdfReader(input_pdf), PdfWriter()
        for page in reader.pages: writer.add_page(page)
        writer.encrypt(password)
        with open(output, "wb") as f: writer.write(f)
        messagebox.showinfo("نجاح", "تم حماية الملف بكلمة مرور بنجاح!")
    except Exception as e: messagebox.showerror("خطأ", str(e))

def compress_pdf():
    input_pdf, output = entry_comp_input.get(), entry_comp_output.get()
    if not input_pdf or not output: return messagebox.showerror("خطأ", "يرجى تعبئة الحقول.")
    try:
        doc = fitz.open(input_pdf)
        doc.save(output, garbage=4, deflate=True) 
        messagebox.showinfo("نجاح", "تم ضغط الملف وتقليل حجمه بنجاح!")
    except Exception as e: messagebox.showerror("خطأ", str(e))

def add_watermark():
    input_pdf, watermark_img, output = entry_wm_input.get(), entry_wm_img.get(), entry_wm_output.get()
    opacity_text = wm_alpha_var.get()
    
    if not input_pdf or not watermark_img or not output: return messagebox.showerror("خطأ", "يرجى تعبئة الحقول.")
    
    try:
        opacity_factor = int(opacity_text.split("%")[0]) / 100.0
        
        img = Image.open(watermark_img).convert("RGBA")
        r, g, b, a = img.split()
        a = a.point(lambda p: p * opacity_factor)
        img.putalpha(a)
        
        img_byte_arr = io.BytesIO()
        img.save(img_byte_arr, format='PNG')
        img_bytes = img_byte_arr.getvalue()

        doc = fitz.open(input_pdf)
        for page in doc:
            rect = page.rect
            w, h = 250, 250
            x0, y0 = (rect.width - w)/2, (rect.height - h)/2
            img_rect = fitz.Rect(x0, y0, x0+w, y0+h)
            page.insert_image(img_rect, stream=img_bytes, keep_proportion=True)
            
        doc.save(output)
        messagebox.showinfo("نجاح", "تم إضافة العلامة المائية الشفافة لجميع الصفحات!")
    except Exception as e: 
        messagebox.showerror("خطأ", str(e))

def rotate_pdf():
    input_pdf, angle, output = entry_rot_input.get(), rot_var.get(), entry_rot_output.get()
    if not input_pdf or not output: return messagebox.showerror("خطأ", "يرجى تعبئة الحقول.")
    try:
        deg = int(angle.replace(" درجة", ""))
        reader, writer = PdfReader(input_pdf), PdfWriter()
        for page in reader.pages:
            writer.add_page(page)
            writer.pages[-1].rotate(deg)
        with open(output, "wb") as f: writer.write(f)
        messagebox.showinfo("نجاح", f"تم تدوير الملف بـ {deg} درجة بنجاح!")
    except Exception as e: messagebox.showerror("خطأ", str(e))

def extract_raw_images():
    input_pdf, output_folder = entry_ext_input.get(), entry_ext_output.get()
    if not input_pdf or not output_folder: return messagebox.showerror("خطأ", "يرجى تعبئة الحقول.")
    try:
        doc = fitz.open(input_pdf)
        img_count = 0
        for i in range(len(doc)):
            for img in doc.get_page_images(i):
                xref = img[0]
                pix = fitz.Pixmap(doc, xref)
                if pix.n - pix.alpha > 3: pix = fitz.Pixmap(fitz.csRGB, pix)
                pix.save(os.path.join(output_folder, f"extracted_img_{img_count}.png"))
                pix = None
                img_count += 1
        messagebox.showinfo("نجاح", f"تم استخراج {img_count} صورة أصلية بنجاح!")
    except Exception as e: messagebox.showerror("خطأ", str(e))

# دالة إظهار نافذة تعليمات OCR
def show_ocr_help():
    help_win = tk.Toplevel(root)
    help_win.title("تعليمات ميزة استخراج النصوص (OCR)")
    help_win.geometry("650x450")
    help_win.resizable(False, False)
    
    help_text = """
    مرحباً بك في أداة التعرف البصري على الحروف (OCR)

    لكي تعمل هذه الميزة بكفاءة وتدعم اللغة العربية، يجب توفر متطلبات أساسية على جهازك:

    1. محرك Tesseract OCR:
    يجب تثبيت محرك Tesseract على نظام ويندوز في مساره الافتراضي، وهو:
    C:\\Program Files\\Tesseract-OCR

    2. حزمة اللغة العربية (ara.traineddata):
    لاستخراج النصوص العربية، يجب تحميل ملف اللغة (ara.traineddata) ونسخه إلى مجلد اللغات:
    C:\\Program Files\\Tesseract-OCR\\tessdata

    --- خطوات العمل (كيف تعمل الميزة؟) ---
    - يقوم البرنامج بتحويل كل صفحة من ملف الـ PDF إلى صورة عالية الدقة (300 DPI).
    - يتم إرسال الصورة إلى محرك Tesseract ليقوم بتحليل المنحنيات واستخراج الحروف.
    - يتم تجميع النصوص المستخرجة وحفظها تلقائياً في مستند Word جديد (.docx).

    ⚠️ ملاحظة هامة جداً:
    عملية استخراج النصوص (OCR) تستهلك موارد المعالج (CPU) وتستغرق وقتاً يتناسب 
    مع عدد صفحات الملف ودقتها. يرجى الانتظار بصبر حتى تظهر لك رسالة "النجاح".
    """
    tk.Label(help_win, text=help_text, justify="right", font=("Arial", 11), padx=15, pady=10).pack(fill="both", expand=True)
    tk.Button(help_win, text="إغلاق", command=help_win.destroy, font=("Arial", 10, "bold"), bg="#f44336", fg="white", width=15).pack(pady=10)


# ==========================================
# --- إعداد الواجهة (GUI) ---
# ==========================================
root = tk.Tk()
root.title("أداة PDF الشاملة الاحترافية")
root.geometry("820x690")
root.resizable(True, True)

# تنسيق التبويبات
style = ttk.Style()
style.configure('TNotebook.Tab', padding=[8, 3], font=('Arial', 10, 'bold'))

# إضافة الشعار
try:
    logo_path = get_resource_path("logo.png")
    img = Image.open(logo_path).resize((250, 80), Image.Resampling.LANCZOS)
    logo_image = ImageTk.PhotoImage(img)
    tk.Label(root, image=logo_image).pack(pady=10)
except Exception:
    pass

notebook = ttk.Notebook(root)
notebook.pack(pady=5, expand=True, fill='both', padx=10)

# شروحات التبويبات باللغة العربية
tab_descriptions = {
    "دمج": "الهدف: دمج عدة ملفات PDF في ملف واحد.\nطريقة العمل: اختر الملف الأول والثاني، حدد مكان الحفظ، ثم اضغط على 'دمج الملفات'.",
    "تقسيم": "الهدف: استخراج صفحات معينة من ملف PDF.\nطريقة العمل: اختر الملف، أدخل أرقام الصفحات (مثال: 1-5 أو 3)، ثم اضغط 'تقسيم الملف'.",
    "إلى صور": "الهدف: تحويل كل صفحة في ملف الـ PDF إلى صورة (JPEG).\nطريقة العمل: اختر الملف، وحدد المجلد الذي ترغب بتصدير وحفظ الصور داخله.",
    "إلى PDF": "الهدف: تجميع عدة صور في ملف PDF واحد.\nطريقة العمل: اختر الصور دفعة واحدة (الترتيب مهم)، ثم حدد مكان حفظ ملف الـ PDF.",
    "OCR نص": "الهدف: استخراج النصوص من ملفات PDF المصورة وتحويلها إلى Word.\nطريقة العمل: اختر الملف واللغة المطابقة، واضغط الزر (يرجى مراجعة التعليمات).",
    "حماية": "الهدف: قفل ملف الـ PDF بكلمة مرور لمنع فتحه بدون إذن.\nطريقة العمل: أدخل الملف، واكتب كلمة المرور في الحقل المخصص، ثم اضغط 'قفل الملف'.",
    "ضغط": "الهدف: تقليل حجم ملف الـ PDF ليسهل إرساله عبر الإنترنت.\nطريقة العمل: اختر الملف الأصلي وحدد مسار حفظ النسخة الجديدة المضغوطة.",
    "علامة مائية": "الهدف: إضافة صورة شفافة أو شعار فوق جميع صفحات الملف لحفظ الحقوق.\nطريقة العمل: اختر ملف الـ PDF، ثم اختر صورة الشعار وحدد نسبة الشفافية.",
    "تدوير": "الهدف: تصحيح اتجاه الصفحات المقلوبة أو المعكوسة.\nطريقة العمل: اختر الملف ثم حدد زاوية التدوير المناسبة من القائمة المنسدلة.",
    "استخراج صور": "الهدف: سحب الصور الأصلية المضمنة داخل ملف الـ PDF وحفظها كصور منفصلة.\nطريقة العمل: اختر الملف وحدد المجلد لتفريغ جميع الصور بداخله."
}

# إنشاء الإطارات
tabs = {}
tab_names = ["دمج", "تقسيم", "إلى صور", "إلى PDF", "OCR نص", "حماية", "ضغط", "علامة مائية", "تدوير", "استخراج صور"]

for name in tab_names:
    tabs[name] = ttk.Frame(notebook)
    tabs[name].columnconfigure(1, weight=1) 
    notebook.add(tabs[name], text=name)
    
    desc_label = tk.Label(tabs[name], text=tab_descriptions[name], justify="right", fg="#424242", font=("Arial", 10, "bold"))
    desc_label.grid(row=0, column=0, columnspan=3, sticky="e", padx=15, pady=15)

pad_x, pad_y = 10, 10
pdf_types = [("ملفات PDF", "*.pdf")]
img_types = [("ملفات صور", "*.jpg;*.jpeg;*.png")]
word_types = [("ملفات Word", "*.docx")]
ent_w = 60 

def create_row(tab, row, label_text, is_button=True, btn_cmd=None, is_dropdown=False, dd_vals=None, is_pass=False):
    tk.Label(tab, text=label_text, font=("Arial", 10)).grid(row=row, column=2, padx=pad_x, pady=pad_y, sticky="e")
    if is_dropdown:
        var = tk.StringVar(value=dd_vals[0])
        widget = ttk.Combobox(tab, textvariable=var, values=dd_vals, state="readonly", justify='right')
        widget.grid(row=row, column=1, sticky="ew", padx=5) 
        return var
    else:
        entry = tk.Entry(tab, justify='right', show="*" if is_pass else None)
        entry.grid(row=row, column=1, sticky="ew", padx=5)
        if is_button:
            tk.Button(tab, text="تصفح", command=lambda e=entry: btn_cmd(e), width=10).grid(row=row, column=0, padx=pad_x, sticky="w")
        return entry

# 1. Merge
entry_pdf1 = create_row(tabs["دمج"], 1, ":ملف PDF الأول", btn_cmd=lambda e: browse_file(e, pdf_types))
entry_pdf2 = create_row(tabs["دمج"], 2, ":ملف PDF الثاني", btn_cmd=lambda e: browse_file(e, pdf_types))
entry_merge_output = create_row(tabs["دمج"], 3, ":حفظ باسم", btn_cmd=lambda e: browse_save(e, ".pdf", pdf_types))
tk.Button(tabs["دمج"], text="دمج الملفات", command=merge_pdfs, bg="#4CAF50", fg="white", font=("Arial", 10, "bold"), width=20).grid(row=4, column=0, columnspan=3, pady=20)

# 2. Split
entry_split_input = create_row(tabs["تقسيم"], 1, ":ملف PDF المدخل", btn_cmd=lambda e: browse_file(e, pdf_types))
entry_pages = create_row(tabs["تقسيم"], 2, ":(الصفحات (مثال: 1-5", is_button=False)
entry_split_output = create_row(tabs["تقسيم"], 3, ":حفظ باسم", btn_cmd=lambda e: browse_save(e, ".pdf", pdf_types))
tk.Button(tabs["تقسيم"], text="تقسيم الملف", command=split_pdf, bg="#2196F3", fg="white", font=("Arial", 10, "bold"), width=20).grid(row=4, column=0, columnspan=3, pady=20)

# 3. PDF to Images
entry_p2i_input = create_row(tabs["إلى صور"], 1, ":ملف PDF المدخل", btn_cmd=lambda e: browse_file(e, pdf_types))
entry_p2i_output = create_row(tabs["إلى صور"], 2, ":مجلد الحفظ", btn_cmd=lambda e: browse_folder(e))
tk.Button(tabs["إلى صور"], text="تحويل لصور", command=pdf_to_images, bg="#FF9800", fg="white", font=("Arial", 10, "bold"), width=20).grid(row=3, column=0, columnspan=3, pady=30)

# 4. Images to PDF
entry_i2p_input = create_row(tabs["إلى PDF"], 1, ":اختر الصور", btn_cmd=lambda e: browse_multiple_files(e, img_types))
entry_i2p_output = create_row(tabs["إلى PDF"], 2, ":حفظ باسم", btn_cmd=lambda e: browse_save(e, ".pdf", pdf_types))
tk.Button(tabs["إلى PDF"], text="تجميع في PDF", command=images_to_pdf, bg="#9C27B0", fg="white", font=("Arial", 10, "bold"), width=20).grid(row=3, column=0, columnspan=3, pady=30)

# 5. PDF to Word (OCR)
entry_p2w_input = create_row(tabs["OCR نص"], 1, ":ملف PDF المدخل", btn_cmd=lambda e: browse_file(e, pdf_types))
lang_var = create_row(tabs["OCR نص"], 2, ":لغة التعرف", is_dropdown=True, dd_vals=["العربية", "الإنجليزية", "العربية + الإنجليزية"])
entry_p2w_output = create_row(tabs["OCR نص"], 3, ":حفظ كـ Word", btn_cmd=lambda e: browse_save(e, ".docx", word_types))

# إضافة الأزرار لتبويب الـ OCR (زر التعليمات بجانب زر الاستخراج)
ocr_btn_frame = tk.Frame(tabs["OCR نص"])
ocr_btn_frame.grid(row=4, column=0, columnspan=3, pady=20)
tk.Button(ocr_btn_frame, text="استخراج النص (OCR)", command=pdf_to_word_ocr, bg="#E91E63", fg="white", font=("Arial", 10, "bold"), width=20).pack(side="left", padx=10)
tk.Button(ocr_btn_frame, text="تعليمات التشغيل (مهم)", command=show_ocr_help, bg="#FFC107", fg="black", font=("Arial", 10, "bold"), width=20).pack(side="left", padx=10)

# 6. Protect PDF
entry_prot_input = create_row(tabs["حماية"], 1, ":ملف PDF المدخل", btn_cmd=lambda e: browse_file(e, pdf_types))
entry_prot_pass = create_row(tabs["حماية"], 2, ":كلمة المرور", is_button=False, is_pass=True)
entry_prot_output = create_row(tabs["حماية"], 3, ":حفظ باسم", btn_cmd=lambda e: browse_save(e, ".pdf", pdf_types))
tk.Button(tabs["حماية"], text="قفل الملف", command=protect_pdf, bg="#F44336", fg="white", font=("Arial", 10, "bold"), width=20).grid(row=4, column=0, columnspan=3, pady=20)

# 7. Compress PDF
entry_comp_input = create_row(tabs["ضغط"], 1, ":ملف PDF المدخل", btn_cmd=lambda e: browse_file(e, pdf_types))
entry_comp_output = create_row(tabs["ضغط"], 2, ":حفظ باسم", btn_cmd=lambda e: browse_save(e, ".pdf", pdf_types))
tk.Button(tabs["ضغط"], text="ضغط وتقليل الحجم", command=compress_pdf, bg="#009688", fg="white", font=("Arial", 10, "bold"), width=20).grid(row=3, column=0, columnspan=3, pady=30)

# 8. Add Watermark
entry_wm_input = create_row(tabs["علامة مائية"], 1, ":ملف PDF المدخل", btn_cmd=lambda e: browse_file(e, pdf_types))
entry_wm_img = create_row(tabs["علامة مائية"], 2, ":صورة العلامة", btn_cmd=lambda e: browse_file(e, img_types))
wm_alpha_var = create_row(tabs["علامة مائية"], 3, ":الشفافية", is_dropdown=True, dd_vals=["50% (نصف شفاف)", "25% (شفاف جداً)", "75% (داكن)", "100% (أصلي)"])
entry_wm_output = create_row(tabs["علامة مائية"], 4, ":حفظ باسم", btn_cmd=lambda e: browse_save(e, ".pdf", pdf_types))
tk.Button(tabs["علامة مائية"], text="إضافة العلامة المائية", command=add_watermark, bg="#607D8B", fg="white", font=("Arial", 10, "bold"), width=20).grid(row=5, column=0, columnspan=3, pady=15)

# 9. Rotate PDF
entry_rot_input = create_row(tabs["تدوير"], 1, ":ملف PDF المدخل", btn_cmd=lambda e: browse_file(e, pdf_types))
rot_var = create_row(tabs["تدوير"], 2, ":زاوية التدوير", is_dropdown=True, dd_vals=["90 درجة", "180 درجة", "270 درجة"])
entry_rot_output = create_row(tabs["تدوير"], 3, ":حفظ باسم", btn_cmd=lambda e: browse_save(e, ".pdf", pdf_types))
tk.Button(tabs["تدوير"], text="تدوير الملف", command=rotate_pdf, bg="#795548", fg="white", font=("Arial", 10, "bold"), width=20).grid(row=4, column=0, columnspan=3, pady=20)

# 10. Extract Raw Images
entry_ext_input = create_row(tabs["استخراج صور"], 1, ":ملف PDF المدخل", btn_cmd=lambda e: browse_file(e, pdf_types))
entry_ext_output = create_row(tabs["استخراج صور"], 2, ":مجلد حفظ الصور", btn_cmd=lambda e: browse_folder(e))
tk.Button(tabs["استخراج صور"], text="استخراج الصور الأصلية", command=extract_raw_images, bg="#3F51B5", fg="white", font=("Arial", 10, "bold"), width=20).grid(row=3, column=0, columnspan=3, pady=30)

# ==========================================
# --- إضافة إشعار الملكية (الفوتر) ---
# ==========================================
copyright_text = "تعود الملكية الفكرية لهذا العمل إلى جامعة المنارة - قسم التسجيل وشؤون الطلبة ، م.م. حسان سهيل صالح ، 2026"
copyright_label = tk.Label(root, text=copyright_text, fg="#616161", font=("Arial", 10, "bold"))
copyright_label.pack(side="bottom", pady=8)

# Start application
root.mainloop()
