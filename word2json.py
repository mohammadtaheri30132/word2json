# -*- coding: utf-8 -*-
import sys
import os
import json
import io
import base64
from docx import Document
from PIL import Image
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout,
                             QHBoxLayout, QPushButton, QLabel, QLineEdit,
                             QTextEdit, QSpinBox, QFileDialog, QMessageBox,
                             QGroupBox, QProgressBar)
from PyQt5.QtCore import Qt, QThread, pyqtSignal

# =============== توابع تبدیل عکس ===============
def resize_image_to_width(image_bytes, target_width=300):
    try:
        img = Image.open(io.BytesIO(image_bytes))
        w_percent = target_width / float(img.size[0])
        h_size = int((float(img.size[1]) * float(w_percent)))
        img = img.resize((target_width, h_size), Image.Resampling.LANCZOS)
        output = io.BytesIO()
        img.save(output, format='PNG')
        return output.getvalue()
    except Exception as e:
        print(f"خطا در resize: {e}")
        return image_bytes

def image_to_base64(image_bytes):
    b64 = base64.b64encode(image_bytes).decode('utf-8')
    return f"data:image/png;base64,{b64}"

def extract_images_from_paragraph(para, doc_part):
    images = []
    try:
        for rel in doc_part.rels.values():
            if "image" in rel.target_ref:
                for run in para.runs:
                    if '<a:blip' in run.element.xml:
                        try:
                            images.append(rel.target_part.blob)
                            break
                        except:
                            pass
    except:
        pass
    return images

def split_into_sentences(text):
    sentences = text.replace('؟', '.').replace('!', '.').split('. ')
    return [s.strip() for s in sentences if s.strip()]

def process_word_file(file_path, output_dir, sentence_limit, log_callback=None):
    doc = Document(file_path)
    doc_part = doc.part

    output = {
        "headings": [],
        "total_pages": 0,
        "pages": [],
    }

    current_page = []
    current_page_number = 1
    sentence_count = 0

    for para in doc.paragraphs:
        text = para.text.strip()
        style = para.style.name.lower()
        
        # تشخیص هدینگ (فقط بر اساس استایل، نه بولد)
        is_heading = 'heading' in style or 'title' in style
        
        # پردازش تصاویر
        images = extract_images_from_paragraph(para, doc_part)
        for img_bytes in images:
            if sentence_count >= sentence_limit:
                output["pages"].append({
                    "page_number": current_page_number,
                    "content": current_page
                })
                current_page_number += 1
                current_page = []
                sentence_count = 0
            
            resized = resize_image_to_width(img_bytes, 300)
            b64_str = image_to_base64(resized)
            current_page.append({
                "type": "image",
                "link": b64_str
            })
            sentence_count += 1
            if log_callback:
                log_callback(f"تصویر استخراج شد (صفحه {current_page_number})")
        
        if not text:
            continue
        
        # پردازش هدینگ
        if is_heading:
            if sentence_count >= sentence_limit:
                output["pages"].append({
                    "page_number": current_page_number,
                    "content": current_page
                })
                current_page_number += 1
                current_page = []
                sentence_count = 0
            
            # ذخیره در headings
            output["headings"].append({
                "title": text,
                "page_number": current_page_number
            })
            
            # اضافه به صفحه
            current_page.append({
                "type": "heading",
                "content": text
            })
            sentence_count += 1
            if log_callback:
                log_callback(f"هدینگ: {text[:50]}...")
        
        # پردازش پاراگراف معمولی
        else:
            sentences = split_into_sentences(text)
            for sentence in sentences:
                if sentence_count >= sentence_limit:
                    output["pages"].append({
                        "page_number": current_page_number,
                        "content": current_page
                    })
                    current_page_number += 1
                    current_page = []
                    sentence_count = 0
                
                current_page.append({
                    "type": "paragraph",
                    "content": sentence
                })
                sentence_count += 1

    # صفحه آخر
    if current_page:
        output["pages"].append({
            "page_number": current_page_number,
            "content": current_page
        })

    output["total_pages"] = len(output["pages"])
    
    # ذخیره فایل
    base_name = os.path.basename(file_path)
    json_name = os.path.splitext(base_name)[0] + '.json'
    output_path = os.path.join(output_dir, json_name)
    
    with io.open(output_path, 'w', encoding='utf-8') as f:
        json.dump(output, f, ensure_ascii=False, indent=2)
    
    return output_path

# =============== ترد تبدیل ===============
class ConvertThread(QThread):
    log = pyqtSignal(str)
    progress = pyqtSignal(int)
    finished = pyqtSignal(bool, str)

    def __init__(self, file_path, output_dir, sentence_limit):
        super().__init__()
        self.file_path = file_path
        self.output_dir = output_dir
        self.sentence_limit = sentence_limit

    def run(self):
        try:
            self.log.emit("شروع تبدیل فایل...")
            out_path = process_word_file(
                self.file_path, self.output_dir, 
                self.sentence_limit, self.log.emit
            )
            self.finished.emit(True, out_path)
        except Exception as e:
            self.finished.emit(False, str(e))

# =============== پنجره اصلی ===============
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("تبدیل Word به JSON - نسخه حرفه‌ای")
        self.setGeometry(100, 100, 800, 600)
        self.setup_ui()

    def setup_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        layout = QVBoxLayout(central)

        # انتخاب فایل Word
        grp1 = QGroupBox("1. انتخاب فایل Word")
        h1 = QHBoxLayout()
        self.word_path = QLineEdit()
        self.word_path.setPlaceholderText("مسیر فایل .docx را انتخاب کنید...")
        btn_word = QPushButton("انتخاب")
        btn_word.clicked.connect(self.browse_word)
        h1.addWidget(self.word_path)
        h1.addWidget(btn_word)
        grp1.setLayout(h1)
        layout.addWidget(grp1)

        # انتخاب پوشه خروجی
        grp2 = QGroupBox("2. انتخاب پوشه خروجی")
        h2 = QHBoxLayout()
        self.out_dir = QLineEdit()
        self.out_dir.setPlaceholderText("محل ذخیره فایل JSON...")
        btn_out = QPushButton("انتخاب")
        btn_out.clicked.connect(self.browse_output)
        h2.addWidget(self.out_dir)
        h2.addWidget(btn_out)
        grp2.setLayout(h2)
        layout.addWidget(grp2)

        # تنظیمات
        grp3 = QGroupBox("3. تنظیمات")
        h3 = QHBoxLayout()
        h3.addWidget(QLabel("محدودیت جملات در هر صفحه:"))
        self.spin_limit = QSpinBox()
        self.spin_limit.setRange(1, 50)
        self.spin_limit.setValue(11)
        h3.addWidget(self.spin_limit)
        h3.addStretch()
        grp3.setLayout(h3)
        layout.addWidget(grp3)

        # دکمه تبدیل
        self.btn_convert = QPushButton("4. شروع تبدیل (استخراج خودکار عکس)")
        self.btn_convert.clicked.connect(self.start_convert)
        self.btn_convert.setStyleSheet("QPushButton { background-color: #4CAF50; color: white; font-size: 14px; padding: 8px; }")
        layout.addWidget(self.btn_convert)

        # نوار پیشرفت
        self.progress = QProgressBar()
        self.progress.setVisible(False)
        layout.addWidget(self.progress)

        # لاگ
        grp4 = QGroupBox("گزارش عملیات")
        self.log_text = QTextEdit()
        self.log_text.setReadOnly(True)
        grp4.setLayout(QVBoxLayout())
        grp4.layout().addWidget(self.log_text)
        layout.addWidget(grp4)

    def browse_word(self):
        path, _ = QFileDialog.getOpenFileName(self, "انتخاب فایل Word", "", "Word Files (*.docx)")
        if path:
            self.word_path.setText(path)
            self.log(f"فایل انتخاب شد: {os.path.basename(path)}")

    def browse_output(self):
        path = QFileDialog.getExistingDirectory(self, "انتخاب پوشه خروجی")
        if path:
            self.out_dir.setText(path)
            self.log(f"پوشه خروجی: {path}")

    def log(self, msg):
        self.log_text.append(msg)

    def start_convert(self):
        if not self.word_path.text() or not os.path.exists(self.word_path.text()):
            QMessageBox.critical(self, "خطا", "لطفاً فایل Word معتبر انتخاب کنید")
            return
        if not self.out_dir.text():
            QMessageBox.critical(self, "خطا", "لطفاً پوشه خروجی را انتخاب کنید")
            return

        self.btn_convert.setEnabled(False)
        self.log_text.clear()
        self.progress.setVisible(True)
        self.progress.setRange(0, 0)  # حالت نامشخص
        
        self.thread = ConvertThread(
            self.word_path.text(), 
            self.out_dir.text(), 
            self.spin_limit.value()
        )
        self.thread.log.connect(self.log)
        self.thread.finished.connect(self.convert_finished)
        self.thread.start()

    def convert_finished(self, success, message):
        self.btn_convert.setEnabled(True)
        self.progress.setVisible(False)
        
        if success:
            self.log(f"\n✅ تبدیل با موفقیت انجام شد!")
            self.log(f"📁 خروجی: {message}")
            QMessageBox.information(self, "موفقیت", f"فایل JSON با موفقیت ساخته شد!\n\n{message}")
        else:
            self.log(f"\n❌ خطا: {message}")
            QMessageBox.critical(self, "خطا", f"خطا در تبدیل:\n{message}")

# =============== اجرا ===============
if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec_())