# -*- coding: utf-8 -*-
import sys
import os
import json
import io
import base64
import html
from docx import Document
from PIL import Image
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout,
                             QHBoxLayout, QPushButton, QLabel, QLineEdit,
                             QTextEdit, QSpinBox, QFileDialog, QMessageBox,
                             QGroupBox, QProgressBar, QTabWidget, QListWidget,
                             QListWidgetItem, QTextBrowser, QSplitter,
                             QCheckBox)
from PyQt5.QtGui import QPixmap, QColor
from PyQt5.QtCore import Qt, QThread, pyqtSignal

NS_A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
R_EMBED = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed'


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


def image_to_base64(image_bytes, mime="image/png"):
    b64 = base64.b64encode(image_bytes).decode('utf-8')
    return f"data:{mime};base64,{b64}"


def extract_images_from_paragraph(para, doc_part):
    """هر عکس داخل پاراگراف را بر اساس rId خودش پیدا می‌کند"""
    images = []
    try:
        for run in para.runs:
            for blip in run.element.iter(NS_A + 'blip'):
                rid = blip.get(R_EMBED)
                if rid and rid in doc_part.related_parts:
                    try:
                        images.append(doc_part.related_parts[rid].blob)
                    except Exception:
                        pass
    except Exception:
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


# =============== تب عکس‌ها ===============
class ImagesTab(QWidget):
    CONTEXT_COUNT = 3          # تعداد آیتم قبل و بعد از عکس که نمایش داده می‌شود
    MIME_BY_EXT = {
        '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.png': 'image/png',
        '.gif': 'image/gif', '.bmp': 'image/bmp', '.webp': 'image/webp',
    }

    def __init__(self, log_callback=None):
        super().__init__()
        self.log_callback = log_callback
        self.json_path = None
        self.data = None
        self.flat = []         # لیست مسطح (شماره صفحه، آیتم) از همه صفحات
        self.images = []       # اندیس عکس‌ها داخل self.flat
        self.setup_ui()

    # ---------- رابط کاربری ----------
    def setup_ui(self):
        layout = QVBoxLayout(self)

        # انتخاب فایل JSON
        grp = QGroupBox("فایل JSON")
        h = QHBoxLayout()
        self.json_edit = QLineEdit()
        self.json_edit.setReadOnly(True)
        self.json_edit.setPlaceholderText("بعد از تبدیل خودکار بارگذاری می‌شود، یا یک فایل JSON انتخاب کنید...")
        btn_load = QPushButton("بارگذاری JSON")
        btn_load.clicked.connect(self.browse_json)
        h.addWidget(self.json_edit)
        h.addWidget(btn_load)
        grp.setLayout(h)
        layout.addWidget(grp)

        splitter = QSplitter(Qt.Horizontal)

        # لیست عکس‌ها
        left = QWidget()
        lv = QVBoxLayout(left)
        lv.setContentsMargins(0, 0, 0, 0)
        self.lbl_summary = QLabel("عکسی بارگذاری نشده")
        self.list_widget = QListWidget()
        self.list_widget.currentRowChanged.connect(self.show_detail)
        lv.addWidget(self.lbl_summary)
        lv.addWidget(self.list_widget)
        splitter.addWidget(left)

        # جزئیات عکس
        right = QWidget()
        rv = QVBoxLayout(right)
        rv.setContentsMargins(0, 0, 0, 0)

        self.lbl_pos = QLabel("یک عکس را از لیست انتخاب کنید")
        self.lbl_pos.setStyleSheet("font-weight: bold;")
        rv.addWidget(self.lbl_pos)

        self.context_view = QTextBrowser()
        self.context_view.setMinimumHeight(220)
        rv.addWidget(self.context_view, 3)

        self.lbl_status = QLabel("")
        rv.addWidget(self.lbl_status)

        self.preview = QLabel("پیش‌نمایش عکس")
        self.preview.setAlignment(Qt.AlignCenter)
        self.preview.setMinimumHeight(200)
        self.preview.setStyleSheet("border: 1px dashed gray;")
        rv.addWidget(self.preview, 2)

        self.lbl_info = QLabel("")
        rv.addWidget(self.lbl_info)

        # دکمه‌ها
        hb = QHBoxLayout()
        self.btn_import = QPushButton("ورود عکس")
        self.btn_import.setStyleSheet(
            "QPushButton { background-color: #2196F3; color: white; padding: 6px 14px; }")
        self.btn_import.clicked.connect(self.import_image)
        self.btn_remove = QPushButton("حذف عکس")
        self.btn_remove.clicked.connect(self.remove_image)
        self.chk_resize = QCheckBox("تغییر عرض به")
        self.spin_width = QSpinBox()
        self.spin_width.setRange(50, 4000)
        self.spin_width.setValue(300)
        self.spin_width.setSuffix(" px")
        hb.addWidget(self.btn_import)
        hb.addWidget(self.btn_remove)
        hb.addStretch()
        hb.addWidget(self.chk_resize)
        hb.addWidget(self.spin_width)
        rv.addLayout(hb)

        splitter.addWidget(right)
        splitter.setSizes([250, 550])
        layout.addWidget(splitter)

        self.set_buttons_enabled(False)

    def set_buttons_enabled(self, enabled):
        self.btn_import.setEnabled(enabled)
        self.btn_remove.setEnabled(enabled)

    def log(self, msg):
        if self.log_callback:
            self.log_callback(msg)

    # ---------- بارگذاری JSON ----------
    def browse_json(self):
        path, _ = QFileDialog.getOpenFileName(self, "انتخاب فایل JSON", "", "JSON Files (*.json)")
        if path:
            self.load_json(path)

    def load_json(self, path):
        try:
            with io.open(path, 'r', encoding='utf-8') as f:
                data = json.load(f)
        except Exception as e:
            QMessageBox.critical(self, "خطا", f"خطا در خواندن فایل JSON:\n{e}")
            return

        self.json_path = path
        self.data = data
        self.json_edit.setText(path)

        # لیست مسطح همه آیتم‌ها؛ آیتم‌ها همان دیکشنری‌های داخل data هستند
        self.flat = []
        for page in data.get("pages", []):
            for item in page.get("content", []):
                self.flat.append((page.get("page_number"), item))
        self.images = [i for i, (_, it) in enumerate(self.flat) if it.get("type") == "image"]

        self.refresh_list()
        if self.images:
            self.list_widget.setCurrentRow(0)
        else:
            self.show_detail(-1)

    # ---------- لیست ----------
    @staticmethod
    def has_image(item):
        link = item.get("link", "")
        return link.startswith("data:image") and ";base64," in link

    def refresh_list(self, keep_row=None):
        self.list_widget.blockSignals(True)
        self.list_widget.clear()
        done = 0
        for n, fi in enumerate(self.images, 1):
            page, item = self.flat[fi]
            ok = self.has_image(item)
            done += 1 if ok else 0
            li = QListWidgetItem(f"{'✔' if ok else '✘'}  عکس {n}  (صفحه {page})")
            li.setForeground(QColor("#2e7d32" if ok else "#c62828"))
            self.list_widget.addItem(li)
        self.list_widget.blockSignals(False)
        self.lbl_summary.setText(f"{len(self.images)} عکس — {done} عدد دارای عکس، {len(self.images) - done} عدد خالی")
        if keep_row is not None and 0 <= keep_row < self.list_widget.count():
            self.list_widget.setCurrentRow(keep_row)

    # ---------- جزئیات ----------
    def render_item(self, page, item):
        t = item.get("type")
        if t == "image":
            body = "🖼 [عکس دیگر]"
        else:
            text = item.get("content", "")
            if len(text) > 250:
                text = text[:250] + "..."
            body = html.escape(text)
            if t == "heading":
                body = f"<b>{body}</b>"
        return (f"<div style='margin:4px 0;'><span style='color:gray;font-size:small;'>"
                f"[صفحه {page} - {'هدینگ' if t == 'heading' else 'متن' if t == 'paragraph' else t}]</span> "
                f"{body}</div>")

    def show_detail(self, row):
        if row < 0 or row >= len(self.images):
            self.lbl_pos.setText("یک عکس را از لیست انتخاب کنید")
            self.context_view.clear()
            self.lbl_status.setText("")
            self.lbl_info.setText("")
            self.preview.setPixmap(QPixmap())
            self.preview.setText("پیش‌نمایش عکس")
            self.set_buttons_enabled(False)
            return

        self.set_buttons_enabled(True)
        fi = self.images[row]
        page, item = self.flat[fi]
        self.lbl_pos.setText(f"عکس {row + 1} از {len(self.images)} — صفحه {page}")

        n = self.CONTEXT_COUNT
        before = self.flat[max(0, fi - n):fi]
        after = self.flat[fi + 1:fi + 1 + n]

        parts = ["<div dir='rtl'>"]
        parts.append("<div style='color:gray;'>▼ متن‌های قبل از عکس</div>")
        if before:
            parts.extend(self.render_item(p, it) for p, it in before)
        else:
            parts.append("<div style='color:gray;'>(ابتدای سند)</div>")

        parts.append(
            "<div style='margin:10px 0;padding:8px;background:#FFF3CD;color:#000;"
            "border:2px solid #FFC107;text-align:center;'>"
            "🖼 <b>محل این عکس در فایل Word</b> 🖼</div>")

        parts.append("<div style='color:gray;'>▲ متن‌های بعد از عکس</div>")
        if after:
            parts.extend(self.render_item(p, it) for p, it in after)
        else:
            parts.append("<div style='color:gray;'>(انتهای سند)</div>")
        parts.append("</div>")
        self.context_view.setHtml("".join(parts))

        self.update_preview(item)

    def update_preview(self, item):
        link = item.get("link", "")
        if not link:
            self.lbl_status.setText("<span style='color:#c62828;'>✘ هنوز عکسی گذاشته نشده است</span>")
            self.preview.setPixmap(QPixmap())
            self.preview.setText("بدون عکس")
            self.lbl_info.setText("")
            return

        pix = QPixmap()
        ok = False
        size_kb = len(link) / 1024.0
        try:
            if ";base64," in link:
                raw = base64.b64decode(link.split(";base64,", 1)[1])
                ok = pix.loadFromData(raw)
        except Exception:
            ok = False

        if ok and not pix.isNull():
            self.lbl_status.setText("<span style='color:#2e7d32;'>✔ عکس به درستی بارگذاری شده است</span>")
            self.preview.setText("")
            self.preview.setPixmap(pix.scaled(360, 260, Qt.KeepAspectRatio, Qt.SmoothTransformation))
            self.lbl_info.setText(f"ابعاد: {pix.width()}×{pix.height()} px — حجم لینک: {size_kb:.1f} KB")
        else:
            self.lbl_status.setText("<span style='color:#c62828;'>✘ لینک پر شده اما base64 معتبر نیست</span>")
            self.preview.setPixmap(QPixmap())
            self.preview.setText("خطا در نمایش عکس")
            self.lbl_info.setText("")

    # ---------- عملیات ----------
    def current_item(self):
        row = self.list_widget.currentRow()
        if row < 0 or row >= len(self.images):
            return None, -1
        return self.flat[self.images[row]][1], row

    def save_json(self):
        try:
            with io.open(self.json_path, 'w', encoding='utf-8') as f:
                json.dump(self.data, f, ensure_ascii=False, indent=2)
            return True
        except Exception as e:
            QMessageBox.critical(self, "خطا", f"خطا در ذخیره فایل JSON:\n{e}")
            return False

    def import_image(self):
        item, row = self.current_item()
        if item is None:
            return

        path, _ = QFileDialog.getOpenFileName(
            self, "انتخاب عکس", "",
            "Images (*.png *.jpg *.jpeg *.gif *.bmp *.webp)")
        if not path:
            return

        try:
            with open(path, 'rb') as f:
                raw = f.read()
        except Exception as e:
            QMessageBox.critical(self, "خطا", f"خطا در خواندن عکس:\n{e}")
            return

        # بررسی معتبر بودن عکس
        test = QPixmap()
        if not test.loadFromData(raw):
            QMessageBox.critical(self, "خطا", "این فایل یک عکس معتبر نیست")
            return

        ext = os.path.splitext(path)[1].lower()
        mime = self.MIME_BY_EXT.get(ext, "image/png")

        if self.chk_resize.isChecked():
            raw = resize_image_to_width(raw, self.spin_width.value())
            mime = "image/png"

        item["link"] = image_to_base64(raw, mime)

        if self.save_json():
            self.log(f"عکس {row + 1} (صفحه {self.flat[self.images[row]][0]}) از فایل {os.path.basename(path)} جایگذاری شد")
            self.refresh_list(keep_row=row)
            self.update_preview(item)

    def remove_image(self):
        item, row = self.current_item()
        if item is None or not item.get("link"):
            return
        if QMessageBox.question(self, "حذف عکس", "لینک این عکس خالی شود؟") != QMessageBox.Yes:
            return
        item["link"] = ""
        if self.save_json():
            self.log(f"عکس {row + 1} خالی شد")
            self.refresh_list(keep_row=row)
            self.update_preview(item)


# =============== پنجره اصلی ===============
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("تبدیل Word به JSON - نسخه حرفه‌ای")
        self.setGeometry(100, 100, 900, 700)
        self.setup_ui()

    def setup_ui(self):
        self.tabs = QTabWidget()
        self.setCentralWidget(self.tabs)

        # ---------- تب تبدیل ----------
        convert_tab = QWidget()
        layout = QVBoxLayout(convert_tab)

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

        self.tabs.addTab(convert_tab, "تبدیل")

        # ---------- تب عکس‌ها ----------
        self.images_tab = ImagesTab(log_callback=self.log)
        self.tabs.addTab(self.images_tab, "عکس‌ها")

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
            # بارگذاری خودکار JSON در تب عکس‌ها
            self.images_tab.load_json(message)
            self.log("🖼 عکس‌ها در تب «عکس‌ها» آماده بررسی و جایگزینی هستند")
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
