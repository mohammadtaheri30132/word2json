# -*- coding: utf-8 -*-
import os
import json
from docx import Document
import io

# گرفتن لیست فایل‌های .docx در پوشه فعلی، نادیده گرفتن فایل‌های موقت که با ~$ شروع می‌شوند
docx_files = [f for f in os.listdir('.') if f.endswith('.docx') and not f.startswith('~$')]

# بررسی وجود فایل‌های docx
if not docx_files:
    print("هیچ فایل .docx در پوشه فعلی یافت نشد!")
    exit()

# محدودیت جملات در هر صفحه
SENTENCE_LIMIT = 11

# تابع برای تقسیم متن به جملات
def split_into_sentences(text):
    sentences = text.split('. ')
    return [s.strip() for s in sentences if s.strip()]

# پردازش هر فایل .docx
for file_name in docx_files:
    # بارگذاری فایل ورد
    try:
        doc = Document(file_name)
    except Exception as e:
        print("خطا در بارگذاری فایل {}: {}".format(file_name, e))
        continue

    # ساختار خروجی
    output = {
        "headings": [],
        "total_pages": 0,
        "pages": [],
        
    }

    current_page = []
    current_page_number = 1
    sentence_count = 0

    # پردازش محتوا
    for para in doc.paragraphs:
        # بررسی وجود تصویر در پاراگراف
        if para.runs:
            for run in para.runs:
                if run.element.xml.find('<a:blip') != -1:
                    # افزودن تصویر به خروجی با لینک خالی
                    if sentence_count >= SENTENCE_LIMIT:
                        output["pages"].append({
                            "page_number": current_page_number,
                            "content": current_page
                        })
                        current_page_number += 1
                        current_page = []
                        sentence_count = 0

                    current_page.append({
                        "type": "image",
                        "link": ""
                    })
                    sentence_count += 1

        text = para.text.strip()
        if not text:
            continue

        # تشخیص نوع متن (Heading یا Paragraph)
        style = para.style.name.lower()
        is_bold = any(run.bold for run in para.runs)  # بررسی بولد بودن پاراگراف

        if 'heading' in style:
            if sentence_count >= SENTENCE_LIMIT:
                output["pages"].append({
                    "page_number": current_page_number,
                    "content": current_page
                })
                current_page_number += 1
                current_page = []
                sentence_count = 0

            output["headings"].append({ 
                "title": text,
                "page_number": current_page_number
            })
            current_page.append({
                "type": "heading", 
                "content": text,
                "is_bold": is_bold
            })
            sentence_count += 1

        else:
            sentences = split_into_sentences(text)
            for sentence in sentences:
                if sentence_count >= SENTENCE_LIMIT:
                    output["pages"].append({
                        "page_number": current_page_number,
                        "content": current_page
                    })
                    current_page_number += 1
                    current_page = []
                    sentence_count = 0

                current_page.append({
                    "type": "paragraph", 
                    "content": sentence,
                    "is_bold": is_bold
                })
                sentence_count += 1

    # افزودن صفحه آخر
    if current_page:
        output["pages"].append({
            "page_number": current_page_number,
            "content": current_page
        })

    # تنظیم تعداد صفحات
    output["total_pages"] = len(output["pages"])

    # ساخت فایل JSON خروجی با io برای پایتون 2 یا 3
    json_file_name = file_name.replace('.docx', '.json')
    with io.open(json_file_name, 'w', encoding='utf-8') as f:
        f.write(json.dumps(output, ensure_ascii=False, indent=2))

    print("فایل JSON با نام {} ساخته شد!".format(json_file_name))

print("همه فایل‌های .docx با موفقیت تبدیل شدند!")