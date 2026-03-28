#!/usr/bin/env python3
"""Extract text and images from the first 20 pages of a textbook PDF."""

import os
import subprocess
import pdfplumber

PDF_PATH = "/home/chenbohan/Downloads/1_26春沪教三下教材（完整版）_unlocked.pdf"
OUTPUT_DIR = "/home/chenbohan/Documents/ppt"
IMG_DIR = os.path.join(OUTPUT_DIR, "textbook_images")
MD_PATH = os.path.join(OUTPUT_DIR, "三下教材-前20页.md")
MAX_PAGES = 20

os.makedirs(IMG_DIR, exist_ok=True)

# Step 1: Extract images using pdfimages (poppler-utils) for pages 1-20
print("=== Extracting images with pdfimages ===")
subprocess.run([
    "pdfimages", "-j",
    "-f", "1", "-l", str(MAX_PAGES),
    PDF_PATH,
    os.path.join(IMG_DIR, "page")
], check=True)

# List extracted images
img_files = sorted([f for f in os.listdir(IMG_DIR) if f.startswith("page")])
print(f"Extracted {len(img_files)} images")

# Step 2: Extract text per page using pdfplumber
print("\n=== Extracting text with pdfplumber ===")
md_lines = []
md_lines.append("# 沪教版三年级下册教材（前20页）\n")
md_lines.append("> 自动解析自 PDF，图片保存在 `textbook_images/` 目录\n\n")

with pdfplumber.open(PDF_PATH) as pdf:
    for i in range(min(MAX_PAGES, len(pdf.pages))):
        page = pdf.pages[i]
        page_num = i + 1
        print(f"Processing page {page_num}...")
        
        md_lines.append(f"---\n\n## 第 {page_num} 页\n")
        
        # Find images belonging to this page (pdfimages names them sequentially)
        page_imgs = [f for f in img_files if f.startswith("page-")]
        
        # Extract text
        text = page.extract_text()
        if text and text.strip():
            md_lines.append(f"### 文字内容\n\n{text.strip()}\n\n")
        else:
            md_lines.append("*（本页无可提取文字，可能为纯图片页）*\n\n")

# Step 3: Add image gallery section
md_lines.append("---\n\n## 图片资源列表\n\n")
md_lines.append("以下为从 PDF 前 20 页提取的所有图片：\n\n")
for img_f in img_files:
    md_lines.append(f"![{img_f}](textbook_images/{img_f})\n\n")

# Write markdown
with open(MD_PATH, "w", encoding="utf-8") as f:
    f.writelines(md_lines)

print(f"\n=== Done ===")
print(f"Markdown: {MD_PATH}")
print(f"Images:   {IMG_DIR}/ ({len(img_files)} files)")
