#!/usr/bin/env python3
"""Reorganize extracted images and generate markdown."""

import os
import shutil

IMG_DIR = "/home/chenbohan/Documents/ppt/textbook_images"
OUTPUT_DIR = "/home/chenbohan/Documents/ppt"
MD_PATH = os.path.join(OUTPUT_DIR, "三下教材-前20页.md")

# Even-numbered images are actual page content, odd ones are masks
# page-000 = page 1, page-002 = page 2, etc.
page_mapping = {}
for i in range(20):
    src_name = f"page-{i*2:03d}.jpg"
    dst_name = f"page-{i+1:02d}.jpg"
    page_mapping[src_name] = (dst_name, i + 1)

# Rename content images, remove mask images
for old_name, (new_name, page_num) in page_mapping.items():
    old_path = os.path.join(IMG_DIR, old_name)
    new_path = os.path.join(IMG_DIR, new_name)
    if os.path.exists(old_path):
        shutil.move(old_path, new_path)
        print(f"Renamed: {old_name} -> {new_name} (Page {page_num})")

# Remove all remaining old-format files
for f in os.listdir(IMG_DIR):
    if f.startswith("page-") and len(f.split("-")[1].split(".")[0]) == 3:
        os.remove(os.path.join(IMG_DIR, f))
        print(f"Removed mask/old: {f}")

# Generate markdown
md_lines = []
md_lines.append("# 沪教版三年级下册教材（前20页）\n\n")
md_lines.append("> 自动解析自 PDF，每页对应一张图片\n")
md_lines.append("> 图片保存在 `textbook_images/` 目录\n\n")

for i in range(1, 21):
    img_name = f"page-{i:02d}.jpg"
    img_path = os.path.join(IMG_DIR, img_name)
    if os.path.exists(img_path):
        size_kb = os.path.getsize(img_path) // 1024
        md_lines.append(f"---\n\n## 第 {i} 页\n\n")
        md_lines.append(f"![第{i}页](textbook_images/{img_name})\n\n")

with open(MD_PATH, "w", encoding="utf-8") as f:
    f.writelines(md_lines)

print(f"\nMarkdown written to: {MD_PATH}")

# Summary
final_imgs = sorted([f for f in os.listdir(IMG_DIR) if f.endswith('.jpg')])
print(f"Final image count: {len(final_imgs)}")
for f in final_imgs:
    size = os.path.getsize(os.path.join(IMG_DIR, f)) // 1024
    print(f"  {f} ({size}KB)")
