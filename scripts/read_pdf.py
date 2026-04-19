#!/usr/bin/env python3
"""
read_pdf.py
使用 pdfplumber 讀取 PDF 文字內容，供 Claude 分析課文。

用法：
  python3 read_pdf.py /tmp/exam_textbook.pdf
  python3 read_pdf.py /tmp/exam_textbook.pdf --pages 1-5

輸出：印出 PDF 全文（或指定頁數）
"""
from __future__ import annotations

import sys
import re

def parse_page_range(s: str) -> list[int] | None:
    """解析頁碼範圍，如 '1-5' 或 '2,4,6'"""
    pages = []
    for part in s.split(','):
        part = part.strip()
        m = re.match(r'^(\d+)-(\d+)$', part)
        if m:
            pages.extend(range(int(m.group(1)), int(m.group(2)) + 1))
        elif re.match(r'^\d+$', part):
            pages.append(int(part))
        else:
            return None
    return pages


def main():
    if len(sys.argv) < 2:
        print("用法：python3 read_pdf.py <PDF路徑> [--pages 1-5]", file=sys.stderr)
        sys.exit(1)

    pdf_path = sys.argv[1]
    page_filter = None

    if '--pages' in sys.argv:
        idx = sys.argv.index('--pages')
        if idx + 1 < len(sys.argv):
            page_filter = parse_page_range(sys.argv[idx + 1])

    try:
        import pdfplumber
    except ImportError:
        print("缺少 pdfplumber，請執行：pip3 install pdfplumber", file=sys.stderr)
        sys.exit(1)

    try:
        with pdfplumber.open(pdf_path) as pdf:
            total_pages = len(pdf.pages)
            print(f"=== PDF 共 {total_pages} 頁 ===\n", file=sys.stderr)

            pages_to_read = page_filter if page_filter else list(range(1, total_pages + 1))

            for page_num in pages_to_read:
                if page_num < 1 or page_num > total_pages:
                    continue
                page = pdf.pages[page_num - 1]
                text = page.extract_text()
                if text:
                    print(f"--- 第 {page_num} 頁 ---")
                    print(text)
                    print()
    except FileNotFoundError:
        print(f"找不到檔案：{pdf_path}", file=sys.stderr)
        sys.exit(1)
    except Exception as e:
        print(f"讀取 PDF 失敗：{e}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
