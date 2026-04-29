# © 2026 上海法义经纬信息技术有限公司 版权所有。
"""扫描合同文件夹，提取新增 docx 文件的元信息，输出 JSON。

用法: python extract_docx.py <合同根文件夹路径>

输出: JSON 数组到 stdout，每个元素包含:
  - filename: 文件名
  - filepath: 相对路径 (日期文件夹/文件名)
  - date: 从文件夹名提取的日期
  - pages: 估算页数
  - excerpt: 正文前500字
"""

import sys
sys.stdout.reconfigure(encoding='utf-8')
import os
import json
import re
from pathlib import Path

try:
    from docx import Document
except ImportError:
    print("错误: 需要安装 python-docx (pip install python-docx)", file=sys.stderr)
    sys.exit(1)


CHARS_PER_PAGE = 1500  # 中文合同每页约1500字
DATE_PATTERN = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def load_tracker(root: Path) -> dict:
    tracker_path = root / ".contract_tracker.json"
    if tracker_path.exists():
        with open(tracker_path, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


def is_new_or_modified(filepath: Path, rel_path: str, tracker: dict) -> bool:
    if rel_path not in tracker:
        return True
    info = tracker[rel_path]
    stat = filepath.stat()
    return stat.st_mtime != info.get("mtime") or stat.st_size != info.get("size")


def estimate_pages(doc: Document) -> int:
    """通过分页符计数 + 字数估算页数。"""
    page_breaks = 0
    total_chars = 0

    for para in doc.paragraphs:
        total_chars += len(para.text)
        for run in para.runs:
            if run._element.xml.find("w:br") != -1 and 'w:type="page"' in run._element.xml:
                page_breaks += 1

    if page_breaks > 0:
        return page_breaks + 1

    pages = max(1, round(total_chars / CHARS_PER_PAGE))
    return pages


def extract_excerpt(doc: Document, max_chars: int = 500) -> str:
    """提取正文前 max_chars 个字符。"""
    text_parts = []
    char_count = 0
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        text_parts.append(text)
        char_count += len(text)
        if char_count >= max_chars:
            break
    full_text = "\n".join(text_parts)
    return full_text[:max_chars]


def scan_folder(root: Path) -> list:
    tracker = load_tracker(root)
    results = []

    for date_dir in sorted(root.iterdir()):
        if not date_dir.is_dir():
            continue
        if not DATE_PATTERN.match(date_dir.name):
            continue

        date_str = date_dir.name

        for docx_file in sorted(date_dir.glob("*.docx")):
            if docx_file.name.startswith("~$"):
                continue

            rel_path = f"{date_str}/{docx_file.name}"

            if not is_new_or_modified(docx_file, rel_path, tracker):
                continue

            try:
                doc = Document(str(docx_file))
                pages = estimate_pages(doc)
                excerpt = extract_excerpt(doc)

                results.append({
                    "filename": docx_file.name,
                    "filepath": rel_path,
                    "date": date_str,
                    "pages": pages,
                    "excerpt": excerpt,
                })
            except Exception as e:
                print(f"警告: 无法处理 {rel_path}: {e}", file=sys.stderr)

    return results


def main():
    if len(sys.argv) != 2:
        print("用法: python extract_docx.py <合同根文件夹路径>", file=sys.stderr)
        sys.exit(1)

    root = Path(sys.argv[1])
    if not root.is_dir():
        print(f"错误: {root} 不是有效的文件夹路径", file=sys.stderr)
        sys.exit(1)

    results = scan_folder(root)
    print(json.dumps(results, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
