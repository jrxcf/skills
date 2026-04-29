# -*- coding: utf-8 -*-
# © 2026 上海法义经纬信息技术有限公司 版权所有。
"""
文档脱敏：在 .docx 文件中执行批量查找替换，保留原始格式。
用法:
  python redact_doc.py <原文件路径> <映射JSON路径> <输出路径>
  python redact_doc.py <原文件路径> --stdin <输出路径>     # 从 stdin 读取映射 JSON
依赖: pip install python-docx
"""
import sys
sys.stdout.reconfigure(encoding='utf-8')
import json
from pathlib import Path
from copy import deepcopy

try:
    from docx import Document
except ImportError:
    print("错误: 需要安装 python-docx (pip install python-docx)", file=sys.stderr)
    sys.exit(1)


def replace_in_paragraph(paragraph, old_text, new_text):
    """在段落中替换文本，尽量保留原始格式。"""
    full_text = paragraph.text
    if old_text not in full_text:
        return 0

    count = full_text.count(old_text)

    # 策略：将所有 run 合并后替换，再用第一个 run 的格式重建
    # 这是处理跨 run 替换的最稳妥方式
    if len(paragraph.runs) == 0:
        return 0

    # 保存第一个 run 的格式信息
    first_run = paragraph.runs[0]

    # 合并所有文本并替换
    new_full_text = full_text.replace(old_text, new_text)

    # 清空所有 run
    for run in paragraph.runs:
        run.text = ""

    # 把替换后的文本放入第一个 run
    first_run.text = new_full_text

    return count


def replace_in_table(table, old_text, new_text):
    """在表格中替换文本。"""
    total = 0
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                total += replace_in_paragraph(paragraph, old_text, new_text)
            # 处理嵌套表格
            for nested_table in cell.tables:
                total += replace_in_table(nested_table, old_text, new_text)
    return total


def redact(source_path, mappings, output_path):
    """执行脱敏替换。"""
    doc = Document(source_path)

    stats = {}  # category -> count

    # 按原文长度降序排列，优先替换较长的文本（避免短文本先替换导致长文本匹配失败）
    sorted_mappings = sorted(mappings, key=lambda m: len(m.get("original", "")), reverse=True)

    for mapping in sorted_mappings:
        original = mapping.get("original", "")
        replacement = mapping.get("replacement", "")
        category = mapping.get("category", "其他")

        if not original or not replacement:
            continue

        count = 0

        # 替换正文段落
        for paragraph in doc.paragraphs:
            count += replace_in_paragraph(paragraph, original, replacement)

        # 替换表格
        for table in doc.tables:
            count += replace_in_table(table, original, replacement)

        # 替换页眉页脚
        for section in doc.sections:
            if section.header:
                for paragraph in section.header.paragraphs:
                    count += replace_in_paragraph(paragraph, original, replacement)
            if section.footer:
                for paragraph in section.footer.paragraphs:
                    count += replace_in_paragraph(paragraph, original, replacement)

        if category not in stats:
            stats[category] = 0
        stats[category] += count

    doc.save(output_path)

    return stats


def main():
    # 用法1: python redact_doc.py <原文件路径> <映射JSON路径> <输出路径>
    # 用法2: python redact_doc.py <原文件路径> --stdin <输出路径>
    if len(sys.argv) >= 4 and sys.argv[2] == "--stdin":
        source_path = str(Path(sys.argv[1]).resolve())
        output_path = str(Path(sys.argv[3]).resolve())
        text = sys.stdin.read()
    elif len(sys.argv) >= 4:
        source_path = str(Path(sys.argv[1]).resolve())
        json_path = Path(sys.argv[2]).resolve()
        output_path = str(Path(sys.argv[3]).resolve())
        if not json_path.exists():
            print("错误: 映射JSON文件不存在 " + str(json_path), file=sys.stderr)
            sys.exit(1)
        with open(json_path, "r", encoding="utf-8") as f:
            text = f.read()
    else:
        print("用法: python redact_doc.py <原文件路径> <映射JSON路径> <输出路径>",
              file=sys.stderr)
        print("      python redact_doc.py <原文件路径> --stdin <输出路径>",
              file=sys.stderr)
        sys.exit(1)

    if not Path(source_path).exists():
        print("错误: 原文件不存在 " + source_path, file=sys.stderr)
        sys.exit(1)

    text = text.replace('\u201c', '\u2018').replace('\u201d', '\u2019')
    data = json.loads(text)

    mappings = data.get("mappings", [])
    if not mappings:
        print("错误: 映射表为空", file=sys.stderr)
        sys.exit(1)

    stats = redact(source_path, mappings, output_path)

    # 输出统计
    total = sum(stats.values())
    print("已生成脱敏文档：" + output_path)
    print("替换统计：")
    for cat, cnt in stats.items():
        print("  " + cat + "：" + str(cnt) + " 处")
    print("  合计：" + str(total) + " 处")

    # 保存对照表（附带在输出文件旁边）
    out = Path(output_path)
    mapping_output = str(out.parent / (out.stem + "_脱敏对照表.json"))
    with open(mapping_output, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print("对照表：" + mapping_output)


if __name__ == "__main__":
    main()

