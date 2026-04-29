# -*- coding: utf-8 -*-
# © 2026 上海法义经纬信息技术有限公司 版权所有。
"""
生成法律备忘录 Word 文档。
用法:
  python create_memo.py <JSON路径> <输出路径>
  python create_memo.py --stdin <输出路径>     # 从 stdin 读取 JSON
依赖: pip install python-docx

备忘录格式：To/From/Date/Subject 头部 + 正文章节
"""
import sys
sys.stdout.reconfigure(encoding='utf-8')
import json
from pathlib import Path

try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("错误: 需要安装 python-docx (pip install python-docx)", file=sys.stderr)
    sys.exit(1)


# ── 工具函数 ──────────────────────────────────────────────────────────

def set_font(run, name_cn="仿宋", name_en="Times New Roman", size=12, bold=False, color=None):
    run.font.size = Pt(size)
    run.bold = bold
    run.font.name = name_en
    r = run._element
    r.rPr.rFonts.set(qn('w:eastAsia'), name_cn)
    if color:
        run.font.color.rgb = color


def add_para(doc, text="", alignment=None, space_before=0, space_after=4,
             first_indent=None, font_size=12, bold=False, font_cn="仿宋",
             line_spacing=22, color=None):
    p = doc.add_paragraph()
    if alignment is not None:
        p.alignment = alignment
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = Pt(line_spacing)
    if first_indent:
        p.paragraph_format.first_line_indent = Cm(first_indent)
    if text:
        run = p.add_run(text)
        set_font(run, name_cn=font_cn, size=font_size, bold=bold, color=color)
    return p


def add_horizontal_line(doc):
    """添加水平分隔线。"""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    pPr = p._element.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '8')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), '999999')
    pBdr.append(bottom)
    pPr.append(pBdr)


# ── 中文数字 ──────────────────────────────────────────────────────────
CN_NUMBERS = ["一", "二", "三", "四", "五", "六", "七", "八", "九", "十"]

def cn_num(i):
    return CN_NUMBERS[i] if i < len(CN_NUMBERS) else str(i + 1)


# ── 主生成函数 ────────────────────────────────────────────────────────

def generate(data, output_path):
    doc = Document()

    for section in doc.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.5)

    to_field = data.get("to", "")
    from_field = data.get("from", "")
    date_field = data.get("date", "")
    subject = data.get("subject", "")
    confidential = data.get("confidential", False)
    sections = data.get("sections", [])
    notes = data.get("notes", "")

    # ── 保密标识（如有）─────────────────────────────────────────────
    if confidential:
        add_para(doc, "【保密】CONFIDENTIAL",
                 alignment=WD_ALIGN_PARAGRAPH.RIGHT,
                 font_size=10, bold=True,
                 color=RGBColor(0xC0, 0x00, 0x00),
                 space_after=8)

    # ── 标题 ─────────────────────────────────────────────────────────
    add_para(doc, "法 律 备 忘 录",
             alignment=WD_ALIGN_PARAGRAPH.CENTER,
             font_size=18, bold=True, font_cn="黑体",
             space_after=12)

    # ── 头部信息（To/From/Date/Re）─────────────────────────────────
    header_items = [
        ("致（To）", to_field),
        ("自（From）", from_field),
        ("日期（Date）", date_field),
        ("主题（Re）", subject),
    ]

    table = doc.add_table(rows=len(header_items), cols=2)
    table.style = 'Table Grid'

    for i, (label, value) in enumerate(header_items):
        lc = table.rows[i].cells[0]
        vc = table.rows[i].cells[1]
        lc.text = label
        vc.text = value
        if lc.paragraphs[0].runs:
            set_font(lc.paragraphs[0].runs[0], size=11, bold=True, name_cn="黑体")
        if vc.paragraphs[0].runs:
            set_font(vc.paragraphs[0].runs[0], size=11)
        lc.width = Cm(3.0)
        vc.width = Cm(11.5)
        # 标签列灰色背景
        tc = lc._tc
        tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), 'F2F2F2')
        tcPr.append(shd)

    add_horizontal_line(doc)

    # ── 正文章节 ─────────────────────────────────────────────────────
    for i, sec in enumerate(sections):
        title = sec.get("title", "")
        content = sec.get("content", "")
        subsections = sec.get("subsections", [])
        num = cn_num(i)

        # 章节标题
        add_para(doc, num + "、" + title,
                 font_size=14, bold=True, font_cn="黑体",
                 space_before=16, space_after=6)

        # 章节内容
        if content:
            for line in content.split("\n"):
                line = line.strip()
                if not line:
                    continue
                add_para(doc, line, first_indent=0.74, font_size=12, space_after=3)

        # 子章节
        if subsections:
            for j, sub in enumerate(subsections):
                sub_title = sub.get("title", "")
                sub_content = sub.get("content", "")

                # 子标题
                sub_num = str(i + 1) + "." + str(j + 1)
                add_para(doc, sub_num + " " + sub_title,
                         font_size=12, bold=True, font_cn="黑体",
                         space_before=8, space_after=4)

                if sub_content:
                    for line in sub_content.split("\n"):
                        line = line.strip()
                        if not line:
                            continue
                        add_para(doc, line, first_indent=0.74, font_size=12, space_after=3)

    # ── 附注 ─────────────────────────────────────────────────────────
    if notes:
        add_horizontal_line(doc)
        add_para(doc, "附注", font_size=11, bold=True, font_cn="黑体",
                 space_before=8, space_after=4)
        for line in notes.split("\n"):
            line = line.strip()
            if line:
                add_para(doc, line, font_size=10,
                         color=RGBColor(0x66, 0x66, 0x66),
                         first_indent=0.74, space_after=2)

    # ── 保存 ─────────────────────────────────────────────────────────
    doc.save(output_path)

    section_count = len(sections)
    print("已生成：" + output_path)
    print("主题：" + subject)
    print("致：" + to_field)
    print("自：" + from_field)
    print("章节数：" + str(section_count))


def main():
    if len(sys.argv) >= 2 and sys.argv[1] == "--stdin":
        if len(sys.argv) < 3:
            print("用法: python create_memo.py --stdin <输出路径>", file=sys.stderr)
            sys.exit(1)
        output_path = str(Path(sys.argv[2]).resolve())
        text = sys.stdin.read()
    elif len(sys.argv) >= 3:
        json_path = Path(sys.argv[1]).resolve()
        output_path = str(Path(sys.argv[2]).resolve())
        if not json_path.exists():
            print("错误: JSON文件不存在 " + str(json_path), file=sys.stderr)
            sys.exit(1)
        with open(json_path, "r", encoding="utf-8") as f:
            text = f.read()
    else:
        print("用法: python create_memo.py <JSON路径> <输出路径>", file=sys.stderr)
        print("      python create_memo.py --stdin <输出路径>", file=sys.stderr)
        sys.exit(1)

    text = text.replace('\u201c', '\u2018').replace('\u201d', '\u2019')
    data = json.loads(text)
    generate(data, output_path)


if __name__ == "__main__":
    main()

