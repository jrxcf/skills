# -*- coding: utf-8 -*-
# © 2026 上海法义经纬信息技术有限公司 版权所有。
"""
生成广告合规审核反馈单 Word 文档。
用法:
  python create_review.py <JSON路径> <输出路径>
  python create_review.py --stdin <输出路径>     # 从 stdin 读取 JSON
依赖: pip install python-docx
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

def set_font(run, name_cn="仿宋", name_en="Times New Roman", size=11, bold=False, color=None):
    run.font.size = Pt(size)
    run.bold = bold
    run.font.name = name_en
    r = run._element
    r.rPr.rFonts.set(qn('w:eastAsia'), name_cn)
    if color:
        run.font.color.rgb = color


def set_cell_bg(cell, hex_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color)
    tcPr.append(shd)


def add_para(doc, text="", alignment=None, space_before=0, space_after=4,
             font_size=11, bold=False, font_cn="仿宋", color=None,
             first_indent=None):
    p = doc.add_paragraph()
    if alignment is not None:
        p.alignment = alignment
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    if first_indent:
        p.paragraph_format.first_line_indent = Cm(first_indent)
    if text:
        run = p.add_run(text)
        set_font(run, name_cn=font_cn, size=font_size, bold=bold, color=color)
    return p


# ── 主生成函数 ────────────────────────────────────────────────────────

def generate(data, output_path):
    doc = Document()

    for section in doc.sections:
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.0)

    title = data.get("title", "合规审核反馈单")
    company = data.get("company", "")
    industry = data.get("industry", "")
    review_date = data.get("review_date", "")
    source_desc = data.get("source_description", "")
    summary = data.get("summary", {})
    issues = data.get("issues", [])
    notes = data.get("notes", "")

    # ── 标题 ─────────────────────────────────────────────────────────
    add_para(doc, title,
             alignment=WD_ALIGN_PARAGRAPH.CENTER,
             font_size=16, bold=True, font_cn="黑体",
             space_after=12)

    # ── 基本信息 ─────────────────────────────────────────────────────
    info_items = []
    if company:
        info_items.append(("送审单位", company))
    if industry:
        info_items.append(("行业类型", industry))
    if source_desc:
        info_items.append(("文案来源", source_desc))
    if review_date:
        info_items.append(("审查日期", review_date))

    if info_items:
        info_table = doc.add_table(rows=len(info_items), cols=2)
        info_table.style = 'Table Grid'
        for i, (label, value) in enumerate(info_items):
            lc = info_table.rows[i].cells[0]
            vc = info_table.rows[i].cells[1]
            lc.text = label
            vc.text = value
            set_cell_bg(lc, "F2F2F2")
            if lc.paragraphs[0].runs:
                set_font(lc.paragraphs[0].runs[0], size=10, bold=True, name_cn="黑体")
            if vc.paragraphs[0].runs:
                set_font(vc.paragraphs[0].runs[0], size=10)
            lc.width = Cm(2.5)
            vc.width = Cm(12.0)
        doc.add_paragraph()

    # ── 审查结果概览 ─────────────────────────────────────────────────
    add_para(doc, "一、审查结果概览",
             font_size=13, bold=True, font_cn="黑体",
             space_before=8, space_after=6)

    total_sent = summary.get("total_sentences", 0)
    total_chars = summary.get("total_chars", 0)
    critical = summary.get("issues_critical", 0)
    warning = summary.get("issues_warning", 0)
    compliant = summary.get("compliant", 0)

    stats = [
        ("审查范围", str(total_sent) + " 句 / " + str(total_chars) + " 字"),
        ("\U0001f534 硬违规（必须修改）", str(critical) + " 处"),
        ("\U0001f7e1 软风险（建议修改）", str(warning) + " 处"),
        ("\U0001f7e2 合规", str(compliant) + " 句"),
    ]

    stat_table = doc.add_table(rows=len(stats), cols=2)
    stat_table.style = 'Table Grid'
    for i, (label, val) in enumerate(stats):
        lc = stat_table.rows[i].cells[0]
        vc = stat_table.rows[i].cells[1]
        lc.text = label
        vc.text = val
        if lc.paragraphs[0].runs:
            set_font(lc.paragraphs[0].runs[0], size=10)
        if vc.paragraphs[0].runs:
            set_font(vc.paragraphs[0].runs[0], size=12, bold=True)
            vc.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        lc.width = Cm(6.0)
        vc.width = Cm(8.5)

    doc.add_paragraph()

    # ── 问题明细表 ───────────────────────────────────────────────────
    if issues:
        add_para(doc, "二、问题明细",
                 font_size=13, bold=True, font_cn="黑体",
                 space_before=12, space_after=6)

        # 表头
        headers = ["序号", "原文", "违禁词", "级别", "违规类别", "法律依据", "修改建议"]
        col_widths = [1.0, 4.0, 1.5, 1.2, 1.5, 2.0, 4.0]

        detail_table = doc.add_table(rows=1 + len(issues), cols=len(headers))
        detail_table.style = 'Table Grid'

        # 设置表头
        for j, header in enumerate(headers):
            cell = detail_table.rows[0].cells[j]
            cell.text = header
            set_cell_bg(cell, "4472C4")
            if cell.paragraphs[0].runs:
                set_font(cell.paragraphs[0].runs[0], size=9, bold=True,
                         color=RGBColor(0xFF, 0xFF, 0xFF), name_cn="黑体")
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

        # 填充数据
        for i, issue in enumerate(issues):
            row = detail_table.rows[i + 1]
            level = issue.get("level", "")

            # 序号
            row.cells[0].text = str(issue.get("index", i + 1))

            # 原文
            row.cells[1].text = issue.get("original_text", "")

            # 违禁词
            row.cells[2].text = issue.get("keyword", "—")

            # 级别
            level_text = ""
            if level == "硬违规":
                level_text = "\U0001f534 硬违规"
            else:
                level_text = "\U0001f7e1 软风险"
            row.cells[3].text = level_text

            # 违规类别
            row.cells[4].text = issue.get("category", "")

            # 法律依据
            row.cells[5].text = issue.get("legal_basis", "")

            # 修改建议
            row.cells[6].text = issue.get("suggestion", "")

            # 设置字体和行背景
            bg_color = "FDE8E8" if level == "硬违规" else "FFF8E1"
            for j in range(len(headers)):
                cell = row.cells[j]
                if j != 3:  # 级别列不设背景，用emoji区分
                    set_cell_bg(cell, bg_color)
                if cell.paragraphs[0].runs:
                    set_font(cell.paragraphs[0].runs[0], size=9)

        doc.add_paragraph()

    # ── 附注 ─────────────────────────────────────────────────────────
    if notes:
        add_para(doc, "三、附注",
                 font_size=13, bold=True, font_cn="黑体",
                 space_before=12, space_after=6)

        for line in notes.split("\n"):
            line = line.strip()
            if line:
                add_para(doc, line, font_size=10,
                         color=RGBColor(0x66, 0x66, 0x66),
                         first_indent=0.74, space_after=2)

    # ── 免责声明 ─────────────────────────────────────────────────────
    add_para(doc, "", space_after=12)
    disclaimer = ("本审核反馈单基于现行《广告法》及相关法规进行分析，"
                   "仅供参考，不构成正式法律意见。"
                   "建议在正式发布前由法务部门复核确认。")
    add_para(doc, disclaimer, font_size=9,
             color=RGBColor(0x99, 0x99, 0x99),
             first_indent=0.74)

    # ── 保存 ─────────────────────────────────────────────────────────
    doc.save(output_path)

    print("已生成：" + output_path)
    print("审查结果：硬违规 " + str(critical)
          + " 处 / 软风险 " + str(warning)
          + " 处 / 合规 " + str(compliant) + " 句")


def main():
    if len(sys.argv) >= 2 and sys.argv[1] == "--stdin":
        if len(sys.argv) < 3:
            print("用法: python create_review.py --stdin <输出路径>", file=sys.stderr)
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
        print("用法: python create_review.py <JSON路径> <输出路径>", file=sys.stderr)
        print("      python create_review.py --stdin <输出路径>", file=sys.stderr)
        sys.exit(1)

    text = text.replace('\u201c', '\u2018').replace('\u201d', '\u2019')
    data = json.loads(text)
    generate(data, output_path)


if __name__ == "__main__":
    main()

