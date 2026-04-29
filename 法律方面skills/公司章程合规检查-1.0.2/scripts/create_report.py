# -*- coding: utf-8 -*-
# © 2026 上海法义经纬信息技术有限公司 版权所有。
"""
生成公司章程合规检查报告 Word 文档。
用法:
  python create_report.py <JSON路径> <输出路径>
  python create_report.py --stdin <输出路径>     # 从 stdin 读取 JSON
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


# ── 标记配色 ──────────────────────────────────────────────────────────
LEVEL_CONFIG = {
    "违规": {"icon": "\U0001f534", "label": "违规", "bg": "C00000", "text_color": RGBColor(0xC0, 0x00, 0x00)},
    "过时": {"icon": "\U0001f7e1", "label": "过时", "bg": "FF8C00", "text_color": RGBColor(0xFF, 0x8C, 0x00)},
    "风险": {"icon": "\U0001f7e0", "label": "风险", "bg": "E68A00", "text_color": RGBColor(0xE6, 0x8A, 0x00)},
    "任意性": {"icon": "\u26aa", "label": "任意性差异", "bg": "4472C4", "text_color": RGBColor(0x44, 0x72, 0xC4)},
}


# ── 工具函数 ──────────────────────────────────────────────────────────

def set_font(run, name_cn="仿宋", name_en="Times New Roman", size=12, bold=False, color=None):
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
             first_indent=None, font_size=12, bold=False, font_cn="仿宋", color=None):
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


def add_heading(doc, text, level=1):
    p = doc.add_paragraph()
    run = p.add_run(text)
    if level == 1:
        set_font(run, name_cn="黑体", size=16, bold=True)
        p.paragraph_format.space_before = Pt(18)
        p.paragraph_format.space_after = Pt(8)
    elif level == 2:
        set_font(run, name_cn="黑体", size=13, bold=True)
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(6)
    else:
        set_font(run, name_cn="黑体", size=12, bold=True)
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(4)
    return p


# ── 主生成函数 ────────────────────────────────────────────────────────

def generate(data, output_path):
    doc = Document()

    for section in doc.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.5)

    company = data.get("company", "[公司名称]")
    company_type = data.get("company_type", "有限责任公司")
    charter_date = data.get("charter_date", "")
    check_date = data.get("check_date", "")
    summary = data.get("summary", {})
    issues = data.get("issues", [])
    missing = data.get("missing_clauses", [])
    verification = data.get("verification", {})

    # ── 封面/标题 ────────────────────────────────────────────────────
    add_para(doc, company,
             alignment=WD_ALIGN_PARAGRAPH.CENTER,
             font_size=16, bold=True, font_cn="黑体", space_after=4)

    add_para(doc, "公司章程合规检查报告",
             alignment=WD_ALIGN_PARAGRAPH.CENTER,
             font_size=22, bold=True, font_cn="黑体",
             space_before=8, space_after=16)

    # 基本信息
    info_lines = [
        ("公司类型", company_type),
        ("章程日期", charter_date if charter_date else "未提供"),
        ("检查日期", check_date if check_date else "未提供"),
        ("适用法律", "《中华人民共和国公司法》（2023年修订，2024年7月1日施行）"),
    ]

    table = doc.add_table(rows=len(info_lines), cols=2)
    table.style = 'Table Grid'
    for i, (label, value) in enumerate(info_lines):
        lc = table.rows[i].cells[0]
        vc = table.rows[i].cells[1]
        lc.text = label
        vc.text = value
        set_cell_bg(lc, "F2F2F2")
        if lc.paragraphs[0].runs:
            set_font(lc.paragraphs[0].runs[0], size=11, bold=True, name_cn="黑体")
        if vc.paragraphs[0].runs:
            set_font(vc.paragraphs[0].runs[0], size=11)
        lc.width = Cm(3.5)
        vc.width = Cm(11.0)

    doc.add_paragraph()

    # ── 一、检查结果概览 ─────────────────────────────────────────────
    add_heading(doc, "一、检查结果概览")

    total = summary.get("total_articles", 0)
    critical = summary.get("issues_critical", 0)
    outdated = summary.get("issues_outdated", 0)
    risk = summary.get("issues_risk", 0)
    optional = summary.get("issues_optional", 0)
    compliant = summary.get("compliant", 0)
    missing_count = summary.get("missing_required", 0)

    # 统计表
    stats = [
        ("\U0001f534 违规条款（必须修改）", str(critical), "C00000"),
        ("\U0001f7e1 过时条款（建议更新）", str(outdated), "FF8C00"),
        ("\U0001f7e0 风险条款（建议完善）", str(risk), "E68A00"),
        ("\U0001f534 遗漏事项（建议补充）", str(missing_count), "C00000"),
        ("\u26aa 任意性差异（仅供参考）", str(optional), "4472C4"),
        ("\U0001f7e2 合规条款", str(compliant), "548235"),
    ]

    stat_table = doc.add_table(rows=len(stats), cols=2)
    stat_table.style = 'Table Grid'
    for i, (label, count, bg) in enumerate(stats):
        lc = stat_table.rows[i].cells[0]
        vc = stat_table.rows[i].cells[1]
        lc.text = label
        vc.text = count
        if lc.paragraphs[0].runs:
            set_font(lc.paragraphs[0].runs[0], size=11)
        if vc.paragraphs[0].runs:
            set_font(vc.paragraphs[0].runs[0], size=14, bold=True)
            vc.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        lc.width = Cm(9.0)
        vc.width = Cm(5.5)

    doc.add_paragraph()

    # 总体评估
    overall = summary.get("overall_assessment", "")
    if overall:
        add_heading(doc, "总体评估", 2)
        add_para(doc, overall, first_indent=0.74, font_size=12, space_after=8)

    # ── 二、问题条款详析 ─────────────────────────────────────────────
    if issues:
        add_heading(doc, "二、问题条款详析")

        for idx, issue in enumerate(issues, 1):
            if "level" not in issue:
                print(f"警告: 第{idx}条问题缺少 level 字段，已默认为'风险'", file=sys.stderr)
            if "article_number" not in issue:
                print(f"警告: 第{idx}条问题缺少 article_number 字段", file=sys.stderr)
            level = issue.get("level", "风险")
            config = LEVEL_CONFIG.get(level, LEVEL_CONFIG["风险"])
            article_num = issue.get("article_number", "")
            article_text = issue.get("article_text", "")
            legal_basis = issue.get("legal_basis", "")
            legal_text = issue.get("legal_text", "")
            analysis = issue.get("analysis", "")
            recommendation = issue.get("recommendation", "")

            # 问题标题
            title = str(idx) + ". " + article_num + "  [" + config["icon"] + " " + config["label"] + "]"
            add_heading(doc, title, 3)

            # 详情表格
            rows_data = []
            if article_text:
                rows_data.append(("章程原文", article_text))
            if legal_basis:
                basis_full = legal_basis
                if legal_text:
                    basis_full = legal_basis + "\n" + legal_text
                rows_data.append(("法律依据", basis_full))
            if analysis:
                rows_data.append(("问题分析", analysis))
            if recommendation:
                rows_data.append(("修改建议", recommendation))

            if rows_data:
                detail_table = doc.add_table(rows=len(rows_data), cols=2)
                detail_table.style = 'Table Grid'
                for ri, (label, val) in enumerate(rows_data):
                    lc = detail_table.rows[ri].cells[0]
                    vc = detail_table.rows[ri].cells[1]
                    lc.text = label
                    vc.text = str(val)
                    set_cell_bg(lc, "F2F2F2")
                    if lc.paragraphs[0].runs:
                        set_font(lc.paragraphs[0].runs[0], size=10, bold=True)
                    if vc.paragraphs[0].runs:
                        set_font(vc.paragraphs[0].runs[0], size=10)
                    lc.width = Cm(2.5)
                    vc.width = Cm(12.0)

                # 第一行标签用问题等级颜色
                set_cell_bg(detail_table.rows[0].cells[0], config["bg"])
                if detail_table.rows[0].cells[0].paragraphs[0].runs:
                    set_font(detail_table.rows[0].cells[0].paragraphs[0].runs[0],
                             size=10, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))

            doc.add_paragraph()

    # ── 三、遗漏条款 ─────────────────────────────────────────────────
    if missing:
        add_heading(doc, "三、遗漏条款")

        for idx, m in enumerate(missing, 1):
            item = m.get("required_item", "")
            basis = m.get("legal_basis", "")
            rec = m.get("recommendation", "")

            add_heading(doc, str(idx) + ". " + item + "  [\U0001f534 遗漏]", 3)

            rows_data = []
            if basis:
                rows_data.append(("法律依据", basis))
            if rec:
                rows_data.append(("建议补充", rec))

            if rows_data:
                m_table = doc.add_table(rows=len(rows_data), cols=2)
                m_table.style = 'Table Grid'
                for ri, (label, val) in enumerate(rows_data):
                    lc = m_table.rows[ri].cells[0]
                    vc = m_table.rows[ri].cells[1]
                    lc.text = label
                    vc.text = str(val)
                    set_cell_bg(lc, "F2F2F2")
                    if lc.paragraphs[0].runs:
                        set_font(lc.paragraphs[0].runs[0], size=10, bold=True)
                    if vc.paragraphs[0].runs:
                        set_font(vc.paragraphs[0].runs[0], size=10)

            doc.add_paragraph()

    # ── 四、核实说明 ─────────────────────────────────────────────────
    if verification:
        add_heading(doc, "四、法律依据核实说明")

        v_date = verification.get("verified_at", "")
        v_sources = verification.get("sources", [])
        v_notes = verification.get("notes", "")

        if v_date:
            add_para(doc, "核实日期：" + v_date, font_size=11)
        if v_sources:
            add_para(doc, "数据来源：" + "、".join(v_sources), font_size=11)
        if v_notes:
            add_para(doc, "说明：" + v_notes, font_size=11)

        add_para(doc, "", space_after=4)
        add_para(doc, "本报告中引用的法律条文均已通过上述来源进行核实。如法律法规发生更新，请以最新版本为准。",
                 font_size=10, color=RGBColor(0x66, 0x66, 0x66), first_indent=0.74)

    # ── 保存 ─────────────────────────────────────────────────────────
    doc.save(output_path)

    print("已生成：" + output_path)
    print("公司：" + company)
    print("章程条款数：" + str(total))
    issue_total = critical + outdated + risk
    print("发现问题：" + str(issue_total) + " 条"
          + "（违规 " + str(critical)
          + " / 过时 " + str(outdated)
          + " / 风险 " + str(risk) + "）")
    if missing_count:
        print("遗漏事项：" + str(missing_count) + " 项")


def main():
    if len(sys.argv) >= 2 and sys.argv[1] == "--stdin":
        if len(sys.argv) < 3:
            print("用法: python create_report.py --stdin <输出路径>", file=sys.stderr)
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
        print("用法: python create_report.py <JSON路径> <输出路径>", file=sys.stderr)
        print("      python create_report.py --stdin <输出路径>", file=sys.stderr)
        sys.exit(1)

    text = text.replace('\u201c', '\u2018').replace('\u201d', '\u2019')
    data = json.loads(text)
    generate(data, output_path)


if __name__ == "__main__":
    main()

