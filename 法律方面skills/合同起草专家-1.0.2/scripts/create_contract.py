# © 2026 上海法义经纬信息技术有限公司 版权所有。
"""
生成合同 Word 文档。
用法:
  python create_contract.py <JSON路径> <输出路径>
  python create_contract.py --stdin <输出路径>     # 从 stdin 读取 JSON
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

def set_font(run, name_cn="仿宋", name_en="Times New Roman", size=12, bold=False):
    """设置中英文字体。"""
    run.font.size = Pt(size)
    run.bold = bold
    run.font.name = name_en
    r = run._element
    r.rPr.rFonts.set(qn('w:eastAsia'), name_cn)


def add_paragraph(doc, text="", alignment=None, space_before=0, space_after=0,
                  first_indent=None, font_size=12, bold=False, font_cn="仿宋"):
    """添加段落并设置格式。"""
    p = doc.add_paragraph()
    if alignment is not None:
        p.alignment = alignment
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = Pt(28)  # 合同标准行距
    if first_indent:
        p.paragraph_format.first_line_indent = Cm(first_indent)
    if text:
        run = p.add_run(text)
        set_font(run, name_cn=font_cn, size=font_size, bold=bold)
    return p


def add_underline_field(p, label, value, font_size=12, field_width=20):
    """添加带下划线的填写字段（如：甲方：____________）。"""
    run = p.add_run(label)
    set_font(run, size=font_size, bold=False)
    if value:
        run2 = p.add_run(value)
        set_font(run2, size=font_size, bold=False)
        run2.underline = True
    else:
        run2 = p.add_run("_" * field_width)
        set_font(run2, size=font_size, bold=False)


# ── 主生成函数 ────────────────────────────────────────────────────────

def generate(data: dict, output_path: str):
    doc = Document()

    # 页边距（合同标准）
    for section in doc.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.5)

    title = data.get("title", "合同")
    contract_number = data.get("contract_number", "")
    parties = data.get("parties", {})
    party_a = parties.get("party_a", {})
    party_b = parties.get("party_b", {})
    preamble = data.get("preamble", "")
    articles = data.get("articles", [])
    attachments = data.get("attachments", [])
    copies = data.get("copies", "")
    sign_date = data.get("date", "    年  月  日")

    # ── 合同标题 ─────────────────────────────────────────────────────
    p = add_paragraph(doc, f"《{title}》",
                      alignment=WD_ALIGN_PARAGRAPH.CENTER,
                      font_size=22, bold=True, font_cn="黑体",
                      space_before=24, space_after=6)

    # 合同编号
    if contract_number:
        add_paragraph(doc, f"合同编号：{contract_number}",
                      alignment=WD_ALIGN_PARAGRAPH.RIGHT,
                      font_size=10, space_after=12)
    else:
        add_paragraph(doc, "合同编号：[          ]",
                      alignment=WD_ALIGN_PARAGRAPH.RIGHT,
                      font_size=10, space_after=12)

    # ── 双方主体信息 ─────────────────────────────────────────────────
    a_role = party_a.get("role", "甲方")
    b_role = party_b.get("role", "乙方")
    a_name = party_a.get("name", "[甲方名称]")
    b_name = party_b.get("name", "[乙方名称]")

    p = add_paragraph(doc, font_size=12, space_after=4)
    add_underline_field(p, f"甲方（{a_role}）：", a_name)

    # 甲方详细信息
    a_rep = party_a.get("legal_rep", "")
    a_addr = party_a.get("address", "")
    a_contact = party_a.get("contact", "")
    if a_rep:
        p = add_paragraph(doc, f"法定代表人/负责人：{a_rep}", font_size=12, space_after=2)
    if a_addr:
        p = add_paragraph(doc, f"地址：{a_addr}", font_size=12, space_after=2)
    if a_contact:
        p = add_paragraph(doc, f"联系方式：{a_contact}", font_size=12, space_after=2)

    add_paragraph(doc, space_after=4)  # 间隔

    p = add_paragraph(doc, font_size=12, space_after=4)
    add_underline_field(p, f"乙方（{b_role}）：", b_name)

    b_rep = party_b.get("legal_rep", "")
    b_addr = party_b.get("address", "")
    b_contact = party_b.get("contact", "")
    if b_rep:
        p = add_paragraph(doc, f"法定代表人/负责人：{b_rep}", font_size=12, space_after=2)
    if b_addr:
        p = add_paragraph(doc, f"地址：{b_addr}", font_size=12, space_after=2)
    if b_contact:
        p = add_paragraph(doc, f"联系方式：{b_contact}", font_size=12, space_after=2)

    add_paragraph(doc, space_after=8)

    # ── 前言/鉴于条款 ────────────────────────────────────────────────
    if preamble:
        for line in preamble.split("\n"):
            line = line.strip()
            if line:
                add_paragraph(doc, line, first_indent=0.74, font_size=12, space_after=4)
        add_paragraph(doc, space_after=4)

    # ── 正文条款 ─────────────────────────────────────────────────────
    for article in articles:
        number = article.get("number", "")
        art_title = article.get("title", "")
        content = article.get("content", "")

        # 条款标题（如：第一条  合同标的）
        title_text = f"{number}  {art_title}" if art_title else number
        add_paragraph(doc, title_text, font_size=12, bold=True, font_cn="黑体",
                      space_before=12, space_after=4)

        # 条款正文（支持换行）
        for line in content.split("\n"):
            line = line.strip()
            if not line:
                continue
            # 判断是否是子条款（以数字、括号、字母开头的缩进内容）
            is_sub = (line.startswith("（") or line.startswith("(") or
                      (len(line) > 1 and line[0].isdigit() and line[1] in ".、．"))
            indent = 0.74 if not is_sub else 1.48
            add_paragraph(doc, line, first_indent=indent, font_size=12, space_after=2)

    add_paragraph(doc, space_after=8)

    # ── 附件清单 ─────────────────────────────────────────────────────
    if attachments:
        add_paragraph(doc, "附件清单：", font_size=12, bold=True, font_cn="黑体",
                      space_before=12, space_after=4)
        for att in attachments:
            add_paragraph(doc, att, first_indent=0.74, font_size=12, space_after=2)

    # ── 合同份数说明 ─────────────────────────────────────────────────
    if copies:
        add_paragraph(doc, space_after=4)
        add_paragraph(doc, copies, first_indent=0.74, font_size=12, space_after=8)

    # ── 签署栏 ───────────────────────────────────────────────────────
    add_paragraph(doc, space_after=12)

    # 使用两列表格实现并排签署栏
    table = doc.add_table(rows=5, cols=2)
    table.autofit = True

    # 移除表格边框
    for row in table.rows:
        for cell in row.cells:
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            tcBorders = OxmlElement('w:tcBorders')
            for border_name in ['top', 'left', 'bottom', 'right']:
                border = OxmlElement(f'w:{border_name}')
                border.set(qn('w:val'), 'none')
                border.set(qn('w:sz'), '0')
                border.set(qn('w:space'), '0')
                border.set(qn('w:color'), 'auto')
                tcBorders.append(border)
            tcPr.append(tcBorders)

    # 甲方签署栏
    cells_a = [table.rows[i].cells[0] for i in range(5)]
    labels_a = [
        f"甲方（{a_role}）：",
        "（盖章）",
        f"法定代表人/授权代表：",
        "签署日期：",
        ""
    ]

    # 乙方签署栏
    cells_b = [table.rows[i].cells[1] for i in range(5)]
    labels_b = [
        f"乙方（{b_role}）：",
        "（盖章）",
        f"法定代表人/授权代表：",
        "签署日期：",
        ""
    ]

    for cells, labels in [(cells_a, labels_a), (cells_b, labels_b)]:
        for i, (cell, label) in enumerate(zip(cells, labels)):
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(16)
            if label:
                run = p.add_run(label)
                set_font(run, size=12, bold=(i == 0))

    # ── 保存 ─────────────────────────────────────────────────────────
    doc.save(output_path)

    print(f"已生成：{output_path}")
    print(f"合同标题：《{data.get('title', '')}》")
    print(f"条款数量：共 {len(articles)} 条")
    print(f"甲方（{a_role}）：{a_name}")
    print(f"乙方（{b_role}）：{b_name}")


def main():
    if len(sys.argv) >= 2 and sys.argv[1] == "--stdin":
        if len(sys.argv) < 3:
            print("用法: python create_contract.py --stdin <输出路径>", file=sys.stderr)
            sys.exit(1)
        output_path = str(Path(sys.argv[2]).resolve())
        text = sys.stdin.read()
    elif len(sys.argv) >= 3:
        json_path = Path(sys.argv[1]).resolve()
        output_path = str(Path(sys.argv[2]).resolve())
        if not json_path.exists():
            print(f"错误: JSON文件不存在 {json_path}", file=sys.stderr)
            sys.exit(1)
        with open(json_path, "r", encoding="utf-8") as f:
            text = f.read()
    else:
        print("用法: python create_contract.py <JSON路径> <输出路径>", file=sys.stderr)
        print("      python create_contract.py --stdin <输出路径>", file=sys.stderr)
        sys.exit(1)

    text = text.replace('\u201c', '\u2018').replace('\u201d', '\u2019')
    data = json.loads(text)
    generate(data, output_path)


if __name__ == "__main__":
    main()

