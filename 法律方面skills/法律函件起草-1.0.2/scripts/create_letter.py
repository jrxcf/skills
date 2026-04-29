# © 2026 上海法义经纬信息技术有限公司 版权所有。
"""
生成法律函件 Word 文档（律师函/催款函/维权通知函等）。
用法:
  python create_letter.py <JSON路径> <输出路径>
  python create_letter.py --stdin <输出路径>     # 从 stdin 读取 JSON
依赖: pip install python-docx

格式规范：
- 页眉：发函方名称（居中、加粗）+ 下划线分隔
- 正文：仿宋/宋体 四号（14pt），行距 28pt
- 签署区域：右对齐，预留盖章空间
- 页脚：发函方地址、电话、传真等联系信息
"""
import sys
sys.stdout.reconfigure(encoding='utf-8')
import json
from pathlib import Path

try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("错误: 需要安装 python-docx (pip install python-docx)", file=sys.stderr)
    sys.exit(1)


# ── 工具函数 ──────────────────────────────────────────────────────────

def set_font(run, name_cn="仿宋", name_en="Times New Roman", size=14, bold=False, color=None):
    """设置中英文字体。"""
    run.font.size = Pt(size)
    run.bold = bold
    run.font.name = name_en
    r = run._element
    r.rPr.rFonts.set(qn('w:eastAsia'), name_cn)
    if color:
        run.font.color.rgb = color


def make_paragraph(doc, text="", alignment=None, space_before=0, space_after=0,
                   first_indent=None, font_size=14, bold=False, font_cn="仿宋",
                   line_spacing=28, color=None):
    """创建格式化段落。"""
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


def set_header_border_bottom(header):
    """为页眉添加底部分隔线。"""
    p = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    pPr = p._element.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '12')  # 1.5pt
    bottom.set(qn('w:space'), '4')
    bottom.set(qn('w:color'), '000000')
    pBdr.append(bottom)
    pPr.append(pBdr)


def set_footer_border_top(footer):
    """为页脚添加顶部分隔线。"""
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    pPr = p._element.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    top = OxmlElement('w:top')
    top.set(qn('w:val'), 'single')
    top.set(qn('w:sz'), '8')
    top.set(qn('w:space'), '4')
    top.set(qn('w:color'), '666666')
    pBdr.append(top)
    pPr.append(pBdr)


# ── 主生成函数 ────────────────────────────────────────────────────────

def generate(data: dict, output_path: str):
    doc = Document()

    # 页边距
    for section in doc.sections:
        section.top_margin = Cm(3.0)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.5)
        section.header_distance = Cm(1.5)
        section.footer_distance = Cm(1.2)

    sender = data.get("sender", {})
    recipient = data.get("recipient", {})
    sign = data.get("sign", {})
    body_paragraphs = data.get("body", [])

    sender_name = sender.get("name", "[发函方名称]")
    sender_type = sender.get("type", "律所")
    sender_addr = sender.get("address", "")
    sender_phone = sender.get("phone", "")
    sender_fax = sender.get("fax", "")
    sender_email = sender.get("email", "")

    ref_number = data.get("reference_number", "")
    letter_date = data.get("date", "    年  月  日")
    subject = data.get("subject", "律师函")
    letter_type = data.get("letter_type", "律师函")
    closing = data.get("closing", "特此函告。")

    recipient_name = recipient.get("name", "[收函方名称]")
    recipient_attn = recipient.get("attention", "")
    recipient_addr = recipient.get("address", "")

    attachments = data.get("attachments", [])
    cc_list = data.get("cc", [])

    # ── 页眉：发函方名称 ─────────────────────────────────────────────
    header = doc.sections[0].header
    hp = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = hp.add_run(sender_name)
    set_font(run, name_cn="黑体", size=16, bold=True)
    hp.paragraph_format.space_after = Pt(4)
    set_header_border_bottom(header)

    # ── 页脚：联系信息 ───────────────────────────────────────────────
    footer = doc.sections[0].footer
    fp = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER

    footer_parts = []
    if sender_addr:
        footer_parts.append(f"地址：{sender_addr}")
    if sender_phone:
        footer_parts.append(f"电话：{sender_phone}")
    if sender_fax:
        footer_parts.append(f"传真：{sender_fax}")
    if sender_email:
        footer_parts.append(f"邮箱：{sender_email}")

    if footer_parts:
        footer_text = "  |  ".join(footer_parts)
        run = fp.add_run(footer_text)
        set_font(run, name_cn="仿宋", size=8, color=RGBColor(0x66, 0x66, 0x66))
        set_footer_border_top(footer)

    # ── 函件编号和日期（右对齐）─────────────────────────────────────
    if ref_number:
        make_paragraph(doc, f"函件编号：{ref_number}",
                       alignment=WD_ALIGN_PARAGRAPH.RIGHT,
                       font_size=11, space_after=2,
                       color=RGBColor(0x66, 0x66, 0x66))

    make_paragraph(doc, letter_date,
                   alignment=WD_ALIGN_PARAGRAPH.RIGHT,
                   font_size=12, space_after=12)

    # ── 致函对象 ─────────────────────────────────────────────────────
    p = make_paragraph(doc, font_size=14, space_after=4)
    run = p.add_run("致：")
    set_font(run, size=14, bold=True, name_cn="黑体")
    run2 = p.add_run(recipient_name)
    set_font(run2, size=14, bold=True, name_cn="黑体")

    if recipient_attn:
        make_paragraph(doc, f"（{recipient_attn} 收）", font_size=12, space_after=4)

    if recipient_addr:
        make_paragraph(doc, f"地址：{recipient_addr}", font_size=11, space_after=8,
                       color=RGBColor(0x66, 0x66, 0x66))

    # ── 主题行 ───────────────────────────────────────────────────────
    make_paragraph(doc, f"关于{subject}",
                   alignment=WD_ALIGN_PARAGRAPH.CENTER,
                   font_size=16, bold=True, font_cn="黑体",
                   space_before=16, space_after=16)

    # ── 正文段落 ─────────────────────────────────────────────────────
    for item in body_paragraphs:
        content = item.get("content", "") if isinstance(item, dict) else str(item)
        # 支持多段换行
        for line in content.split("\n"):
            line = line.strip()
            if not line:
                continue
            make_paragraph(doc, line, first_indent=0.74,
                           font_size=14, space_after=4)

    # ── 结束语 ───────────────────────────────────────────────────────
    make_paragraph(doc, "", space_after=4)
    make_paragraph(doc, closing, first_indent=0.74,
                   font_size=14, space_after=8)

    # ── 附件清单（如有）─────────────────────────────────────────────
    if attachments:
        make_paragraph(doc, "", space_after=4)
        make_paragraph(doc, "附件：", font_size=14, bold=True, font_cn="黑体", space_after=4)
        for i, att in enumerate(attachments, 1):
            make_paragraph(doc, f"{i}. {att}", font_size=12, space_after=2,
                           first_indent=0.74)

    # ── 签署区域（右对齐）───────────────────────────────────────────
    make_paragraph(doc, "", space_after=24)
    make_paragraph(doc, "", space_after=12)

    # 签署方名称
    sign_entity = sign.get("entity", sender_name)
    make_paragraph(doc, sign_entity,
                   alignment=WD_ALIGN_PARAGRAPH.RIGHT,
                   font_size=14, bold=True, font_cn="黑体",
                   space_after=4)

    # 盖章区域占位
    make_paragraph(doc, "（盖章）",
                   alignment=WD_ALIGN_PARAGRAPH.RIGHT,
                   font_size=12, space_after=8,
                   color=RGBColor(0x99, 0x99, 0x99))

    # 经办律师/签名
    lawyers = sign.get("lawyers", [])
    if lawyers:
        for lawyer in lawyers:
            make_paragraph(doc, f"经办律师：{lawyer}",
                           alignment=WD_ALIGN_PARAGRAPH.RIGHT,
                           font_size=14, space_after=2)

    # 签署日期
    sign_date = sign.get("date", letter_date)
    make_paragraph(doc, sign_date,
                   alignment=WD_ALIGN_PARAGRAPH.RIGHT,
                   font_size=14, space_after=4)

    # ── 抄送（如有）─────────────────────────────────────────────────
    if cc_list:
        make_paragraph(doc, "", space_after=12)
        p = make_paragraph(doc, font_size=11, space_after=2)
        run = p.add_run("抄送：")
        set_font(run, size=11, bold=True, name_cn="黑体")
        run2 = p.add_run("、".join(cc_list))
        set_font(run2, size=11)

    # ── 保存 ─────────────────────────────────────────────────────────
    doc.save(output_path)

    body_count = len(body_paragraphs)
    print(f"已生成：{output_path}")
    print(f"函件类型：{letter_type}")
    print(f"发函方：{sender_name}")
    print(f"收函方：{recipient_name}")
    print(f"主题：{subject}")
    print(f"正文段落数：{body_count}")
    if attachments:
        print(f"附件数量：{len(attachments)}")
    if cc_list:
        print(f"抄送：{'、'.join(cc_list)}")


def main():
    if len(sys.argv) >= 2 and sys.argv[1] == "--stdin":
        if len(sys.argv) < 3:
            print("用法: python create_letter.py --stdin <输出路径>", file=sys.stderr)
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
        print("用法: python create_letter.py <JSON路径> <输出路径>", file=sys.stderr)
        print("      python create_letter.py --stdin <输出路径>", file=sys.stderr)
        sys.exit(1)

    text = text.replace('\u201c', '\u2018').replace('\u201d', '\u2019')
    data = json.loads(text)
    generate(data, output_path)


if __name__ == "__main__":
    main()

