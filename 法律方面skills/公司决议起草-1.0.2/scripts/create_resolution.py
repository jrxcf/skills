# -*- coding: utf-8 -*-
# © 2026 上海法义经纬信息技术有限公司 版权所有。
"""
生成公司决议及章程修正案 Word 文档。
用法:
  python create_resolution.py <JSON路径> <输出目录>
  python create_resolution.py --stdin <输出目录>     # 从 stdin 读取 JSON
依赖: pip install python-docx

支持一次生成多份文件：股东会决议、董事会决议、监事会决议、章程修正案等。
"""
import sys
sys.stdout.reconfigure(encoding='utf-8')
import json
import re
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

def set_font(run, name_cn="仿宋", name_en="Times New Roman", size=14, bold=False):
    """设置中英文字体。"""
    run.font.size = Pt(size)
    run.bold = bold
    run.font.name = name_en
    r = run._element
    r.rPr.rFonts.set(qn('w:eastAsia'), name_cn)


def add_para(doc, text="", alignment=None, space_before=0, space_after=6,
             first_indent=None, font_size=14, bold=False, font_cn="仿宋",
             line_spacing=28):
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
        set_font(run, name_cn=font_cn, size=font_size, bold=bold)
    return p


def add_sign_block(doc, signatories, company):
    """添加签署区域。"""
    add_para(doc, "", space_after=16)
    add_para(doc, "签署栏：", font_size=14, bold=True, font_cn="黑体", space_after=12)

    for s in signatories:
        name = s.get("name", "")
        sign_type = s.get("sign_type", "签字/盖章")
        p = add_para(doc, space_after=24)
        run = p.add_run(name + "（" + sign_type + "）：")
        set_font(run, size=14)
        # 添加签名线
        run2 = p.add_run("_" * 30)
        set_font(run2, size=14)

    add_para(doc, "", space_after=8)
    add_para(doc, "日期：    年  月  日",
             alignment=WD_ALIGN_PARAGRAPH.RIGHT, font_size=14)


# ── 中文数字 ──────────────────────────────────────────────────────────
CN_NUMBERS = ["一", "二", "三", "四", "五", "六", "七", "八", "九", "十",
              "十一", "十二", "十三", "十四", "十五"]


def cn_num(i):
    return CN_NUMBERS[i] if i < len(CN_NUMBERS) else str(i + 1)


# ── 生成决议文件 ──────────────────────────────────────────────────────

def generate_resolution(doc_data, company, output_dir):
    """生成股东会/董事会/监事会决议。"""
    doc = Document()

    # 页边距
    for section in doc.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.5)

    doc_type = doc_data.get("type", "股东会决议")
    number = doc_data.get("number", "")
    meeting_date = doc_data.get("meeting_date", "    年  月  日")
    meeting_place = doc_data.get("meeting_place", "公司会议室")
    meeting_ordinal = doc_data.get("meeting_ordinal", "")
    presider = doc_data.get("presider", "")
    notice_date = doc_data.get("notice_date", "")
    notice_method = doc_data.get("notice_method", "")
    attendees = doc_data.get("attendees", [])
    observers = doc_data.get("observers", [])
    quorum_statement = doc_data.get("quorum_statement", "")
    resolutions = doc_data.get("resolutions", [])
    signatories = doc_data.get("signatories", [])

    # ── 标题 ─────────────────────────────────────────────────────────
    add_para(doc, company,
             alignment=WD_ALIGN_PARAGRAPH.CENTER,
             font_size=16, bold=True, font_cn="黑体",
             space_after=4)

    add_para(doc, doc_type,
             alignment=WD_ALIGN_PARAGRAPH.CENTER,
             font_size=22, bold=True, font_cn="黑体",
             space_before=8, space_after=8)

    if number:
        add_para(doc, "（" + number + "）",
                 alignment=WD_ALIGN_PARAGRAPH.CENTER,
                 font_size=12, space_after=16)

    # ── 会议概况 ─────────────────────────────────────────────────────
    ordinal_text = meeting_ordinal if meeting_ordinal else ""
    meeting_type = doc_type.replace("决议", "会议")
    intro_parts = [
        company,
        '（以下简称"公司"）于',
        meeting_date,
        "在",
        meeting_place,
        "召开了",
        ordinal_text,
        meeting_type,
        "。"
    ]
    intro = "".join(intro_parts)
    add_para(doc, intro, first_indent=0.74, font_size=14, space_after=4)

    # 通知情况
    if notice_date:
        method_text = "以" + notice_method if notice_method else ""
        notice_line = "本次会议通知于" + notice_date + method_text + "发出。"
        add_para(doc, notice_line,
                 first_indent=0.74, font_size=14, space_after=4)

    # 出席情况
    if attendees:
        if "股东" in doc_type:
            names = []
            for a in attendees:
                ratio = a.get("share_ratio", "")
                if ratio:
                    names.append(a["name"] + "（持股" + ratio + "）")
                else:
                    names.append(a["name"])
            attendee_list = "、".join(names)
            line = "出席本次会议的股东共" + str(len(attendees)) + "名：" + attendee_list + "。"
        else:
            role = "董事" if "董事" in doc_type else "监事"
            attendee_list = "、".join([a["name"] for a in attendees])
            total = str(len(attendees))
            line = "应出席" + role + total + "名，实到" + total + "名：" + attendee_list + "。"

        add_para(doc, line, first_indent=0.74, font_size=14, space_after=4)

    if quorum_statement:
        add_para(doc, quorum_statement, first_indent=0.74, font_size=14, space_after=4)

    if presider:
        presider_line = "会议由" + presider + "主持，符合《中华人民共和国公司法》及《公司章程》的有关规定。"
        add_para(doc, presider_line,
                 first_indent=0.74, font_size=14, space_after=4)

    if observers:
        add_para(doc, "列席人员：" + "、".join(observers) + "。",
                 first_indent=0.74, font_size=14, space_after=4)

    # ── 分隔 ─────────────────────────────────────────────────────────
    add_para(doc, "", space_after=4)
    add_para(doc, "会议审议通过了以下议题：",
             first_indent=0.74, font_size=14, bold=False, space_after=12)

    # ── 议题 ─────────────────────────────────────────────────────────
    for i, res in enumerate(resolutions):
        num = cn_num(i)
        title = res.get("title", "议题" + num)
        content = res.get("content", "")
        vote_for = res.get("vote_for", "")
        vote_against = res.get("vote_against", "0")
        vote_abstain = res.get("vote_abstain", "0")
        result = res.get("result", "通过")

        # 议题标题
        add_para(doc, num + "、" + title,
                 font_size=14, bold=True, font_cn="黑体",
                 space_before=12, space_after=4)

        # 议案内容
        for line in content.split("\n"):
            line = line.strip()
            if line:
                add_para(doc, line, first_indent=0.74, font_size=14, space_after=2)

        # 表决结果
        add_para(doc, "", space_after=2)
        vote_text = "表决结果：赞成" + vote_for
        if vote_against and vote_against != "0":
            vote_text += "，反对" + vote_against
        if vote_abstain and vote_abstain != "0":
            vote_text += "，弃权" + vote_abstain
        vote_text += "。本议案" + result + "。"
        add_para(doc, vote_text, first_indent=0.74, font_size=14, space_after=8)

    # ── 生效声明 ─────────────────────────────────────────────────────
    add_para(doc, "", space_after=8)
    if "股东" in doc_type:
        add_para(doc, "本决议自全体股东签字（盖章）之日起生效。",
                 first_indent=0.74, font_size=14, space_after=8)
    elif "董事" in doc_type:
        add_para(doc, "本决议自出席会议的全体董事签字之日起生效。",
                 first_indent=0.74, font_size=14, space_after=8)
    else:
        add_para(doc, "本决议自出席会议的全体监事签字之日起生效。",
                 first_indent=0.74, font_size=14, space_after=8)

    # ── 签署区域 ─────────────────────────────────────────────────────
    add_sign_block(doc, signatories, company)

    # ── 保存 ─────────────────────────────────────────────────────────
    safe_name = re.sub(r'[\\/:*?"<>|]', '_', company + doc_type)
    filename = safe_name + ".docx"
    filepath = str(Path(output_dir) / filename)
    doc.save(filepath)
    return filepath, doc_type, len(resolutions)


# ── 生成章程修正案 ────────────────────────────────────────────────────

def generate_amendment(doc_data, company, output_dir):
    """生成公司章程修正案。"""
    doc = Document()

    for section in doc.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.5)

    basis = doc_data.get("basis", "")
    amendments = doc_data.get("amendments", [])
    signatories = doc_data.get("signatories", [])

    # ── 标题 ─────────────────────────────────────────────────────────
    add_para(doc, company,
             alignment=WD_ALIGN_PARAGRAPH.CENTER,
             font_size=16, bold=True, font_cn="黑体",
             space_after=4)

    add_para(doc, "公司章程修正案",
             alignment=WD_ALIGN_PARAGRAPH.CENTER,
             font_size=22, bold=True, font_cn="黑体",
             space_before=8, space_after=16)

    # ── 修正依据 ─────────────────────────────────────────────────────
    if basis:
        add_para(doc, basis + "，现对《公司章程》作如下修改：",
                 first_indent=0.74, font_size=14, space_after=12)
    else:
        add_para(doc, "根据公司股东会决议，现对《公司章程》作如下修改：",
                 first_indent=0.74, font_size=14, space_after=12)

    # ── 修正内容 ─────────────────────────────────────────────────────
    for i, am in enumerate(amendments):
        num = cn_num(i)
        article = am.get("article", "")
        original = am.get("original", "")
        amended = am.get("amended", "")

        add_para(doc, num + "、" + article,
                 font_size=14, bold=True, font_cn="黑体",
                 space_before=12, space_after=4)

        if original:
            add_para(doc, "原文：\u201c" + original + "\u201d",
                     first_indent=0.74, font_size=14, space_after=2)

        add_para(doc, "修改为：\u201c" + amended + "\u201d",
                 first_indent=0.74, font_size=14, space_after=8)

    # ── 兜底声明 ─────────────────────────────────────────────────────
    add_para(doc, "", space_after=8)
    add_para(doc, "除上述修改外，《公司章程》其他条款不变。",
             first_indent=0.74, font_size=14, space_after=4)
    add_para(doc, "本修正案自全体股东签署之日起生效，作为《公司章程》的组成部分，与《公司章程》具有同等法律效力。",
             first_indent=0.74, font_size=14, space_after=8)

    # ── 签署区域 ─────────────────────────────────────────────────────
    add_sign_block(doc, signatories, company)

    # ── 保存 ─────────────────────────────────────────────────────────
    safe_name = re.sub(r'[\\/:*?"<>|]', '_', company + "章程修正案")
    filename = safe_name + ".docx"
    filepath = str(Path(output_dir) / filename)
    doc.save(filepath)
    return filepath, len(amendments)


# ── 主函数 ────────────────────────────────────────────────────────────

def generate(data, output_dir):
    company = data.get("company", "[公司名称]")
    documents = data.get("documents", [])

    output_path = Path(output_dir)
    output_path.mkdir(parents=True, exist_ok=True)

    generated = []

    for doc_data in documents:
        doc_type = doc_data.get("type", "")

        if "决议" in doc_type:
            filepath, dtype, res_count = generate_resolution(doc_data, company, output_dir)
            generated.append({
                "type": dtype,
                "path": filepath,
                "detail": str(res_count) + " 项议题"
            })

        elif "修正案" in doc_type:
            filepath, am_count = generate_amendment(doc_data, company, output_dir)
            generated.append({
                "type": "章程修正案",
                "path": filepath,
                "detail": str(am_count) + " 处修改"
            })

    # 输出结果
    print("公司：" + company)
    print("共生成 " + str(len(generated)) + " 份文件：")
    for g in generated:
        print("  [" + g["type"] + "] " + g["path"] + " — " + g["detail"])


def main():
    if len(sys.argv) >= 2 and sys.argv[1] == "--stdin":
        if len(sys.argv) < 3:
            print("用法: python create_resolution.py --stdin <输出目录>", file=sys.stderr)
            sys.exit(1)
        output_dir = str(Path(sys.argv[2]).resolve())
        text = sys.stdin.read()
    elif len(sys.argv) >= 3:
        json_path = Path(sys.argv[1]).resolve()
        output_dir = str(Path(sys.argv[2]).resolve())
        if not json_path.exists():
            print("错误: JSON文件不存在 " + str(json_path), file=sys.stderr)
            sys.exit(1)
        with open(json_path, "r", encoding="utf-8") as f:
            text = f.read()
    else:
        print("用法: python create_resolution.py <JSON路径> <输出目录>", file=sys.stderr)
        print("      python create_resolution.py --stdin <输出目录>", file=sys.stderr)
        sys.exit(1)

    text = text.replace('\u201c', '\u2018').replace('\u201d', '\u2019')
    data = json.loads(text)
    generate(data, output_dir)


if __name__ == "__main__":
    main()

