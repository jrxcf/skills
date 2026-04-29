# -*- coding: utf-8 -*-
# © 2026 上海法义经纬信息技术有限公司 版权所有。
"""
生成法律规范检索报告（Word + HTML 双版本）。
用法:
  python generate_report.py <JSON路径> <输出路径>
  python generate_report.py --stdin <输出路径>     # 从 stdin 读取 JSON
依赖: pip install python-docx

<输出路径> 为 .docx 文件路径，HTML 版自动在同目录生成同名 .html 文件。

JSON Schema 说明见 SKILL.md。

© 2026 上海法义经纬信息技术有限公司 版权所有。
本文件为上海法义经纬信息技术有限公司专有知识产权，未经书面授权，
任何单位和个人不得复制、修改、分发、传播、出售或以其他方式使用。
律界芯人® 是上海法义经纬信息技术有限公司的注册商标。
"""
import sys
sys.stdout.reconfigure(encoding='utf-8')
import json
import html as html_mod
from pathlib import Path
from datetime import datetime

try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor, Emu
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("错误: 需要安装 python-docx (pip install python-docx)", file=sys.stderr)
    sys.exit(1)


# ═══════════════════════════════════════════════════════════════════════
# 颜色与排版常量（严格对应 SKILL.md 排版规范）
# ═══════════════════════════════════════════════════════════════════════

COLOR_PRIMARY    = "2C5AA0"   # 蓝色 - 一级标题、表头、要点解读标题
COLOR_TABLE_HEAD = "2C5AA0"   # 表头背景
COLOR_ROW_ALT    = "F8F9FA"   # 偶数行背景
COLOR_WARN_BG    = "FFF3CD"   # 警告框背景
COLOR_WARN_SIDE  = "FFC107"   # 警告框侧边
COLOR_INFO_BG    = "D4EDDA"   # 说明框背景
COLOR_INFO_SIDE  = "28A745"   # 说明框侧边
COLOR_DANGER_BG  = "F8D7DA"   # 声明框背景
COLOR_DANGER_TXT = "721C24"   # 声明框文字

# ── 字体规格 ──
FONT_MAIN_TITLE    = ("黑体", 18, True)    # 主标题
FONT_H1            = ("黑体", 14, True)    # 一级标题 A/B/C
FONT_H2            = ("黑体", 12, True)    # 二级标题（法规名）
FONT_H3            = ("宋体", 11, True)    # 三级标题（条款）
FONT_BODY          = ("宋体", 10.5, False) # 正文
FONT_QUOTE         = ("楷体", 11, False)   # 条文原文
FONT_INTERP_TITLE  = ("宋体", 11, True)    # 要点解读标题

# ── 页面设置 ──
MARGIN_TOP    = 2.54
MARGIN_BOTTOM = 2.54
MARGIN_LEFT   = 3.17
MARGIN_RIGHT  = 3.17


# ═══════════════════════════════════════════════════════════════════════
# Word 工具函数
# ═══════════════════════════════════════════════════════════════════════

def add_horizontal_line(doc):
    """添加 Word 原生水平线分隔符。"""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    pPr = p._element.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '6')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), 'CCCCCC')
    pBdr.append(bottom)
    pPr.append(pBdr)
    return p


def set_cell_word_wrap(cell):
    """设置单元格内容自动换行（防止长 URL 溢出）。"""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    noWrap = tcPr.find(qn('w:noWrap'))
    if noWrap is not None:
        tcPr.remove(noWrap)
    tcW = tcPr.find(qn('w:tcW'))
    if tcW is not None:
        tcW.set(qn('w:type'), 'dxa')

def set_font(run, name_cn="宋体", name_en="Times New Roman", size=10.5,
             bold=False, color=None, italic=False):
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.name = name_en
    r = run._element
    r.rPr.rFonts.set(qn('w:eastAsia'), name_cn)
    if color:
        if isinstance(color, str):
            r_val = int(color[0:2], 16)
            g_val = int(color[2:4], 16)
            b_val = int(color[4:6], 16)
            run.font.color.rgb = RGBColor(r_val, g_val, b_val)
        else:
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
             first_indent=None, font_cn="宋体", font_size=10.5,
             bold=False, color=None):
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


def add_quote_para(doc, text):
    """添加条文原文引用段落 — 楷体、左缩进。"""
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(1.0)
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    set_font(run, name_cn="楷体", size=11, italic=False)
    return p


def add_alert_box(doc, text, alert_type="warning"):
    """添加提示框（通过表格模拟左侧彩边效果）。"""
    if alert_type == "warning":
        bg, side = COLOR_WARN_BG, COLOR_WARN_SIDE
        prefix = "⚠ 注意"
    elif alert_type == "info":
        bg, side = COLOR_INFO_BG, COLOR_INFO_SIDE
        prefix = "✅ 说明"
    else:  # danger
        bg, side = COLOR_DANGER_BG, COLOR_DANGER_TXT
        prefix = "⚠ 声明"

    table = doc.add_table(rows=1, cols=2)
    table.style = 'Table Grid'

    # 左侧色条
    left_cell = table.rows[0].cells[0]
    left_cell.text = ""
    set_cell_bg(left_cell, side)
    left_cell.width = Cm(0.3)

    # 右侧内容
    right_cell = table.rows[0].cells[1]
    set_cell_bg(right_cell, bg)
    p = right_cell.paragraphs[0]
    run_title = p.add_run(prefix + "：")
    if alert_type == "danger":
        set_font(run_title, name_cn="黑体", size=10.5, bold=True, color=COLOR_DANGER_TXT)
    else:
        set_font(run_title, name_cn="黑体", size=10.5, bold=True)
    run_body = p.add_run(text)
    if alert_type == "danger":
        set_font(run_body, name_cn="宋体", size=10.5, color=COLOR_DANGER_TXT)
    else:
        set_font(run_body, name_cn="宋体", size=10.5)
    right_cell.width = Cm(13.0)

    doc.add_paragraph()


def make_info_table(doc, rows_data):
    """创建简单的两列信息表（标签-值），内容列自动换行。"""
    table = doc.add_table(rows=len(rows_data), cols=2)
    table.style = 'Table Grid'
    for i, (label, value) in enumerate(rows_data):
        lc = table.rows[i].cells[0]
        vc = table.rows[i].cells[1]
        lc.text = label
        vc.text = str(value)
        set_cell_bg(lc, COLOR_TABLE_HEAD)
        set_cell_word_wrap(vc)
        if lc.paragraphs[0].runs:
            set_font(lc.paragraphs[0].runs[0], name_cn="黑体", size=10.5,
                     bold=True, color="FFFFFF")
        if vc.paragraphs[0].runs:
            set_font(vc.paragraphs[0].runs[0], name_cn="宋体", size=10.5)
        # 偶数行背景
        if i % 2 == 1:
            set_cell_bg(vc, COLOR_ROW_ALT)
        lc.width = Cm(3.5)
        vc.width = Cm(10.0)
    return table


# ═══════════════════════════════════════════════════════════════════════
# Word 报告生成
# ═══════════════════════════════════════════════════════════════════════

def _add_header_footer(doc, title):
    """为文档添加页眉（报告名称）和页脚（页码）。"""
    for section in doc.sections:
        # ── 页眉 ──
        header = section.header
        header.is_linked_to_previous = False
        hp = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hp.paragraph_format.space_after = Pt(0)
        run = hp.add_run(title)
        set_font(run, name_cn="宋体", size=9, color="999999")
        # 页眉下划线
        pPr = hp._element.get_or_add_pPr()
        pBdr = OxmlElement('w:pBdr')
        bottom = OxmlElement('w:bottom')
        bottom.set(qn('w:val'), 'single')
        bottom.set(qn('w:sz'), '4')
        bottom.set(qn('w:space'), '1')
        bottom.set(qn('w:color'), 'CCCCCC')
        pBdr.append(bottom)
        pPr.append(pBdr)

        # ── 页脚（页码）──
        footer = section.footer
        footer.is_linked_to_previous = False
        fp = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fp.paragraph_format.space_before = Pt(0)
        run_pre = fp.add_run("第 ")
        set_font(run_pre, name_cn="宋体", size=9, color="999999")
        # 插入页码域
        fldChar1 = OxmlElement('w:fldChar')
        fldChar1.set(qn('w:fldCharType'), 'begin')
        run1 = fp.add_run()
        run1._element.append(fldChar1)
        instrText = OxmlElement('w:instrText')
        instrText.set(qn('xml:space'), 'preserve')
        instrText.text = ' PAGE '
        run2 = fp.add_run()
        run2._element.append(instrText)
        fldChar2 = OxmlElement('w:fldChar')
        fldChar2.set(qn('w:fldCharType'), 'end')
        run3 = fp.add_run()
        run3._element.append(fldChar2)
        run_suf = fp.add_run(" 页")
        set_font(run_suf, name_cn="宋体", size=9, color="999999")

def generate_word(data, output_path):
    doc = Document()

    # 页面设置
    for section in doc.sections:
        section.top_margin = Cm(MARGIN_TOP)
        section.bottom_margin = Cm(MARGIN_BOTTOM)
        section.left_margin = Cm(MARGIN_LEFT)
        section.right_margin = Cm(MARGIN_RIGHT)

    title = data.get("title", "法律规范检索报告")
    meta = data.get("meta", {})
    formal_sources = data.get("formal_sources", [])
    judicial_policy = data.get("judicial_policy", [])
    official_interps = data.get("official_interpretations", [])
    law_comparison = data.get("law_comparison", {})
    practical = data.get("practical_points", {})
    guide = data.get("application_guide", {})
    ref_list = data.get("reference_list", [])
    alerts = data.get("alerts", [])
    disclaimer = data.get("disclaimer", "")

    # ── 页眉页脚 ──────────────────────────────────────────────────────────
    _add_header_footer(doc, title)

    # ── 主标题 ────────────────────────────────────────────────────────────
    add_para(doc, title,
             alignment=WD_ALIGN_PARAGRAPH.CENTER,
             font_cn="黑体", font_size=18, bold=True,
             space_after=16)

    # ── 元信息 ────────────────────────────────────────────────────────
    meta_rows = []
    if meta.get("search_date"):
        meta_rows.append(("检索日期", meta["search_date"]))
    if meta.get("search_purpose"):
        meta_rows.append(("检索目的", meta["search_purpose"]))
    if meta.get("search_scope"):
        meta_rows.append(("检索范围", meta["search_scope"]))

    if meta_rows:
        make_info_table(doc, meta_rows)
        doc.add_paragraph()

    # ── 提示框 ────────────────────────────────────────────────────────
    for alert in alerts:
        add_alert_box(doc, alert.get("content", ""), alert.get("type", "warning"))

    # ── A. 正式法源 ───────────────────────────────────────────────────
    if formal_sources:
        add_para(doc, "A. 正式法源",
                 font_cn="黑体", font_size=14, bold=True,
                 color=COLOR_PRIMARY, space_before=12, space_after=8)

        # 按 category 分组
        categories = {}
        for src in formal_sources:
            cat = src.get("category", "其他")
            categories.setdefault(cat, []).append(src)

        seq = 1
        for cat_name, sources in categories.items():
            # 类别小标题
            add_para(doc, "▪ " + cat_name,
                     font_cn="黑体", font_size=12, bold=True,
                     space_before=8, space_after=4)

            for src in sources:
                # 法规名称
                add_para(doc, str(seq) + ". 《" + src.get("name", "") + "》",
                         font_cn="黑体", font_size=12, bold=True,
                         space_before=8, space_after=4)

                # 法规信息表
                info_rows = []
                if src.get("doc_number"):
                    info_rows.append(("文号", src["doc_number"]))
                if src.get("publish_date"):
                    info_rows.append(("公布日期", src["publish_date"]))
                if src.get("effective_date"):
                    info_rows.append(("施行日期", src["effective_date"]))
                if src.get("status"):
                    info_rows.append(("效力状态", src["status"]))
                if src.get("source_url"):
                    info_rows.append(("来源链接", src["source_url"]))

                if info_rows:
                    make_info_table(doc, info_rows)

                # 条款
                for art in src.get("articles", []):
                    art_title = art.get("number", "")
                    if art.get("title"):
                        art_title += " —— " + art["title"]
                    add_para(doc, art_title,
                             font_cn="宋体", font_size=11, bold=True,
                             space_before=6, space_after=2)

                    # 条文原文
                    original = art.get("original_text", "")
                    if original:
                        add_quote_para(doc, "【条文原文】\n" + original)

                    # 要点解读
                    interps = art.get("interpretation", [])
                    if interps:
                        add_para(doc, "【要点解读】",
                                 font_cn="宋体", font_size=11, bold=True,
                                 color=COLOR_PRIMARY, space_before=2, space_after=2)
                        for pt in interps:
                            add_para(doc, "• " + pt,
                                     font_cn="宋体", font_size=10.5,
                                     first_indent=0.5, space_after=2)

                # 分隔线
                add_horizontal_line(doc)
                seq += 1

    # ── B. 司法政策文件 ───────────────────────────────────────────────
    if judicial_policy:
        add_para(doc, "B. 司法政策文件",
                 font_cn="黑体", font_size=14, bold=True,
                 color=COLOR_PRIMARY, space_before=12, space_after=4)
        add_alert_box(doc, "以下为司法政策参考，不得在裁判文书中直接引用", "warning")

        for idx, src in enumerate(judicial_policy, 1):
            add_para(doc, str(idx) + ". 《" + src.get("name", "") + "》",
                     font_cn="黑体", font_size=12, bold=True,
                     space_before=8, space_after=4)

            info_rows = []
            if src.get("doc_number"):
                info_rows.append(("文号", src["doc_number"]))
            if src.get("publish_date"):
                info_rows.append(("发布日期", src["publish_date"]))
            if src.get("source_url"):
                info_rows.append(("来源链接", src["source_url"]))
            if info_rows:
                make_info_table(doc, info_rows)

            for art in src.get("articles", []):
                art_title = art.get("number", "")
                if art.get("title"):
                    art_title += "（" + art["title"] + "）"
                add_para(doc, art_title,
                         font_cn="宋体", font_size=11, bold=True,
                         space_before=6, space_after=2)
                if art.get("original_text"):
                    add_quote_para(doc, art["original_text"])
                for pt in art.get("interpretation", []):
                    add_para(doc, "• " + pt, font_cn="宋体", font_size=10.5,
                             first_indent=0.5, space_after=2)

            add_horizontal_line(doc)

    # ── C. 官方权威解读 ───────────────────────────────────────────────
    if official_interps:
        add_para(doc, "C. 官方权威解读",
                 font_cn="黑体", font_size=14, bold=True,
                 color=COLOR_PRIMARY, space_before=12, space_after=8)

        for idx, interp in enumerate(official_interps, 1):
            add_para(doc, str(idx) + ". 《" + interp.get("name", "") + "》",
                     font_cn="黑体", font_size=12, bold=True,
                     space_before=8, space_after=4)

            info_rows = []
            if interp.get("author"):
                info_rows.append(("编著单位", interp["author"]))
            if interp.get("publish_date"):
                info_rows.append(("出版时间", interp["publish_date"]))
            if interp.get("target_article"):
                info_rows.append(("针对条文", interp["target_article"]))
            if interp.get("source"):
                info_rows.append(("来源", interp["source"]))
            if info_rows:
                make_info_table(doc, info_rows)

            if interp.get("summary"):
                add_para(doc, "【解读摘要】",
                         font_cn="宋体", font_size=11, bold=True,
                         color=COLOR_PRIMARY, space_before=4, space_after=2)
                add_quote_para(doc, interp["summary"])

            add_horizontal_line(doc)

    # ── D. 新旧法对比 ────────────────────────────────────────────────
    comparison_items = law_comparison.get("items", [])
    if comparison_items:
        add_para(doc, "D. 新旧法对比",
                 font_cn="黑体", font_size=14, bold=True,
                 color=COLOR_PRIMARY, space_before=12, space_after=8)

        headers = ["比较主题", "旧法规定", "新法规定", "影响说明"]
        table = doc.add_table(rows=1 + len(comparison_items), cols=4)
        table.style = 'Table Grid'

        for j, h in enumerate(headers):
            cell = table.rows[0].cells[j]
            cell.text = h
            set_cell_bg(cell, COLOR_TABLE_HEAD)
            if cell.paragraphs[0].runs:
                set_font(cell.paragraphs[0].runs[0], name_cn="黑体", size=10.5,
                         bold=True, color="FFFFFF")
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

        for i, item in enumerate(comparison_items):
            row = table.rows[i + 1]
            row.cells[0].text = item.get("topic", "")
            row.cells[1].text = item.get("old_law", "")
            row.cells[2].text = item.get("new_law", "")
            row.cells[3].text = item.get("impact", "")
            if i % 2 == 1:
                for j in range(4):
                    set_cell_bg(row.cells[j], COLOR_ROW_ALT)
            for j in range(4):
                if row.cells[j].paragraphs[0].runs:
                    set_font(row.cells[j].paragraphs[0].runs[0], size=10)

        doc.add_paragraph()

    # ── E. 实务要点 ───────────────────────────────────────────────────
    has_practical = any(practical.get(k) for k in
                        ["criteria", "burden_of_proof", "procedure", "disputes"])
    if has_practical:
        add_para(doc, "E. 实务要点",
                 font_cn="黑体", font_size=14, bold=True,
                 color=COLOR_PRIMARY, space_before=12, space_after=8)

        section_map = [
            ("criteria", "认定标准"),
            ("burden_of_proof", "举证责任"),
            ("procedure", "程序路径"),
            ("disputes", "争议问题"),
        ]
        for key, label in section_map:
            items = practical.get(key, [])
            if items:
                add_para(doc, "▪ " + label,
                         font_cn="黑体", font_size=12, bold=True,
                         space_before=6, space_after=4)
                for pt in items:
                    add_para(doc, "• " + pt, font_cn="宋体", font_size=10.5,
                             first_indent=0.5, space_after=2)

    # ── F. 适用指引 ───────────────────────────────────────────────────
    has_guide = any(guide.get(k) for k in
                    ["for_creditor", "for_company", "for_shareholder"])
    if has_guide:
        add_para(doc, "F. 适用指引",
                 font_cn="黑体", font_size=14, bold=True,
                 color=COLOR_PRIMARY, space_before=12, space_after=8)

        guide_map = [
            ("for_creditor", "对债权人/权利人的建议"),
            ("for_company", "对公司/义务人的建议"),
            ("for_shareholder", "对股东/相关方的建议"),
        ]
        for key, label in guide_map:
            items = guide.get(key, [])
            if items:
                add_para(doc, "▪ " + label,
                         font_cn="黑体", font_size=12, bold=True,
                         space_before=6, space_after=4)
                for pt in items:
                    add_para(doc, "• " + pt, font_cn="宋体", font_size=10.5,
                             first_indent=0.5, space_after=2)

    # ── G. 引用法规清单 ──────────────────────────────────────────────
    if ref_list:
        add_para(doc, "G. 引用法规清单",
                 font_cn="黑体", font_size=14, bold=True,
                 color=COLOR_PRIMARY, space_before=12, space_after=8)

        headers = ["序号", "法规名称", "文号", "施行日期", "效力状态"]
        table = doc.add_table(rows=1 + len(ref_list), cols=5)
        table.style = 'Table Grid'

        for j, h in enumerate(headers):
            cell = table.rows[0].cells[j]
            cell.text = h
            set_cell_bg(cell, COLOR_TABLE_HEAD)
            if cell.paragraphs[0].runs:
                set_font(cell.paragraphs[0].runs[0], name_cn="黑体", size=10,
                         bold=True, color="FFFFFF")
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

        for i, ref in enumerate(ref_list):
            row = table.rows[i + 1]
            row.cells[0].text = str(i + 1)
            row.cells[1].text = ref.get("name", "")
            row.cells[2].text = ref.get("doc_number", "")
            row.cells[3].text = ref.get("effective_date", "")
            row.cells[4].text = ref.get("status", "")
            if i % 2 == 1:
                for j in range(5):
                    set_cell_bg(row.cells[j], COLOR_ROW_ALT)
            for j in range(5):
                if row.cells[j].paragraphs[0].runs:
                    set_font(row.cells[j].paragraphs[0].runs[0], size=10)
            row.cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

        doc.add_paragraph()

    # ── 适用优先级说明 ────────────────────────────────────────────────
    add_alert_box(doc, "适用优先级：法律 > 行政法规 > 司法解释 > 部门规章。"
                  "司法政策文件（会议纪要等）不是正式法源，仅供裁判说理参考。", "info")

    # ── 免责声明 ──────────────────────────────────────────────────────
    default_disclaimer = ("本报告仅供法律专业人士参考，不构成正式法律意见。"
                          "报告中引用的法律法规文本已尽力核实，但法律法规持续更新，"
                          "使用时请结合最新法律法规进行核实。本报告不对任何"
                          "基于其内容作出的决策或行为承担法律责任。")
    disc_text = disclaimer if disclaimer else default_disclaimer
    add_alert_box(doc, disc_text, "danger")

    # ── 保存 ──────────────────────────────────────────────────────────
    doc.save(output_path)
    return output_path


# ═══════════════════════════════════════════════════════════════════════
# HTML 报告生成
# ═══════════════════════════════════════════════════════════════════════

HTML_TEMPLATE_HEAD = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{title}</title>
<style>
* {{ margin: 0; padding: 0; box-sizing: border-box; }}
body {{ font-family: "宋体", "SimSun", "Noto Serif CJK SC", serif;
        font-size: 14px; line-height: 1.8; color: #333;
        background: #f5f5f5; padding: 20px; }}
.container {{ max-width: 900px; margin: 0 auto; background: #fff;
              padding: 40px 50px; box-shadow: 0 2px 10px rgba(0,0,0,0.08); }}
h1 {{ font-family: "黑体", "SimHei", sans-serif; font-size: 24px;
      text-align: center; margin-bottom: 24px; }}
h2 {{ font-family: "黑体", "SimHei", sans-serif; font-size: 18px;
      color: #2C5AA0; margin: 24px 0 12px; padding-bottom: 6px;
      border-bottom: 2px solid #2C5AA0; }}
h3 {{ font-family: "黑体", "SimHei", sans-serif; font-size: 15px;
      margin: 16px 0 8px; }}
h4 {{ font-family: "宋体", "SimSun", serif; font-size: 14px;
      font-weight: bold; margin: 12px 0 4px; }}
.meta-table {{ width: 100%; border-collapse: collapse; margin-bottom: 20px; }}
.meta-table th {{ background: #2C5AA0; color: #fff; padding: 8px 12px;
                  text-align: left; font-family: "黑体", "SimHei", sans-serif;
                  font-size: 14px; width: 120px; }}
.meta-table td {{ padding: 8px 12px; border: 1px solid #ddd; font-size: 14px; }}
table.data-table {{ width: 100%; border-collapse: collapse; margin: 12px 0 20px; }}
table.data-table th {{ background: #2C5AA0; color: #fff; padding: 8px 12px;
                       text-align: center; font-family: "黑体", "SimHei", sans-serif;
                       font-size: 13px; border: 1px solid #bbb; }}
table.data-table td {{ padding: 8px 12px; border: 1px solid #ddd; font-size: 13px; }}
table.data-table tr:nth-child(even) {{ background: #F8F9FA; }}
.quote {{ font-family: "楷体", "KaiTi", serif; font-size: 15px;
          padding: 10px 16px; margin: 6px 0 10px 16px;
          border-left: 3px solid #2C5AA0; background: #f9f9f9; }}
.interp-title {{ font-weight: bold; color: #2C5AA0; margin-top: 8px; }}
.alert {{ padding: 12px 16px; margin: 12px 0; border-radius: 4px; }}
.alert-warning {{ background: #FFF3CD; border-left: 4px solid #FFC107; }}
.alert-info {{ background: #D4EDDA; border-left: 4px solid #28A745; }}
.alert-danger {{ background: #F8D7DA; border-left: 4px solid #DC3545; color: #721C24; }}
.alert-title {{ font-weight: bold; font-family: "黑体", "SimHei", sans-serif; }}
.separator {{ border: none; border-top: 1px solid #ddd; margin: 16px 0; }}
ul {{ margin: 4px 0 8px 24px; }}
li {{ margin-bottom: 4px; }}
.category-label {{ font-family: "黑体", "SimHei", sans-serif; font-size: 15px;
                   font-weight: bold; margin: 12px 0 6px; }}
a {{ color: #2C5AA0; text-decoration: none; }}
a:hover {{ text-decoration: underline; }}
@media print {{
  body {{ background: #fff; padding: 0; }}
  .container {{ box-shadow: none; padding: 20px; }}
  .alert {{ -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
}}
@media (max-width: 640px) {{
  .container {{ padding: 16px; }}
  h1 {{ font-size: 20px; }}
  h2 {{ font-size: 16px; }}
}}
</style>
</head>
<body>
<div class="container">
"""

HTML_TEMPLATE_FOOT = """
</div>
</body>
</html>"""


def esc(text):
    return html_mod.escape(str(text)) if text else ""


def generate_html(data, output_path):
    title = data.get("title", "法律规范检索报告")
    meta = data.get("meta", {})
    formal_sources = data.get("formal_sources", [])
    judicial_policy = data.get("judicial_policy", [])
    official_interps = data.get("official_interpretations", [])
    law_comparison = data.get("law_comparison", {})
    practical = data.get("practical_points", {})
    guide = data.get("application_guide", {})
    ref_list = data.get("reference_list", [])
    alerts = data.get("alerts", [])
    disclaimer = data.get("disclaimer", "")

    parts = []
    parts.append(HTML_TEMPLATE_HEAD.format(title=esc(title)))

    # 标题
    parts.append("<h1>" + esc(title) + "</h1>\n")

    # 元信息
    if any(meta.get(k) for k in ["search_date", "search_purpose", "search_scope"]):
        parts.append('<table class="meta-table">\n')
        for key, label in [("search_date", "检索日期"),
                           ("search_purpose", "检索目的"),
                           ("search_scope", "检索范围")]:
            if meta.get(key):
                parts.append("<tr><th>" + label + "</th><td>" + esc(meta[key]) + "</td></tr>\n")
        parts.append("</table>\n")

    # 提示框
    for alert in alerts:
        atype = alert.get("type", "warning")
        parts.append('<div class="alert alert-' + atype + '">')
        parts.append('<span class="alert-title">')
        if atype == "warning":
            parts.append("⚠ 注意：")
        elif atype == "info":
            parts.append("✅ 说明：")
        else:
            parts.append("⚠ 声明：")
        parts.append("</span>" + esc(alert.get("content", "")) + "</div>\n")

    # A. 正式法源
    if formal_sources:
        parts.append('<h2>A. 正式法源</h2>\n')
        categories = {}
        for src in formal_sources:
            cat = src.get("category", "其他")
            categories.setdefault(cat, []).append(src)

        seq = 1
        for cat_name, sources in categories.items():
            parts.append('<div class="category-label">▪ ' + esc(cat_name) + '</div>\n')
            for src in sources:
                parts.append("<h3>" + str(seq) + ". 《" + esc(src.get("name", "")) + "》</h3>\n")
                parts.append('<table class="meta-table">\n')
                for key, label in [("doc_number", "文号"), ("publish_date", "公布日期"),
                                   ("effective_date", "施行日期"), ("status", "效力状态"),
                                   ("source_url", "来源链接")]:
                    val = src.get(key, "")
                    if val:
                        if key == "source_url":
                            parts.append("<tr><th>" + label + '</th><td><a href="' + esc(val)
                                         + '" target="_blank">' + esc(val) + "</a></td></tr>\n")
                        else:
                            parts.append("<tr><th>" + label + "</th><td>" + esc(val) + "</td></tr>\n")
                parts.append("</table>\n")

                for art in src.get("articles", []):
                    art_title = art.get("number", "")
                    if art.get("title"):
                        art_title += " —— " + art["title"]
                    parts.append("<h4>" + esc(art_title) + "</h4>\n")
                    if art.get("original_text"):
                        parts.append('<div class="quote">【条文原文】<br>' +
                                     esc(art["original_text"]).replace("\n", "<br>") + "</div>\n")
                    interps = art.get("interpretation", [])
                    if interps:
                        parts.append('<div class="interp-title">【要点解读】</div>\n<ul>\n')
                        for pt in interps:
                            parts.append("<li>" + esc(pt) + "</li>\n")
                        parts.append("</ul>\n")

                parts.append('<hr class="separator">\n')
                seq += 1

    # B. 司法政策文件
    if judicial_policy:
        parts.append('<h2>B. 司法政策文件</h2>\n')
        parts.append('<div class="alert alert-warning"><span class="alert-title">'
                     '⚠ 注意：</span>以下为司法政策参考，不得在裁判文书中直接引用</div>\n')
        for idx, src in enumerate(judicial_policy, 1):
            parts.append("<h3>" + str(idx) + ". 《" + esc(src.get("name", "")) + "》</h3>\n")
            parts.append('<table class="meta-table">\n')
            for key, label in [("doc_number", "文号"), ("publish_date", "发布日期"),
                               ("source_url", "来源链接")]:
                val = src.get(key, "")
                if val:
                    if key == "source_url":
                        parts.append("<tr><th>" + label + '</th><td><a href="' + esc(val)
                                     + '" target="_blank">' + esc(val) + "</a></td></tr>\n")
                    else:
                        parts.append("<tr><th>" + label + "</th><td>" + esc(val) + "</td></tr>\n")
            parts.append("</table>\n")
            for art in src.get("articles", []):
                art_title = art.get("number", "")
                if art.get("title"):
                    art_title += "（" + art["title"] + "）"
                parts.append("<h4>" + esc(art_title) + "</h4>\n")
                if art.get("original_text"):
                    parts.append('<div class="quote">' +
                                 esc(art["original_text"]).replace("\n", "<br>") + "</div>\n")
                for pt in art.get("interpretation", []):
                    parts.append("<ul><li>" + esc(pt) + "</li></ul>\n")
            parts.append('<hr class="separator">\n')

    # C. 官方权威解读
    if official_interps:
        parts.append('<h2>C. 官方权威解读</h2>\n')
        for idx, interp in enumerate(official_interps, 1):
            parts.append("<h3>" + str(idx) + ". 《" + esc(interp.get("name", "")) + "》</h3>\n")
            parts.append('<table class="meta-table">\n')
            for key, label in [("author", "编著单位"), ("publish_date", "出版时间"),
                               ("target_article", "针对条文"), ("source", "来源")]:
                if interp.get(key):
                    parts.append("<tr><th>" + label + "</th><td>" + esc(interp[key]) + "</td></tr>\n")
            parts.append("</table>\n")
            if interp.get("summary"):
                parts.append('<div class="interp-title">【解读摘要】</div>\n')
                parts.append('<div class="quote">' +
                             esc(interp["summary"]).replace("\n", "<br>") + "</div>\n")
            parts.append('<hr class="separator">\n')

    # D. 新旧法对比
    comparison_items = law_comparison.get("items", [])
    if comparison_items:
        parts.append('<h2>D. 新旧法对比</h2>\n')
        parts.append('<table class="data-table">\n')
        parts.append("<tr><th>比较主题</th><th>旧法规定</th><th>新法规定</th><th>影响说明</th></tr>\n")
        for item in comparison_items:
            parts.append("<tr><td>" + esc(item.get("topic", "")) +
                         "</td><td>" + esc(item.get("old_law", "")) +
                         "</td><td>" + esc(item.get("new_law", "")) +
                         "</td><td>" + esc(item.get("impact", "")) + "</td></tr>\n")
        parts.append("</table>\n")

    # E. 实务要点
    has_practical = any(practical.get(k) for k in
                        ["criteria", "burden_of_proof", "procedure", "disputes"])
    if has_practical:
        parts.append('<h2>E. 实务要点</h2>\n')
        for key, label in [("criteria", "认定标准"), ("burden_of_proof", "举证责任"),
                           ("procedure", "程序路径"), ("disputes", "争议问题")]:
            items = practical.get(key, [])
            if items:
                parts.append('<div class="category-label">▪ ' + label + '</div>\n<ul>\n')
                for pt in items:
                    parts.append("<li>" + esc(pt) + "</li>\n")
                parts.append("</ul>\n")

    # F. 适用指引
    has_guide = any(guide.get(k) for k in
                    ["for_creditor", "for_company", "for_shareholder"])
    if has_guide:
        parts.append('<h2>F. 适用指引</h2>\n')
        for key, label in [("for_creditor", "对债权人/权利人的建议"),
                           ("for_company", "对公司/义务人的建议"),
                           ("for_shareholder", "对股东/相关方的建议")]:
            items = guide.get(key, [])
            if items:
                parts.append('<div class="category-label">▪ ' + label + '</div>\n<ul>\n')
                for pt in items:
                    parts.append("<li>" + esc(pt) + "</li>\n")
                parts.append("</ul>\n")

    # G. 引用法规清单
    if ref_list:
        parts.append('<h2>G. 引用法规清单</h2>\n')
        parts.append('<table class="data-table">\n')
        parts.append("<tr><th>序号</th><th>法规名称</th><th>文号</th>"
                     "<th>施行日期</th><th>效力状态</th></tr>\n")
        for i, ref in enumerate(ref_list, 1):
            parts.append("<tr><td>" + str(i) +
                         "</td><td>" + esc(ref.get("name", "")) +
                         "</td><td>" + esc(ref.get("doc_number", "")) +
                         "</td><td>" + esc(ref.get("effective_date", "")) +
                         "</td><td>" + esc(ref.get("status", "")) + "</td></tr>\n")
        parts.append("</table>\n")

    # 适用优先级
    parts.append('<div class="alert alert-info"><span class="alert-title">'
                 '✅ 说明：</span>适用优先级：法律 &gt; 行政法规 &gt; 司法解释 &gt; 部门规章。'
                 '司法政策文件（会议纪要等）不是正式法源，仅供裁判说理参考。</div>\n')

    # 免责声明
    default_disc = ("本报告仅供法律专业人士参考，不构成正式法律意见。"
                    "报告中引用的法律法规文本已尽力核实，但法律法规持续更新，"
                    "使用时请结合最新法律法规进行核实。本报告不对任何"
                    "基于其内容作出的决策或行为承担法律责任。")
    disc = disclaimer if disclaimer else default_disc
    parts.append('<div class="alert alert-danger"><span class="alert-title">'
                 '⚠ 免责声明：</span>' + esc(disc) + '</div>\n')

    parts.append(HTML_TEMPLATE_FOOT)

    with open(output_path, "w", encoding="utf-8") as f:
        f.write("".join(parts))

    return output_path


# ═══════════════════════════════════════════════════════════════════════
# 主入口
# ═══════════════════════════════════════════════════════════════════════

def main():
    if len(sys.argv) >= 2 and sys.argv[1] == "--stdin":
        if len(sys.argv) < 3:
            print("用法: python generate_report.py --stdin <输出路径.docx>", file=sys.stderr)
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
        print("用法: python generate_report.py <JSON路径> <输出路径.docx>", file=sys.stderr)
        print("      python generate_report.py --stdin <输出路径.docx>", file=sys.stderr)
        print("", file=sys.stderr)
        print("输出路径为 .docx 文件路径，HTML 版自动生成同名 .html 文件。", file=sys.stderr)
        sys.exit(1)

    # JSON 特殊字符预处理
    # 中文引号 “” ‘’ 在 JSON 字符串内会与 JSON 双引号冲突，统一替换为不会冲突的字符
    text = text.replace('\u201c', '\u300c').replace('\u201d', '\u300d')  # “” → 「」
    text = text.replace('\u2018', '\u300e').replace('\u2019', '\u300f')  # ‘’ → 『』
    try:
        data = json.loads(text)
    except json.JSONDecodeError as e:
        print(f"JSON 解析错误: {e}", file=sys.stderr)
        print("提示: 请检查 JSON 中是否包含未转义的引号字符", file=sys.stderr)
        print("      建议使用书名号《》或直角引号「」替代中文双引号", file=sys.stderr)
        sys.exit(1)

    # 确保输出路径以 .docx 结尾
    if not output_path.lower().endswith(".docx"):
        output_path = output_path + ".docx"

    # 生成 Word 版
    generate_word(data, output_path)

    # 生成 HTML 版（同目录同名 .html）
    html_path = output_path.rsplit(".", 1)[0] + ".html"
    generate_html(data, html_path)

    title = data.get("title", "法律规范检索报告")
    formal_count = len(data.get("formal_sources", []))
    judicial_count = len(data.get("judicial_policy", []))
    interp_count = len(data.get("official_interpretations", []))
    ref_count = len(data.get("reference_list", []))

    print("已生成 Word 版：" + output_path)
    print("已生成 HTML 版：" + html_path)
    print("报告标题：" + title)
    print("正式法源：" + str(formal_count) + " 部")
    print("司法政策文件：" + str(judicial_count) + " 部")
    print("官方解读：" + str(interp_count) + " 篇")
    print("引用法规清单：" + str(ref_count) + " 项")


if __name__ == "__main__":
    main()
