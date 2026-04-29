# -*- coding: utf-8 -*-
# © 2026 上海法义经纬信息技术有限公司 版权所有。
"""
生成合同台账 Excel 文档。
用法:
  python create_ledger.py <JSON路径> <输出路径>
  python create_ledger.py --stdin <输出路径>     # 从 stdin 读取 JSON
依赖: pip install openpyxl
"""
import sys
sys.stdout.reconfigure(encoding='utf-8')
import json
from pathlib import Path

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    print("错误: 需要安装 openpyxl (pip install openpyxl)", file=sys.stderr)
    sys.exit(1)


# ── 列配置 ────────────────────────────────────────────────────────────
COLUMNS = [
    {"key": "index",            "header": "序号",     "width": 6},
    {"key": "name",             "header": "合同名称",  "width": 25},
    {"key": "number",           "header": "合同编号",  "width": 16},
    {"key": "type",             "header": "合同类型",  "width": 12},
    {"key": "party_a",          "header": "甲方",     "width": 22},
    {"key": "party_b",          "header": "乙方",     "width": 22},
    {"key": "sign_date",        "header": "签约日期",  "width": 14},
    {"key": "amount",           "header": "合同金额",  "width": 18},
    {"key": "term",             "header": "合同期限",  "width": 20},
    {"key": "expiry_date",      "header": "到期日",    "width": 14},
    {"key": "payment",          "header": "付款方式",  "width": 22},
    {"key": "jurisdiction",     "header": "管辖条款",  "width": 18},
    {"key": "penalty",          "header": "违约金",    "width": 18},
    {"key": "confidentiality",  "header": "保密期限",  "width": 14},
    {"key": "notes",            "header": "备注",     "width": 25},
]


# ── 样式定义 ──────────────────────────────────────────────────────────

# 中文字体名称。Windows 默认有"微软雅黑"，Mac/Linux 可改为 "SimSun" 或 "Arial Unicode MS"
FONT_CN = "微软雅黑"

HEADER_FONT = Font(name=FONT_CN, size=10, bold=True, color="FFFFFF")
HEADER_FILL = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)

DATA_FONT = Font(name=FONT_CN, size=10)
DATA_ALIGN = Alignment(horizontal="left", vertical="center", wrap_text=True)
CENTER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)

TITLE_FONT = Font(name=FONT_CN, size=14, bold=True)
SUBTITLE_FONT = Font(name=FONT_CN, size=10, color="666666")

THIN_BORDER = Border(
    left=Side(style="thin", color="B4B4B4"),
    right=Side(style="thin", color="B4B4B4"),
    top=Side(style="thin", color="B4B4B4"),
    bottom=Side(style="thin", color="B4B4B4"),
)

ALT_FILL = PatternFill(start_color="F2F7FB", end_color="F2F7FB", fill_type="solid")
MISSING_FONT = Font(name=FONT_CN, size=10, color="999999", italic=True)


# ── 主生成函数 ────────────────────────────────────────────────────────

def generate(data, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "合同台账"

    title = data.get("title", "合同台账")
    generated_date = data.get("generated_date", "")
    contracts = data.get("contracts", [])
    summary = data.get("summary", {})

    num_cols = len(COLUMNS)

    # ── 标题行 ───────────────────────────────────────────────────────
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
    title_cell = ws.cell(row=1, column=1, value=title)
    title_cell.font = TITLE_FONT
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 35

    # 生成日期
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=num_cols)
    subtitle = "生成日期：" + generated_date if generated_date else ""
    total = summary.get("total_contracts", len(contracts))
    subtitle += "    合同总数：" + str(total) + " 份"
    total_amount = summary.get("total_amount", "")
    if total_amount:
        subtitle += "    合计金额：" + total_amount
    date_cell = ws.cell(row=2, column=1, value=subtitle)
    date_cell.font = SUBTITLE_FONT
    date_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 22

    # ── 表头 ─────────────────────────────────────────────────────────
    header_row = 4
    for j, col in enumerate(COLUMNS, 1):
        cell = ws.cell(row=header_row, column=j, value=col["header"])
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = HEADER_ALIGN
        cell.border = THIN_BORDER
        ws.column_dimensions[get_column_letter(j)].width = col["width"]

    ws.row_dimensions[header_row].height = 28

    # ── 数据行 ───────────────────────────────────────────────────────
    for i, contract in enumerate(contracts):
        row = header_row + 1 + i
        is_alt = i % 2 == 1

        for j, col in enumerate(COLUMNS, 1):
            key = col["key"]
            value = contract.get(key, "")
            if value is None:
                value = ""

            cell = ws.cell(row=row, column=j, value=str(value))
            cell.border = THIN_BORDER

            # 缺失字段用灰色斜体
            if value in ("未约定", "未找到", "—", ""):
                cell.font = MISSING_FONT
                if not value:
                    cell.value = "—"
            else:
                cell.font = DATA_FONT

            # 序号列居中
            if key == "index":
                cell.alignment = CENTER_ALIGN
            else:
                cell.alignment = DATA_ALIGN

            # 隔行变色
            if is_alt:
                cell.fill = ALT_FILL

        ws.row_dimensions[row].height = 28

    # ── 汇总行 ───────────────────────────────────────────────────────
    if contracts:
        summary_row = header_row + 1 + len(contracts) + 1

        # 最近到期提醒
        nearest = summary.get("nearest_expiry", "")
        if nearest:
            ws.merge_cells(start_row=summary_row, start_column=1,
                           end_row=summary_row, end_column=num_cols)
            remind_cell = ws.cell(row=summary_row, column=1,
                                  value="提醒：最近到期合同 — " + nearest)
            remind_cell.font = Font(name=FONT_CN, size=10, color="C00000", bold=True)
            remind_cell.alignment = Alignment(horizontal="left", vertical="center")

    # ── 冻结窗格 ─────────────────────────────────────────────────────
    ws.freeze_panes = "A5"

    # ── 自动筛选 ─────────────────────────────────────────────────────
    last_col = get_column_letter(num_cols)
    last_row = header_row + len(contracts)
    ws.auto_filter.ref = "A" + str(header_row) + ":" + last_col + str(last_row)

    # ── 保存 ─────────────────────────────────────────────────────────
    wb.save(output_path)

    print("已生成：" + output_path)
    print("合同数量：" + str(len(contracts)) + " 份")
    if total_amount:
        print("合计金额：" + total_amount)
    nearest = summary.get("nearest_expiry", "")
    if nearest:
        print("最近到期：" + nearest)


def main():
    if len(sys.argv) >= 2 and sys.argv[1] == "--stdin":
        if len(sys.argv) < 3:
            print("用法: python create_ledger.py --stdin <输出路径>", file=sys.stderr)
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
        print("用法: python create_ledger.py <JSON路径> <输出路径>", file=sys.stderr)
        print("      python create_ledger.py --stdin <输出路径>", file=sys.stderr)
        sys.exit(1)

    text = text.replace('\u201c', '\u2018').replace('\u201d', '\u2019')
    data = json.loads(text)
    generate(data, output_path)


if __name__ == "__main__":
    main()

