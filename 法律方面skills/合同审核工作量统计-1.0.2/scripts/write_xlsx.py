# © 2026 上海法义经纬信息技术有限公司 版权所有。
"""读取 JSON 数据，写入/更新 xlsx 报表。

用法:
  python write_xlsx.py <xlsx路径> <json文件路径>
  echo '<json>' | python write_xlsx.py <xlsx路径>

JSON 数组，每个元素包含 date, filename, contract_type, pages
输出: 更新 xlsx 文件（明细 + 汇总 sheet），并更新 tracker。
"""

import sys
sys.stdout.reconfigure(encoding='utf-8')
import json
from pathlib import Path
from collections import defaultdict

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
except ImportError:
    print("错误: 需要安装 openpyxl (pip install openpyxl)", file=sys.stderr)
    sys.exit(1)

# 中文字体名称。Windows 默认有"微软雅黑"，Mac/Linux 可改为 "SimSun" 或 "Arial Unicode MS"
FONT_CN = "微软雅黑"

HEADER_FONT_WHITE = Font(name=FONT_CN, bold=True, size=11, color="FFFFFF")
HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
CELL_FONT = Font(name=FONT_CN, size=10)
THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)


def style_header(ws, row, col_count):
    for col in range(1, col_count + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = HEADER_FONT_WHITE
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")
        cell.border = THIN_BORDER


def style_row(ws, row, col_count):
    for col in range(1, col_count + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = CELL_FONT
        cell.border = THIN_BORDER


def write_xlsx(xlsx_path: Path, new_records: list, tracker_dir: Path):
    # Load existing data if xlsx exists
    existing = []
    if xlsx_path.exists():
        wb = load_workbook(str(xlsx_path))
        if "合同明细" in wb.sheetnames:
            ws = wb["合同明细"]
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[0] is not None:
                    existing.append({
                        "date": str(row[0]),
                        "filename": str(row[1]),
                        "contract_type": str(row[2]),
                        "pages": int(row[3]),
                    })
        wb.close()

    # Merge: existing + new (dedup by date+filename)
    seen = {(r["date"], r["filename"]) for r in existing}
    all_records = list(existing)
    for r in new_records:
        key = (r["date"], r["filename"])
        if key not in seen:
            all_records.append(r)
            seen.add(key)

    # Sort by date desc, then filename
    all_records.sort(key=lambda r: (r["date"], r["filename"]), reverse=True)

    # Create workbook
    wb = Workbook()

    # Sheet 1: 合同明细
    ws1 = wb.active
    ws1.title = "合同明细"
    headers1 = ["日期", "文件名", "合同类型", "页数"]
    ws1.append(headers1)
    style_header(ws1, 1, len(headers1))

    for i, r in enumerate(all_records, start=2):
        ws1.append([r["date"], r["filename"], r.get("contract_type", "未分类"), r["pages"]])
        style_row(ws1, i, len(headers1))

    ws1.column_dimensions["A"].width = 14
    ws1.column_dimensions["B"].width = 40
    ws1.column_dimensions["C"].width = 16
    ws1.column_dimensions["D"].width = 8

    # Sheet 2: 汇总统计
    ws2 = wb.create_sheet("汇总统计")

    # 按日期汇总
    date_stats = defaultdict(lambda: {"count": 0, "pages": 0})
    for r in all_records:
        date_stats[r["date"]]["count"] += 1
        date_stats[r["date"]]["pages"] += r["pages"]

    ws2.append(["按日期汇总"])
    ws2.cell(row=1, column=1).font = Font(name=FONT_CN, bold=True, size=12)

    headers_date = ["日期", "合同数量", "总页数"]
    ws2.append(headers_date)
    style_header(ws2, 2, len(headers_date))

    row_num = 3
    for date in sorted(date_stats.keys(), reverse=True):
        s = date_stats[date]
        ws2.append([date, s["count"], s["pages"]])
        style_row(ws2, row_num, len(headers_date))
        row_num += 1

    # 空行
    ws2.append([])
    row_num += 1

    # 按类型汇总
    type_stats = defaultdict(lambda: {"count": 0, "pages": 0})
    for r in all_records:
        type_stats[r.get("contract_type", "未分类")]["count"] += 1
        type_stats[r.get("contract_type", "未分类")]["pages"] += r["pages"]

    ws2.append(["按类型汇总"])
    ws2.cell(row=row_num, column=1).font = Font(name=FONT_CN, bold=True, size=12)
    row_num += 1

    headers_type = ["合同类型", "合同数量", "总页数"]
    ws2.append(headers_type)
    style_header(ws2, row_num, len(headers_type))
    row_num += 1

    for ctype in sorted(type_stats.keys()):
        s = type_stats[ctype]
        ws2.append([ctype, s["count"], s["pages"]])
        style_row(ws2, row_num, len(headers_type))
        row_num += 1

    # 总计行
    total_count = sum(s["count"] for s in type_stats.values())
    total_pages = sum(s["pages"] for s in type_stats.values())
    ws2.append(["合计", total_count, total_pages])
    style_row(ws2, row_num, len(headers_type))
    ws2.cell(row=row_num, column=1).font = Font(name=FONT_CN, bold=True, size=10)

    ws2.column_dimensions["A"].width = 16
    ws2.column_dimensions["B"].width = 12
    ws2.column_dimensions["C"].width = 10

    wb.save(str(xlsx_path))

    # Update tracker
    update_tracker(tracker_dir, new_records)

    return len(new_records), len(all_records)


def update_tracker(tracker_dir: Path, new_records: list):
    tracker_path = tracker_dir / ".contract_tracker.json"
    tracker = {}
    if tracker_path.exists():
        with open(tracker_path, "r", encoding="utf-8") as f:
            tracker = json.load(f)

    for r in new_records:
        rel = f"{r['date']}/{r['filename']}"
        filepath = tracker_dir / rel
        if filepath.exists():
            stat = filepath.stat()
            tracker[rel] = {
                "mtime": stat.st_mtime,
                "size": stat.st_size,
            }

    with open(tracker_path, "w", encoding="utf-8") as f:
        json.dump(tracker, f, ensure_ascii=False, indent=2)


def main():
    if len(sys.argv) < 2:
        print("用法: python write_xlsx.py <xlsx路径> [json文件路径]", file=sys.stderr)
        sys.exit(1)

    xlsx_path = Path(sys.argv[1])
    tracker_dir = xlsx_path.parent  # 合同根文件夹

    # 支持从文件或 stdin 读取 JSON
    if len(sys.argv) >= 3:
        json_path = Path(sys.argv[2])
        with open(json_path, "r", encoding="utf-8") as f:
            data = json.load(f)
    else:
        data = json.loads(sys.stdin.read())
    if not data:
        print("没有新数据需要写入。", file=sys.stderr)
        sys.exit(0)

    new_count, total_count = write_xlsx(xlsx_path, data, tracker_dir)
    print(json.dumps({
        "new_count": new_count,
        "total_count": total_count,
        "xlsx_path": str(xlsx_path),
    }, ensure_ascii=False))


if __name__ == "__main__":
    main()
