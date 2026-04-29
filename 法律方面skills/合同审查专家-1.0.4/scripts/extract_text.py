# © 2026 上海法义经纬信息技术有限公司 版权所有。
"""
提取 .docx 文件的全部文本内容（使用 COM 引擎，与 track_changes.py 一致）。
用法: python extract_text.py <docx文件路径>
输出: 将全文文本打印到 stdout。

每段带 [P编号] 前缀，编号与 Word COM 的 doc.Paragraphs(编号) 一一对应。
表格内段落额外标注 [T:R行C列]。
空段落跳过输出但保留编号（确保编号对齐）。
"""
import sys
sys.stdout.reconfigure(encoding='utf-8')
from pathlib import Path

try:
    import win32com.client
    import pythoncom
except ImportError:
    print("错误: 需要安装 pywin32 (pip install pywin32)", file=sys.stderr)
    sys.exit(1)

# Word 常量
WD_WITH_IN_TABLE = 12
WD_START_OF_RANGE_ROW_NUMBER = 13
WD_START_OF_RANGE_COLUMN_NUMBER = 16


def extract_text(docx_path: str) -> str:
    """提取文档全部段落文本，返回带 [P编号] 前缀的文本。"""
    pythoncom.CoInitialize()

    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0

    try:
        doc = word.Documents.Open(docx_path, ReadOnly=True)
        lines = []
        total = doc.Paragraphs.Count

        for i in range(1, total + 1):
            para = doc.Paragraphs(i)
            rng = para.Range
            text = rng.Text.rstrip('\r\x07').strip()

            if not text:
                continue

            in_table = rng.Information(WD_WITH_IN_TABLE)
            if in_table:
                row = rng.Information(WD_START_OF_RANGE_ROW_NUMBER)
                col = rng.Information(WD_START_OF_RANGE_COLUMN_NUMBER)
                lines.append(f"[P{i}][T:R{row}C{col}] {text}")
            else:
                lines.append(f"[P{i}] {text}")

        doc.Close(False)
        return '\n'.join(lines)

    except Exception as e:
        print(f"错误: {str(e)}", file=sys.stderr)
        sys.exit(1)

    finally:
        word.Quit()
        pythoncom.CoUninitialize()


def main():
    if len(sys.argv) < 2:
        print("用法: python extract_text.py <docx文件路径>", file=sys.stderr)
        sys.exit(1)

    docx_path = str(Path(sys.argv[1]).resolve())
    if not Path(docx_path).exists():
        print(f"错误: 文件不存在 {docx_path}", file=sys.stderr)
        sys.exit(1)

    print(extract_text(docx_path))


if __name__ == "__main__":
    main()
