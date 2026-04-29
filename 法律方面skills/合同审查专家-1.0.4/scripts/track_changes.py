# © 2026 上海法义经纬信息技术有限公司 版权所有。
"""
在 Word 文档中执行修订（Track Changes）和批注操作。

支持三种调用方式:
  1. python track_changes.py <docx路径> <JSON文件路径>
  2. python track_changes.py <docx路径> --stdin
  3. from track_changes import execute_operations  (模块导入)

操作类型:
  - modify: 按段落编号替换整段文本 + 批注
  - modify_partial: 按段落编号，在段落内搜索片段并替换 + 批注
  - comment_only: 按段落编号添加批注（不修改文本）
  - append_comment: 在文档末尾添加批注（用于缺失条款）

操作JSON格式:
{
  "operations": [
    {
      "type": "modify",
      "paragraph_index": 5,
      "new_text": "修改后的整段文本",
      "comment": "【高风险】修改理由"
    },
    {
      "type": "modify_partial",
      "paragraph_index": 8,
      "search_text": "段落内需要修改的片段",
      "new_text": "替换后的文本",
      "comment": "【中风险】修改理由"
    },
    {
      "type": "comment_only",
      "paragraph_index": 10,
      "comment": "【低风险】风险说明"
    },
    {
      "type": "append_comment",
      "comment": "【重大遗漏】缺失条款说明及建议补充文本"
    }
  ]
}
"""
import sys
sys.stdout.reconfigure(encoding='utf-8')
import json
from pathlib import Path

try:
    import win32com.client
    import pythoncom
except ImportError:
    print("错误: 需要安装 pywin32 (pip install pywin32)", file=sys.stderr)
    sys.exit(1)


def _search_in_range(doc, start, end, search_text, match_case=True):
    """在指定范围内搜索文本，返回匹配的 Range 或 None。"""
    search_range = doc.Range(start, end)
    find = search_range.Find
    find.ClearFormatting()
    find.Text = search_text
    find.Forward = True
    find.Wrap = 0  # wdFindStop
    find.MatchCase = match_case
    find.MatchWholeWord = False
    if find.Execute():
        return search_range
    return None


def execute_operations(doc_path: str, operations: list) -> dict:
    """执行所有操作，返回统计结果。

    Args:
        doc_path: Word 文档的绝对路径
        operations: 操作列表

    Returns:
        {
            "stats": {"modify": N, "modify_partial": N, "comment_only": N, "append_comment": N, "failed": N},
            "errors": [...],
            "warnings": [...]
        }
    """
    pythoncom.CoInitialize()

    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0

    stats = {"modify": 0, "modify_partial": 0, "comment_only": 0, "append_comment": 0, "failed": 0}
    errors = []
    warnings = []

    try:
        doc = word.Documents.Open(doc_path)
        doc.TrackRevisions = True
        para_count = doc.Paragraphs.Count

        for i, op in enumerate(operations):
            op_type = op.get("type", "")
            p_idx = op.get("paragraph_index")

            try:
                # --- 段落编号校验 ---
                if op_type in ("modify", "modify_partial", "comment_only"):
                    if p_idx is None:
                        stats["failed"] += 1
                        errors.append(f"操作{i+1}[{op_type}]: 缺少 paragraph_index")
                        continue
                    if not (1 <= p_idx <= para_count):
                        stats["failed"] += 1
                        errors.append(
                            f"操作{i+1}[{op_type}]: paragraph_index={p_idx} 超出范围 [1, {para_count}]"
                        )
                        continue

                # --- modify: 替换整段文本 ---
                if op_type == "modify":
                    new_text = op.get("new_text", "")
                    comment = op.get("comment", "")

                    if not new_text:
                        stats["failed"] += 1
                        errors.append(f"操作{i+1}[modify]: new_text 为空")
                        continue

                    # 防护：new_text 含换行符会拆段，导致后续索引全部错位
                    if '\r' in new_text or '\n' in new_text:
                        stats["failed"] += 1
                        errors.append(
                            f"操作{i+1}[modify]: new_text 包含换行符，会导致段落拆分和索引错位，请拆分为多个操作"
                        )
                        continue

                    para = doc.Paragraphs(p_idx)
                    rng = para.Range
                    # 不删除段落标记符（最后一个字符是 \r 或 \x07）
                    rng.End = rng.End - 1
                    rng.Text = new_text

                    if comment:
                        # 重新获取段落 range（文本替换后 range 可能偏移）
                        new_rng = doc.Paragraphs(p_idx).Range
                        new_rng.End = new_rng.End - 1
                        doc.Comments.Add(new_rng, comment)

                    stats["modify"] += 1

                # --- modify_partial: 段落内部分替换 ---
                elif op_type == "modify_partial":
                    search_text = op.get("search_text", "")
                    new_text = op.get("new_text", "")
                    comment = op.get("comment", "")

                    if not search_text or not new_text:
                        stats["failed"] += 1
                        errors.append(f"操作{i+1}[modify_partial]: search_text 或 new_text 为空")
                        continue

                    para = doc.Paragraphs(p_idx)
                    para_start = para.Range.Start
                    para_end = para.Range.End

                    # 先尝试大小写敏感搜索，失败则降级
                    found_range = _search_in_range(doc, para_start, para_end, search_text, True)
                    case_sensitive = True
                    if found_range is None:
                        found_range = _search_in_range(doc, para_start, para_end, search_text, False)
                        case_sensitive = False

                    if found_range is None:
                        stats["failed"] += 1
                        errors.append(
                            f"操作{i+1}[modify_partial]: 在段落P{p_idx}中未找到 \"{search_text[:40]}\""
                        )
                        continue

                    if not case_sensitive:
                        warnings.append(f"操作{i+1}: 大小写不敏感匹配成功")

                    found_range.Text = new_text
                    if comment:
                        doc.Comments.Add(found_range, comment)

                    stats["modify_partial"] += 1

                # --- comment_only: 仅批注 ---
                elif op_type == "comment_only":
                    comment = op.get("comment", "")
                    if not comment:
                        stats["failed"] += 1
                        errors.append(f"操作{i+1}[comment_only]: comment 为空")
                        continue

                    para = doc.Paragraphs(p_idx)
                    rng = para.Range
                    rng.End = rng.End - 1
                    doc.Comments.Add(rng, comment)
                    stats["comment_only"] += 1

                # --- append_comment: 末尾批注 ---
                elif op_type == "append_comment":
                    comment = op.get("comment", "")
                    if not comment:
                        stats["failed"] += 1
                        errors.append(f"操作{i+1}[append_comment]: comment 为空")
                        continue

                    end_range = doc.Content
                    end_range.Collapse(0)  # wdCollapseEnd
                    doc.Comments.Add(end_range, comment)
                    stats["append_comment"] += 1

                else:
                    stats["failed"] += 1
                    errors.append(f"操作{i+1}: 未知操作类型 \"{op_type}\"")

            except Exception as e:
                stats["failed"] += 1
                errors.append(f"操作{i+1}: {str(e)}")

        doc.Save()
        doc.Close()

    except Exception as e:
        print(f"错误: {str(e)}", file=sys.stderr)
        sys.exit(1)

    finally:
        word.Quit()
        pythoncom.CoUninitialize()

    return {"stats": stats, "errors": errors, "warnings": warnings}


def _print_result(result: dict):
    """格式化输出执行结果。"""
    s = result["stats"]
    print("执行完成:")
    print(f"  整段修改:   {s['modify']}处")
    print(f"  部分修改:   {s['modify_partial']}处")
    print(f"  仅批注:     {s['comment_only']}条")
    print(f"  末尾批注:   {s['append_comment']}条")
    if s["failed"] > 0:
        print(f"  失败:       {s['failed']}项")
        for err in result["errors"]:
            print(f"    ✗ {err}")
    if result["warnings"]:
        print("  提示:")
        for w in result["warnings"]:
            print(f"    ⚠ {w}")


def main():
    if len(sys.argv) < 3:
        print("用法: python track_changes.py <docx路径> <JSON文件路径>", file=sys.stderr)
        print("      python track_changes.py <docx路径> --stdin", file=sys.stderr)
        sys.exit(1)

    doc_path = str(Path(sys.argv[1]).resolve())
    if not Path(doc_path).exists():
        print(f"错误: 文档不存在 {doc_path}", file=sys.stderr)
        sys.exit(1)

    if sys.argv[2] == "--stdin":
        text = sys.stdin.read()
    else:
        json_path = Path(sys.argv[2]).resolve()
        if not json_path.exists():
            print(f"错误: JSON文件不存在 {json_path}", file=sys.stderr)
            sys.exit(1)
        with open(json_path, "r", encoding="utf-8") as f:
            text = f.read()

    data = json.loads(text)
    operations = data.get("operations", [])
    if not operations:
        print("警告: 无操作需要执行")
        return

    result = execute_operations(doc_path, operations)
    _print_result(result)


if __name__ == "__main__":
    main()
