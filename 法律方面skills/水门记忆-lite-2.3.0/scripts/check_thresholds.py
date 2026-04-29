#!/usr/bin/env python3
"""
Water Squad Memory - 自动阈值检查和维护脚本
v2.3 阈值驱动蒸馏机制的实现

功能：
1. 检查 shared-context.md 条目数（>50条触发归档）
2. 检查 MEMORY.md 大小（>2000行或>100KB触发蒸馏）
3. 检查 daily logs 大小（>50KB触发切换）
4. 自动备份、归档、清理

用法：
    python3 check_memory_thresholds.py [--dry-run]

选项：
    --dry-run    只检查不执行，预览将要进行的操作
"""

import os
import sys
import re
import shutil
from pathlib import Path
from datetime import datetime

WORKSPACE = Path(os.environ.get('OPENCLAW_WORKSPACE', os.getcwd()))
MEMORY_DIR = WORKSPACE / 'memory'
CONV_DIR = MEMORY_DIR / 'conversations'

# 阈值配置
THRESHOLDS = {
    'shared_context_entries': 50,      # shared-context.md 条目数
    'memory_md_lines': 2000,            # MEMORY.md 行数
    'memory_md_size_kb': 100,           # MEMORY.md 大小(KB)
    'daily_log_size_kb': 50,            # 单日志文件大小(KB)
    'daily_log_lines': 500,             # 单日志文件行数
}

def get_file_stats(filepath: Path):
    """获取文件统计信息"""
    if not filepath.exists():
        return None
    
    with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
        content = f.read()
    
    return {
        'lines': content.count('\n') + 1,
        'size_bytes': filepath.stat().st_size,
        'size_kb': filepath.stat().st_size / 1024,
    }

def count_entries_in_shared_context(filepath: Path) -> int:
    """计算 shared-context.md 中的条目数（以 ### 开头的条目）"""
    if not filepath.exists():
        return 0
    
    with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
        content = f.read()
    
    # 匹配 ### 开头的条目
    entries = re.findall(r'^### ', content, re.MULTILINE)
    return len(entries)

def backup_file(filepath: Path) -> Path:
    """创建备份文件"""
    timestamp = datetime.now().strftime('%Y%m%d-%H%M%S')
    backup_path = filepath.with_suffix(f'{filepath.suffix}.bak.{timestamp}')
    shutil.copy2(filepath, backup_path)
    return backup_path

def archive_shared_context(filepath: Path, keep_entries: int = 50, dry_run: bool = False):
    """归档 shared-context.md 旧条目"""
    if not filepath.exists():
        return None
    
    with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
        lines = f.readlines()
    
    # 找到所有条目起始行
    entry_indices = []
    for i, line in enumerate(lines):
        if re.match(r'^### ', line):
            entry_indices.append(i)
    
    if len(entry_indices) <= keep_entries:
        return None  # 不需要归档
    
    # 保留最新的 keep_entries 条
    keep_from_line = entry_indices[-keep_entries] if len(entry_indices) >= keep_entries else 0
    
    # 分离保留和归档部分
    keep_lines = lines[:keep_from_line]
    archive_lines = lines[keep_from_line:]
    
    # 归档文件
    archive_file = filepath.parent / 'shared-context-history.md'
    
    if dry_run:
        print(f"[DRY-RUN] 将归档 {len(entry_indices) - keep_entries} 条旧条目到 {archive_file}")
        return True
    
    # 备份原文件
    backup_file(filepath)
    
    # 写入归档文件
    with open(archive_file, 'a', encoding='utf-8') as f:
        if archive_file.exists() and archive_file.stat().st_size > 0:
            f.write('\n\n---\n\n')
        f.write(f'# 归档记录 - {datetime.now().strftime("%Y-%m-%d %H:%M")}\n\n')
        f.writelines(archive_lines)
    
    # 写入保留内容
    with open(filepath, 'w', encoding='utf-8') as f:
        f.writelines(keep_lines)
    
    print(f"✅ 已归档 {len(entry_indices) - keep_entries} 条旧条目到 {archive_file}")
    print(f"✅ 保留 {keep_entries} 条最新条目在 {filepath}")
    return True

def distill_memory_md(filepath: Path, dry_run: bool = False):
    """蒸馏 MEMORY.md - 删除过期待办、合并重复规则"""
    if not filepath.exists():
        return None
    
    stats = get_file_stats(filepath)
    if not stats:
        return None
    
    if stats['lines'] <= THRESHOLDS['memory_md_lines'] and stats['size_kb'] <= THRESHOLDS['memory_md_size_kb']:
        return None  # 不需要蒸馏
    
    with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
        content = f.read()
    
    if dry_run:
        print(f"[DRY-RUN] MEMORY.md 需要蒸馏：{stats['lines']} 行, {stats['size_kb']:.1f} KB")
        print("[DRY-RUN] 建议：删除过期待办、合并重复规则、提炼核心信息")
        return True
    
    # 备份
    backup_file(filepath)
    
    # 创建归档
    archive_file = filepath.parent / 'MEMORY-history.md'
    with open(archive_file, 'a', encoding='utf-8') as f:
        f.write(f'\n\n# 蒸馏归档 - {datetime.now().strftime("%Y-%m-%d %H:%M")}\n\n')
        f.write(content)
    
    # 简化提示（不自动删除，提示用户手动处理）
    print(f"⚠️  MEMORY.md 达到阈值：{stats['lines']} 行, {stats['size_kb']:.1f} KB")
    print(f"   已备份到 {archive_file}")
    print("   建议操作：")
    print("   1. 删除已过期的待办事项")
    print("   2. 合并重复的规则/偏好")
    print("   3. 提炼核心信息，移除冗余描述")
    return True

def rotate_daily_log(filepath: Path, dry_run: bool = False):
    """切换每日日志文件"""
    if not filepath.exists():
        return None
    
    stats = get_file_stats(filepath)
    if not stats:
        return None
    
    if stats['lines'] <= THRESHOLDS['daily_log_lines'] and stats['size_kb'] <= THRESHOLDS['daily_log_size_kb']:
        return None  # 不需要切换
    
    # 生成新文件名：YYYY-MM-DD+1.md, YYYY-MM-DD+2.md, ...
    base_name = filepath.stem  # YYYY-MM-DD
    counter = 1
    while True:
        new_path = filepath.with_name(f"{base_name}+{counter}.md")
        if not new_path.exists():
            break
        counter += 1
    
    if dry_run:
        print(f"[DRY-RUN] 日志文件达到阈值：{stats['lines']} 行, {stats['size_kb']:.1f} KB")
        print(f"[DRY-RUN] 将创建新日志文件：{new_path.name}")
        return True
    
    # 创建新日志文件，开头注明切换来源
    today = datetime.now().strftime('%Y-%m-%d')
    new_content = f'# {today}+{counter} 工作日志\n\n> 从 {filepath.name} 切换而来（达到阈值：{stats["lines"]} 行, {stats["size_kb"]:.1f} KB）\n\n'
    
    with open(new_path, 'w', encoding='utf-8') as f:
        f.write(new_content)
    
    print(f"✅ 已创建新日志文件：{new_path}")
    print(f"   原文件 {filepath.name} 保留（{stats['lines']} 行, {stats['size_kb']:.1f} KB）")
    return True

def main():
    dry_run = '--dry-run' in sys.argv
    
    if dry_run:
        print("🔍 DRY-RUN 模式（只检查不执行）\n")
    
    print(f"📁 检查目录：{WORKSPACE}\n")
    print("=" * 50)
    
    results = []
    
    # 1. 检查 shared-context.md
    print("\n1️⃣  检查 shared-context.md")
    shared_context_path = CONV_DIR / 'shared-context.md'
    entries = count_entries_in_shared_context(shared_context_path)
    print(f"   当前条目数：{entries} / 阈值：{THRESHOLDS['shared_context_entries']}")
    
    if entries > THRESHOLDS['shared_context_entries']:
        result = archive_shared_context(shared_context_path, dry_run=dry_run)
        results.append(('shared-context.md', result))
    else:
        print("   ✅ 正常")
    
    # 2. 检查 MEMORY.md
    print("\n2️⃣  检查 MEMORY.md")
    memory_path = WORKSPACE / 'MEMORY.md'
    stats = get_file_stats(memory_path)
    if stats:
        print(f"   行数：{stats['lines']} / 阈值：{THRESHOLDS['memory_md_lines']}")
        print(f"   大小：{stats['size_kb']:.1f} KB / 阈值：{THRESHOLDS['memory_md_size_kb']} KB")
        
        if stats['lines'] > THRESHOLDS['memory_md_lines'] or stats['size_kb'] > THRESHOLDS['memory_md_size_kb']:
            result = distill_memory_md(memory_path, dry_run=dry_run)
            results.append(('MEMORY.md', result))
        else:
            print("   ✅ 正常")
    else:
        print("   ⚠️  文件不存在")
    
    # 3. 检查 daily logs
    print("\n3️⃣  检查每日日志")
    today = datetime.now().strftime('%Y-%m-%d')
    daily_log_path = MEMORY_DIR / f'{today}.md'
    stats = get_file_stats(daily_log_path)
    if stats:
        print(f"   文件：{daily_log_path.name}")
        print(f"   行数：{stats['lines']} / 阈值：{THRESHOLDS['daily_log_lines']}")
        print(f"   大小：{stats['size_kb']:.1f} KB / 阈值：{THRESHOLDS['daily_log_size_kb']} KB")
        
        if stats['lines'] > THRESHOLDS['daily_log_lines'] or stats['size_kb'] > THRESHOLDS['daily_log_size_kb']:
            result = rotate_daily_log(daily_log_path, dry_run=dry_run)
            results.append(('daily log', result))
        else:
            print("   ✅ 正常")
    else:
        print(f"   今日日志不存在：{daily_log_path}")
    
    # 4. 检查其他日志文件
    print("\n4️⃣  检查历史日志文件")
    log_files = list(MEMORY_DIR.glob('2026-*.md')) + list(MEMORY_DIR.glob('2025-*.md'))
    large_logs = []
    for log_file in log_files:
        if '+' in log_file.name:  # 跳过已切换的日志
            continue
        stats = get_file_stats(log_file)
        if stats and (stats['size_kb'] > THRESHOLDS['daily_log_size_kb'] or stats['lines'] > THRESHOLDS['daily_log_lines']):
            large_logs.append((log_file.name, stats['lines'], stats['size_kb']))
    
    if large_logs:
        print(f"   发现 {len(large_logs)} 个需要关注的大日志文件：")
        for name, lines, size in large_logs:
            print(f"   - {name}: {lines} 行, {size:.1f} KB")
    else:
        print("   ✅ 历史日志正常")
    
    # 总结
    print("\n" + "=" * 50)
    if dry_run:
        print("\n🔍 DRY-RUN 完成，未执行任何修改")
        if any(r[1] for r in results if r[1]):
            print("\n📋 发现需要处理的项目，去掉 --dry-run 执行实际清理")
    else:
        executed = [r[0] for r in results if r[1]]
        if executed:
            print(f"\n✅ 已执行维护操作：{', '.join(executed)}")
        else:
            print("\n✅ 所有文件正常，无需维护")

if __name__ == '__main__':
    main()
