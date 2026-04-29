#!/usr/bin/env python3
from pathlib import Path
from datetime import datetime
import shutil

WORKSPACE = Path.cwd()
SKILL_DIR = Path(__file__).resolve().parents[1]
ASSETS = SKILL_DIR / 'assets'
MEMORY_DIR = WORKSPACE / 'memory'
CONV_DIR = MEMORY_DIR / 'conversations'
TODAY = datetime.now().strftime('%Y-%m-%d')


def write_if_missing(dst: Path, src: Path):
    if dst.exists():
        print(f'skip existing: {dst}')
        return
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(src, dst)
    print(f'created: {dst}')


def main():
    CONV_DIR.mkdir(parents=True, exist_ok=True)
    write_if_missing(WORKSPACE / 'MEMORY.md', ASSETS / 'MEMORY.template.md')
    write_if_missing(WORKSPACE / 'HEARTBEAT.md', ASSETS / 'HEARTBEAT.template.md')
    write_if_missing(WORKSPACE / 'AGENTS.md', ASSETS / 'AGENTS.template.md')
    write_if_missing(CONV_DIR / 'shared-context.md', ASSETS / 'shared-context.template.md')

    daily = MEMORY_DIR / f'{TODAY}.md'
    if not daily.exists():
        daily.write_text(f'# {TODAY} 工作日志\n\n')
        print(f'created: {daily}')
    else:
        print(f'skip existing: {daily}')

    print('\nBootstrap complete.')
    print('Next steps:')
    print('1. Edit AGENTS.md startup rules if needed')
    print('2. Confirm HEARTBEAT.md checklist fits the deployment')
    print('3. Optionally configure memory-lancedb-pro')


if __name__ == '__main__':
    main()
