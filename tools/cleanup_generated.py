#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
清理工作目录中的自动生成试卷文件（函数级注释）。

目标与安全性：
- 仅删除 `unique_papers_auto_test/` 与 `unique_papers_v4/` 目录下的 `group_*.xlsx`；
- 不删除规则模板、题库、备份或导出统计文件；
- 打印删除前后清单，用于审计与回滚参考。
"""

import os
from pathlib import Path
from typing import List


def list_group_files(root: Path) -> List[Path]:
    """列出指定目录下的 group_*.xlsx 文件列表。"""
    if not root.exists():
        return []
    return sorted(root.glob('group_*.xlsx'))


def remove_files(files: List[Path]) -> int:
    """删除给定文件列表，返回成功删除数量。"""
    cnt = 0
    for f in files:
        try:
            f.unlink(missing_ok=True)
            cnt += 1
        except Exception:
            pass
    return cnt


def main():
    """命令行入口：执行清理并打印结果。"""
    ROOT = Path(__file__).resolve().parent.parent
    targets = [
        ROOT / 'unique_papers_auto_test',
        ROOT / 'unique_papers_v4',
    ]
    print('开始清理以下目录的 group_*.xlsx:')
    for t in targets:
        print(f' - {t}')

    before_total = 0
    for t in targets:
        files = list_group_files(t)
        before_total += len(files)
        for f in files:
            print(f'准备删除: {f}')
        removed = remove_files(files)
        print(f'目录 {t} 删除 {removed} 个文件')

    print(f'总计删除: {before_total} 个文件')
    print('清理完成')


if __name__ == '__main__':
    main()