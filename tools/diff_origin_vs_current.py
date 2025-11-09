#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
仓库差异对比脚本

函数级注释：
- 以 `61-PHRL_question_bank` 作为“原始基线”目录，当前仓库根作为“现状”目录；
- 针对关键文件（app.py、excel_importer.py、paper_generator.py、tools/check_sheet1.py 等）输出统一 diff；
- 若后续成功克隆 `_origin_repo`，也会优先使用该目录作为更早的基线。
"""

import sys
import os
from pathlib import Path
import difflib
import argparse

def pick_baseline(base: Path) -> Path:
    """选择基线目录。
    优先 `_origin_repo`（若克隆成功），否则使用 `61-PHRL_question_bank` 子目录。
    """
    cand = [base/'_origin_repo', base/'61-PHRL_question_bank']
    for p in cand:
        if p.exists():
            return p
    return None

def unified_diff_file(baseline_file: Path, current_file: Path) -> str:
    """返回两个文本文件的统一 diff 字符串。"""
    try:
        a = baseline_file.read_text(encoding='utf-8', errors='ignore').splitlines()
        b = current_file.read_text(encoding='utf-8', errors='ignore').splitlines()
    except Exception as e:
        return f"[DIFF] 读取文件失败: {e}\n"
    diff = list(difflib.unified_diff(a, b, fromfile=str(baseline_file), tofile=str(current_file), n=2))
    if not diff:
        return '[DIFF] 无变化\n'
    return '\n'.join(diff) + '\n'

def main():
    """主函数：执行差异对比并输出摘要，可选输出到文件。"""
    parser = argparse.ArgumentParser(description='对比当前与基线代码差异')
    parser.add_argument('--out', type=str, default='', help='保存完整 diff 的文件路径')
    args = parser.parse_args()

    base = Path('.').resolve()
    baseline = pick_baseline(base)
    if not baseline:
        msg = '[ERROR] 未找到基线目录：请先克隆 _origin_repo 或确保存在 61-PHRL_question_bank\n'
        if args.out:
            Path(args.out).write_text(msg, encoding='utf-8')
        print(msg, end='')
        sys.exit(1)
    header = f'[INFO] 使用基线目录: {baseline}\n'

    pairs = [
        ('app.py', 'app.py'),
        ('excel_importer.py', 'excel_importer.py'),
        ('paper_generator.py', 'paper_generator.py'),
        ('tools/check_sheet1.py', 'tools/check_sheet1.py'),
        ('tools/check_rule_template.py', 'tools/check_rule_template.py'),
    ]

    out_buf = [header]
    for cur_rel, bl_rel in pairs:
        cur = base / cur_rel
        blf = baseline / bl_rel
        out_buf.append(f"\n==== DIFF {cur_rel} ====\n")
        if not cur.exists():
            out_buf.append(f"[SKIP] 当前文件不存在: {cur}\n")
            continue
        if not blf.exists():
            out_buf.append(f"[SKIP] 基线文件不存在: {blf}\n")
            continue
        out_buf.append(unified_diff_file(blf, cur))

    full_text = ''.join(out_buf)
    if args.out:
        Path(args.out).write_text(full_text, encoding='utf-8')
    # 同时打印到控制台，但可能遇到编码问题；尽量容错
    try:
        print(full_text)
    except UnicodeEncodeError:
        print('[WARN] 控制台编码不支持完整输出，已写入文件。')

if __name__ == '__main__':
    main()