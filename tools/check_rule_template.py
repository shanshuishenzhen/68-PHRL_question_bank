# -*- coding: utf-8 -*-
"""检查并修复组卷规则模板的Sheet1列名。

函数级注释：
- 读取 `Sheet1/题型分布`，规范化列名，判断是否存在“题型”列。
- 若缺失但存在“题型代码”，则补齐“题型”列并保存修复副本。
- 将关键信息打印到控制台，便于核对。
"""

import os
import sys
import datetime
import pandas as pd


def normalize_columns(df):
    """函数：规范化双行表头到中文列名。

    - 行为：只取第一行中文部分，移除换行、空格、全角空格。
    - 返回：处理过的DataFrame。
    """
    new_cols = []
    for col in df.columns:
        # MultiIndex 情况：取第一个层级
        if isinstance(col, tuple) and len(col) > 0:
            base = col[0]
        else:
            base = col
        base = str(base)
        if "\n" in base:
            base = base.split("\n")[0]
        base = base.strip().replace(" ", "").replace("　", "")
        new_cols.append(base)
    df.columns = new_cols
    return df


def log_file_info(prefix, path):
    """函数：打印文件绝对路径与修改时间。"""
    try:
        abs_path = os.path.abspath(path)
        mtime = os.path.getmtime(abs_path)
        ts = datetime.datetime.fromtimestamp(mtime).strftime('%Y-%m-%d %H:%M:%S')
        print(f"[CHECK] {prefix}: path={abs_path} mtime={ts}")
    except Exception as e:
        print(f"[CHECK] {prefix}: 获取文件信息失败 {path}: {e}")


def main(xlsx_path):
    """函数：读取模板并检查Sheet1是否含“题型”。

    - 若缺失且存在“题型代码”，则补齐并保存 `forced_fix_*.xlsx`。
    """
    log_file_info('template', xlsx_path)
    # 依次尝试 '题型分布' 与 'Sheet1'
    xls = pd.ExcelFile(xlsx_path, engine='openpyxl')
    df1 = None
    for cand in ['题型分布', 'Sheet1', 'sheet1', 'SHEET1']:
        try:
            df1 = xls.parse(cand, header=[0, 1])
            print(f"[CHECK] 命中工作表: {cand}")
            break
        except Exception:
            continue
    if df1 is None:
        print("[CHECK] 未找到题型分布相关工作表")
        sys.exit(2)

    df1 = normalize_columns(df1)
    print(f"[CHECK] 规范化后列：{list(df1.columns)}")
    has_tixing = '题型' in df1.columns
    has_code = '题型代码' in df1.columns
    print(f"[CHECK] 是否含'题型': {has_tixing}; 是否含'题型代码': {has_code}")

    if not has_tixing and has_code:
        df1['题型'] = df1['题型代码']
        # 保存修复副本
        fixed_name = os.path.join(os.path.dirname(xlsx_path), 'forced_fix_' + os.path.basename(xlsx_path))
        with pd.ExcelWriter(fixed_name, engine='openpyxl') as writer:
            df1.to_excel(writer, sheet_name='题型分布', index=False)
        log_file_info('forced-fix saved', fixed_name)
        print("[CHECK] 已强制补齐'题型'并保存修复副本")
    else:
        print("[CHECK] 无需修复，模板列满足要求")


if __name__ == '__main__':
    # 默认路径取用户之前提供的SPCT-4-LL模板
    default_path = r"D:\68-PHRL_question_bank\uploads\Paper-Compilation-Template_SPCT-4-LL.xlsx"
    path = sys.argv[1] if len(sys.argv) > 1 else default_path
    main(path)