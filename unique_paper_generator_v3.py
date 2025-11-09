#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
按【知识点分布】页中的 3 级代码比重 精确分配题数，
再从【题型分布】页读取 B/C 题型数量，
生成 100 题组卷，组内 & 组间试题 ID 完全不重复。
"""
import os
import random
import pandas as pd
from typing import Dict, List


def clean_col(c: str) -> str:
    """去掉全角括号、空格，统一列名"""
    return c.replace('（', '').replace('）', '').replace(' ', '').strip()


def load_requirement(template_path: str) -> Dict[str, int]:
    """
    读取模板文件两个工作表：
      1) 题型分布 -> 取 B/C 题型题量
      2) 知识点分布 -> 取 3 级代码 及 3级比重(%)
    返回 dict：{3级代码: 需求题数}，已按比重四舍五入且总和=100
    """
    # 读取题型分布
    df_type = pd.read_excel(template_path, sheet_name='题型分布')
    df_type.columns = [clean_col(c) for c in df_type.columns]
    type_qty = {
        row['题型代码'][0]: int(row['题量'])
        for _, row in df_type.iterrows()
        if row['题型代码'][0] in {'B', 'C'}
    }
    b_total = type_qty.get('B', 70)
    c_total = type_qty.get('C', 30)

    # 读取知识点分布
    df_know = pd.read_excel(template_path, sheet_name='知识点分布')
    df_know.columns = [clean_col(c) for c in df_know.columns]
    df_know = df_know[['3级代码', '3级比重(%)']].dropna()
    df_know['需求题数'] = (df_know['3级比重(%)'] * 100 / 100).round().astype(int)
    # 四舍五入后可能总和不是 100，做最后一行微调
    delta = 100 - df_know['需求题数'].sum()
    if delta != 0:
        df_know.iloc[-1, df_know.columns.get_loc('需求题数')] += delta
    need = dict(zip(df_know['3级代码'], df_know['需求题数']))
    return need


def load_pool(pool_path: str) -> pd.DataFrame:
    """读取题库，仅保留 SPCT-4-LL 且题型为 B/C 的记录"""
    df = pd.read_excel(pool_path)
    df['题型代码'] = df['题型代码'].astype(str).str[0]
    df = df[(df['题库名称'] == 'SPCT-4-LL') & (df['题型代码'].isin(['B', 'C']))]
    return df[['题库名称', '试题ID', '3级代码', '题型代码']].reset_index(drop=True)


def pick_one_group(pool: pd.DataFrame, need: Dict[str, int], used: set) -> pd.DataFrame:
    """按 3 级代码需求题数随机抽取，返回 100 题 DataFrame，并更新已用 ID 集合"""
    group = pd.DataFrame(columns=pool.columns)
    for code, qty in need.items():
        cand = pool[(pool['3级代码'] == code) & (~pool['试题ID'].isin(used))]
        if len(cand) < qty:
            raise RuntimeError(f'{code} 可用题不足：需要{qty}，剩余{len(cand)}')
        pick = cand.sample(n=qty, random_state=random.randint(0, 99999))
        group = pd.concat([group, pick], ignore_index=True)
        used.update(pick['试题ID'].tolist())
    return group


def main():
    template = r'D:\68-PHRL_question_bank\uploads\简化版数据表\Paper-Compilation-Template_SPCT-4-LL.xlsx'
    pool_file = r'D:\68-PHRL_question_bank\uploads\简化版数据表\Question-Bank-Template_SPCT-4-LL.xlsx'
    out_dir = r'D:\68-PHRL_question_bank\unique_papers_v3'
    os.makedirs(out_dir, exist_ok=True)

    need = load_requirement(template)
    pool_df = load_pool(pool_file)
    print(f'题库总量：{len(pool_df)}')
    print('各3级代码需求：', need)

    groups = int(input('请输入需要生成的组数（正整数）：') or 1)
    used_ids = set()
    generated: List[str] = []

    for g in range(1, groups + 1):
        picked = pick_one_group(pool_df, need, used_ids)
        fname = os.path.join(out_dir, f'group_{g}.xlsx')
        picked.to_excel(fname, index=False)
        generated.append(os.path.abspath(fname))
        print(f'已生成：{fname}  （累计已用ID：{len(used_ids)}）')

    print('\n===== 生成完成，文件列表 =====')
    for f in generated:
        print(f)


if __name__ == '__main__':
    main()