#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
按【题型分布】页先锁定 B=70、C=30 上限，
再在各自题型内部按【知识点分布】页 3 级代码比重精确抽题，
确保最终 B 型题 70 道、C 型题 30 道，组内 & 组间 ID 不重复。
"""
import os
import random
import pandas as pd
from typing import Dict, List, Tuple


def clean_col(c: str) -> str:
    """去掉全角括号、空格，统一列名"""
    return c.replace('（', '').replace('）', '').replace(' ', '').strip()


def load_type_limits(template_path: str) -> Tuple[int, int]:
    """读取“题型分布”页，返回 (B上限, C上限)"""
    df = pd.read_excel(template_path, sheet_name='题型分布')
    df.columns = [clean_col(c) for c in df.columns]
    qty = {row['题型代码'][0]: int(row['题量']) for _, row in df.iterrows()}
    return qty.get('B', 70), qty.get('C', 30)


def load_knowledge_ratio(template_path: str) -> Dict[str, float]:
    """读取“知识点分布”页，返回 {3级代码: 占比}（已归一化）"""
    df = pd.read_excel(template_path, sheet_name='知识点分布')
    df.columns = [clean_col(c) for c in df.columns]
    df = df[['3级代码', '3级比重(%)']].dropna()
    total = df['3级比重(%)'].sum()
    if total == 0:
        raise ValueError('知识点比重总和为0，请检查模板')
    return dict(zip(df['3级代码'], df['3级比重(%)'] / total))


def allocate_qty(ratio: Dict[str, float], total: int) -> Dict[str, int]:
    """按比例分配 total 题数，四舍五入后最后一行补差，确保总和=total"""
    codes = list(ratio.keys())
    alloc = {c: round(ratio[c] * total) for c in codes}
    delta = total - sum(alloc.values())
    if delta != 0:
        # 把差值补到占比最大的代码上，避免越界
        max_code = max(codes, key=lambda c: ratio[c])
        alloc[max_code] += delta
    return alloc


def load_pool(pool_path: str) -> pd.DataFrame:
    """读取题库，仅保留 SPCT-4-LL 且题型为 B/C 的记录"""
    df = pd.read_excel(pool_path)
    df['题型代码'] = df['题型代码'].astype(str).str[0]
    df = df[(df['题库名称'] == 'SPCT-4-LL') & (df['题型代码'].isin(['B', 'C']))]
    return df[['题库名称', '试题ID', '3级代码', '题型代码']].reset_index(drop=True)


def pick_one_group(pool: pd.DataFrame, b_need: Dict[str, int], c_need: Dict[str, int], used: set) -> pd.DataFrame:
    """按题型内部 3 级代码需求抽题，返回 100 题 DataFrame"""
    group = pd.DataFrame(columns=pool.columns)
    for q_type, need in (('B', b_need), ('C', c_need)):
        for code, qty in need.items():
            cand = pool[(pool['题型代码'] == q_type) & (pool['3级代码'] == code) & (~pool['试题ID'].isin(used))]
            if len(cand) < qty:
                raise RuntimeError(f'{q_type}-{code} 可用题不足：需要{qty}，剩余{len(cand)}')
            pick = cand.sample(n=qty, random_state=random.randint(0, 99999))
            group = pd.concat([group, pick], ignore_index=True)
            used.update(pick['试题ID'].tolist())
    return group


def main():
    template = r'D:\68-PHRL_question_bank\uploads\简化版数据表\Paper-Compilation-Template_SPCT-4-LL.xlsx'
    pool_file = r'D:\68-PHRL_question_bank\uploads\简化版数据表\Question-Bank-Template_SPCT-4-LL.xlsx'
    out_dir = r'D:\68-PHRL_question_bank\unique_papers_v4'
    os.makedirs(out_dir, exist_ok=True)

    b_max, c_max = load_type_limits(template)
    ratio = load_knowledge_ratio(template)
    # 在 B/C 各自内部按比例分配
    b_alloc = allocate_qty(ratio, b_max)
    c_alloc = allocate_qty(ratio, c_max)

    pool_df = load_pool(pool_file)
    print(f'题库总量：{len(pool_df)}')
    print(f'B 题型分配（共{b_max}）：{b_alloc}')
    print(f'C 题型分配（共{c_max}）：{c_alloc}')

    groups = int(input('请输入需要生成的组数（正整数）：') or 1)
    used_ids = set()
    generated: List[str] = []

    for g in range(1, groups + 1):
        picked = pick_one_group(pool_df, b_alloc, c_alloc, used_ids)
        # 二次验证
        assert picked['题型代码'].value_counts().get('B', 0) == b_max
        assert picked['题型代码'].value_counts().get('C', 0) == c_max
        fname = os.path.join(out_dir, f'group_{g}.xlsx')
        picked.to_excel(fname, index=False)
        generated.append(os.path.abspath(fname))
        print(f'已生成：{fname}  （累计已用ID：{len(used_ids)}）')

    print('\n===== 生成完成，文件列表 =====')
    for f in generated:
        print(f)


if __name__ == '__main__':
    main()