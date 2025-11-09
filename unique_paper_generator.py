#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
独立 100 题组卷脚本（组内 & 组间 ID 均不重复）
"""
import os
import random
import pandas as pd


def load_requirement(path: str) -> dict:
    """读取需求文件，返回 {'B':70, 'C':30}"""
    df = pd.read_excel(path)
    # 题型代码列可能带中文括号，统一取第一个字符
    df['题型代码'] = df['题型代码'].astype(str).str[0]
    df = df[(df['题库名称'] == 'SPCT-4-LL') & (df['题型代码'].isin(['B', 'C']))]
    return {row['题型代码']: int(row['题量']) for _, row in df.iterrows()}


def load_pool(path: str) -> pd.DataFrame:
    """读取数据文件，返回题库 DataFrame"""
    df = pd.read_excel(path)
    # 同样处理题型代码
    df['题型代码'] = df['题型代码'].astype(str).str[0]
    cols = ['题库名称', '试题ID', '3级代码', '题型代码']
    df = df[cols]
    df = df[(df['题库名称'] == 'SPCT-4-LL') & (df['题型代码'].isin(['B', 'C']))]
    return df.reset_index(drop=True)


def pick_one_group(pool: pd.DataFrame, need: dict, used: set) -> pd.DataFrame:
    """抽取一组 100 题，更新已用 ID 集合"""
    group = pd.DataFrame(columns=pool.columns)
    for qtype, qty in need.items():
        cand = pool[(pool['题型代码'] == qtype) & (~pool['试题ID'].isin(used))]
        if len(cand) < qty:
            raise RuntimeError(f'{qtype}型可用题不足：需{qty}，剩{len(cand)}')
        pick = cand.sample(n=qty, random_state=random.randint(0, 99999))
        group = pd.concat([group, pick], ignore_index=True)
        used.update(pick['试题ID'].tolist())
    return group


def main():
    # 固定路径
    req_path = r'D:\68-PHRL_question_bank\uploads\简化版数据表\Paper-Compilation-Template_SPCT-4-LL.xlsx'
    pool_path = r'D:\68-PHRL_question_bank\uploads\简化版数据表\Question-Bank-Template_SPCT-4-LL.xlsx'
    out_dir = r'D:\68-PHRL_question_bank\unique_papers'
    os.makedirs(out_dir, exist_ok=True)

    need = load_requirement(req_path)
    pool_df = load_pool(pool_path)
    print(f'题库总量：{len(pool_df)}，需求：{need}')

    groups = int(input('请输入需要生成的组数（正整数）：') or 1)
    used_ids = set()
    generated = []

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