#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
按【级比重(%)】精确分配各 3 级代码题数的 100 题组卷脚本
组内 & 组间 试题ID 完全不重复
若需求文件只有‘题量’列，则按题型(B/C)抽取，并提示用户补充3级代码粒度文件
"""
import os
import random
import pandas as pd
from typing import Dict


def load_requirement(path: str) -> Dict[str, int]:
    """
    读取需求文件，返回 dict：{维度: 需求题数}
    若列名含‘3级代码’+‘级比重(%)’，则按3级代码计算；
    否则若含‘题量’列，则按题型代码汇总；
    否则抛出异常提示用户检查文件
    """
    df = pd.read_excel(path)
    if {'3级代码', '级比重(%))'}.issubset(df.columns):
        df = df[['3级代码', '级比重(%)']].dropna()
        df['需求题数'] = (df['级比重(%)'] * 100 / 100).round().astype(int)
        return dict(zip(df['3级代码'], df['需求题数']))
    elif '题量' in df.columns:
        # 按题型汇总，B70/C30
        df = df.groupby('题型代码')['题量'].first().to_dict()
        # 取题型代码首字符，去掉中文括号
        return {k[0]: int(v) for k, v in df.items() if k[0] in {'B', 'C'}}
    else:
        raise ValueError('需求文件缺少必要列：请提供含“3级代码”+“级比重(%)”或“题量”列的文件')


def load_pool(path: str) -> pd.DataFrame:
    """
    读取数据文件，返回题库 DataFrame
    仅保留 SPCT-4-LL 且题型为 B/C 的记录
    """
    df = pd.read_excel(path)
    df['题型代码'] = df['题型代码'].astype(str).str[0]
    df = df[(df['题库名称'] == 'SPCT-4-LL') & (df['题型代码'].isin(['B', 'C']))]
    return df[['题库名称', '试题ID', '3级代码', '题型代码']].reset_index(drop=True)


def pick_one_group(pool: pd.DataFrame, need: Dict[str, int], used: set) -> pd.DataFrame:
    """
    按 need 中各维度需求题数随机抽取，返回 100 题 DataFrame
    并更新已用 ID 集合
    """
    group = pd.DataFrame(columns=pool.columns)
    # 若 need 的 key 是题型代码，则按题型过滤；若是3级代码，则按3级代码过滤
    dim_col = '题型代码' if all(k in {'B', 'C'} for k in need.keys()) else '3级代码'
    for code, qty in need.items():
        cand = pool[(pool[dim_col] == code) & (~pool['试题ID'].isin(used))]
        if len(cand) < qty:
            raise RuntimeError(f'{code} 可用题不足：需要{qty}，剩余{len(cand)}')
        pick = cand.sample(n=qty, random_state=random.randint(0, 99999))
        group = pd.concat([group, pick], ignore_index=True)
        used.update(pick['试题ID'].tolist())
    return group


def main():
    # 固定路径
    req_path = r'D:\68-PHRL_question_bank\uploads\简化版数据表\Paper-Compilation-Template_SPCT-4-LL.xlsx'
    pool_path = r'D:\68-PHRL_question_bank\uploads\简化版数据表\Question-Bank-Template_SPCT-4-LL.xlsx'
    out_dir = r'D:\68-PHRL_question_bank\unique_papers_v2'
    os.makedirs(out_dir, exist_ok=True)

    # 读取需求与题库
    need = load_requirement(req_path)
    pool_df = load_pool(pool_path)
    print(f'题库总量：{len(pool_df)}')
    print('需求分布：', need)
    if all(k in {'B', 'C'} for k in need.keys()):
        print('\n提示：当前按【题型代码】粒度抽取，如需按【3级代码+级比重】粒度，请提供对应需求文件。')

    # 交互：生成几组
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