import argparse
from pathlib import Path
import math
import pandas as pd


def load_question_bank(path: Path) -> pd.DataFrame:
    """
    加载简化版题库 Excel（sheet='题库'），并返回包含必要列的 DataFrame。

    期望列：
    - '试题ID': 题目唯一标识
    - '3级代码': 三级知识点代码，例如 'B-C-B'
    - '题型代码': 题型，如 'B（单选题）' 或 'C（判断题）'
    """
    df = pd.read_excel(path, sheet_name='题库')
    required = {'试题ID', '3级代码', '题型代码'}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f'题库缺少必要列: {missing}')
    return df


def load_template(path: Path) -> tuple[int, int, pd.DataFrame]:
    """
    加载简化版模板 Excel，返回 B/C 题量上限与 Sheet2（知识点分布）。

    返回:
    - b_total: B（单选题）每组题量
    - c_total: C（判断题）每组题量
    - dist_df: Sheet2 的分布表，包含 '3级代码' 与 '3级比重(%)'
    """
    s1 = pd.read_excel(path, sheet_name='题型分布')
    s2 = pd.read_excel(path, sheet_name='知识点分布')
    # 获取 B/C 总量
    b_row = s1.loc[s1['题型代码'].astype(str).str.contains('B（单选题）')]
    c_row = s1.loc[s1['题型代码'].astype(str).str.contains('C（判断题）')]
    if b_row.empty or c_row.empty:
        raise ValueError('题型分布页未找到 B（单选题）或 C（判断题）行')
    b_total = int(b_row.iloc[0]['题量'])
    c_total = int(c_row.iloc[0]['题量'])
    # 校验 Sheet2 列
    required = {'3级代码', '3级比重(%)'}
    missing = required - set(s2.columns)
    if missing:
        raise ValueError(f'知识点分布缺少必要列: {missing}')
    return b_total, c_total, s2[['3级代码', '3级比重(%)']]


def compute_targets_per_group(b_total: int, c_total: int, dist_df: pd.DataFrame) -> dict:
    """
    依据 Sheet2 比重，将 B/C 总量按比例分配到每个 3级代码，得到每组目标数量。

    采用四舍五入规则，确保各代码目标之和分别约等于 b_total、c_total。
    返回字典：{'B': {code: qty}, 'C': {code: qty}}
    """
    targets = {'B': {}, 'C': {}}
    for _, row in dist_df.iterrows():
        code = str(row['3级代码']).strip()
        ratio = float(row['3级比重(%)']) / 100.0
        targets['B'][code] = int(round(b_total * ratio))
        targets['C'][code] = int(round(c_total * ratio))
    return targets


def availability_by_code(df: pd.DataFrame) -> dict:
    """
    统计题库中各题型下每个 3级代码的可用题量（按唯一试题ID计）。

    返回字典：{'B': {code: unique_count}, 'C': {code: unique_count}}
    """
    out = {'B': {}, 'C': {}}
    for q_type_label, bucket in [('B', 'B（单选题）'), ('C', 'C（判断题）')]:
        sub = df[df['题型代码'] == bucket]
        for code, grp in sub.groupby('3级代码'):
            out[q_type_label][code] = grp['试题ID'].nunique()
    return out


def main():
    """
    命令行入口：读取题库与模板，计算每组目标与题库可用量，对比输出告警与可生成的最大组数上限。

    输出示例：
        B-C-B: target/group=3, available_unique=11, max_groups=3, shortage=9
    """
    parser = argparse.ArgumentParser(description='Check availability vs template targets for simplified Excel')
    parser.add_argument('-q', '--question_bank', required=True)
    parser.add_argument('-t', '--template', required=True)
    args = parser.parse_args()

    q_df = load_question_bank(Path(args.question_bank))
    b_total, c_total, dist_df = load_template(Path(args.template))
    targets = compute_targets_per_group(b_total, c_total, dist_df)
    avail = availability_by_code(q_df)

    print(f'Per-group totals: B={b_total}, C={c_total}')
    print('--- Summary (unique IDs) ---')
    rows = []
    for q_type in ['B', 'C']:
        for code, target in targets[q_type].items():
            available = avail[q_type].get(code, 0)
            max_groups = math.floor(available / max(target, 1)) if target > 0 else float('inf')
            shortage = max(0, target - available)
            rows.append((q_type, code, target, available, max_groups, shortage))
    # 排序：按可生成组数升序，优先显示可能短缺的代码
    rows.sort(key=lambda x: (x[5] > 0, x[4], x[0], x[1]))
    for q_type, code, target, available, max_groups, shortage in rows:
        print(f'{q_type}-{code}: target/group={target}, available_unique={available}, max_groups={max_groups}, shortage={shortage}')