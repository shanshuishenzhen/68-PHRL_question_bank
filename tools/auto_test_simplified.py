#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
自动化测试：使用指定的『组卷规则模板（Sheet1/Sheet2）』和『题库模板』两份Excel，
在内存中直接按B/C题型与三级代码比例生成一套试卷，并输出校验报告。

特点：
- 不依赖数据库或后端服务，纯Excel数据处理；
- 在B(70)/C(30)内部使用“最大余数法”进行比例分配，确保四舍五入后总量严格匹配；
- 生成后校核整体三级代码目标（以整卷100题计），打印差异与关键计数（含 D-A-B）。
"""

import os
import sys
import re
import json
import random
from pathlib import Path
from typing import Dict, List, Tuple
import pandas as pd

# 便于导入项目根目录下的导出工具
ROOT_IMPORT = Path(__file__).resolve().parent.parent
if str(ROOT_IMPORT) not in sys.path:
    sys.path.insert(0, str(ROOT_IMPORT))
try:
    from excel_exporter import apply_excel_template_style
except Exception:
    apply_excel_template_style = None


def norm_code(code: str) -> str:
    """规范化三级代码字符串。

    - 统一各类连字符为'-'（包含 '‐‑–—﹣－' 等变体）
    - 去除所有空白字符（ASCII与常见Unicode空格）
    - 去除括号及其后缀，如 'D-A-B（说明）' -> 'D-A-B'
    - 仅保留字母、数字和连字符，并统一为大写
    """
    if code is None:
        return ''
    s = str(code).strip()
    # 统一连字符
    s = re.sub(r"[\u2010\u2011\u2012\u2013\u2014\uFE63\uFF0D]", "-", s)
    # 去空白
    s = re.sub(r"[\s\u00A0\u1680\u2000-\u200A\u202F\u205F\u3000]", "", s)
    # 去括号及其后缀
    s = re.sub(r"[（(].*$", "", s)
    # 仅保留字母/数字/连字符
    s = re.sub(r"[^A-Za-z0-9-]", "", s)
    return s.upper()


def read_type_limits(template_path: str) -> Tuple[int, int]:
    """读取『题型分布』页，返回 (B题上限, C题上限)。

    - 兼容列名『题型』或『题型代码』，按首字母识别题型（B/C）
    - 若缺失则退回默认 B=70, C=30
    """
    try:
        df = pd.read_excel(template_path, sheet_name='题型分布', dtype=str).fillna('')
        cols = list(df.columns)
        type_col = '题型' if '题型' in cols else ('题型代码' if '题型代码' in cols else None)
        if not type_col or '题量' not in cols:
            return 70, 30
        df[type_col] = df[type_col].astype(str).str.strip().str[0]
        # 汇总不同行的题量
        qty = df.groupby(type_col)['题量'].apply(lambda s: sum(int(str(x).strip() or '0') for x in s)).to_dict()
        return int(qty.get('B', 70)), int(qty.get('C', 30))
    except Exception:
        return 70, 30


def read_level3_targets(template_path: str) -> Tuple[Dict[str, int], int]:
    """读取『知识点分布』页，返回 (targets, sum_raw)。

    - 兼容列名『3级代码』『3级比重(%)』，并处理『百分号』或纯数字
    - 对每个代码进行规范化，避免因符号/空格导致匹配失败
    - 返回值中的 sum_raw 为原始列的求和，可能是 70、100 或其它值
    """
    # 读取Sheet2，容错命名
    xls = pd.ExcelFile(template_path, engine='openpyxl')
    df = None
    for cand in ['知识点分布', 'Sheet2', 'sheet2', 'SHEET2']:
        try:
            df = pd.read_excel(xls, sheet_name=cand, dtype=str)
            break
        except Exception:
            continue
    if df is None:
        # 兜底：第二个或第一个工作表
        sheet_name = xls.sheet_names[1] if len(xls.sheet_names) > 1 else xls.sheet_names[0]
        df = pd.read_excel(xls, sheet_name=sheet_name, dtype=str)
    df = df.fillna('')

    # 标准化列名映射
    mapping = {}
    for c in df.columns:
        cs = str(c)
        if '3级代码' in cs or '三级代码' in cs or 'Level3' in cs:
            mapping[c] = '3级代码'
        if '3级比重' in cs:
            mapping[c] = '3级比重(%)'
    if mapping:
        df = df.rename(columns=mapping)

    targets: Dict[str, int] = {}
    for _, row in df.iterrows():
        raw_code = row.get('3级代码', '')
        raw_ratio = str(row.get('3级比重(%)', '')).strip().replace('％', '%')
        code = norm_code(raw_code)
        if not code:
            continue
        s = raw_ratio.strip()
        if s.endswith('%'):
            s = s[:-1]
        try:
            val = int(round(float(s)))
            if val > 0:
                targets[code] = val
        except Exception:
            continue
    return targets, int(sum(targets.values()))


def allocate_by_ratio(ratio: Dict[str, float], total: int) -> Dict[str, int]:
    """按比例对『total』进行最大余数法分配，确保总和精确等于total。

    - 先取floor（向下取整），统计剩余差值delta；
    - 按小数部分从大到小，逐一+1直到差值耗尽；
    - 该方法比简单round更稳定，避免全局±1误差。
    """
    codes = list(ratio.keys())
    floors = {c: int((ratio[c] * total) // 1) for c in codes}
    remainders = [(c, (ratio[c] * total) - floors[c]) for c in codes]
    delta = total - sum(floors.values())
    # 按余数排序，余数大的优先补1
    remainders.sort(key=lambda x: x[1], reverse=True)
    alloc = floors.copy()
    i = 0
    while delta > 0 and i < len(remainders):
        alloc[remainders[i][0]] += 1
        delta -= 1
        i += 1
    return alloc


def load_pool(pool_path: str) -> pd.DataFrame:
    """
    读取题库Excel并过滤为 B/C 题型记录（函数级注释）。

    兼容不同题库名称（如『SPCT-4-LL』『RLZY-4-LL』等），不再限定『题库名称』；
    仅保留列『题库名称』『试题ID』『3级代码』『题型代码』，并对『3级代码』规范化。
    """
    df = pd.read_excel(pool_path, dtype=str).fillna('')
    # 题型代码标准化为首字母（B/C），兼容 'B（单选题）' 等形式
    df['题型代码'] = df['题型代码'].astype(str).str[0]
    df = df[df['题型代码'].isin(['B', 'C'])]
    df['3级代码'] = df['3级代码'].apply(norm_code)
    return df[['题库名称', '试题ID', '3级代码', '题型代码']].reset_index(drop=True)


def pick_one_group(pool: pd.DataFrame, b_need: Dict[str, int], c_need: Dict[str, int], used: set, forbid_cross_group_reuse: bool = True) -> pd.DataFrame:
    """
    按题型内部的三级代码需求抽取题目，返回组成一套试卷的 DataFrame（函数级注释）。

    行为说明：
    - 若 `forbid_cross_group_reuse=True`：与原逻辑一致，跨组不允许复用，候选集排除 `used`；
    - 若 `forbid_cross_group_reuse=False`：允许跨组复用，但同一组内不允许复用。为此候选集先对 `试题ID` 去重，并排除本组已选 ID；
    - 当候选唯一试题不足以满足该代码的当组需求时抛错（保障“同组不重复”的约束）。
    """
    group = pd.DataFrame(columns=pool.columns)
    group_ids: set = set()
    for q_type, need in (('B', b_need), ('C', c_need)):
        for code, qty in need.items():
            if qty <= 0:
                continue
            base = pool[(pool['题型代码'] == q_type) & (pool['3级代码'] == code)]
            if forbid_cross_group_reuse:
                cand = base[~base['试题ID'].isin(used)]
                if len(cand) < qty:
                    raise RuntimeError(f'{q_type}-{code} 可用题不足：需要{qty}，剩余{len(cand)}')
                pick = cand.sample(n=qty, random_state=random.randint(0, 999999))
            else:
                # 允许跨组复用，但同组不重复：优先选择未被其他组使用的题；不足时再用已用题补齐
                base_unique = base.drop_duplicates(subset=['试题ID'])
                pref = base_unique[~base_unique['试题ID'].isin(used)]
                pref = pref[~pref['试题ID'].isin(group_ids)]
                need = qty
                picks = []
                if len(pref) > 0:
                    k = min(len(pref), need)
                    picks.append(pref.sample(n=k, random_state=random.randint(0, 999999)))
                    need -= k
                if need > 0:
                    # 备选：允许复用，但仍避免同组重复
                    backup = base_unique[~base_unique['试题ID'].isin(group_ids)]
                    if picks:
                        taken = set(pd.concat(picks)['试题ID'].tolist())
                        backup = backup[~backup['试题ID'].isin(taken)]
                    if len(backup) < need:
                        remain = len(pref) + len(backup)
                        raise RuntimeError(f'{q_type}-{code} 可用题不足：需要{qty}，剩余{remain}')
                    picks.append(backup.sample(n=need, random_state=random.randint(0, 999999)))
                if picks:
                    pick = pd.concat(picks, ignore_index=True)
                else:
                    # 没有 pref 时，直接从唯一题集中抽样
                    if len(base_unique) < qty:
                        raise RuntimeError(f'{q_type}-{code} 可用题不足：需要{qty}，剩余{len(base_unique)}')
                    pick = base_unique.sample(n=qty, random_state=random.randint(0, 999999))
            group = pd.concat([group, pick], ignore_index=True)
            group_ids.update(pick['试题ID'].tolist())
            # 无论是否允许跨组复用，都更新 used，用于后续组的优先选择以降低重叠
            used.update(pick['试题ID'].tolist())
    return group

def compute_max_sets(pool: pd.DataFrame, global_target: Dict[str, int], b_need: Dict[str, int], c_need: Dict[str, int]) -> Tuple[int, str]:
    """
    计算最大可生成套数 N（函数级注释）。

    依据约束（与实际拆分一致）：
    - 题型总约束：N * sum(b_need) <= 总B库存；N * sum(c_need) <= 总C库存；
    - 逐代码在 B/C 类型上的约束：N * b_need[code] <= B_stock(code)，N * c_need[code] <= C_stock(code)；
    - 逐代码总量约束：N * (b_need[code] + c_need[code]) <= B_stock(code) + C_stock(code)。
    返回：(N_max, 限制因子描述)。
    注意：本函数直接使用传入的 b_need/c_need，不再按比例反推，以避免与灵活拆分不一致。
    """
    b_stock_map = pool[pool['题型代码'] == 'B'].groupby('3级代码')['试题ID'].count().to_dict()
    c_stock_map = pool[pool['题型代码'] == 'C'].groupby('3级代码')['试题ID'].count().to_dict()
    total_b = int(sum(b_stock_map.values()))
    total_c = int(sum(c_stock_map.values()))
    # 总体上界（题型总量）
    b_total = int(sum(b_need.values()))
    c_total = int(sum(c_need.values()))
    n_b_total = total_b // max(b_total, 1)
    n_c_total = total_c // max(c_total, 1)
    limiting = ('B总量', n_b_total) if n_b_total <= n_c_total else ('C总量', n_c_total)

    # 逐代码总量上界（合并 B/C）
    n_code_total = float('inf')
    min_code_total = None
    for code in set(list(b_need.keys()) + list(c_need.keys())):
        need = int(b_need.get(code, 0)) + int(c_need.get(code, 0))
        if need <= 0:
            continue
        cap = int(b_stock_map.get(code, 0)) + int(c_stock_map.get(code, 0))
        n_i = cap // need
        if n_i < n_code_total:
            n_code_total = n_i
            min_code_total = code

    # 逐代码在 B/C 类型上的上界（直接使用传入的拆分）
    b_one = b_need
    c_one = c_need

    n_b_code = float('inf')
    min_b_code = None
    for code, need_b in b_one.items():
        if need_b > 0:
            cap_b = int(b_stock_map.get(code, 0))
            n_i = cap_b // need_b
            if n_i < n_b_code:
                n_b_code = n_i
                min_b_code = code
    n_c_code = float('inf')
    min_c_code = None
    for code, need_c in c_one.items():
        if need_c > 0:
            cap_c = int(c_stock_map.get(code, 0))
            n_i = cap_c // need_c
            if n_i < n_c_code:
                n_c_code = n_i
                min_c_code = code

    # 综合上界
    candidates = [n_b_total, n_c_total]
    if n_code_total != float('inf'):
        candidates.append(int(n_code_total))
    if n_b_code != float('inf'):
        candidates.append(int(n_b_code))
    if n_c_code != float('inf'):
        candidates.append(int(n_c_code))
    n_max = int(max(0, min(candidates)))

    # 选择限制描述（取最小值来源）
    smallest = n_max
    reason = '未知'
    if smallest == n_b_total:
        reason = 'B总量'
    elif smallest == n_c_total:
        reason = 'C总量'
    elif min_code_total is not None and smallest == int(n_code_total):
        reason = f'{min_code_total}(总量)'
    elif min_b_code is not None and smallest == int(n_b_code):
        reason = f'{min_b_code}(B类型)'
    elif min_c_code is not None and smallest == int(n_c_code):
        reason = f'{min_c_code}(C类型)'
    desc = f"限制因子: {reason}，上界={n_max}；B总界={n_b_total}，C总界={n_c_total}"
    return n_max, desc


def scale_targets_to_exam_size(targets: Dict[str, int], sum_raw: int, exam_total: int) -> Dict[str, int]:
    """将 Sheet2 原始目标按试卷总量进行缩放/对齐，使用最大余数法确保和=exam_total。

    - 如果 sum_raw == exam_total：直接返回原目标；
    - 否则按因子 exam_total / sum_raw 缩放，并用最大余数法补差；
    - 该过程避免简单四舍五入导致的总量偏差。
    """
    if sum_raw <= 0:
        # 兜底：平均分配
        codes = list(targets.keys())
        base = exam_total // max(len(codes), 1)
        alloc = {c: base for c in codes}
        alloc[codes[0]] += exam_total - sum(alloc.values())
        return alloc
    if sum_raw == exam_total:
        return targets.copy()
    # 按比例缩放
    ratio = {c: targets[c] / float(sum_raw) for c in targets.keys()}
    return allocate_by_ratio(ratio, exam_total)


def compute_pairwise_reuse_rate(new_ids: set, prev_groups: List[set], group_size: int) -> float:
    """
    计算新生成的一组与历史任一组之间的最大“试题复用率”（函数级注释）。

    定义：复用率 = 两组交集试题数量 / 单组题量（group_size）。
    - 仅跨组统计；同一组内不允许重复（由选题逻辑保证）。
    - 返回在所有历史组中的最大值；若无历史组，返回 0.0。
    """
    if not prev_groups:
        return 0.0
    max_rate = 0.0
    for prev in prev_groups:
        overlap = len(new_ids & prev)
        rate = overlap / float(max(group_size, 1))
        if rate > max_rate:
            max_rate = rate
    return max_rate


def split_targets_into_b_c(global_target: Dict[str, int], b_total: int, c_total: int) -> Tuple[Dict[str, int], Dict[str, int]]:
    """将全局每个三级代码的目标拆分到 B/C，使每个代码的 B+C 和恰好等于全局目标。

    - 依据全局目标占比分配到 B_total（最大余数法），得到 b_need；
    - c_need[code] = global_target[code] - b_need[code]；
    - 保证 sum(b_need)=B_total、sum(c_need)=C_total，且逐代码保持一致性。
    """
    exam_total = int(sum(global_target.values()))
    ratio = {c: global_target[c] / float(exam_total) for c in global_target.keys()}
    b_need = allocate_by_ratio(ratio, b_total)
    # 校正：确保和为 b_total（allocate_by_ratio 已保证）
    c_need = {c: global_target[c] - b_need.get(c, 0) for c in global_target.keys()}
    assert sum(b_need.values()) == b_total, f"B拆分和不等于{b_total}"
    assert sum(c_need.values()) == c_total, f"C拆分和不等于{c_total}"
    return b_need, c_need


def split_targets_flex_by_availability(pool: pd.DataFrame, global_target: Dict[str, int], b_total: int, c_total: int) -> Tuple[Dict[str, int], Dict[str, int]]:
    """
    基于题库可用性进行『灵活拆分』：为每个三级代码按 B/C 可用题量动态分配（函数级注释）。

    设计目标：
    - 保证逐代码的 B_need[code] + C_need[code] == global_target[code]；
    - 保证 sum(B_need) == b_total、sum(C_need) == c_total；
    - 倾向将该代码的需求分配到可用题量更充足的题型，降低复用压力。

    算法概述：
    - 统计每个代码在题库中的 B/C 可用量 b_cap/c_cap（按记录数近似）；
    - 初始分配：优先分配到容量较大的类型，数量不超过该代码的需求与该类型总剩余；
    - 校正：若总和未达到 b_total/c_total，则在既有容量允许的前提下跨类型挪动数量以平衡总量；
    - 输出逐代码的 b_need/c_need。
    """
    codes = list(global_target.keys())
    b_need: Dict[str, int] = {c: 0 for c in codes}
    c_need: Dict[str, int] = {c: 0 for c in codes}

    # 容量统计
    b_cap_map = pool[pool['题型代码'] == 'B'].groupby('3级代码')['试题ID'].count().to_dict()
    c_cap_map = pool[pool['题型代码'] == 'C'].groupby('3级代码')['试题ID'].count().to_dict()

    # 初始分配：按容量差排序，优先处理极端不均衡的代码
    remaining_b = int(b_total)
    remaining_c = int(c_total)
    skew = sorted(codes, key=lambda x: abs(int(b_cap_map.get(x, 0)) - int(c_cap_map.get(x, 0))), reverse=True)
    for code in skew:
        need = int(global_target.get(code, 0))
        if need <= 0:
            continue
        b_cap = int(b_cap_map.get(code, 0))
        c_cap = int(c_cap_map.get(code, 0))
        # 优先放入容量更充足的类型
        if b_cap >= c_cap:
            take_b = min(need, remaining_b, b_cap)
            b_need[code] = take_b
            need -= take_b
            remaining_b -= take_b
            if need > 0:
                take_c = min(need, remaining_c, c_cap)
                c_need[code] = take_c
                need -= take_c
                remaining_c -= take_c
        else:
            take_c = min(need, remaining_c, c_cap)
            c_need[code] = take_c
            need -= take_c
            remaining_c -= take_c
            if need > 0:
                take_b = min(need, remaining_b, b_cap)
                b_need[code] = take_b
                need -= take_b
                remaining_b -= take_b
        # 若仍有未分配的需求（容量或总量不足），尝试在两侧剩余中继续分配
        if need > 0:
            if remaining_b > 0 and b_cap > b_need[code]:
                add_b = min(need, remaining_b, b_cap - b_need[code])
                b_need[code] += add_b
                remaining_b -= add_b
                need -= add_b
            if need > 0 and remaining_c > 0 and c_cap > c_need[code]:
                add_c = min(need, remaining_c, c_cap - c_need[code])
                c_need[code] += add_c
                remaining_c -= add_c
                need -= add_c

    # 校正阶段：如果总和没有达到目标总量，进行微调
    def total_fix():
        nonlocal remaining_b, remaining_c
        # 当 B 还差时，从 C 可挪到 B 的代码中挪动
        if remaining_b > 0:
            for code in codes:
                b_cap = int(b_cap_map.get(code, 0))
                moveable = max(0, b_cap - b_need[code])
                if c_need[code] > 0 and moveable > 0:
                    mv = min(remaining_b, c_need[code], moveable)
                    b_need[code] += mv
                    c_need[code] -= mv
                    remaining_b -= mv
                    remaining_c += mv  # C 被挪出
                    if remaining_b == 0:
                        break
        # 当 C 还差时，从 B 可挪到 C 的代码中挪动
        if remaining_c > 0:
            for code in codes:
                c_cap = int(c_cap_map.get(code, 0))
                moveable = max(0, c_cap - c_need[code])
                if b_need[code] > 0 and moveable > 0:
                    mv = min(remaining_c, b_need[code], moveable)
                    c_need[code] += mv
                    b_need[code] -= mv
                    remaining_c -= mv
                    remaining_b += mv
                    if remaining_c == 0:
                        break

    total_fix()

    # 最终断言：逐代码一致性与总量一致性
    for code in codes:
        assert b_need[code] + c_need[code] == int(global_target.get(code, 0)), f"{code} 拆分不一致"
    assert sum(b_need.values()) == b_total, f"B拆分和不等于{b_total}"
    assert sum(c_need.values()) == c_total, f"C拆分和不等于{c_total}"
    return b_need, c_need


def build_allocations(template_path: str) -> Tuple[Dict[str, int], Dict[str, int], Dict[str, int]]:
    """生成 B/C 内部三级代码分配，以及与试卷总量一致的全局目标。

    - 读取题型上限：B_total, C_total，试卷总量 exam_total=B+C；
    - 读取 Sheet2 原始目标 targets_raw 与其和 sum_raw；
    - 将 targets_raw 缩放/对齐到 exam_total，得到 global_target；
    - 将 global_target 拆分为 b_need/c_need，并保证逐代码一致性。
    """
    b_total, c_total = read_type_limits(template_path)
    exam_total = int(b_total + c_total)
    targets_raw, sum_raw = read_level3_targets(template_path)
    global_target = scale_targets_to_exam_size(targets_raw, sum_raw, exam_total)
    b_need, c_need = split_targets_into_b_c(global_target, b_total, c_total)
    return b_need, c_need, global_target


def build_allocations_flex(template_path: str, pool_df: pd.DataFrame) -> Tuple[Dict[str, int], Dict[str, int], Dict[str, int]]:
    """
    生成『灵活拆分』下的 B/C 内部分配（函数级注释）。

    - 读取模板中的 B/C 总量与 Sheet2 目标，并对齐到试卷总量；
    - 调用基于题库可用性的拆分函数，得到每个三级代码的 b_need/c_need；
    - 返回 (b_need, c_need, global_target)。
    """
    b_total, c_total = read_type_limits(template_path)
    exam_total = int(b_total + c_total)
    targets_raw, sum_raw = read_level3_targets(template_path)
    global_target = scale_targets_to_exam_size(targets_raw, sum_raw, exam_total)
    b_need, c_need = split_targets_flex_by_availability(pool_df, global_target, b_total, c_total)
    return b_need, c_need, global_target


def parse_tier_reuse(arg_value: str) -> List[float]:
    """
    解析 "--tier-reuse" 参数为复用率上限序列（函数级注释）。

    支持格式："0,0.09,0.15" 或 "0.0;0.09;0.2"，返回有序列表，自动去重与排序。
    若解析失败，回退默认序列 [0.0, 0.09, 0.20]。
    """
    try:
        parts = re.split(r'[;,]', arg_value.strip())
        vals = []
        for p in parts:
            if p:
                vals.append(float(p))
        vals = sorted(set(vals))
        return vals if vals else [0.0, 0.09, 0.20]
    except Exception:
        return [0.0, 0.09, 0.20]


def generate_groups_tiered(pool_df: pd.DataFrame, b_need: Dict[str, int], c_need: Dict[str, int], global_target: Dict[str, int], target_groups: int, tier_limits: List[float], out_dir: Path, attempts_per_group: int = 3) -> Tuple[List[str], List[str], List[Tuple[int, float]]]:
    """
    分层组卷生成流程（函数级注释）。

    目标：尽量达到 target_groups 套；
    层级：
    - 第一级：不允许跨组复用（复用率阈值=0.0）；
    - 第二级：允许复用但复用率 < tier_limits 中的下一档（如 0.09）；
    - 第三级及以上：继续放宽复用率阈值（如 0.15、0.20），直到达到目标或库存上限；

    行为：
    - 每层在不超过题库库存上界的前提下尝试生成；
    - 每个新组支持多次重采样 attempts_per_group 以争取低复用；
    - 返回 (生成的文件路径列表, 异常/拦截原因摘要列表, 复用率标记列表 rate_marks)。
    """
    generated: List[str] = []
    anomalies: List[str] = []
    rate_marks: List[Tuple[int, float]] = []
    used_ids: set = set()
    prev_group_ids: List[set] = []
    total_exam_size = int(sum(b_need.values()) + sum(c_need.values()))
    # 库存上界（不含复用率约束）仅用于提示，不再作为硬上限，以便在高复用层继续生成。
    n_max, limit_desc = compute_max_sets(pool_df, global_target, b_need, c_need)
    anomalies.append(f"库存上界评估 | {limit_desc}")
    cap = int(max(target_groups, 1))

    tier_idx = 0
    while len(generated) < cap and tier_idx < len(tier_limits):
        limit = float(tier_limits[tier_idx])
        forbid = (limit <= 0.0)
        # 生成直到达到 cap 或复用率触顶
        # 首组：尝试生成（若已生成跳过）
        if not generated:
            try:
                g = pick_one_group(pool_df, b_need, c_need, used_ids, forbid_cross_group_reuse=forbid)
                fn = out_dir / 'group_1.xlsx'
                g.to_excel(fn, index=False)
                generated.append(str(fn))
                prev_group_ids.append(set(g['试题ID'].tolist()))
                # 首组与历史组比较的最大复用率定义为 0.0
                rate_marks.append((1, 0.0))
            except Exception as e:
                anomalies.append(f"首组生成失败（{str(e)}）")
                break
        # 后续组
        while len(generated) < cap:
            success = False
            last_max_rate = 0.0
            for _ in range(max(1, attempts_per_group)):
                try:
                    p = pick_one_group(pool_df, b_need, c_need, used_ids, forbid_cross_group_reuse=forbid)
                except Exception as e:
                    anomalies.append(f"选题失败：{str(e)}")
                    success = False
                    break
                cur_ids = set(p['试题ID'].tolist())
                max_pair_rate = compute_pairwise_reuse_rate(cur_ids, prev_group_ids, total_exam_size)
                last_max_rate = max_pair_rate
                if limit > 0.0 and max_pair_rate >= limit:
                    # 超限，尝试重采样
                    success = False
                    continue
                # 通过复用率校验
                fn = out_dir / f'group_{len(generated) + 1}.xlsx'
                p.to_excel(fn, index=False)
                generated.append(str(fn))
                prev_group_ids.append(cur_ids)
                rate_marks.append((len(generated), float(max_pair_rate)))
                success = True
                break
            if not success:
                anomalies.append(f"达到复用率上限：最大={last_max_rate:.4f} ≥ 阈值={limit:.4f}，切换到下一层。")
                break
        tier_idx += 1

    if len(generated) < target_groups:
        anomalies.append(f"未满足目标组数：目标={target_groups}，实际={len(generated)}。可能原因：库存上界或复用率上限拦截。")
    return generated, anomalies, rate_marks


def compute_per_code_upper_bounds(pool: pd.DataFrame, b_need: Dict[str, int], c_need: Dict[str, int]) -> List[Dict[str, int]]:
    """
    计算每个三级代码的“单项可支撑套数上界”（函数级注释）。

    定义：
    - 对于代码 `X`，每套卷需 `b_need[X]` 个 B 类型、`c_need[X]` 个 C 类型（可能为 0）。
    - 代码 `X` 的 B 库存为 `B_cap[X]`，C 库存为 `C_cap[X]`。
    - 上界为三者的最小值：
      n_b = B_cap[X] // b_need[X]（若 b_need[X]>0，否则视为无穷）；
      n_c = C_cap[X] // c_need[X]（若 c_need[X]>0，否则视为无穷）；
      n_total = (B_cap[X]+C_cap[X]) // (b_need[X]+c_need[X])（若总需求>0）。
    - 返回每个代码的 {code, need_b, need_c, cap_b, cap_c, max_sets} 列表，按 max_sets 升序。
    """
    b_cap_map = pool[pool['题型代码'] == 'B'].groupby('3级代码')['试题ID'].count().to_dict()
    c_cap_map = pool[pool['题型代码'] == 'C'].groupby('3级代码')['试题ID'].count().to_dict()
    codes = sorted(set(list(b_need.keys()) + list(c_need.keys())))
    report: List[Dict[str, int]] = []
    for code in codes:
        need_b = int(b_need.get(code, 0))
        need_c = int(c_need.get(code, 0))
        cap_b = int(b_cap_map.get(code, 0))
        cap_c = int(c_cap_map.get(code, 0))
        n_b = (cap_b // need_b) if need_b > 0 else float('inf')
        n_c = (cap_c // need_c) if need_c > 0 else float('inf')
        total_need = need_b + need_c
        n_total = ((cap_b + cap_c) // total_need) if total_need > 0 else float('inf')
        # 计算最终上界（处理无穷）
        candidates = [n_total]
        if n_b != float('inf'):
            candidates.append(int(n_b))
        if n_c != float('inf'):
            candidates.append(int(n_c))
        max_sets = int(max(0, min(candidates))) if candidates else 0
        report.append({
            'code': code,
            'need_b': need_b,
            'need_c': need_c,
            'cap_b': cap_b,
            'cap_c': cap_c,
            'max_sets': max_sets,
        })
    report.sort(key=lambda x: x['max_sets'])
    return report


def verify_global_targets(group_df: pd.DataFrame, global_target: Dict[str, int], total_exam_size: int) -> Dict[str, Tuple[int, int]]:
    """校核整套试卷的三级代码计数是否满足『对齐后全局目标』。

    - 这里的 global_target 已通过对齐/缩放，使得 sum(global_target)=试卷总量；
    - 直接与实际计数比较，无需再次缩放；
    - 返回 {code: (实际count, 目标count)}，仅包含存在差异的代码。
    """
    actual = group_df['3级代码'].value_counts().to_dict()
    diffs = {}
    for code, tgt in global_target.items():
        cnt = int(actual.get(code, 0))
        if cnt != int(tgt):
            diffs[code] = (cnt, int(tgt))
    return diffs


def export_rate_marks(rate_marks: List[Tuple[int, float]], out_dir: Path, qualify_threshold: float = 0.09) -> Path:
    """
    导出分层复用率标记到一个 Excel 工作簿的单独 Sheet（函数级注释）。

    输入：
    - rate_marks：列表 [(组号, 最大跨组复用率)]，按生成顺序排列。
    - out_dir：输出目录。
    - qualify_threshold：判定“合格”的复用率阈值（默认 0.09）。

    行为：
    - 在 out_dir 下生成文件 `reuse_rate_marks.xlsx`；
    - 写入 Sheet 名为 `复用率标记`，包含三列：`组号`、`最大跨组复用率`、`是否合格`；
    - 返回生成文件的路径。
    """
    df = pd.DataFrame(
        [
            {
                '组号': int(idx),
                '最大跨组复用率': float(rate),
                '是否合格': bool(rate < qualify_threshold)
            }
            for idx, rate in rate_marks
        ]
    )
    out_path = out_dir / 'reuse_rate_marks.xlsx'
    with pd.ExcelWriter(out_path, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='复用率标记', index=False)
    return out_path


def export_upper_bounds_report(per_code: List[Dict[str, int]], global_target: Dict[str, int], out_dir: Path) -> Path:
    """
    导出“单项上界报表”与 Sheet2 对齐后的全局目标到 Excel（函数级注释）。

    输入：
    - per_code：由 compute_per_code_upper_bounds 返回的列表，包含每个三级代码的需求、库存与单项上界。
    - global_target：Sheet2 对齐后的全局目标映射 {代码: 每套题数}。
    - out_dir：输出目录。

    行为：
    - 在 out_dir 下生成文件 `diagnostics.xlsx`；
    - 写入两个 Sheet：
      1) `单项上界报表`：列为 `3级代码`、`需求B`、`需求C`、`库存B`、`库存C`、`单项上界`；
      2) `Sheet2对齐目标`：列为 `3级代码`、`每套目标题数`；
    - 返回生成文件的路径。
    """
    df_bounds = pd.DataFrame([
        {
            '3级代码': row['code'],
            '需求B': row['need_b'],
            '需求C': row['need_c'],
            '库存B': row['cap_b'],
            '库存C': row['cap_c'],
            '单项上界': row['max_sets'],
        }
        for row in per_code
    ])
    df_targets = pd.DataFrame([
        {'3级代码': code, '每套目标题数': int(cnt)} for code, cnt in global_target.items()
    ])
    out_path = out_dir / 'diagnostics.xlsx'
    with pd.ExcelWriter(out_path, engine='openpyxl') as writer:
        df_bounds.to_excel(writer, sheet_name='单项上界报表', index=False)
        df_targets.to_excel(writer, sheet_name='Sheet2对齐目标', index=False)
    return out_path


def export_combined_groups(out_dir: Path, combined_name: str = 'all_groups_single.xlsx', sheet_name: str = '全部试卷合并') -> Path:
    """
    合并已生成的 14 套（或指定套数）试卷到一个 Excel 的单个工作表（函数级注释）。

    输入：
    - out_dir：组卷输出目录，包含 `group_*.xlsx` 文件。
    - combined_name：合并输出文件名，默认 `all_groups_single.xlsx`。
    - sheet_name：工作表名称，默认 `全部试卷合并`。

    行为：
    - 读取 out_dir 下的所有 `group_*.xlsx`，按组号排序；
    - 逐文件读取第一个工作表，新增列 `组号` 与 `在试卷顺序`（行号从 1 开始）；
    - 合并为一个 DataFrame；
    - 若存在 `apply_excel_template_style`，使用中文单行表头样式导出；否则回退为 pandas 默认写出；
    - 返回生成文件的路径。
    """
    from glob import glob
    group_files = sorted(glob(str(out_dir / 'group_*.xlsx')), key=lambda p: int(re.findall(r"group_(\d+)\.xlsx$", os.path.basename(p))[0]))
    if not group_files:
        # 若不存在生成文件，返回预期路径但不创建
        return out_dir / combined_name
    frames: List[pd.DataFrame] = []
    for f in group_files:
        try:
            df = pd.read_excel(f, sheet_name=0)
        except Exception:
            # 若读取失败，跳过此文件
            continue
        # 提取组号
        m = re.search(r"group_(\d+)\.xlsx$", os.path.basename(f))
        group_id = int(m.group(1)) if m else 0
        # 在试卷顺序列（1..N）
        order_col = list(range(1, len(df) + 1))
        df = df.copy()
        df['组号'] = group_id
        if '在试卷顺序' not in df.columns:
            df['在试卷顺序'] = order_col
        frames.append(df)

    all_df = pd.concat(frames, axis=0, ignore_index=True) if frames else pd.DataFrame()
    out_path = out_dir / combined_name
    # 确保目录存在
    os.makedirs(out_dir, exist_ok=True)
    if apply_excel_template_style is not None and not all_df.empty:
        # 使用模板样式导出
        apply_excel_template_style(all_df, str(out_path), sheet_name=sheet_name)
    else:
        # 退回到默认导出
        with pd.ExcelWriter(out_path, engine='openpyxl') as writer:
            all_df.to_excel(writer, sheet_name=sheet_name, index=False)
    return out_path


def main():
    """命令行入口：读取两份Excel，生成一套试卷并输出校验摘要。

    用法：
    python tools/auto_test_simplified.py <模板.xlsx> <题库.xlsx> [组数] [输出目录]
    - 若未提供路径，默认使用 uploads/简化版数据表 下的两份文件；
    - 组数默认1，只生成一套用于验证算法一致性；
    - 可选第4参数指定输出目录；也支持 `--out=PATH` 或 `--output=PATH`。
    """
    ROOT = Path(__file__).resolve().parent.parent
    default_template = ROOT / 'uploads' / '简化版数据表' / 'Paper-Compilation-Template_SPCT-4-LL.xlsx'
    default_pool = ROOT / 'uploads' / '简化版数据表' / 'Question-Bank-Template_SPCT-4-LL.xlsx'

    template_path = Path(sys.argv[1]) if len(sys.argv) >= 2 and sys.argv[1].lower().endswith('.xlsx') else default_template
    pool_path = Path(sys.argv[2]) if len(sys.argv) >= 3 and sys.argv[2].lower().endswith('.xlsx') else default_pool
    groups = 1
    out_dir_arg: Path = None
    # 解析第3/第4参数与 --out/--output 标志
    if len(sys.argv) >= 4:
        # 第3参数优先视为组数（纯数字）
        try:
            groups = int(sys.argv[3])
        except Exception:
            groups = 1
    if len(sys.argv) >= 5:
        try:
            out_dir_arg = Path(sys.argv[4])
        except Exception:
            out_dir_arg = None
    # 支持 --out=PATH / --output=PATH / --groups=N / --max-reuse-rate=FLOAT / --flex-split / --tiered / --tier-reuse=LIST / --attempts-per-group=N / --export-rate / --qualify-threshold=FLOAT
    for arg in sys.argv[1:]:
        if isinstance(arg, str) and (arg.startswith('--out=') or arg.startswith('--output=')):
            try:
                out_dir_arg = Path(arg.split('=', 1)[1])
            except Exception:
                pass
        if isinstance(arg, str) and arg.startswith('--groups='):
            try:
                groups = int(arg.split('=', 1)[1])
            except Exception:
                groups = 1
    max_reuse_rate = 0.0
    flex_split = False
    tiered = False
    tier_limits: List[float] = []
    attempts_per_group = 3
    export_rate = False
    export_diagnostics = False
    export_combined = False
    combined_name = 'all_groups_single.xlsx'
    qualify_threshold = 0.09
    for arg in sys.argv[1:]:
        if isinstance(arg, str) and arg.startswith('--max-reuse-rate='):
            try:
                max_reuse_rate = float(arg.split('=', 1)[1])
            except Exception:
                max_reuse_rate = 0.0
        if isinstance(arg, str) and arg == '--flex-split':
            flex_split = True
        if isinstance(arg, str) and arg == '--tiered':
            tiered = True
        if isinstance(arg, str) and arg.startswith('--tier-reuse='):
            tier_limits = parse_tier_reuse(arg.split('=', 1)[1])
        if isinstance(arg, str) and arg.startswith('--attempts-per-group='):
            try:
                attempts_per_group = int(arg.split('=', 1)[1])
            except Exception:
                attempts_per_group = 3
        if isinstance(arg, str) and arg == '--export-rate':
            export_rate = True
        if isinstance(arg, str) and arg == '--export-diagnostics':
            export_diagnostics = True
        if isinstance(arg, str) and arg == '--export-combined':
            export_combined = True
        if isinstance(arg, str) and arg.startswith('--combined-name='):
            try:
                combined_name = arg.split('=', 1)[1]
            except Exception:
                combined_name = 'all_groups_single.xlsx'
        if isinstance(arg, str) and arg.startswith('--qualify-threshold='):
            try:
                qualify_threshold = float(arg.split('=', 1)[1])
            except Exception:
                qualify_threshold = 0.09

    pool_df = load_pool(str(pool_path))
    if flex_split:
        b_need, c_need, global_target = build_allocations_flex(str(template_path), pool_df)
    else:
        b_need, c_need, global_target = build_allocations(str(template_path))
    print(f"模板: {template_path}")
    print(f"题库: {pool_path}")
    print(f"B/C 上限: B={sum(b_need.values())}, C={sum(c_need.values())}")
    if flex_split:
        print("拆分模式: 按可用性灵活分配 B/C（--flex-split）")
    # 打印单项上界报表
    per_code = compute_per_code_upper_bounds(pool_df, b_need, c_need)
    print("—— 单项上界报表（每个三级代码独立可支撑套数）——")
    for row in per_code:
        print(f"{row['code']}: 上界={row['max_sets']} | 需求 B/C={row['need_b']}/{row['need_c']} | 库存 B/C={row['cap_b']}/{row['cap_c']}")
    if 'export_diagnostics' in locals() and export_diagnostics:
        diag_path = export_upper_bounds_report(per_code, global_target, out_dir_arg if out_dir_arg else (ROOT / 'unique_papers_auto_test'))
        print(f"已导出上界报表到: {diag_path}")
    print(f"Sheet2 对齐后全局目标(总量={sum(global_target.values())}): {json.dumps(global_target, ensure_ascii=False)}")
    print(f"题库记录数(过滤后): {len(pool_df)}")

    out_dir = out_dir_arg if out_dir_arg else (ROOT / 'unique_papers_auto_test')
    os.makedirs(out_dir, exist_ok=True)
    used_ids: set = set()
    generated: List[str] = []
    prev_group_ids: List[set] = []

    if tiered:
        # 分层组卷：按复用率阈值序列逐层尝试
        if not tier_limits:
            # 默认分层复用率策略：先零复用，再合格阈值，最后放宽
            tier_limits = [0.0, qualify_threshold, 0.20]
        print(f"分层组卷: 复用率阈值序列={tier_limits}")
        files, anomalies, rate_marks = generate_groups_tiered(pool_df, b_need, c_need, global_target, groups, tier_limits, out_dir, attempts_per_group=attempts_per_group)
        generated.extend(files)
        # 首套校核（若至少生成了一套）
        if generated:
            first = pd.read_excel(generated[0])
            total_exam_size = int(sum(b_need.values()) + sum(c_need.values()))
            diffs = verify_global_targets(first, global_target, total_exam_size)
            print("—— 生成完成 ——")
            print(f"输出文件: {generated[0]}")
            if diffs:
                print("存在与对齐后全局目标不一致的代码: ")
                for code, (cnt, tgt) in diffs.items():
                    print(f"  {code}: 实际 {cnt}，目标 {tgt}")
            else:
                print("逐代码一致性满足（全局目标与实际完全一致）。")
        if anomalies:
            print("—— 异常/拦截原因 ——")
            for msg in anomalies:
                print(msg)
        if rate_marks:
            print("—— 分层复用率标记 ——")
            for idx, r in rate_marks:
                status = "(合格)" if r < qualify_threshold else "(不合格)"
                print(f"  Group {idx}: 最大跨组复用率={r:.4f} {status}")
            if export_rate:
                out_path = export_rate_marks(rate_marks, out_dir, qualify_threshold=qualify_threshold)
                print(f"已导出复用率标记到: {out_path}")
        if export_diagnostics:
            diag_path = export_upper_bounds_report(per_code, global_target, out_dir)
            print(f"已导出上界报表到: {diag_path}")
        if export_combined:
            combined_path = export_combined_groups(out_dir, combined_name=combined_name, sheet_name='全部试卷合并')
            print(f"已导出合并单页到: {combined_path}")
    else:
        # 保持原有单层逻辑
        picked = pick_one_group(pool_df, b_need, c_need, used_ids, forbid_cross_group_reuse=(max_reuse_rate <= 0.0))
        assert picked['题型代码'].value_counts().get('B', 0) == sum(b_need.values())
        assert picked['题型代码'].value_counts().get('C', 0) == sum(c_need.values())
        total_exam_size = int(sum(b_need.values()) + sum(c_need.values()))
        diffs = verify_global_targets(picked, global_target, total_exam_size)
        fname = out_dir / 'group_1.xlsx'
        picked.to_excel(fname, index=False)
        generated.append(str(fname))
        prev_group_ids.append(set(picked['试题ID'].tolist()))
        print("—— 生成完成 ——")
        print(f"输出文件: {fname}")
        if diffs:
            print("存在与对齐后全局目标不一致的代码: ")
            for code, (cnt, tgt) in diffs.items():
                print(f"  {code}: 实际 {cnt}，目标 {tgt}")
        else:
            print("逐代码一致性满足（全局目标与实际完全一致）。")
        # 评估最大可生成套数，使用实际的 b_need/c_need 拆分
        n_max, limit_desc = compute_max_sets(pool_df, global_target, b_need, c_need)
        print(f"可生成的最大套数（含首套）N={n_max} | {limit_desc}")
        if n_max > 1:
            for g in range(2, n_max + 1):
                p = pick_one_group(pool_df, b_need, c_need, used_ids, forbid_cross_group_reuse=(max_reuse_rate <= 0.0))
                cur_ids = set(p['试题ID'].tolist())
                max_pair_rate = compute_pairwise_reuse_rate(cur_ids, prev_group_ids, total_exam_size)
                if max_reuse_rate > 0.0 and max_pair_rate >= max_reuse_rate:
                    print(f"达到试题复用率上限：当前最大复用率={max_pair_rate:.4f} ≥ 设定上限={max_reuse_rate:.4f}，停止生成后续组。")
                    break
                fn = out_dir / f'group_{g}.xlsx'
                p.to_excel(fn, index=False)
                generated.append(str(fn))
                prev_group_ids.append(cur_ids)
                print(f"—— 生成完成 ——\n输出文件: {fn}")
        if export_combined:
            combined_path = export_combined_groups(out_dir, combined_name=combined_name, sheet_name='全部试卷合并')
            print(f"已导出合并单页到: {combined_path}")
    print('\n===== 自动测试完成，文件列表 =====')
    for f in generated:
        print(f)


if __name__ == '__main__':
    main()