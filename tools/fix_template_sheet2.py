import pandas as pd
from pathlib import Path
from typing import Dict, List, Tuple
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker
import sys

# 路径配置
ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.append(str(ROOT))
SRC = ROOT / "uploads" / "Paper-Compilation-Template_SPCT-4-LL.xlsx"
DST = ROOT / "uploads" / "Paper-Compilation-Template_SPCT-4-LL_fixed.xlsx"

# 数据库选择（与项目保持一致）
DB_PATH_DATA = ROOT / 'data' / 'phrl.db'
DB_PATH_LOCAL = ROOT / 'local_dev.db'
db_url = f"sqlite:///{DB_PATH_DATA}" if DB_PATH_DATA.exists() else f"sqlite:///{DB_PATH_LOCAL}"
engine = create_engine(db_url)
SessionLocal = sessionmaker(bind=engine)

# 推荐的C题型目标分配（按30题）及对应百分比（相对于整卷100题）
recommended_counts_c = {
    "A-B-C": 8,
    "B-B-A": 6,
    "A-A-A": 3,
    "B-A-D": 3,
    "B-B-B": 3,
    "A-A-B": 2,
    "B-A-A": 2,
    "B-A-E": 1,
    "A-B-D": 1,
    "A-B-E": 1,
}
C_TOTAL = 30
B_TOTAL = 70

BLOCKING_CODES = [
    "B-B-D", "B-C-B", "B-C-C", "B-B-C", "B-C-D", "B-C-E",
    "B-D-A", "B-D-B", "B-D-C", "B-D-D", "B-D-E", "B-E-A", "B-E-B"
]


def load_sheet1() -> pd.DataFrame:
    xls = pd.ExcelFile(SRC, engine='openpyxl')
    try:
        df1 = pd.read_excel(xls, sheet_name='题型分布', dtype=str)
    except Exception:
        for cand in ['Sheet1', 'sheet1', 'SHEET1']:
            try:
                df1 = pd.read_excel(xls, sheet_name=cand, dtype=str)
                break
            except Exception:
                df1 = None
        if df1 is None:
            raise RuntimeError('无法读取Sheet1: 题型分布')
    return df1.fillna("")


def get_bank_types(df1: pd.DataFrame) -> Tuple[List[str], List[str]]:
    # 识别列名
    type_col = None
    for cand in ['题型', '题型代码']:
        if cand in df1.columns:
            type_col = cand
            break
    if not type_col:
        raise RuntimeError('题型分布表缺少列: 题型 或 题型代码')
    bank_col = '题库名称' if '题库名称' in df1.columns else None
    if not bank_col:
        raise RuntimeError('题型分布表缺少列: 题库名称')
    banks_b, banks_c = [], []
    for _, r in df1.iterrows():
        bank = str(r[bank_col]).strip()
        t = str(r[type_col]).strip()
        if not bank or not t:
            continue
        prefix = t.split('（')[0].strip()
        if prefix.upper() == 'B':
            banks_b.append(bank)
        elif prefix.upper() == 'C':
            banks_c.append(bank)
    # 去重
    banks_b = sorted(set(banks_b))
    banks_c = sorted(set(banks_c))
    return banks_b, banks_c


def fetch_level3_counts(session, banks: List[str], type_prefix: str) -> Dict[str, int]:
    from models import Question, QuestionBank
    if not banks:
        return {}
    totals: Dict[str, int] = {}
    for bank in banks:
        qset = session.query(Question).join(QuestionBank).filter(
            QuestionBank.题库名称 == bank,
            Question.question_type_code.like(f"{type_prefix}%")
        ).all()
        for q in qset:
            try:
                parts = q.id.split('-')
                if len(parts) >= 9:
                    code = f"{parts[4]}-{parts[5]}-{parts[6]}"
                    totals[code] = totals.get(code, 0) + 1
            except Exception:
                continue
    return totals


def distribute_b_codes(b_counts: Dict[str, int], target_total: int = B_TOTAL, top_n: int = 15) -> Dict[str, float]:
    if not b_counts:
        return {}
    # 选择可用量最多的TopN代码
    sorted_codes = sorted(b_counts.items(), key=lambda kv: kv[1], reverse=True)[:top_n]
    total_avail = sum(cnt for _, cnt in sorted_codes)
    if total_avail == 0:
        return {}
    # 按可用量比例分配到70%
    raw = {code: (cnt / total_avail) * 100.0 * (target_total / 100.0) for code, cnt in sorted_codes}
    # 四舍五入并修正和为70
    rounded = {code: round(val, 2) for code, val in raw.items()}
    sum_rounded = sum(rounded.values())
    diff = round(target_total - sum_rounded, 2)
    if abs(diff) >= 0.01 and rounded:
        # 将差值加到第一个代码上以平衡总和
        first_code = sorted_codes[0][0]
        rounded[first_code] = round(rounded[first_code] + diff, 2)
    return rounded


def build_fixed_sheet2(df1: pd.DataFrame, session) -> pd.DataFrame:
    banks_b, banks_c = get_bank_types(df1)
    b_counts = fetch_level3_counts(session, banks_b, 'B')
    # C的代码直接使用推荐分配（总和30）
    c_percent = {code: float(cnt) for code, cnt in recommended_counts_c.items()}
    # B的代码按可用量分配到70
    b_percent = distribute_b_codes(b_counts, target_total=B_TOTAL, top_n=15)

    rows = []
    # 添加C题型建议代码（相对于100题的百分比）
    for code, pct in c_percent.items():
        rows.append({'3级代码': code, '3级比重(%)': pct})
    # 添加B题型Top代码分配（总和70）
    for code, pct in b_percent.items():
        # 避免与C建议重复代码的冲突，若重复则累加
        existing = next((r for r in rows if r['3级代码'] == code), None)
        if existing:
            existing['3级比重(%)'] = round(existing['3级比重(%)'] + pct, 2)
        else:
            rows.append({'3级代码': code, '3级比重(%)': pct})
    # 明确阻塞代码设为0（便于可视化与校验）
    for code in BLOCKING_CODES:
        if not any(r['3级代码'] == code for r in rows):
            rows.append({'3级代码': code, '3级比重(%)': 0.0})

    df2 = pd.DataFrame(rows, columns=['3级代码', '3级比重(%)'])
    # 最终校验总和为100
    total_pct = round(df2['3级比重(%)'].sum(), 2)
    if abs(total_pct - 100.0) >= 0.01 and len(df2) > 0:
        # 调整第一行以匹配100
        df2.at[0, '3级比重(%)'] = round(df2.at[0, '3级比重(%)'] + (100.0 - total_pct), 2)
    return df2


def main():
    session = SessionLocal()
    try:
        df1 = load_sheet1()
        df2 = build_fixed_sheet2(df1, session)
        # 写入新文件
        with pd.ExcelWriter(DST, engine='openpyxl') as writer:
            df1.to_excel(writer, sheet_name='题型分布', index=False)
            df2.to_excel(writer, sheet_name='知识点分布', index=False)
        print(f"写入完成: {DST}")
        print("新Sheet2总比重:", round(df2['3级比重(%)'].sum(), 2))
        print("新Sheet2预览前25行:")
        print(df2.head(25).to_string(index=False))
    finally:
        session.close()


if __name__ == '__main__':
    main()