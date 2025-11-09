from pathlib import Path
import sys
from typing import Dict, List, Tuple

# Ensure project root on path
ROOT = Path(__file__).resolve().parent.parent
sys.path.append(str(ROOT))

import pandas as pd
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker
# Setup DB session without importing app (avoids importing paper_generator)
DB_PATH_DATA = ROOT / 'data' / 'phrl.db'
DB_PATH_LOCAL = ROOT / 'local_dev.db'
db_url = f"sqlite:///{DB_PATH_DATA}" if DB_PATH_DATA.exists() else f"sqlite:///{DB_PATH_LOCAL}"
engine = create_engine(db_url)
SessionLocal = sessionmaker(bind=engine)

from models import Question, QuestionBank
from app import get_latest_template_path

# 使用与模板生成脚本一致的默认路径（改为优先使用最新上传的 SPCT 规则文件）
# 函数级注释：本模块默认从项目根目录的 uploads\Paper-Compilation-Template_SPCT-4-LL.xlsx 读取模板，
# 同时仍支持通过命令行参数 --sheet 显式指定路径；避免误读旧版 RLZY 模板。
EXCEL_PATH = get_latest_template_path()


def parse_template(path: str):
    """解析模板：Sheet1题型分布与Sheet2知识点分布（容错双语/变体列头）。"""
    xls = pd.ExcelFile(path, engine='openpyxl')
    # Sheet1: 题型分布
    df1 = pd.read_excel(xls, sheet_name='题型分布', dtype=str)
    df1 = df1.fillna('')
    # 使用中文表头，兼容'题型'或'题型代码'
    type_col = '题型' if '题型' in df1.columns else ('题型代码' if '题型代码' in df1.columns else None)
    required_cols_s1 = ['题库名称', type_col, '题量', '分值'] if type_col else []
    for col in required_cols_s1:
        if col not in df1.columns:
            raise ValueError(f"题型分布表缺少列: {col}")
    paper_structure = []
    for _, row in df1.iterrows():
        bank = str(row['题库名称']).strip()
        qtype = str(row[type_col]).strip()
        if not bank or not qtype:
            continue
        try:
            count = int(str(row['题量']).strip())
        except Exception:
            continue
        try:
            score = float(str(row['分值']).strip())
        except Exception:
            score = 1.0
        paper_structure.append({
            'question_bank_name': bank,
            'question_type': qtype,  # 保留完整题型字符串，如 'B（单选题）'
            'count': count,
            'score_per_question': score,
        })

    # Sheet2: 知识点分布（容错不同命名）
    df2 = None
    for cand in ['知识点分布', 'Sheet2', 'sheet2', 'SHEET2']:
        try:
            df2 = pd.read_excel(xls, sheet_name=cand, dtype=str)
            break
        except Exception:
            continue
    if df2 is None:
        # 兜底使用第二个或第一个工作表
        sheet_name = xls.sheet_names[1] if len(xls.sheet_names) > 1 else xls.sheet_names[0]
        df2 = pd.read_excel(xls, sheet_name=sheet_name, dtype=str)
    df2 = df2.fillna('')
    # 标准列名
    if '3级代码' not in df2.columns or '3级比重(%)' not in df2.columns:
        # 尝试映射可能的别名
        mapping = {}
        for col in df2.columns:
            c = str(col)
            if '3级代码' in c or '三级代码' in c or 'Level3Code' in c:
                mapping[col] = '3级代码'
            if '3级比重' in c or '三级比重' in c or 'Level3Proportion' in c or '3级比重%' in c:
                mapping[col] = '3级比重(%)'
        if mapping:
            df2 = df2.rename(columns=mapping)
    knowledge_distribution = {}
    for _, row in df2.iterrows():
        code = str(row.get('3级代码','')).strip()
        ratio = str(row.get('3级比重(%)','')).strip()
        if not code or not ratio:
            continue
        # 支持 '50', '50%', ' 50 % '
        s = ratio.strip().replace('％','%')
        if s.endswith('%'):
            s = s[:-1]
        s = s.replace(' ', '')
        try:
            knowledge_distribution[code] = float(s)
        except Exception:
            continue
    return paper_structure, knowledge_distribution


def get_level3_code(qid: str) -> str:
    try:
        parts = str(qid).split('-')
        if len(parts) >= 9:
            return f"{parts[4]}-{parts[5]}-{parts[6]}"
    except Exception:
        pass
    return ""


def normalize_distribution(dist: Dict[str, float]) -> Dict[str, float]:
    # Normalize percentages to sum to 100 if needed
    total = sum([v for v in dist.values() if isinstance(v, (int, float))])
    if total <= 0:
        return {k: 0.0 for k in dist}
    # If already close to 100, keep as-is
    if abs(total - 100.0) < 1e-6:
        return dist
    return {k: (v / total) * 100.0 for k, v in dist.items()}


def allocate_counts_by_ratio(ratio: Dict[str, float], total_count: int) -> Dict[str, int]:
    # Deterministic proportional allocation with remainder handling
    if total_count <= 0 or not ratio:
        return {k: 0 for k in ratio}
    norm = normalize_distribution(ratio)
    raw: Dict[str, float] = {k: (norm[k] / 100.0) * total_count for k in norm}
    base: Dict[str, int] = {k: int(raw[k]) for k in raw}
    remainder = total_count - sum(base.values())
    if remainder > 0:
        # sort by fractional part desc, then by %-weight desc, then code lexicographically
        order = sorted(
            norm.keys(),
            key=lambda k: (raw[k] - int(raw[k]), norm[k], k),
            reverse=True,
        )
        for k in order:
            if remainder <= 0:
                break
            base[k] += 1
            remainder -= 1
    elif remainder < 0:
        # remove from lowest fractional part first
        order = sorted(
            norm.keys(),
            key=lambda k: (raw[k] - int(raw[k]), norm[k], k),
        )
        for k in order:
            if remainder >= 0:
                break
            if base[k] > 0:
                base[k] -= 1
                remainder += 1
    return base


def count_availability_for_types(session, bank_name: str, codes: List[str], types: List[str]) -> Dict[str, Dict[str, Dict[str, int]]]:
    result: Dict[str, Dict[str, Dict[str, int]]] = {t: {c: {'unused': 0, 'used': 0, 'total': 0} for c in codes} for t in types}
    for t in types:
        qlist: List[Question] = (
            session.query(Question)
            .join(QuestionBank, Question.question_bank_id == QuestionBank.id)
            .filter(QuestionBank.题库名称 == str(bank_name))
            .filter(Question.question_type_code.like(f"{t}%"))
            .all()
        )
        for q in qlist:
            code3 = get_level3_code(q.id)
            if code3 in result[t]:
                if getattr(q, 'is_used', False):
                    result[t][code3]['used'] += 1
                else:
                    result[t][code3]['unused'] += 1
                result[t][code3]['total'] += 1
    return result


def main():
    session = SessionLocal()
    try:
        paper_structure, knowledge_distribution = parse_template(EXCEL_PATH)
        if not paper_structure:
            print("[Error] 模板Sheet1未解析到题型分布")
            return
        bank_name = paper_structure[0]['question_bank_name']
        # 仅关注模板Sheet2出现的三级代码
        codes = list(knowledge_distribution.keys())
        # 类型总题量
        type_totals: Dict[str, int] = {}
        for r in paper_structure:
            qtype = str(r['question_type']).split('（')[0].strip()  # 'B' or 'C'
            type_totals[qtype] = type_totals.get(qtype, 0) + int(r['count'])
        total_B = type_totals.get('B', 0)
        total_C = type_totals.get('C', 0)

        # 诊断可用量
        types = ['B', 'C']
        availability = count_availability_for_types(session, bank_name, codes, types)

        # 计算按比例对C题型的分配需求
        allocated_C = allocate_counts_by_ratio(knowledge_distribution, total_C)

        # 输出诊断
        print(f"模板: {EXCEL_PATH}")
        print(f"题库: {bank_name}")
        print(f"题型总量: B={total_B}, C={total_C}")

        # 表头
        print("\n=== 详细诊断表（按Sheet2三级代码）===")
        print("代码\tC_需配数\tC_未用\tC_已用\tC_总\tC_缺口\t|\tB_未用\tB_已用\tB_总")
        shortages: List[Tuple[str, int, int]] = []  # (code, need, unused)
        for code in codes:
            c_need = allocated_C.get(code, 0)
            c_unused = availability['C'][code]['unused'] if 'C' in availability and code in availability['C'] else 0
            c_used = availability['C'][code]['used'] if 'C' in availability and code in availability['C'] else 0
            c_total = availability['C'][code]['total'] if 'C' in availability and code in availability['C'] else 0
            c_gap = max(c_need - c_unused, 0)
            if c_gap > 0:
                shortages.append((code, c_need, c_unused))
            b_unused = availability['B'][code]['unused'] if 'B' in availability and code in availability['B'] else 0
            b_used = availability['B'][code]['used'] if 'B' in availability and code in availability['B'] else 0
            b_total = availability['B'][code]['total'] if 'B' in availability and code in availability['B'] else 0
            print(f"{code}\t{c_need}\t{c_unused}\t{c_used}\t{c_total}\t{c_gap}\t|\t{b_unused}\t{b_used}\t{b_total}")

        # 汇总并识别阻塞代码
        total_need_C = sum(allocated_C.values())
        total_unused_C = sum(availability['C'][c]['unused'] for c in codes) if 'C' in availability else 0
        print(f"\nC题型总需求(按比例): {total_need_C}，C题型未使用可用: {total_unused_C}")

        blocking_shortages = [s for s in shortages if s[1] > s[2]]
        blocking_shortages_sorted = sorted(blocking_shortages, key=lambda x: (x[1] - x[2], x[1]), reverse=True)
        print("\n=== 阻塞C题型完成的三级代码（需配数>未用可用）===")
        if not blocking_shortages_sorted:
            print("无阻塞代码，理论上C题型按当前Sheet2可完成")
        else:
            for code, need, unused in blocking_shortages_sorted:
                print(f"{code} | 需配: {need} | 未用: {unused} | 缺口: {need - unused}")

        # 推荐可替换/扩充的代码（按C题型未用可用量排序）
        top_available_C = sorted([(c, availability['C'][c]['unused']) for c in codes], key=lambda x: x[1], reverse=True)
        print("\n=== 推荐在Sheet2中增加比重的代码（C题型未用量高）===")
        for code, unused in top_available_C[:10]:
            print(f"{code}: C未用可用 {unused}")

        # 调整建议
        print("\n=== 模板调整建议（针对Sheet2）===")
        if blocking_shortages_sorted:
            print("1) 将上述阻塞代码的比重下调至与未用可用量匹配，或暂时置0。")
            print("2) 将比重转移到C题型未用可用量较高的代码（上表Top 10）以保证C题型可达{0}题。".format(total_C))
            print("3) 若需保持现有比重结构，建议放宽约束：允许同题型跨三级代码补齐，以满足题量。")
        else:
            print("当前Sheet2与C题型总量匹配良好，如仍无法生成，需检查代码匹配逻辑或过滤条件。")

    finally:
        session.close()


if __name__ == "__main__":
    main()