import sys
import json
import pandas as pd
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker
from pathlib import Path

# 修复路径以便导入项目根下的 models
ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.append(str(ROOT))

from models import Paper, PaperQuestion


def parse_template_level3(template_path: str):
    # 与生成脚本保持一致的解析方式：按列名读取Sheet2
    xls = pd.ExcelFile(template_path, engine='openpyxl')
    try:
        df2 = pd.read_excel(xls, sheet_name='知识点分布', dtype=str)
    except Exception:
        df2 = None
        for cand in ['Sheet2', 'sheet2', 'SHEET2']:
            try:
                df2 = pd.read_excel(xls, sheet_name=cand, dtype=str)
                break
            except Exception:
                continue
        if df2 is None:
            df2 = pd.DataFrame(columns=['3级代码','3级比重(%)'])
    df2 = df2.fillna('')
    # 列名映射以兼容变体
    if '3级代码' not in df2.columns or '3级比重(%)' not in df2.columns:
        mapping = {}
        for col in df2.columns:
            sc = str(col)
            if '3级代码' in sc or '三级代码' in sc or '知识点代码' in sc:
                mapping[col] = '3级代码'
            if '3级比重' in sc or '比例' in sc or '%' in sc or '占比' in sc:
                mapping[col] = '3级比重(%)'
        if mapping:
            df2 = df2.rename(columns=mapping)
    dist = {}
    for _, row in df2.iterrows():
        code = str(row.get('3级代码','')).strip()
        ratio = str(row.get('3级比重(%)','')).strip()
        if not code or code.count('-') != 2:
            continue
        try:
            s = ratio.replace('％','%').strip()
            if s.endswith('%'):
                s = s[:-1]
            s = s.replace(' ', '')
            dist[code] = float(s)
        except Exception:
            # 宽松处理：尝试在本行寻找可解析的数字
            candidates = [x for x in row.tolist() if str(x).strip().replace('％','%').replace('%','').replace('.', '', 1).isdigit()]
            if candidates:
                try:
                    dist[code] = float(str(candidates[-1]).strip().replace('％','%').replace('%',''))
                except Exception:
                    dist[code] = 0.0
            else:
                dist[code] = 0.0
    return dist


def compute_targets(dist: dict, total: int):
    # 百分比 -> 整数目标（向下取整+最大余数法补足）
    if not dist:
        return {}
    exact = {k: (v / 100.0) * total for k, v in dist.items()}
    base = {k: int(v) for k, v in exact.items()}
    allocated = sum(base.values())
    remaining = total - allocated
    if remaining > 0:
        rema = sorted([(k, exact[k] - base[k]) for k in base.keys()], key=lambda x: x[1], reverse=True)
        if not rema:
            return base
        for i in range(remaining):
            k = rema[i % len(rema)][0]
            base[k] += 1
    return base


def get_last_paper_counts(session):
    paper = session.query(Paper).order_by(Paper.created_at.desc()).first()
    if not paper:
        print("No paper found")
        sys.exit(0)
    qs = session.query(PaperQuestion).filter(PaperQuestion.paper_id == paper.id).all()
    counts = {}
    for pq in qs:
        parts = pq.question_id.split('-')
        if len(parts) >= 9:
            code = f"{parts[4]}-{parts[5]}-{parts[6]}"
            counts[code] = counts.get(code, 0) + 1
    return paper, counts


def main():
    if len(sys.argv) < 2:
        print("Usage: python tools/compare_paper_vs_template.py <template_path>")
        sys.exit(1)
    template_path = sys.argv[1]
    dist = parse_template_level3(template_path)
    # 选择数据库路径（与其他工具保持一致）
    if (ROOT / 'data' / 'phrl.db').exists():
        db_url = f"sqlite:///{ROOT / 'data' / 'phrl.db'}"
    elif (ROOT / 'local_dev.db').exists():
        db_url = f"sqlite:///{ROOT / 'local_dev.db'}"
    else:
        db_url = "sqlite:///local_dev.db"
    engine = create_engine(db_url)
    Session = sessionmaker(bind=engine)
    session = Session()
    paper, counts = get_last_paper_counts(session)
    total = sum(counts.values())
    targets = compute_targets(dist, total)

    print(f"Paper ID: {paper.id}\nName: {paper.name}\nTotal: {total}")
    print("code\t目标\t实际\t差异")
    diff_sum = 0
    for code in sorted(set(list(targets.keys()) + list(counts.keys()))):
        t = targets.get(code, 0)
        a = counts.get(code, 0)
        d = a - t
        diff_sum += abs(d)
        print(f"{code}\t{t}\t{a}\t{d}")
    print(f"\n差异绝对值合计: {diff_sum}")
    if diff_sum == 0:
        print("✅ 与模板需求完全一致")
    else:
        print("⚠️ 与模板需求不一致，请检查分配与题库可用量")


if __name__ == '__main__':
    main()