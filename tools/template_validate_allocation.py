import sys
from pathlib import Path
from collections import defaultdict
import pandas as pd
import os, json

ROOT = Path(__file__).resolve().parent.parent
sys.path.append(str(ROOT))  # 确保可以导入项目根的models

info_file = ROOT / 'uploads' / '.template_info.json'
latest_file = ROOT / 'uploads' / 'latest_template.xlsx'
try:
    if info_file.exists():
        info = json.load(open(info_file, 'r', encoding='utf-8'))
        p = info.get('path')
        if p and os.path.exists(p):
            XLSX_PATH = Path(p)
        else:
            XLSX_PATH = latest_file
    else:
        XLSX_PATH = latest_file
except Exception:
    XLSX_PATH = latest_file
# BANK_NAME 从模板Sheet1中解析，不再硬编码
BANK_NAME = None

TOTAL = 100
if len(sys.argv) >= 2:
    try:
        TOTAL = int(sys.argv[1])
    except:
        pass

# 解析模板第二张表，提取3级代码与比重
xl = pd.ExcelFile(XLSX_PATH)
# 解析Sheet1题型分布，提取题库名称作为 BANK_NAME
try:
    df1 = xl.parse('题型分布', dtype=str).fillna('')
except Exception:
    df1 = xl.parse(xl.sheet_names[0], dtype=str).fillna('')
if '题库名称' in df1.columns and not df1.empty:
    BANK_NAME = str(df1.iloc[0]['题库名称']).strip()
else:
    BANK_NAME = '默认题库'
sheet_name = xl.sheet_names[1] if len(xl.sheet_names) > 1 else xl.sheet_names[0]
df = xl.parse(sheet_name, header=None, dtype=str).fillna('')

level3_pcts = []  # [(code3, pct)] e.g. ('A-B-C', 4.0)
current_L1 = ''
current_L2 = ''
for _, row in df.iterrows():
    cells = (row.tolist() + [''] * 6)[:6]
    c0, c1, c2, c3, c4, c5 = cells
    if c0.strip():
        current_L1 = c0.strip()
    if c2.strip():
        current_L2 = c2.strip()
    if c4.strip():
        code3 = c4.strip()
        try:
            pct = float(str(c5).strip())
        except:
            continue
        if code3.count('-') == 2:
            level3_pcts.append((code3, pct))

# 最大余数法分配
alloc_base = []
rems = []
for code3, pct in level3_pcts:
    exact = TOTAL * pct / 100.0
    base = int(exact)
    alloc_base.append((code3, base))
    rems.append((code3, exact - base))

allocated = {c: b for c, b in alloc_base}
remaining = TOTAL - sum(b for _, b in alloc_base)
for code3, _ in sorted(rems, key=lambda x: x[1], reverse=True)[:remaining]:
    allocated[code3] += 1

# 统计数据库RLZY-4-LL题库的3级代码可用题量（忽略难度/一致性）
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker
from models import Question, QuestionBank

db_url = f"sqlite:///{ROOT / 'data' / 'phrl.db'}" if (ROOT / 'data' / 'phrl.db').exists() else f"sqlite:///{ROOT / 'local_dev.db'}"
engine = create_engine(db_url)
Session = sessionmaker(bind=engine)
s = Session()

level3_counts = defaultdict(int)
rows = (
    s.query(Question.id)
     .join(QuestionBank, Question.question_bank_id == QuestionBank.id)
     .filter(QuestionBank.题库名称 == BANK_NAME)
     .all()
)
for (qid,) in rows:
    if not isinstance(qid, str):
        continue
    parts = qid.split('-')
    if len(parts) < 9:
        continue
    code3 = f"{parts[4]}-{parts[5]}-{parts[6]}"
    # 验证模式：忽略 is_used，统计题库总可用量（用于对比模板整数需求）
    level3_counts[code3] += 1

print(f"模板: {XLSX_PATH}")
print(f"题库: {BANK_NAME}")
print(f"目标总题量: {TOTAL}")
print("\n3级分配与数据库可用题量:")
print("代码\t比重(%)\t目标数\t可用数\t差异(可用-目标)")
for code3, pct in level3_pcts:
    tgt = allocated.get(code3, 0)
    avail = level3_counts.get(code3, 0)
    diff = avail - tgt
    print(f"{code3}\t{pct}\t{tgt}\t{avail}\t{diff}")

sum_tgt = sum(allocated.values())
print(f"\n目标合计: {sum_tgt} (应等于 {TOTAL})")
if sum_tgt != TOTAL:
    print("警告: 分配合计不等于总数，请检查百分比或分配算法。")

print("\n说明: 本验证严格忽略 is_used 状态，仅基于3级代码与题库总量核对模板整数分配。")