import sys
from pathlib import Path
from collections import defaultdict
from app import get_latest_template_path

# 让脚本可以导入项目根下的models
ROOT = Path(__file__).resolve().parent.parent
sys.path.append(str(ROOT))

from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker
from models import Question, QuestionBank

# 选用数据库路径
if (ROOT / 'data' / 'phrl.db').exists():
    db_url = f"sqlite:///{ROOT / 'data' / 'phrl.db'}"
else:
    db_url = f"sqlite:///{ROOT / 'local_dev.db'}"

engine = create_engine(db_url)
Session = sessionmaker(bind=engine)
session = Session()

BANK_NAME = None

# 从最新模板的Sheet1解析题库名称
try:
    import pandas as pd
    tpl = get_latest_template_path()
    xl = pd.ExcelFile(str(tpl))
    df1 = None
    for cand in ['题型分布', 'Sheet1', 'sheet1', 'SHEET1']:
        try:
            df1 = xl.parse(cand, dtype=str)
            break
        except Exception:
            continue
    if df1 is None:
        df1 = xl.parse(xl.sheet_names[0], dtype=str)
    df1 = df1.fillna('')
    if '题库名称' in df1.columns and not df1.empty:
        BANK_NAME = str(df1.iloc[0]['题库名称']).strip()
    else:
        BANK_NAME = '默认题库'
except Exception:
    BANK_NAME = '默认题库'

rows = (
    session.query(Question.id)
    .join(QuestionBank, Question.question_bank_id == QuestionBank.id)
    .filter(QuestionBank.name == BANK_NAME)  # 使用混合属性name，实际映射到“题库名称”
    .all()
)

level1 = defaultdict(int)
level2 = defaultdict(int)
level3 = defaultdict(int)

for (qid,) in rows:
    if not isinstance(qid, str):
        continue
    parts = qid.split('-')
    # 期望格式: RLZY-<num>-LL-<type>-<L1>-<L2>-<L3>-<seq>-<subseq>
    if len(parts) < 9:
        continue
    L1 = parts[4]
    L2 = parts[5]
    L3 = parts[6]
    level1[L1] += 1
    level2[f"{L1}-{L2}"] += 1
    level3[f"{L1}-{L2}-{L3}"] += 1

print(f"题库: {BANK_NAME}")
print(f"总题量: {len(rows)}")
print("\n1级代码统计:")
for k in sorted(level1.keys()):
    print(f"  {k}: {level1[k]}")

print("\n2级代码统计:")
for k in sorted(level2.keys()):
    print(f"  {k}: {level2[k]}")

print("\n3级代码统计:")
for k in sorted(level3.keys()):
    print(f"  {k}: {level3[k]}")

print("\n说明: 未使用难度代码或一致性代码进行任何筛选，仅按层级代码统计。")