import os, sys
from sqlalchemy import create_engine, func
from sqlalchemy.orm import sessionmaker

# Ensure project root is importable
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from models import Question, QuestionBank


def detect_db_path() -> str:
    if os.path.exists("data/phrl.db"):
        return "data/phrl.db"
    if os.path.exists("local_dev.db"):
        return "local_dev.db"
    # Fallback to fixed path used in docs/tools
    return "d:/68-PHRL_question_bank/data/phrl.db"


def seg_count(qid: str) -> int:
    return len((qid or "").split("-")) if qid else 0


db_path = detect_db_path()
print(f"DB path: {db_path}")

engine = create_engine(f"sqlite:///{db_path}")
Session = sessionmaker(bind=engine)
s = Session()
try:
    total_q = s.query(func.count(Question.id)).scalar() or 0
    used_q = s.query(func.count(Question.id)).filter(Question.is_used == True).scalar() or 0
    avail_q = s.query(func.count(Question.id)).filter(Question.is_used == False).scalar() or 0
    print(f"Total questions: {total_q}, Used: {used_q}, Available: {avail_q}")

    banks = s.query(QuestionBank).all()
    print(f"Question banks: {len(banks)}")

    # Per-bank counts (including zero via outer join)
    rows = (
        s.query(QuestionBank.题库名称.label('name'), func.count(Question.id).label('cnt'))
         .outerjoin(Question, Question.question_bank_id == QuestionBank.id)
         .group_by(QuestionBank.id)
         .all()
    )
    for name, cnt in rows:
        print(f"Bank: {name!r} -> {cnt}")

    # Sample IDs and segment counts
    ids = [row[0] for row in s.query(Question.id).limit(30).all()]
    print("Sample ID segment counts:")
    from collections import Counter
    dist = Counter(seg_count(qid) for qid in ids)
    for qid in ids:
        print(f"  {qid} -> {seg_count(qid)}")
    print(f"Segment distribution(sample): {dict(dist)}")

    # Distinct question_type_code values
    types = [t[0] for t in s.query(Question.question_type_code).distinct().all()]
    print("Distinct question_type_code:", types)
finally:
    s.close()