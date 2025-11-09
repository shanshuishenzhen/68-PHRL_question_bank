import sys
from pathlib import Path
from typing import Dict, List, Set, Tuple
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker

# 项目根路径，确保可以导入 models
ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.append(str(ROOT))

from models import Paper, PaperQuestion


def get_db_session():
    """根据现有路径选择数据库并返回会话。"""
    if (ROOT / 'data' / 'phrl.db').exists():
        db_url = f"sqlite:///{ROOT / 'data' / 'phrl.db'}"
    elif (ROOT / 'local_dev.db').exists():
        db_url = f"sqlite:///{ROOT / 'local_dev.db'}"
    else:
        db_url = "sqlite:///local_dev.db"
    engine = create_engine(db_url)
    Session = sessionmaker(bind=engine)
    return Session()


def load_paper_questions(session) -> Dict[str, Set[str]]:
    """加载所有试卷的题目ID集合。返回 {paper_id: set(question_id)}。"""
    paper_ids = [p.id for p in session.query(Paper).all()]
    mapping: Dict[str, Set[str]] = {}
    for pid in paper_ids:
        qids = session.query(PaperQuestion.question_id).filter(PaperQuestion.paper_id == pid).all()
        mapping[pid] = set(qid for (qid,) in qids)
    return mapping


def get_latest_paper(session) -> Paper:
    latest = session.query(Paper).order_by(Paper.created_at.desc()).first()
    if not latest:
        raise RuntimeError("未找到任何试卷")
    return latest


def compute_repeat_rates(latest_id: str, papers_questions: Dict[str, Set[str]]) -> List[Tuple[str, int, float]]:
    """计算与最新试卷的重复率: 返回列表[(other_paper_id, overlap_count, rate%)]，按rate降序。"""
    latest_set = papers_questions.get(latest_id, set())
    if not latest_set:
        return []
    results: List[Tuple[str, int, float]] = []
    for pid, qset in papers_questions.items():
        if pid == latest_id:
            continue
        overlap = len(latest_set & qset)
        rate = (overlap / len(latest_set) * 100.0) if latest_set else 0.0
        results.append((pid, overlap, round(rate, 2)))
    results.sort(key=lambda x: x[2], reverse=True)
    return results


def compute_in_paper_duplicates(latest_id: str, session) -> int:
    """统计最新试卷内部重复题(同ID)。返回重复计数。"""
    rows = session.query(PaperQuestion.question_id).filter(PaperQuestion.paper_id == latest_id).all()
    ids = [qid for (qid,) in rows]
    return len(ids) - len(set(ids))


def main():
    session = get_db_session()
    try:
        latest = get_latest_paper(session)
        mapping = load_paper_questions(session)
        dup_in_latest = compute_in_paper_duplicates(latest.id, session)
        rates = compute_repeat_rates(latest.id, mapping)
        print(f"最新试卷: {latest.id} | 名称: {getattr(latest, 'name', '')}")
        total_latest = len(mapping.get(latest.id, set()))
        print(f"最新试卷题量: {total_latest}")
        print(f"最新试卷内部重复题数: {dup_in_latest}")
        print("\n与历史试卷重复率 (相对于最新试卷):")
        print("paper_id\t重合题数\t重复率(%)")
        for pid, overlap, rate in rates:
            print(f"{pid}\t{overlap}\t{rate}")
        if rates:
            top = rates[0]
            print(f"\n最高重复率: 试卷 {top[0]} | 重合题数 {top[1]} / {total_latest} | 重复率 {top[2]}%")
        else:
            print("\n没有历史试卷可对比。")
    finally:
        session.close()


if __name__ == '__main__':
    main()