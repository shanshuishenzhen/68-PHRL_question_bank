import sys
from pathlib import Path
import pandas as pd
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker

# 路径与DB配置
ROOT = Path(__file__).resolve().parent.parent
# 确保项目根路径可导入models
if str(ROOT) not in sys.path:
    sys.path.append(str(ROOT))
SRC = ROOT / "uploads" / "Paper-Compilation-Template_SPCT-4-LL.xlsx"
DST = ROOT / "uploads" / "Paper-Compilation-Template_SPCT-4-LL_locked.xlsx"
DB_PATH_DATA = ROOT / 'data' / 'phrl.db'
DB_PATH_LOCAL = ROOT / 'local_dev.db'
db_url = f"sqlite:///{DB_PATH_DATA}" if DB_PATH_DATA.exists() else f"sqlite:///{DB_PATH_LOCAL}"
engine = create_engine(db_url)
Session = sessionmaker(bind=engine)

# C题型保持推荐分配（按30题，直接以题数为比例）
RECOMMENDED_C = {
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


def parse_sheet1_keep(path: Path) -> pd.DataFrame:
    """
    保留原模板的Sheet1（题型分布）内容，不做修改。
    兼容中文表名；若不存在，则回退到第一个Sheet。
    返回：DataFrame，填充空值为字符串空。
    """
    xls = pd.ExcelFile(path, engine='openpyxl')
    # 优先使用中文名
    try:
        df1 = pd.read_excel(xls, sheet_name='题型分布', dtype=str)
    except Exception:
        # 回退
        df1 = pd.read_excel(xls, sheet_name=xls.sheet_names[0], dtype=str)
    return df1.fillna("")


def get_latest_paper_b_counts(session) -> dict:
    """
    统计数据库中最新试卷的B题型各三级代码的实际题数分布。
    通过连接PaperQuestion与Question来获取题型与三级代码。
    返回：dict，键为三级代码，值为实际题数。
    """
    from models import Paper, PaperQuestion, Question
    paper = session.query(Paper).order_by(Paper.created_at.desc()).first()
    if not paper:
        raise RuntimeError("No paper found to lock distribution from.")
    b_counts = {}
    # 通过连接Question以获取题型与ID
    pqs = session.query(PaperQuestion, Question).join(Question, PaperQuestion.question_id == Question.id).\
        filter(PaperQuestion.paper_id == paper.id).all()
    for pq, q in pqs:
        qtype = str(q.question_type_code or '').split('（')[0].strip().upper()
        if qtype != 'B':
            continue
        parts = (q.id or '').split('-')
        if len(parts) >= 9:
            code = f"{parts[4]}-{parts[5]}-{parts[6]}"
            b_counts[code] = b_counts.get(code, 0) + 1
    return b_counts


def build_sheet2(b_counts: dict) -> pd.DataFrame:
    """
    构建锁定版Sheet2（知识点分布）：
    - C题型使用推荐分配，按30题直接以题数作为“比重(%)”。
    - B题型使用最新试卷的实际分配，按70题直接以题数作为“比重(%)”。
    注意：此处“比重(%)”为整数题数，总和应为100。
    返回：包含两列['3级代码','3级比重(%)']的DataFrame。
    """
    rows = []
    # 添加C题型推荐分配（总和30）
    for code, cnt in RECOMMENDED_C.items():
        rows.append({'3级代码': code, '3级比重(%)': float(cnt)})
    # 添加B题型实际分配（应总和70）
    for code, cnt in b_counts.items():
        # 若与C重叠代码，累加（罕见但处理）
        existing = next((r for r in rows if r['3级代码'] == code), None)
        if existing:
            existing['3级比重(%)'] = float(existing['3级比重(%)']) + float(cnt)
        else:
            rows.append({'3级代码': code, '3级比重(%)': float(cnt)})
    df2 = pd.DataFrame(rows, columns=['3级代码', '3级比重(%)'])
    total = float(df2['3级比重(%)'].sum())
    if abs(total - 100.0) > 1e-6:
        print(f"[WARN] Sheet2总比重为{total}，预期应为100。若与实际不符，请检查B题型题数是否为70。")
    return df2


def main():
    """
    生成锁定版模板：
    - 读取原模板Sheet1（题型分布）保持不变；
    - 从数据库最新试卷读取B题型实际分布，合并C题型推荐分布生成Sheet2；
    - 写入到uploads目录的锁定版模板文件。
    日志使用ASCII标签以兼容Windows控制台编码。
    """
    # 保持Sheet1原样
    df1 = parse_sheet1_keep(SRC)
    session = Session()
    try:
        b_counts = get_latest_paper_b_counts(session)
    finally:
        session.close()
    df2 = build_sheet2(b_counts)
    with pd.ExcelWriter(DST, engine='openpyxl') as writer:
        df1.to_excel(writer, sheet_name='题型分布', index=False)
        df2.to_excel(writer, sheet_name='知识点分布', index=False)
    print(f"[OK] 已生成锁定版模板: {DST}")
    print("[INFO] Sheet2预览(前30行):")
    print(df2.head(30).to_string(index=False))
    print("[STATS] 总比重:", float(df2['3级比重(%)'].sum()))


if __name__ == '__main__':
    main()