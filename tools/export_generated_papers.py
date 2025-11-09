#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""导出套卷到单页Excel

本脚本用于将已生成的套卷（名称包含“套卷_第”）的所有试题统一导出到一个Excel文件，
仅一个工作表（单页）。导出格式采用项目现有的中文单行表头样式，并额外附加试卷名称、
试卷ID、题目在试卷中的顺序三列，方便后续查阅与对照。

使用方法（Windows）：
    python tools\export_generated_papers.py [输出路径]

参数说明：
    - 输出路径（可选）：例如 d:\\68-PHRL_question_bank\\exports\\generated_paper_sets.xlsx
      若不提供，则默认输出到项目根目录下的 exports\generated_paper_sets.xlsx。
"""

import os
import sys
import pandas as pd
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker

# 让项目根路径可被导入
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from models import Question, Paper, PaperQuestion, QuestionBank  # noqa: E402
from excel_exporter import apply_excel_template_style  # noqa: E402


def detect_db_url() -> str:
    """检测数据库路径并返回SQLAlchemy连接URL。

    优先使用 data\phrl.db，其次使用项目根的 local_dev.db；若两者都不存在则创建 local_dev.db。
    """
    db_path_data = os.path.join(ROOT, 'data', 'phrl.db')
    db_path_local = os.path.join(ROOT, 'local_dev.db')
    if os.path.exists(db_path_data):
        return f"sqlite:///{db_path_data}"
    if os.path.exists(db_path_local):
        return f"sqlite:///{db_path_local}"
    return f"sqlite:///{db_path_local}"


def get_session():
    """创建并返回数据库会话。"""
    engine = create_engine(detect_db_url())
    Session = sessionmaker(bind=engine)
    return Session()


def load_generated_papers(session):
    """查询“我生成的套卷”列表。

    逻辑：名称包含“套卷_第”的试卷视为批量脚本生成的套卷。
    返回按创建时间近到远排序的列表。
    """
    papers = (
        session.query(Paper)
        .filter(Paper.name.like('%套卷_第%'))
        .order_by(Paper.created_at.desc())
        .all()
    )
    return papers


def build_rows_for_sheet(session, paper):
    """构造某套试卷的导出行列表。

    每题返回一行，列为中文单行表头对应字段，附加：
    - 试卷名称
    - 试卷ID
    - 在试卷顺序
    """
    rows = []
    pq_list = (
        session.query(PaperQuestion)
        .filter(PaperQuestion.paper_id == paper.id)
        .order_by(PaperQuestion.question_order.asc())
        .all()
    )
    for pq in pq_list:
        q = pq.question
        # 获取题库名称
        bank = session.query(QuestionBank).filter(QuestionBank.id == q.question_bank_id).first()
        bank_name = bank.name if bank else '未知题库'
        rows.append({
            '题库名称': bank_name,
            'ID': q.id or '',
            '序号': str(pq.question_order) if pq.question_order is not None else '',
            '认定点代码': q.assessment_code or '',
            '题型代码': q.question_type_code or '',
            '题号': q.question_number or '',
            '试题（题干）': q.question_stem or '',
            '试题（选项A）': q.option_a or '',
            '试题（选项B）': q.option_b or '',
            '试题（选项C）': q.option_c or '',
            '试题（选项D）': q.option_d or '',
            '试题（选项E）': q.option_e or '',
            '图片位置': q.image_location or '',
            '正确答案': q.correct_answer or '',
            '难度代码': getattr(q, 'difficulty_code', '') or '',
            '一致性代码': getattr(q, 'consistency_code', '') or '',
            '解析': getattr(q, 'analysis', '') or '',
            # 附加信息列（放在末尾，避免影响既有列宽设置）
            '试卷名称': paper.name,
            '试卷ID': paper.id,
            '在试卷顺序': str(pq.question_order) if pq.question_order is not None else ''
        })
    return rows


def export_all_to_single_sheet(session, papers, output_path):
    """将所有套卷题目合并到一个工作表并导出到Excel。

    - 使用中文单行表头样式；
    - sheet 名称为“套卷汇总”。
    """
    all_rows = []
    for p in papers:
        all_rows.extend(build_rows_for_sheet(session, p))

    df = pd.DataFrame(all_rows)
    # 确保输出目录存在
    out_dir = os.path.dirname(output_path)
    if out_dir and not os.path.exists(out_dir):
        os.makedirs(out_dir, exist_ok=True)
    # 应用模板样式并保存
    apply_excel_template_style(df, output_path, sheet_name='套卷汇总')
    return len(df)


def main():
    """主入口：汇总并导出套卷到一个Excel单页。

    - 自动连接项目数据库；
    - 筛选名称包含“套卷_第”的试卷；
    - 合并到一个工作表并导出；
    - 打印生成结果摘要与输出路径。
    """
    # 默认输出路径
    default_output = os.path.join(ROOT, 'exports', 'generated_paper_sets.xlsx')
    output_path = sys.argv[1] if len(sys.argv) > 1 else default_output

    session = get_session()
    try:
        papers = load_generated_papers(session)
        if not papers:
            print('未找到名称包含“套卷_第”的试卷，请先批量生成。')
            return
        total_rows = export_all_to_single_sheet(session, papers, output_path)
        print(f'[DONE] 已导出 {len(papers)} 套试卷，共 {total_rows} 行题目。')
        print(f'输出文件：{output_path}')
    finally:
        session.close()


if __name__ == '__main__':
    main()