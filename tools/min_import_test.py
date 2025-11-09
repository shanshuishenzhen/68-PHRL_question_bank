#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
最小导入验证脚本：构造一个不包含“难度代码”的Excel，调用标准导入器，
验证导入过程不会出现“难度代码无效”的提示，并且难度自动回退为'3'。
"""

import os
import sys
import json
import pandas as pd
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker

# 将项目根目录加入路径，确保相对导入正常
ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), '..'))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from models import Base, Question, QuestionBank  # noqa
from excel_importer import import_questions_from_excel_standard  # noqa


def build_test_excel(output_path: str) -> None:
    """生成仅包含必需列且不含“难度代码”的测试Excel。"""
    data = [
        {
            '试题ID\nquestion_id': 'TEST-001',
            '题库名称\nquestion_bank_name': 'SPCT-TEST-BANK',
            '题型代码\nquestion_type_code': 'B（单选题）',
            '试题（题干）\nquestion_stem': '下面哪个选项是A？',
            '正确答案\ncorrect_answer': 'A'
            # 故意不提供 '难度代码\ndifficulty_code' 列用于验证默认回退
        }
    ]
    df = pd.DataFrame(data)
    # 保存为xlsx
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        # 写两行表头结构（中文/英文）以兼容标准导入器的预处理
        header_cn = [c.split('\n')[0] for c in df.columns]
        header_en = [c.split('\n')[1] for c in df.columns]
        header_df = pd.DataFrame([header_cn, header_en])
        header_df.to_excel(writer, index=False, header=False, sheet_name='Sheet1')
        start_row = 2  # 数据从第三行开始
        df.to_excel(writer, index=False, header=False, sheet_name='Sheet1', startrow=start_row)


def get_session(db_url: str = 'sqlite:///local_dev.db'):
    """创建数据库会话并确保表结构存在。"""
    engine = create_engine(db_url)
    Base.metadata.create_all(engine)
    Session = sessionmaker(bind=engine)
    return Session()


def main() -> None:
    """执行最小导入验证并打印结果摘要。"""
    test_path = os.path.join(ROOT, 'uploads', 'min_test_no_diff.xlsx')
    build_test_excel(test_path)
    session = get_session()
    try:
        added, errors = import_questions_from_excel_standard(test_path, session, overwrite_duplicates=True)
        print('[验证] 成功导入数量:', len(added))
        print('[验证] 错误条目数:', len(errors))
        if errors:
            for e in errors[:5]:
                print('[错误示例]', e)
        # 进一步检查数据库中该题的难度代码是否为'3'
        q = session.query(Question).filter(Question.id == 'TEST-001').first()
        if q:
            print('[验证] 数据库难度代码:', getattr(q, 'difficulty_code', None))
        else:
            print('[验证] 未查询到导入题 TEST-001')
    finally:
        session.close()


if __name__ == '__main__':
    main()