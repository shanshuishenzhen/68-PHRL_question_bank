import sys
from pathlib import Path
ROOT = Path(__file__).resolve().parent.parent
sys.path.append(str(ROOT))

import os
import json
import pandas as pd
from paper_generator import PaperGenerator
from app import SessionLocal
from models import PaperQuestion, Paper

# 优先使用应用提供的统一路径解析，避免依赖文件名（函数级注释）
try:
    from app import get_latest_template_path as _get_tpl
    EXCEL_PATH = _get_tpl()
except Exception:
    info_file = ROOT / 'uploads' / '.template_info.json'
    latest_file = ROOT / 'uploads' / 'latest_template.xlsx'
    try:
        if info_file.exists():
            info = json.load(open(info_file, 'r', encoding='utf-8'))
            p = info.get('path')
            EXCEL_PATH = p if p and os.path.exists(p) else str(latest_file)
        else:
            EXCEL_PATH = str(latest_file)
    except Exception:
        EXCEL_PATH = str(latest_file)


def parse_template(path: str):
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

    # Sheet2: 知识点分布
    try:
        df2 = pd.read_excel(xls, sheet_name='知识点分布', dtype=str)
    except Exception:
        # 兼容不同命名
        for cand in ['Sheet2', 'sheet2', 'SHEET2']:
            try:
                df2 = pd.read_excel(xls, sheet_name=cand, dtype=str)
                break
            except Exception:
                df2 = None
        if df2 is None:
            df2 = pd.DataFrame(columns=['3级代码','3级比重(%)'])
    df2 = df2.fillna('')
    # 标准列名
    if '3级代码' not in df2.columns or '3级比重(%)' not in df2.columns:
        # 尝试映射可能的别名
        mapping = {}
        for col in df2.columns:
            if '3级代码' in str(col):
                mapping[col] = '3级代码'
            if '3级比重' in str(col):
                mapping[col] = '3级比重(%)'
        if mapping:
            df2 = df2.rename(columns=mapping)
    knowledge_distribution = {}
    for _, row in df2.iterrows():
        code = str(row.get('3级代码','')).strip()
        ratio = str(row.get('3级比重(%)','')).strip()
        if not code or not ratio:
            continue
        try:
            # 支持传入百分比字符串，如 50% 或 50
            s = ratio.strip().replace('％','%')
            if s.endswith('%'):
                s = s[:-1]
            s = s.replace(' ', '')
            # 解析为整数计数（而非百分比）
            knowledge_distribution[code] = int(float(s))
        except Exception:
            continue
    return paper_structure, knowledge_distribution


def main():
    """
    解析Excel模板的Sheet1与Sheet2，调用PaperGenerator按模板规则生成试卷，
    并输出类型统计与总题数校验结果。为兼容Windows控制台GBK编码，日志不使用emoji。
    """
    # 支持从命令行传入模板路径
    template_path = EXCEL_PATH
    if len(sys.argv) >= 2 and sys.argv[1].lower().endswith('.xlsx'):
        template_path = sys.argv[1]
    paper_structure, knowledge_distribution = parse_template(template_path)
    db = SessionLocal()
    try:
        generator = PaperGenerator(db)
        paper = generator.generate_paper_by_knowledge_distribution(
            paper_name=f"{paper_structure[0]['question_bank_name']} - 自动组卷 测试",
            paper_structure=paper_structure,
            knowledge_distribution=knowledge_distribution,
            validation_mode=True,
            ignore_repeat_rate=True,
            strict_level3_zero_diff=True,
            allow_flexible_fill=False
        )
        # 统计题数
        count = db.query(PaperQuestion).filter(PaperQuestion.paper_id == paper.id).count()
        print(f"试卷ID: {paper.id}, 生成题数: {count}")
        # 简单类型统计
        pq_list = db.query(PaperQuestion).filter(PaperQuestion.paper_id == paper.id).all()
        type_counts = {}
        for pq in pq_list:
            code = pq.question.question_type_code
            type_counts[code] = type_counts.get(code, 0) + 1
        print("题型统计:")
        for k, v in type_counts.items():
            print(f"  {k}: {v}")
        # 断言生成题数为100
        if count != 100:
            raise AssertionError(f"生成题数不为100: {count}")
        else:
            print("[OK] 模板测试通过：成功生成100道题")
    except Exception as e:
        print(f"模板生成失败: {e}")
        raise
    finally:
        db.close()


if __name__ == '__main__':
    main()