#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Excel导出器 - 支持中文单行表头格式
"""

import pandas as pd
import os
from sqlalchemy.orm import sessionmaker
from sqlalchemy import create_engine
from models import Question, QuestionBank
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils.dataframe import dataframe_to_rows

# 中文单行表头定义
CHINESE_HEADERS = [
    '题库名称', 'ID', '序号', '认定点代码', '题型代码', '题号',
    '试题（题干）', '试题（选项A）', '试题（选项B）', '试题（选项C）',
    '试题（选项D）', '试题（选项E）', '图片位置', '正确答案',
    '难度代码', '一致性代码', '解析'
]

def apply_excel_template_style(df, output_path, sheet_name="题库", workbook=None, is_paper_rule=False):
    """应用Excel模板样式 - 中文单行表头格式"""
    if workbook is None:
        wb = Workbook()
    else:
        wb = workbook
    
    # 如果是新工作簿，使用active工作表；否则创建新工作表
    if workbook is None:
        ws = wb.active
        ws.title = sheet_name
    else:
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb.create_sheet(sheet_name)
    
    # 设置样式
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    # 添加中文单行表头
    headers = df.columns.tolist()
    ws.append(headers)
    
    # 添加数据，从第2行开始（清洗值，避免被Excel识别为公式）
    def _sanitize_excel_value(v):
        """清洗单元格值，防止被Excel误识别为公式"""
        if v is None:
            return ""
        if isinstance(v, str):
            # 如果以'='开头，前置单引号，使其作为文本
            return "'" + v if v.startswith("=") else v
        return v

    for index, row in df.iterrows():
        ws.append([_sanitize_excel_value(row[col]) for col in df.columns])
    
    # 设置表头样式（仅应用于第1行）
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
    
    # 根据不同的模板类型设置列宽
    if is_paper_rule:
        column_widths = {
            'A': 20,  # 题库名称
            'B': 15,  # 题型代码
            'C': 15,  # 认定点代码
            'D': 10,  # 难度代码
            'E': 10,  # 题目数量
            'F': 30   # 备注
        }
    else:
        column_widths = {
            'A': 20,  # 题库名称
            'B': 20,  # ID
            'C': 10,  # 序号
            'D': 15,  # 认定点代码
            'E': 12,  # 题型代码
            'F': 10,  # 题号
            'G': 50,  # 试题（题干）
            'H': 20,  # 试题（选项A）
            'I': 20,  # 试题（选项B）
            'J': 20,  # 试题（选项C）
            'K': 20,  # 试题（选项D）
            'L': 20,  # 试题（选项E）
            'M': 15,  # 图片位置
            'N': 15,  # 正确答案
            'O': 12,  # 难度代码
            'P': 12,  # 一致性代码
            'Q': 30   # 解析
        }
    
    # 设置列宽
    for col, width in column_widths.items():
        ws.column_dimensions[col].width = width
    
    # 如果提供了输出路径，保存文件
    if output_path:
        wb.save(output_path)
    
    return wb

def export_questions_to_excel(questions, output_path, bank_name="样例题库"):
    """
    将题目列表导出为Excel文件 - 中文单行表头格式
    """
    # 准备数据框架
    data = []
    for q in questions:
        # 处理选项，将选项对象转换为字符串
        options = q.get("options", [])
        option_a = next((opt['text'] for opt in options if opt['key'] == 'A'), "")
        option_b = next((opt['text'] for opt in options if opt['key'] == 'B'), "")
        option_c = next((opt['text'] for opt in options if opt['key'] == 'C'), "")
        option_d = next((opt['text'] for opt in options if opt['key'] == 'D'), "")
        option_e = next((opt['text'] for opt in options if opt['key'] == 'E'), "")
        
        # 创建行数据 - 使用中文单行表头
        row = {
            '题库名称': bank_name,
            'ID': q.get("id", ""),
            '序号': "",
            '认定点代码': "",
            '题型代码': q.get("type_name", ""),
            '题号': "",
            '试题（题干）': q.get("stem", ""),
            '试题（选项A）': option_a,
            '试题（选项B）': option_b,
            '试题（选项C）': option_c,
            '试题（选项D）': option_d,
            '试题（选项E）': option_e,
            '图片位置': "",
            '正确答案': q.get("answer", ""),
            '难度代码': f"{int(float(q.get('difficulty', 0.5))*5)}",
            '一致性代码': "3",
            '解析': q.get("explanation", "")
        }
        data.append(row)
    
    # 创建DataFrame并导出为Excel
    df = pd.DataFrame(data)
    
    # 确保输出目录存在
    output_dir = os.path.dirname(output_path)
    if output_dir and not os.path.exists(output_dir):
        os.makedirs(output_dir, exist_ok=True)
    
    # 应用Excel模板样式
    apply_excel_template_style(df, output_path)
    
    return len(data)

def export_db_questions_to_excel(db_session, output_path, bank_name=None):
    """
    从数据库导出题目到Excel文件 - 中文单行表头格式
    """
    # 查询题目
    query = db_session.query(Question)
    if bank_name:
        bank = db_session.query(QuestionBank).filter_by(name=bank_name).first()
        if bank:
            query = query.filter_by(question_bank_id=bank.id)
    
    questions = query.all()
    
    # 准备数据框架
    data = []
    for q in questions:
        # 获取题库名称
        question_bank = db_session.query(QuestionBank).filter_by(id=q.question_bank_id).first()
        current_bank_name = question_bank.name if question_bank else "未知题库"
        
        # 创建行数据 - 使用中文单行表头
        row = {
            '题库名称': current_bank_name,
            'ID': q.id or "",
            '序号': q.seq_num or "",
            '认定点代码': q.assessment_code or "",
            '题型代码': q.question_type_code or "",
            '题号': q.question_number or "",
            '试题（题干）': q.question_stem or "",
            '试题（选项A）': q.option_a or "",
            '试题（选项B）': q.option_b or "",
            '试题（选项C）': q.option_c or "",
            '试题（选项D）': q.option_d or "",
            '试题（选项E）': q.option_e or "",
            '图片位置': q.image_location or "",
            '正确答案': q.correct_answer or "",
            '难度代码': q.difficulty_code or "",
            '一致性代码': q.consistency_code or "",
            '解析': q.analysis or ""
        }
        data.append(row)
    
    # 创建DataFrame并导出为Excel
    df = pd.DataFrame(data)
    
    # 确保输出目录存在
    output_dir = os.path.dirname(output_path)
    if output_dir and not os.path.exists(output_dir):
        os.makedirs(output_dir, exist_ok=True)
    
    # 应用Excel模板样式
    apply_excel_template_style(df, output_path)
    
    return len(data)

def export_paper_rules_to_excel(rules, output_path):
    """
    导出组卷规则到Excel文件 - 中文单行表头格式
    """
    # 准备数据框架
    data = []
    for rule in rules:
        row = {
            '题库名称': rule.get('bank_name', ''),
            '题型代码': rule.get('question_type', ''),
            '认定点代码': rule.get('assessment_code', ''),
            '难度代码': rule.get('difficulty', ''),
            '题目数量': rule.get('count', 0),
            '备注': rule.get('note', '')
        }
        data.append(row)
    
    # 创建DataFrame
    df = pd.DataFrame(data)
    
    # 确保输出目录存在
    output_dir = os.path.dirname(output_path)
    if output_dir and not os.path.exists(output_dir):
        os.makedirs(output_dir, exist_ok=True)
    
    # 应用Excel模板样式
    apply_excel_template_style(df, output_path, sheet_name="组卷规则", is_paper_rule=True)
    
    return len(data)

def main():
    """主函数 - 用于测试"""
    # 数据库连接
    engine = create_engine('sqlite:///local_dev.db')
    Session = sessionmaker(bind=engine)
    session = Session()
    
    try:
        # 测试导出
        output_path = 'exported_questions.xlsx'
        count = export_db_questions_to_excel(session, output_path)
        print(f"导出完成: {count} 条记录")
        print(f"文件保存至: {output_path}")
    
    finally:
        session.close()

if __name__ == "__main__":
    main()