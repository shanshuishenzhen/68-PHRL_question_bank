
#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Excel导入器 - 支持中文单行表头格式
"""

import pandas as pd
import openpyxl
import os
import datetime
import time
from sqlalchemy.orm import sessionmaker
from sqlalchemy import create_engine, text
from sqlalchemy.exc import OperationalError
from models import Question, QuestionBank

# 中文单行表头字段映射到数据库字段
CHINESE_FIELD_MAPPING = {
    '题库名称': 'question_bank_name',
    'ID': 'id',  # 修正：Question模型的主键字段是id，不是question_id
    '试题ID': 'id',  # 支持实际Excel文件中的字段名
    '序号': 'seq_num',
    '认定点代码': 'assessment_code',
    '题型代码': 'question_type_code',
    '题号': 'question_number',
    '试题（题干）': 'question_stem',
    '试题（选项A）': 'option_a',
    '试题（选项B）': 'option_b',
    '试题（选项C）': 'option_c',
    '试题（选项D）': 'option_d',
    '试题（选项E）': 'option_e',
    '图片位置': 'image_location',
    '【图】及位置': 'image_location',  # 支持实际Excel文件中的字段名
    '正确答案': 'correct_answer',
    '难度代码': 'difficulty_code',
    '一致性代码': 'consistency_code',
    '解析': 'analysis'
}

# 必需字段列表（更新为支持实际Excel文件格式）
REQUIRED_FIELDS = ['题库名称', '题型代码', '试题（题干）', '正确答案']
# ID字段支持两种格式：'ID' 或 '试题ID'

# 从standard_field_config.json加载标准配置
import json
import sys

def get_resource_path(relative_path):
    """获取资源文件的绝对路径，兼容PyInstaller打包后的环境"""
    try:
        # PyInstaller创建临时文件夹，并将路径存储在_MEIPASS中
        base_path = sys._MEIPASS
        resource_path = os.path.join(base_path, relative_path)
        if os.path.exists(resource_path):
            return resource_path
    except Exception:
        pass
    
    # 尝试多个可能的路径
    possible_paths = [
        # 开发环境下使用脚本所在目录
        os.path.join(os.path.dirname(os.path.abspath(__file__)), relative_path),
        # 当前工作目录
        os.path.join(os.getcwd(), relative_path),
        # 可执行文件所在目录
        os.path.join(os.path.dirname(sys.executable), relative_path),
        # 相对路径
        relative_path
    ]
    
    for path in possible_paths:
        if os.path.exists(path):
            return path
    
    # 如果都找不到，抛出详细错误信息
    raise FileNotFoundError(f"无法找到资源文件: {relative_path}。已尝试的路径: {possible_paths}")

# 获取配置文件路径
config_path = get_resource_path('standard_field_config.json')
with open(config_path, 'r', encoding='utf-8') as f:
    config = json.load(f)

# 标准配置
STANDARD_QUESTION_TYPES = config['question_types']
STANDARD_DIFFICULTY_CODES = config['difficulty_codes']
STANDARD_CONSISTENCY_CODES = config['consistency_codes']

def is_valid_bank_name(bank_name):
    """验证题库名称是否有效"""
    if not bank_name or pd.isna(bank_name):
        return False
    return len(str(bank_name).strip()) > 0

def is_valid_question_id(question_id):
    """验证试题ID是否有效"""
    if not question_id or pd.isna(question_id):
        return False
    return len(str(question_id).strip()) > 0

def is_valid_question_type(question_type):
    """验证题型代码是否有效"""
    if not question_type or pd.isna(question_type):
        return False
    
    question_type_str = str(question_type).strip()
    
    # 检查是否是标准格式（如"B（单选题）"）
    if question_type_str in STANDARD_QUESTION_TYPES.values():
        return True
    
    # 检查是否是简单代码（如"B"）
    if question_type_str in STANDARD_QUESTION_TYPES.keys():
        return True
    
    # 提取括号前的代码，例如从 "B（单选题）" 中提取 "B"
    if '（' in question_type_str:
        clean_code = question_type_str.split('（')[0].strip()
        return clean_code in STANDARD_QUESTION_TYPES.keys()
    
    # 检查是否是中文名称（如"单选题"）
    chinese_names = {
        "单选题": "B",
        "多选题": "G", 
        "判断题": "C",
        "填空题": "T",
        "简答题": "D",
        "计算题": "U",
        "论述题": "W",
        "案例分析题": "E",
        "综合题": "F"
    }
    
    if question_type_str in chinese_names:
        return True
    
    return False

def is_valid_question_stem(question_stem):
    """验证题干是否有效"""
    if not question_stem or pd.isna(question_stem):
        return False
    return len(str(question_stem).strip()) > 0

def is_valid_correct_answer(correct_answer):
    """验证正确答案是否有效"""
    if not correct_answer or pd.isna(correct_answer):
        return False
    
    answer = str(correct_answer).strip()
    if not answer:
        return False
    
    # 对于选择题，检查是否是有效的选项组合
    answer_upper = answer.upper()
    
    # 单选答案 (A, B, C, D, E)
    if answer_upper in ['A', 'B', 'C', 'D', 'E']:
        return True
    
    # 多选答案 (A,B,C 或 A、B、C 等格式)
    if ',' in answer or '、' in answer:
        # 分割并检查每个选项
        separators = [',', '、']
        for sep in separators:
            if sep in answer:
                options = [opt.strip().upper() for opt in answer.split(sep)]
                if all(opt in ['A', 'B', 'C', 'D', 'E'] for opt in options):
                    return True
    
    # 对于判断题和其他题型，允许任何非空答案
    return True

def is_valid_difficulty_code(difficulty_code):
    """验证难度代码是否有效"""
    if not difficulty_code or pd.isna(difficulty_code):
        return True  # 难度代码是可选的
    
    difficulty_str = str(difficulty_code).strip()
    
    # 检查是否是标准格式（如"3（中等）"）
    if difficulty_str in STANDARD_DIFFICULTY_CODES.values():
        return True
    
    # 检查是否是简单代码（如"3"）
    if difficulty_str in STANDARD_DIFFICULTY_CODES.keys():
        return True
    
    # 提取括号前的代码，例如从 "3（中等）" 中提取 "3"
    if '（' in difficulty_str:
        clean_code = difficulty_str.split('（')[0].strip()
        return clean_code in STANDARD_DIFFICULTY_CODES.keys()
    
    # 检查是否是中文名称（如"容易"、"中等"）
    chinese_difficulty_names = {
        "很简单": "1",
        "简单": "2", 
        "容易": "2",  # 容易对应简单
        "中等": "3",
        "困难": "4",
        "很难": "5"
    }
    
    if difficulty_str in chinese_difficulty_names:
        return True
    
    return False

def is_valid_consistency_code(consistency_code):
    """验证一致性代码是否有效"""
    if not consistency_code or pd.isna(consistency_code):
        return True  # 一致性代码是可选的
    
    consistency_str = str(consistency_code).strip()
    
    # 检查是否是标准格式（如"4（高）"）
    if consistency_str in STANDARD_CONSISTENCY_CODES.values():
        return True
    
    # 检查是否是简单代码（如"4"）
    if consistency_str in STANDARD_CONSISTENCY_CODES.keys():
        return True
    
    # 提取括号前的代码，例如从 "4（高）" 中提取 "4"
    if '（' in consistency_str:
        clean_code = consistency_str.split('（')[0].strip()
        return clean_code in STANDARD_CONSISTENCY_CODES.keys()
    
    # 检查是否是中文名称（如"一致"、"高"）
    chinese_consistency_names = {
        "很低": "1",
        "低": "2",
        "中等": "3",
        "高": "4",
        "很高": "5",
        "一致": "4"  # 一致对应高
    }
    
    if consistency_str in chinese_consistency_names:
        return True
    
    return False

def validate_excel_columns(df):
    """验证Excel文件的列名是否符合要求"""
    columns = df.columns.tolist()
    missing_required = []
    
    for required_field in REQUIRED_FIELDS:
        if required_field not in columns:
            missing_required.append(required_field)
    
    # 特殊检查ID字段：支持'ID'或'试题ID'
    has_id_field = 'ID' in columns or '试题ID' in columns
    if not has_id_field:
        missing_required.append('ID或试题ID')
    
    if missing_required:
        return False, f"缺少必需的列: {', '.join(missing_required)}"
    
    return True, "列名验证通过"

def clean_cell_value(value):
    """清理单元格值"""
    if pd.isna(value):
        return None
    if isinstance(value, str):
        return value.strip()
    return str(value).strip()

def import_questions_from_excel(file_path, db_session):
    """从Excel文件导入试题"""
    try:
        # 读取Excel文件
        df = pd.read_excel(file_path, engine='openpyxl')
        
        # 验证列名
        is_valid, message = validate_excel_columns(df)
        if not is_valid:
            return False, message, 0, []
        
        # 统计信息
        total_rows = len(df)
        success_count = 0
        errors = []
        
        # 逐行处理数据
        for index, row in df.iterrows():
            try:
                # 清理数据
                cleaned_row = {}
                for col in df.columns:
                    if col in CHINESE_FIELD_MAPPING:
                        db_field = CHINESE_FIELD_MAPPING[col]
                        cleaned_row[db_field] = clean_cell_value(row[col])
                
                # 验证必需字段
                if not is_valid_bank_name(cleaned_row.get('question_bank_name')):
                    errors.append(f"第{index+2}行: 题库名称无效")
                    continue
                
                if not is_valid_question_id(cleaned_row.get('id')):
                    errors.append(f"第{index+2}行: 试题ID无效")
                    continue
                
                if not is_valid_question_type(cleaned_row.get('question_type_code')):
                    errors.append(f"第{index+2}行: 题型代码无效 (值: '{cleaned_row.get('question_type_code')}')")
                    continue
                
                if not is_valid_question_stem(cleaned_row.get('question_stem')):
                    errors.append(f"第{index+2}行: 题干无效")
                    continue
                
                if not is_valid_correct_answer(cleaned_row.get('correct_answer')):
                    errors.append(f"第{index+2}行: 正确答案无效")
                    continue
                
                # 验证可选字段
                if not is_valid_difficulty_code(cleaned_row.get('difficulty_code')):
                    errors.append(f"第{index+2}行: 难度代码无效")
                    continue
                
                if not is_valid_consistency_code(cleaned_row.get('consistency_code')):
                    errors.append(f"第{index+2}行: 一致性代码无效")
                    continue
                
                # 检查题库是否存在，不存在则创建
                bank_name = cleaned_row['question_bank_name']
                question_bank = db_session.query(QuestionBank).filter_by(name=bank_name).first()
                if not question_bank:
                    question_bank = QuestionBank(题库名称=bank_name)
                    db_session.add(question_bank)
                    db_session.flush()  # 获取ID
                
                # 检查试题是否已存在
                existing_question = db_session.query(Question).filter_by(
                    id=cleaned_row['id'],
                    question_bank_id=question_bank.id
                ).first()
                
                if existing_question:
                    # 更新现有试题
                    for field, value in cleaned_row.items():
                        if field != 'question_bank_name' and hasattr(existing_question, field):
                            setattr(existing_question, field, value)
                    existing_question.updated_at = datetime.datetime.now()
                else:
                    # 创建新试题
                    question = Question(
                        id=cleaned_row.get('id'),
                        question_bank_id=question_bank.id,
                        seq_num=cleaned_row.get('seq_num'),
                        assessment_code=cleaned_row.get('assessment_code'),
                        question_type_code=cleaned_row.get('question_type_code'),
                        question_number=cleaned_row.get('question_number'),
                        question_stem=cleaned_row.get('question_stem'),
                        option_a=cleaned_row.get('option_a'),
                        option_b=cleaned_row.get('option_b'),
                        option_c=cleaned_row.get('option_c'),
                        option_d=cleaned_row.get('option_d'),
                        option_e=cleaned_row.get('option_e'),
                        image_location=cleaned_row.get('image_location'),
                        correct_answer=cleaned_row.get('correct_answer'),
                        difficulty_code=cleaned_row.get('difficulty_code'),
                        consistency_code=cleaned_row.get('consistency_code'),
                        analysis=cleaned_row.get('analysis'),
                        created_at=datetime.datetime.now(),
                        updated_at=datetime.datetime.now()
                    )
                    db_session.add(question)
                
                success_count += 1
                
            except Exception as e:
                errors.append(f"第{index+2}行: 处理错误 - {str(e)}")
                continue
        
        # 提交事务
        db_session.commit()
        
        return True, f"成功导入 {success_count}/{total_rows} 条记录", success_count, errors
        
    except Exception as e:
        db_session.rollback()
        return False, f"导入失败: {str(e)}", 0, []

def main():
    """主函数 - 用于测试"""
    # 数据库连接
    engine = create_engine('sqlite:///local_dev.db')
    Session = sessionmaker(bind=engine)
    session = Session()
    
    try:
        # 测试导入
        file_path = 'test_options.xlsx'
        if os.path.exists(file_path):
            success, message, count, errors = import_questions_from_excel(file_path, session)
            print(f"导入结果: {message}")
            print(f"成功导入: {count} 条")
            if errors:
                print("错误信息:")
                for error in errors[:10]:  # 只显示前10个错误
                    print(f"  - {error}")
        else:
            print(f"文件不存在: {file_path}")
    
    finally:
        session.close()

if __name__ == "__main__":
    main()
