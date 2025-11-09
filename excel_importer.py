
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
import json
import sys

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

# 资源路径查找（兼容打包环境）
def get_resource_path(relative_path):
    """返回打包或源码环境下的资源文件绝对路径"""
    try:
        base_path = sys._MEIPASS  # type: ignore
    except Exception:
        base_path = os.path.dirname(__file__)
    return os.path.join(base_path, relative_path)

# 加载标准配置
config_path = get_resource_path('standard_field_config.json')
with open(config_path, 'r', encoding='utf-8') as f:
    config = json.load(f)

STANDARD_QUESTION_TYPES = config['question_types']
STANDARD_DIFFICULTY_CODES = config['difficulty_codes']
STANDARD_CONSISTENCY_CODES = config['consistency_codes']

# 列名别名（支持中文/英文/混排/换行/多余空格/全角空格）
COLUMN_ALIASES = {
    '题库名称': ['题库名称', '题库名称Question Bank Name', '题库名称\nQuestion Bank Name', 'Question Bank Name', '题库代码', '题库代码/Bank Code'],
    'ID': ['ID', '试题ID', '试题ID\nQuestion ID', 'Question ID'],
    '题型代码': ['题型代码', '题型', '题型代码\nQuestion Type Code', 'Question Type Code', '题型\nQuestion Type'],
    '题号': ['题号', '题号Question Number', '题号\nQuestion Number', 'Question Number'],
    '试题（题干）': ['试题（题干）', '题干', '试题题干', '试题（题干）\nQuestion Stem', 'Question Stem'],
    '试题（选项A）': ['试题（选项A）', '选项A', 'A', '试题选项A'],
    '试题（选项B）': ['试题（选项B）', '选项B', 'B', '试题选项B'],
    '试题（选项C）': ['试题（选项C）', '选项C', 'C', '试题选项C'],
    '试题（选项D）': ['试题（选项D）', '选项D', 'D', '试题选项D'],
    '试题（选项E）': ['试题（选项E）', '选项E', 'E', '试题选项E'],
    '图片位置': ['图片位置', '【图】及位置', '图片路径'],
    '正确答案': ['正确答案', '答案', '正确答案\nCorrect Answer', 'Answer'],
    '难度代码': ['难度代码', '难度', '难度代码\nDifficulty Code'],
    '一致性代码': ['一致性代码', '一致性', '一致性代码\nConsistency Code'],
    '解析': ['解析', '题目解析', '解析说明']
}

def _normalize(col: str) -> str:
    """标准化列名（去空格/全角空格/换行）"""
    if col is None:
        return ''
    s = str(col).replace('\n', ' ')
    s = ' '.join(s.split())  # 合并多空格
    s = s.replace('　', '')   # 去除全角空格
    return s.strip()

def build_column_mapping(columns):
    """根据别名构建DataFrame列到标准列的映射。
    返回: {原始列: 标准列}
    """
    mapping = {}
    normalized_columns = {_normalize(c): c for c in columns}
    for std_col, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            norm_alias = _normalize(alias)
            if norm_alias in normalized_columns:
                original = normalized_columns[norm_alias]
                mapping[original] = std_col
                break
    return mapping

def is_valid_bank_name(bank_name):
    """验证题库名称是否有效"""
    if not bank_name or pd.isna(bank_name):
        return False
    return len(str(bank_name).strip()) > 0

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

def is_valid_difficulty_code(code):
    """验证难度代码是否有效"""
    if code is None or pd.isna(code):
        return False
    code_str = str(code).strip()
    return code_str in STANDARD_DIFFICULTY_CODES

def is_valid_consistency_code(code):
    """验证一致性代码是否有效"""
    if code is None or pd.isna(code):
        return False
    code_str = str(code).strip()
    return code_str in STANDARD_CONSISTENCY_CODES

def validate_excel_columns(df):
    """验证Excel文件的列名是否符合要求（含别名）"""
    columns = list(df.columns)
    missing_required = []
    
    for required_field in REQUIRED_FIELDS:
        # 只要别名中有任何一个匹配即可
        aliases = COLUMN_ALIASES.get(required_field, [required_field])
        found = False
        for alias in aliases:
            if _normalize(alias) in [_normalize(c) for c in columns]:
                found = True
                break
        if not found:
            missing_required.append(required_field)
    
    if missing_required:
        return False, f"缺少必需的列: {', '.join(missing_required)}"
    
    return True, "列名验证通过"

def clean_cell_value(value):
    """清理单元格值
    - 将NaN/None统一为空字符串，避免数据库非空约束问题
    - 字符串去除首尾空格
    """
    if value is None or pd.isna(value):
        return ''
    if isinstance(value, str):
        return value.strip()
    return str(value).strip()

def load_excel_dataframe(file_path: str) -> pd.DataFrame:
    """自动选择包含数据且列名有效的工作表并返回DataFrame。
    - 优先选择同时满足：列名合法 + 至少有一行有效数据（题库名称/题干非空）
    - 如果没有满足条件的工作表，则返回空DataFrame

    函数级注释：为定位问题，增加调试输出，不对列名进行重命名，仅打印建议映射。
    """
    try:
        abs_path = os.path.abspath(file_path)
        print(f"[导入调试] 读取Excel文件: {abs_path}")
        xls = pd.ExcelFile(file_path, engine='openpyxl')
        print(f"[导入调试] 可用工作表: {xls.sheet_names}")
        for sheet in xls.sheet_names:
            print(f"[导入调试] 尝试读取工作表: {sheet}")
            df = xls.parse(sheet)
            # 打印原始列信息
            try:
                print(f"[导入调试] 原始列名({sheet}): {list(df.columns)}")
            except Exception:
                pass
            # 计算建议映射（不应用重命名，仅打印）
            col_mapping = build_column_mapping(df.columns)
            if col_mapping:
                try:
                    print(f"[导入调试] 建议列映射数量: {len(col_mapping)}")
                    for _old, _new in list(col_mapping.items())[:10]:
                        print(f"  - {_old} -> {_new}")
                except Exception:
                    pass
            # 验证列
            is_valid, _ = validate_excel_columns(df) if len(df.columns) > 0 else (False, '')
            print(f"[导入调试] 列验证结果({sheet}): {is_valid}")
            if not is_valid:
                continue
            # 判断是否存在有效数据行
            if not df.empty:
                # 以题库名称或题干是否非空为有效数据标志
                has_data = False
                name_col = '题库名称' if '题库名称' in df.columns else None
                stem_col = '试题（题干）' if '试题（题干）' in df.columns else None
                if name_col:
                    has_data = df[name_col].astype(str).str.strip().replace({'nan': ''}).ne('').any()
                if not has_data and stem_col:
                    has_data = df[stem_col].astype(str).str.strip().replace({'nan': ''}).ne('').any()
                try:
                    print(f"[导入调试] 数据行数({sheet}): {len(df)}，是否存在有效数据: {has_data}")
                    print(f"[导入调试] 前5行预览({sheet}):")
                    print(df.head(5))
                except Exception:
                    pass
                if has_data:
                    print(f"[导入调试] 选用工作表: {sheet}")
                    return df
        # 没有找到合适工作表，返回空
        print("[导入调试] 未找到满足条件的工作表")
        return pd.DataFrame()
    except Exception as e:
        # 读取失败，返回空
        print(f"[导入调试] 读取Excel失败: {e}")
        return pd.DataFrame()

def _extract_bank_code(bank_name: str) -> str:
    """从题库名称中提取代码前缀（尽力而为）。
    - 优先返回形如 'RLZY-3-LL' 的带短横线片段
    - 否则返回去空格后的题库名称的首段
    """
    if not bank_name:
        return 'BANK'
    name = str(bank_name).strip()
    # 查找包含-的片段
    parts = [p for p in name.split() if '-' in p]
    if parts:
        return parts[0]
    # 直接使用名称，去除空白
    return name.replace(' ', '')

def _generate_auto_id(bank_name: str, question_type_code: str, index_one_based: int) -> str:
    """生成自动题目ID，确保唯一性（用于Excel缺少ID时）。
    格式：<bank_code>-<type>-AUTO-<rowIndex3>-<yyMMddHHmmss>
    """
    bank_code = _extract_bank_code(bank_name)
    type_code = (question_type_code or 'X').strip()
    row_part = f"{index_one_based:03d}"
    ts = datetime.datetime.now().strftime('%y%m%d%H%M%S')
    return f"{bank_code}-{type_code}-AUTO-{row_part}-{ts}"

def import_questions_from_excel(file_path, db_session, overwrite_duplicates: bool = False):
    """从Excel文件导入试题
    参数:
        file_path (str): Excel文件路径
        db_session: SQLAlchemy会话
        overwrite_duplicates (bool): 是否覆盖已存在的试题
    返回:
        (success: bool, message: str, count: int, errors: list)
    """
    try:
        # 读取Excel文件并自动选择有效工作表
        df = load_excel_dataframe(file_path)
        # 额外调试打印：绝对路径、列名、前5行
        try:
            print(f"[导入调试] 文件绝对路径: {os.path.abspath(file_path)}")
            print(f"[导入调试] DataFrame列名: {list(df.columns)}")
            print(f"[导入调试] DataFrame前5行预览:")
            print(df.head(5))
        except Exception as _e:
            print(f"[导入调试] 打印DataFrame预览失败: {_e}")
        
        # 调试：打印列名与前几行关键字段
        try:
            print(f"[导入调试] 工作表列: {list(df.columns)}")
            sample_cols = [c for c in ['题库名称', '题型代码', '试题（题干）', '正确答案', '难度代码', '一致性代码'] if c in df.columns]
            if sample_cols:
                print(f"[导入调试] 前3行样本: {df[sample_cols].head(3).to_dict(orient='records')}")
        except Exception as _log_err:
            print(f"[导入调试] 打印样本失败: {_log_err}")
        
        if df.empty:
            return False, "Excel文件没有有效数据行或未找到有效工作表", 0, []
        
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
                # 清理数据：只处理映射中定义的列
                cleaned_row = {}
                for col in df.columns:
                    if col in CHINESE_FIELD_MAPPING:
                        db_field = CHINESE_FIELD_MAPPING[col]
                        cleaned_row[db_field] = clean_cell_value(row[col])
                
                # 为可选字段设置默认值（难度/一致性不作为判断项）
                # 数据库对难度有非空约束，缺省设为 '3'（中等）
                if not cleaned_row.get('difficulty_code'):
                    cleaned_row['difficulty_code'] = '3'
                # 一致性代码允许为空，不强制默认；如需默认可设置为'3'
                # if not cleaned_row.get('consistency_code'):
                #     cleaned_row['consistency_code'] = '3'
                
                # 验证必需字段
                if not is_valid_bank_name(cleaned_row.get('question_bank_name')):
                    errors.append(f"第{index+2}行: 题库名称无效")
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
                
                # 检查题库是否存在，不存在则创建
                bank_name = cleaned_row['question_bank_name']
                question_bank = db_session.query(QuestionBank).filter_by(name=bank_name).first()
                if not question_bank:
                    question_bank = QuestionBank(题库名称=bank_name)
                    db_session.add(question_bank)
                    db_session.flush()  # 获取ID
                
                # 处理缺失的试题ID：自动生成
                if not cleaned_row.get('id'):
                    cleaned_row['id'] = _generate_auto_id(bank_name, cleaned_row.get('question_type_code'), cleaned_row.get('question_number'))
                
                existing_question = db_session.query(Question).filter_by(id=cleaned_row.get('id')).first()
                if existing_question:
                    if overwrite_duplicates:
                        # 覆盖更新
                        existing_question.question_bank_id = question_bank.id
                        existing_question.question_type_code = cleaned_row.get('question_type_code')
                        existing_question.question_number = cleaned_row.get('question_number')
                        existing_question.question_stem = cleaned_row.get('question_stem')
                        existing_question.option_a = cleaned_row.get('option_a')
                        existing_question.option_b = cleaned_row.get('option_b')
                        existing_question.option_c = cleaned_row.get('option_c')
                        existing_question.option_d = cleaned_row.get('option_d')
                        existing_question.option_e = cleaned_row.get('option_e')
                        existing_question.image_location = cleaned_row.get('image_location')
                        existing_question.correct_answer = cleaned_row.get('correct_answer')
                        existing_question.difficulty_code = cleaned_row.get('difficulty_code')
                        existing_question.consistency_code = cleaned_row.get('consistency_code')
                        existing_question.analysis = cleaned_row.get('analysis')
                        existing_question.updated_at = datetime.datetime.now()
                        success_count += 1
                    else:
                        # 跳过重复
                        continue
                else:
                    # 创建新题目
                    question = Question(
                        id=cleaned_row.get('id'),
                        question_bank_id=question_bank.id,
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
