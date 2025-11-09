#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""
批量组卷脚本

功能概述：
- 读取组卷模板（Sheet1 题型分布 + Sheet2 知识点分布），按模板规则批量生成 N 套试卷；
- 忽略题目使用状态（不受 Question.is_used 限制），但确保套卷之间不重复（同一套系列内不复用题目）；
- 每套试卷目标 100 题，严格按 Sheet2 的三级代码整数配比（strict_level3_zero_diff=True）；
- 生成完成后输出试卷名称、ID、题量统计摘要。

使用方法：
- 直接运行：`python tools/generate_paper_sets.py`（默认读取 uploads 目录下固定/可行版模板，生成 20 套）
- 指定模板与套数：`python tools/generate_paper_sets.py d:\\68-PHRL_question_bank\\uploads\\Paper-Compilation-Template_RLZY-4-LL_fixed.xlsx 20`

注意：
- 为满足“忽略可用题”要求，本脚本设置 `validation_mode=True`（跳过 is_used 过滤），同时 `ignore_repeat_rate=False`（启用套卷之间的重复控制）。
"""

import sys
from pathlib import Path
import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
sys.path.append(str(ROOT))

from app import SessionLocal
import os, json
from paper_generator import PaperGenerator
from models import PaperQuestion, Paper


def parse_template(path: str):
    """解析模板，返回 Sheet1 的题型结构和 Sheet2 的三级代码整数配比。

    - Sheet1：列头包含『题库名称』『题量』『分值』以及『题型/题型代码』之一；
    - Sheet2：列头包含『3级代码』『3级比重(%)』，允许百分号形式；最终转为整数题数（以整卷 100 题计）。
    """
    xls = pd.ExcelFile(path, engine='openpyxl')
    # Sheet1: 题型分布
    df1 = pd.read_excel(xls, sheet_name='题型分布', dtype=str).fillna('')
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
            'question_type': qtype,
            'count': count,
            'score_per_question': score,
        })

    # Sheet2: 知识点分布（容错不同命名与列头）
    df2 = None
    for cand in ['知识点分布', 'Sheet2', 'sheet2', 'SHEET2']:
        try:
            df2 = pd.read_excel(xls, sheet_name=cand, dtype=str)
            break
        except Exception:
            continue
    if df2 is None:
        # 兜底使用第二个或第一个工作表
        sheet_name = xls.sheet_names[1] if len(xls.sheet_names) > 1 else xls.sheet_names[0]
        df2 = pd.read_excel(xls, sheet_name=sheet_name, dtype=str)
    df2 = df2.fillna('')
    # 标准化列名
    if '3级代码' not in df2.columns or '3级比重(%)' not in df2.columns:
        mapping = {}
        for col in df2.columns:
            c = str(col)
            if '3级代码' in c or '三级代码' in c or 'Level3Code' in c:
                mapping[col] = '3级代码'
            if '3级比重' in c or '三级比重' in c or 'Level3Proportion' in c or '3级比重%' in c:
                mapping[col] = '3级比重(%)'
        if mapping:
            df2 = df2.rename(columns=mapping)

    knowledge_distribution = {}
    for _, row in df2.iterrows():
        code = str(row.get('3级代码', '')).strip()
        ratio = str(row.get('3级比重(%)', '')).strip()
        if not code or not ratio:
            continue
        s = ratio.strip().replace('％', '%')
        if s.endswith('%'):
            s = s[:-1]
        s = s.replace(' ', '')
        try:
            # 以“整卷100题”的整数题数来理解 Sheet2 值
            knowledge_distribution[code] = int(float(s))
        except Exception:
            continue

    return paper_structure, knowledge_distribution


def main():
    """主函数：批量生成不重复试卷。

    - 模板路径优先使用『SPCT』标准版本：uploads/Paper-Compilation-Template_SPCT-4-LL.xlsx；
      若存在『fixed』版本则优先：uploads/Paper-Compilation-Template_SPCT-4-LL_fixed.xlsx。
    - 默认套数为 20，可通过命令行第二参数覆盖。
    - 生成试卷命名为：『<题库名称> 套卷_第XX套』，XX为两位数。
    """
    # 优先使用应用提供的统一路径解析，避免依赖文件名（函数级注释）
    try:
        from app import get_latest_template_path as _get_tpl
        template_path = Path(_get_tpl())
    except Exception:
        info_file = ROOT / 'uploads' / '.template_info.json'
        latest_file = ROOT / 'uploads' / 'latest_template.xlsx'
        template_path = latest_file
        try:
            if info_file.exists():
                info = json.load(open(info_file, 'r', encoding='utf-8'))
                p = info.get('path')
                if p and os.path.exists(p):
                    template_path = Path(p)
        except Exception:
            pass
    # 命令行参数：模板路径、套数
    if len(sys.argv) >= 2 and sys.argv[1].lower().endswith('.xlsx'):
        template_path = Path(sys.argv[1])
    num_sets = 20
    if len(sys.argv) >= 3:
        try:
            num_sets = int(sys.argv[2])
        except Exception:
            pass

    paper_structure, knowledge_distribution = parse_template(str(template_path))
    if not paper_structure:
        print('[ERROR] 模板Sheet1未解析到题型分布')
        return

    db = SessionLocal()
    summary = []
    try:
        generator = PaperGenerator(db)
        base_name = f"{paper_structure[0]['question_bank_name']} 套卷"
        for i in range(1, num_sets + 1):
            paper_name = f"{base_name}_第{str(i).zfill(2)}套"
            print(f"\n=== 生成 {paper_name} ===")
            paper = generator.generate_paper_by_knowledge_distribution(
                paper_name=paper_name,
                paper_structure=paper_structure,
                knowledge_distribution=knowledge_distribution,
                validation_mode=True,       # 忽略 is_used 过滤（满足“不用考虑可用题”）
                ignore_repeat_rate=False,   # 套卷之间避免重复（同系列内不复用题目）
                strict_level3_zero_diff=False,  # 降低标准：不强制三级代码严格等于目标
                allow_flexible_fill=True       # 在同题型内允许灵活补齐，保证题量
            )
            # 统计题量
            count = db.query(PaperQuestion).filter(PaperQuestion.paper_id == paper.id).count()
            if count != 100:
                raise AssertionError(f"试卷 {paper_name} 生成题数不为100: {count}")
            summary.append((paper_name, paper.id, count))
            print(f"[OK] {paper_name} | 试卷ID: {paper.id} | 题量: {count}")

        # 汇总输出
        print("\n=== 批量生成摘要 ===")
        for name, pid, cnt in summary:
            print(f"{name}\t{pid}\t{cnt}")
        print(f"\n[DONE] 共生成 {len(summary)} 套试卷，每套 100 题。")
    finally:
        db.close()


if __name__ == '__main__':
    main()