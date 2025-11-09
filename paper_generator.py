#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
组题功能核心逻辑
支持按规则自动组题和手动组题
"""

import random
from typing import List, Dict, Optional, Tuple, Set
from sqlalchemy.orm import Session
from models import Question, Paper, PaperQuestion, QuestionGroup, QuestionBank, PaperUsageStatus
import datetime
from docx import Document
from docx.shared import Pt
from io import BytesIO
import os
import json
import time
import sys

class PaperGenerator:
    """试卷生成器"""
    
    def __init__(self, db_session: Session):
        self.db_session = db_session

    def generate_paper_by_rules(self, 
                               paper_name: str,
                               paper_description: str = "",
                               total_score: float = 100.0,
                               duration: int = 120,
                               difficulty_level: str = "中等",
                               rules: Optional[List[Dict]] = None,
                               validate_usage_status: bool = True) -> Paper:
        """
        根据规则自动生成试卷
        
        Args:
            paper_name: 试卷名称
            paper_description: 试卷描述
            total_score: 试卷总分
            duration: 考试时长（分钟）
            difficulty_level: 试卷难度等级
            rules: 组题规则列表，格式如下：
                [
                    {
                        "question_type": "B",  # 题型代码
                        "difficulty": "3",     # 难度代码
                        "count": 10,           # 题目数量
                        "score_per_question": 5.0,  # 每题分值
                        "section_name": "单选题"    # 章节名称
                    },
                    ...
                ]
        
        Returns:
            Paper: 生成的试卷对象

        Notes:
            - 本方法不在生成阶段标记题目为已使用（Question.is_used）。
              题目使用状态由 PaperStatusService 在试卷状态切换到 USED 时统一处理，
              以避免在草稿/验证阶段过早耗尽题库的未用可用量。
        """
        if rules is None:
            rules = self._get_default_rules()
        
        # 创建试卷
        paper = Paper(
            name=paper_name,
            description=paper_description,
            total_score=total_score,
            duration=duration,
            difficulty_level=difficulty_level,
            usage_status=PaperUsageStatus.DRAFT.value  # 设置初始使用状态为草稿
        )
        
        self.db_session.add(paper)
        self.db_session.flush()  # 获取paper.id
        
        # 按规则选择题目
        question_order = 1
        for rule in rules:
            questions = self._select_questions_by_rule(rule, validate_usage_status)
            
            if len(questions) < rule.get('count', 1):
                raise ValueError(f"题型 {rule.get('question_type')} 难度 {rule.get('difficulty')} 的题目数量不足，需要 {rule.get('count')} 题，只有 {len(questions)} 题")
            
            # 随机选择指定数量的题目
            selected_questions = random.sample(questions, rule.get('count', 1))
            
            # 添加到试卷
            for question in selected_questions:
                paper_question = PaperQuestion(
                    paper_id=paper.id,
                    question_id=question.id,
                    question_order=question_order,
                    score=rule.get('score_per_question', 5.0),
                    section_name=rule.get('section_name', '')
                )
                self.db_session.add(paper_question)
                
                # 不在组卷阶段标记题目为已使用
                # 说明：题目使用状态由 PaperStatusService 在试卷状态变更为 USED 时统一标记。
                # 这样可以避免在草稿/验证阶段不必要地耗尽题库可用量。
                
                question_order += 1
        
        self.db_session.commit()
        return paper
    
    def _select_questions_by_rule(self, rule: Dict, validate_usage_status: bool = True) -> List[Question]:
        """
        根据规则选择题目

        Args:
            rule: 规则字典，包含题库、题型、数量等信息
            validate_usage_status: 为 True 时仅选择未使用题目（Question.is_used == False）

        Returns:
            满足规则的题目列表（不在此处修改题目使用状态）

        Notes:
            - 本方法仅过滤，不在选择阶段标记题目为已使用；
              使用状态标记由试卷状态服务在后续状态切换时统一完成。
        """
        query = self.db_session.query(Question)
        
        # 按题库筛选（新增）
        if rule.get('bank_id'):
            # 通过题库名称查找题库ID，然后筛选题目
            from models import QuestionBank
            bank = self.db_session.query(QuestionBank).filter(QuestionBank.题库名称 == rule['bank_id']).first()
            if bank:
                query = query.filter(Question.question_bank_id == bank.id)
            else:
                # 如果找不到题库，返回空结果
                return []
        
        # 按题型筛选 - 精确匹配题型代码
        if rule.get('question_type'):
            rule_type = rule['question_type'].strip()
            query = query.filter(Question.question_type_code == rule_type)
        
        # 排除已使用的题目（强制）
        if validate_usage_status:
            query = query.filter(Question.is_used == False)
        
        return query.all()
    
    def _get_default_rules(self) -> List[Dict]:
        """获取默认组题规则"""
        return [
            {
                "question_type": "B",
                "difficulty": "3",
                "count": 10,
                "score_per_question": 5.0,
                "section_name": "单选题"
            },
            {
                "question_type": "G",
                "difficulty": "3",
                "count": 5,
                "score_per_question": 8.0,
                "section_name": "多选题"
            },
            {
                "question_type": "C",
                "difficulty": "3",
                "count": 5,
                "score_per_question": 2.0,
                "section_name": "判断题"
            },
            {
                "question_type": "T",
                "difficulty": "3",
                "count": 3,
                "score_per_question": 5.0,
                "section_name": "填空题"
            },
            {
                "question_type": "D",
                "difficulty": "3",
                "count": 2,
                "score_per_question": 10.0,
                "section_name": "简答题"
            }
        ]
    

    
    def can_use_question(self, question_id: str) -> bool:
        """检查题目是否可以使用（未被使用）"""
        question = self.db_session.query(Question).filter(Question.id == question_id).first()
        return question is not None and not question.is_used
    
    def update_paper_usage_status(self, paper_id: str, status: PaperUsageStatus, changed_by: str = "system"):
        """更新试卷使用状态"""
        paper = self.db_session.query(Paper).filter(Paper.id == paper_id).first()
        if paper:
            paper.usage_status = status.value if isinstance(status, PaperUsageStatus) else status
            paper.usage_changed_at = datetime.datetime.now()
            paper.usage_changed_by = changed_by
            self.db_session.commit()
            return True
        return False
    
    def get_available_questions_count(self, question_bank_name: str = None, question_type: str = None) -> int:
        """获取可用题目数量"""
        query = self.db_session.query(Question).filter(Question.is_used == False)
        
        if question_bank_name:
            query = query.join(QuestionBank).filter(QuestionBank.题库名称 == question_bank_name)
        
        if question_type:
            query = query.filter(Question.question_type_code.startswith(question_type))
        
        return query.count()
    
    def _get_question_type_name(self, question_type_code: str) -> str:
        """获取题型名称，能处理 'B' 或 'B（单选题）' 等格式"""
        if not question_type_code:
            return "未知题型"
        
        # 提取括号前的代码，例如从 "B（单选题）" 中提取 "B"
        clean_code = question_type_code.split('（')[0].strip()

        type_names = {
            "B": "单选题",
            "G": "多选题", 
            "C": "判断题",
            "T": "填空题",
            "D": "简答题",
            "U": "计算题",
            "W": "论述题",
            "E": "案例分析",
            "F": "综合题"
        }
        return type_names.get(clean_code, "未知题型")
    
    def get_paper_statistics(self, paper_id: str) -> Dict:
        """获取试卷统计信息"""
        paper = self.db_session.query(Paper).filter(Paper.id == paper_id).first()
        if not paper:
            return {}
        
        paper_questions = self.db_session.query(PaperQuestion).filter(
            PaperQuestion.paper_id == paper_id
        ).order_by(PaperQuestion.question_order).all()
        
        # 统计信息
        stats = {
            "total_questions": len(paper_questions),
            "total_score": sum(pq.score for pq in paper_questions),
            "question_types": {},
            "difficulty_distribution": {},
            "sections": {}
        }
        
        for pq in paper_questions:
            question = pq.question
            
            # 题型统计
            question_type = question.question_type_code
            if question_type not in stats["question_types"]:
                stats["question_types"][question_type] = {
                    "count": 0,
                    "total_score": 0,
                    "name": self._get_question_type_name(question_type)
                }
            stats["question_types"][question_type]["count"] += 1
            stats["question_types"][question_type]["total_score"] += pq.score
            
            # 难度分布
            difficulty = question.difficulty_code
            if difficulty not in stats["difficulty_distribution"]:
                stats["difficulty_distribution"][difficulty] = {
                    "count": 0,
                    "total_score": 0
                }
            stats["difficulty_distribution"][difficulty]["count"] += 1
            stats["difficulty_distribution"][difficulty]["total_score"] += pq.score
            
            # 章节统计
            section_name = pq.section_name or "未分类"
            if section_name not in stats["sections"]:
                stats["sections"][section_name] = {
                    "count": 0,
                    "total_score": 0
                }
            stats["sections"][section_name]["count"] += 1
            stats["sections"][section_name]["total_score"] += pq.score
        
        return stats
    
    def export_paper_to_text(self, paper_id: str) -> str:
        """导出试卷为文本格式"""
        paper = self.db_session.query(Paper).filter(Paper.id == paper_id).first()
        if not paper:
            return "试卷不存在"
        
        paper_questions = self.db_session.query(PaperQuestion).filter(
            PaperQuestion.paper_id == paper_id
        ).order_by(PaperQuestion.question_order).all()
        
        # 生成试卷文本
        text = f"试卷名称：{paper.name}\n"
        text += f"试卷描述：{paper.description}\n"
        text += f"总分：{paper.total_score}分\n"
        text += f"考试时长：{paper.duration}分钟\n"
        text += f"难度等级：{paper.difficulty_level}\n"
        text += "=" * 50 + "\n\n"
        
        current_section = ""
        for i, pq in enumerate(paper_questions, 1):
            question = pq.question
            
            # 章节标题
            section_name = str(pq.section_name) if pq.section_name is not None else None
            if section_name is not None and section_name != current_section:
                current_section = pq.section_name
                text += f"\n{current_section}\n"
                text += "-" * 30 + "\n"
            
            # 题目内容
            text += f"{i}. ({pq.score}分) {question.stem}\n"
            
            # 选项（如果有）
            if question.option_a:
                text += f"   A. {question.option_a}\n"
            if question.option_b:
                text += f"   B. {question.option_b}\n"
            if question.option_c:
                text += f"   C. {question.option_c}\n"
            if question.option_d:
                text += f"   D. {question.option_d}\n"
            if question.option_e:
                text += f"   E. {question.option_e}\n"
            
            text += "\n"
        
        return text

    def generate_paper_by_knowledge_distribution(self, paper_name, paper_structure, knowledge_distribution, **kwargs):
        """
        核心组卷逻辑：按题库、题型、知识点分布生成试卷。
        
        函数用途：
        - 实现严格的三级代码比例分配，仅在当前题库内选题；不进行跨题库补齐。
        - 支持套卷模式下的重复率管控或直接忽略重复率。
        
        参数说明：
        - paper_name: 试卷名称。
        - paper_structure: 试卷结构，包含题型、题量、分值等信息。
        - knowledge_distribution: 知识点分布（键为三级代码，如"A-B-C"；允许通配符"X"表示任意层级）。
        - kwargs:
            - paper_description: 试卷描述。
            - total_score: 试卷总分。
            - duration: 考试时长（分钟）。
            - difficulty_level: 试卷难度等级。
            - repeat_rate_limit: 试题ID重复率限制，默认为0.09（9%）。
            - allow_cross_bank_fallback: 是否允许跨题库兜底（已禁用，始终视为False）。
            - allow_flexible_fill: 严格按三级代码分配后仍不足时，允许同题型内不限定三级代码补齐（默认True）。
            - ignore_repeat_rate: 忽略试题ID重复率（跨试卷重复不做限制，默认True）。
            - strict_level3_zero_diff: 严格保证三级代码差异为0（关闭宽松补齐，默认True）。
        
        返回：
        - Paper: 生成的试卷对象。
        """
        try:
            repeat_rate_limit = kwargs.get('repeat_rate_limit', 0.09)
            ignore_repeat_rate = bool(kwargs.get('ignore_repeat_rate', True))
            strict_level3_zero_diff = bool(kwargs.get('strict_level3_zero_diff', True))
            # 如果要求严格三级代码差异为0，则关闭宽松补齐
            if strict_level3_zero_diff:
                kwargs['allow_flexible_fill'] = False
            if ignore_repeat_rate:
                print("忽略重复率: 不过滤历史已用题、不做跨试卷重复校验")
            else:
                print(f"使用试题ID重复率限制: {repeat_rate_limit * 100}%")
            
            paper = Paper(
                name=paper_name,
                description=kwargs.get('paper_description', f"基于知识点分布自动生成的试卷"),
                total_score=kwargs.get('total_score', 100.0),
                duration=kwargs.get('duration', 120),
                difficulty_level=kwargs.get('difficulty_level', '中等'),
                usage_status=PaperUsageStatus.DRAFT.value  # 设置初始使用状态为草稿
            )
            self.db_session.add(paper)
            self.db_session.flush()
            print(f"创建试卷成功，试卷ID: {paper.id}")
        except Exception as e:
            print(f"创建试卷失败: {str(e)}")
            self.db_session.rollback()
            raise

        # 记录已使用的题目ID和历史套卷信息
        used_question_ids = set()
        previous_papers_questions = []
        paper_set_num = None
        
        # 检查是否为套卷模式
        if "_第" in paper_name and "套" in paper_name:
            try:
                paper_set_num = int(paper_name.split("_第")[1].split("套")[0])
            except (ValueError, IndexError):
                pass
        
        # 只有在套卷模式且套数大于1时才考虑历史重复率；若忽略重复率则跳过
        if paper_set_num and paper_set_num > 1 and not ignore_repeat_rate:
            base_paper_name = paper_name.split("_第")[0]
            previous_papers = self.db_session.query(Paper).filter(
                Paper.name.like(f"{base_paper_name}%")
            ).all()
            
            # 限制历史套卷数量，避免过度限制题目选择
            max_history_papers = 5  # 最多考虑前5套试卷的重复率
            recent_papers = sorted(previous_papers, key=lambda p: p.id, reverse=True)[:max_history_papers]
            
            for prev_paper in recent_papers:
                prev_questions = self.db_session.query(PaperQuestion).filter(
                    PaperQuestion.paper_id == prev_paper.id
                ).all()
                paper_question_ids = []
                for pq in prev_questions:
                    used_question_ids.add(pq.question_id)
                    paper_question_ids.append(pq.question_id)
                if paper_question_ids:
                    previous_papers_questions.append(paper_question_ids)
            print(f"套卷模式: 考虑最近{len(recent_papers)}套试卷的重复率，已使用题目: {len(used_question_ids)}道")
        else:
            print(f"独立组卷模式: {'忽略重复率' if ignore_repeat_rate else '不考虑历史重复率'}")

        # 预扫描：收集本次组卷所有题型下可用的三级代码及其题目数量（总量与按题型分量）
        available_level3_counts: Dict[str, int] = {}
        type_level3_availability: Dict[str, Dict[str, int]] = {}
        type_level3_availability_all: Dict[str, Dict[str, int]] = {}
        type_sequence: List[str] = [r['question_type'] for r in paper_structure]
        for rule in paper_structure:
            bank_name = rule['question_bank_name']
            q_type = rule['question_type']
            # 兼容题型代码格式：支持 'B' 或 'B（单选题）'，按前缀匹配
            clean_q_type = str(q_type).split('（')[0].strip()
            _filters = [
                QuestionBank.题库名称 == str(bank_name),
                Question.question_type_code.like(f"{clean_q_type}%")
            ]
            if not bool(kwargs.get('validation_mode', False)) and not ignore_repeat_rate:
                _filters.append(Question.is_used == False)
            base_query = self.db_session.query(Question).join(QuestionBank).filter(*_filters)
            base_query_all = self.db_session.query(Question).join(QuestionBank).filter(
                QuestionBank.题库名称 == str(bank_name),
                Question.question_type_code.like(f"{clean_q_type}%")
            )
            code_counts_for_type: Dict[str, int] = type_level3_availability.get(q_type, {}).copy()
            for q in base_query.all():
                try:
                    parts = q.id.split('-')
                    if len(parts) >= 9:
                        code = f"{parts[4]}-{parts[5]}-{parts[6]}"
                        code_counts_for_type[code] = code_counts_for_type.get(code, 0) + 1
                        available_level3_counts[code] = available_level3_counts.get(code, 0) + 1
                except Exception:
                    continue
            type_level3_availability[q_type] = code_counts_for_type
            # 全量可用（包含已使用），用于矩阵容量以支持打破重复率
            code_counts_for_type_all: Dict[str, int] = type_level3_availability_all.get(q_type, {}).copy()
            for q in base_query_all.all():
                try:
                    parts = q.id.split('-')
                    if len(parts) >= 9:
                        code = f"{parts[4]}-{parts[5]}-{parts[6]}"
                        code_counts_for_type_all[code] = code_counts_for_type_all.get(code, 0) + 1
                except Exception:
                    continue
            type_level3_availability_all[q_type] = code_counts_for_type_all
        print(f"预扫描可用三级代码数量: {len(available_level3_counts)} 个 | 题型覆盖: {list(type_level3_availability_all.keys())}")

        # 规范化并展开知识点分布（支持'X'通配符），只保留题库中存在的三级代码
        def _expand_wildcard_distribution(dist: Dict[str, float], available_counts: Dict[str, int]) -> Dict[str, float]:
            """
            展开含有通配符的三级代码分布，将如'A-X-X'均匀/按可用数量分配到实际存在的具体三级代码上。
            返回有效的、可应用的具体三级代码比例字典。
            """
            expanded: Dict[str, float] = {}
            for key, ratio in dist.items():
                try:
                    parts = key.split('-')
                    if len(parts) != 3:
                        continue
                    l1, l2, l3 = parts
                    # 找到所有匹配的实际三级代码
                    matched = []
                    for code in available_counts.keys():
                        c1, c2, c3 = code.split('-')
                        if (l1 == 'X' or l1 == c1) and (l2 == 'X' or l2 == c2) and (l3 == 'X' or l3 == c3):
                            matched.append(code)
                    if not matched:
                        print(f"警告: 规则 '{key}' 未匹配到任何题库中的三级代码，跳过")
                        continue
                    # 按可用数量加权分配比例（更稳健），权重为 available_counts
                    total_available = sum(available_counts[m] for m in matched)
                    if total_available <= 0:
                        # 退化为均分
                        per = ratio / len(matched)
                        for m in matched:
                            expanded[m] = expanded.get(m, 0.0) + per
                    else:
                        for m in matched:
                            weight = available_counts[m] / total_available
                            expanded[m] = expanded.get(m, 0.0) + ratio * weight
                except Exception as e:
                    print(f"展开规则 '{key}' 失败: {e}")
                    continue
            return expanded

        effective_knowledge_distribution = _expand_wildcard_distribution(knowledge_distribution or {}, available_level3_counts)
        if not effective_knowledge_distribution:
            # 如果上传分布为空或全部不匹配，则退化为均衡分配到所有可用代码
            if available_level3_counts:
                equal = 100.0 / len(available_level3_counts)
                effective_knowledge_distribution = {code: equal for code in available_level3_counts.keys()}
            else:
                effective_knowledge_distribution = {}
        print(f"有效知识点分布: {effective_knowledge_distribution}")

        # FIXED: 在生成矩阵前进行“3级代码比例校准”，并以校准后的整数目标作为严格列约束
        global_level3_allocations = {}
        if effective_knowledge_distribution:
            total_questions = sum(rule['count'] for rule in paper_structure)
            print(f"\n=== 3级代码比例校准与全局目标计算 ===")
            print(f"试卷总题目数: {total_questions}道题")

            # 先进行比例校准（硬容量不足时整体下调，避免巨大差异）
            calibrated_targets, calibrate_report = self._calibrate_targets(
                total_questions,
                effective_knowledge_distribution,
                available_level3_counts
            )
            if not calibrated_targets:
                raise ValueError("比例校准失败：无有效目标，请检查模板或题库容量")

            # 转换为原有格式以保持兼容性
            for level3_code, count in calibrated_targets.items():
                global_level3_allocations[level3_code] = {
                    'total_count': count,
                    'exact_count': float(count),
                    'remainder': 0.0,
                    'allocated_by_type': {},
                    'remaining_to_allocate': count
                }

            print(f"\n全局(校准后)三级代码目标:")
            for code, allocation in sorted(global_level3_allocations.items()):
                percentage = round((allocation['total_count'] / total_questions) * 100, 1)
                print(f"  {code}: {allocation['total_count']}道题 ({percentage}%)")

            allocated_total = sum(a['total_count'] for a in global_level3_allocations.values())
            print(f"\n全局目标验证: 总分配{allocated_total}道题, 预期{total_questions}道题")
            if allocated_total != total_questions:
                raise ValueError(f"校准后目标总和不等于试卷总题数: {allocated_total}!={total_questions}")

            # 计算题型总量并生成类型-代码矩阵分配（严格列约束）
            type_totals: Dict[str, int] = {}
            for r in paper_structure:
                t = r['question_type']
                type_totals[t] = type_totals.get(t, 0) + r['count']
            allocation_matrix_by_type = self._compute_type_code_allocation_matrix(
                type_totals,
                calibrated_targets,
                type_level3_availability_all,
                enforce_column_exact=bool(strict_level3_zero_diff)
            )

        question_order = 1
        for rule in paper_structure:
            bank_name = rule['question_bank_name']
            q_type = rule['question_type']
            count = rule['count']
            score = rule['score_per_question']
            # 兼容题型代码格式：支持 'B' 与 'B（单选题）' 的查询
            clean_q_type = str(q_type).split('（')[0].strip()
            _filters2 = [
                QuestionBank.题库名称 == str(bank_name),
                Question.question_type_code.like(f"{clean_q_type}%")
            ]
            if not bool(kwargs.get('validation_mode', False)) and not ignore_repeat_rate:
                _filters2.append(Question.is_used == False)
            base_query = self.db_session.query(Question).join(QuestionBank).filter(*_filters2)
            available_questions = base_query.all()
            if len(available_questions) < count:
                # 严格限定本题库：若不足则直接报错
                raise RuntimeError(f"题库 '{bank_name}' 中题型 '{q_type}' 的题目不足。需要 {count} 道，但只有 {len(available_questions)} 道。请补充题库或调整模板。")

            if effective_knowledge_distribution:
                questions_by_level3: Dict[str, List[Question]] = {}
                for q in available_questions:
                    if q.id in used_question_ids:
                        continue
                    if paper_set_num and paper_set_num > 1 and previous_papers_questions and not ignore_repeat_rate:
                        should_skip = False
                        for prev_paper_questions in previous_papers_questions:
                            if q.id in prev_paper_questions:
                                should_skip = True
                                break
                        if should_skip:
                            continue
                    try:
                        parts = q.id.split('-')
                        if len(parts) >= 9:
                            l3_code = f"{parts[4]}-{parts[5]}-{parts[6]}"
                            questions_by_level3.setdefault(l3_code, []).append(q)
                    except Exception:
                        continue
                # 构建包含已使用题目的分组（仅限当前题库）。
                base_query_all = self.db_session.query(Question).join(QuestionBank).filter(
                    QuestionBank.题库名称 == str(bank_name),
                    Question.question_type_code.like(f"{clean_q_type}%")
                )
                questions_by_level3_all: Dict[str, List[Question]] = {}
                for q in base_query_all.all():
                    try:
                        parts = q.id.split('-')
                        if len(parts) >= 9:
                            l3_code = f"{parts[4]}-{parts[5]}-{parts[6]}"
                            questions_by_level3_all.setdefault(l3_code, []).append(q)
                    except Exception:
                        continue

                selected_questions: List[Question] = []
                print(f"\n=== 题型 {q_type} 知识点分配 ===")
                print(f"题型需求: {count}道题")

                # 使用矩阵分配：直接按矩阵为当前题型分配各三级代码数量
                type_level3_allocations: Dict[str, Dict[str, int]] = {}
                per_code_counts = allocation_matrix_by_type.get(q_type, {})
                for code, global_alloc in global_level3_allocations.items():
                    base = int(per_code_counts.get(code, 0))
                    type_level3_allocations[code] = {
                        'base_count': base,
                        'global_count': global_alloc['total_count'],
                        'remaining_to_allocate': global_alloc['remaining_to_allocate'],
                    }

                # 将按题型分配结果写回全局剩余（并记录按题型的分配）
                for code, allocation in type_level3_allocations.items():
                    allocated = allocation['base_count']
                    global_level3_allocations[code]['allocated_by_type'][q_type] = allocated
                    global_level3_allocations[code]['remaining_to_allocate'] = max(0, global_level3_allocations[code]['remaining_to_allocate'] - allocated)

                # 严格按比例分配逻辑 - 确保精确匹配模板要求
                for code, allocation in type_level3_allocations.items():
                    required = allocation['base_count']
                    if required > 0:
                        print(f"三级代码 {code}: 严格分配{required}道题")
                        if code in questions_by_level3:
                            # 强制排序：代码→题型→难度→使用状态
                            available_for_code = sorted(
                                questions_by_level3[code],
                                key=lambda q: (
                                    q.difficulty_code or '3',
                                    0 if (q.is_used is False) else 1,
                                    q.id
                                )
                            )
                            selected_count = 0
                            used_in_this_paper = set()
                            for q in available_for_code:
                                if selected_count >= required:
                                    break
                                if q.id not in used_question_ids and q.id not in used_in_this_paper:
                                    selected_questions.append(q)
                                    used_in_this_paper.add(q.id)
                                    selected_count += 1
                            # 若不足，打破重复率：在本题库同题型同三级代码内选择历史已使用题目补足（允许跨试卷重复，但避免本试卷重复）
                            if selected_count < required:
                                # 打破重复率的补足同样按难度与使用状态排序
                                fallback_list = sorted(
                                    questions_by_level3_all.get(code, []),
                                    key=lambda q: (
                                        q.difficulty_code or '3',
                                        0 if (q.is_used is False) else 1,
                                        q.id
                                    )
                                )
                                for q in fallback_list:
                                    if selected_count >= required:
                                        break
                                    # 避免同卷内跨题型重复
                                    if q.id in used_in_this_paper or q.id in used_question_ids:
                                        continue
                                    selected_questions.append(q)
                                    used_in_this_paper.add(q.id)
                                    used_question_ids.add(q.id)
                                    selected_count += 1
                            # 不允许试卷内重复；若不足则保留短缺并记录
                            if selected_count < required:
                                # 当前题库不足即报错，绝不跨题库借题
                                need = required - selected_count
                                raise RuntimeError(f"题库[{bank_name}] 三级代码[{code}] 候选题不足：需求{required}，实际{selected_count}，请补充题库或调整模板")
                            if selected_count == required:
                                print(f"  [OK] 严格分配: {required}道题")
                            else:
                                print(f"  [WARN] 分配不足: 需要{required}道题，只选择了{selected_count}道题")
                                actual_allocated = selected_count
                                shortage = required - selected_count
                                print(f"  [STATS] 实际分配: {actual_allocated}道题，短缺: {shortage}道题")
                        else:
                            print(f"  [WARN] 题库中没有三级代码为 {code} 的未使用题目")
                print(f"\n题型分配验证: 总分配{sum(a['base_count'] for a in type_level3_allocations.values())}道题, 预期{count}道题")

                # 若本题型仍无任何选题，直接报错
                if len(selected_questions) == 0:
                    raise RuntimeError(f"题库[{bank_name}] 题型[{q_type}] 无可选题。请补充题库或调整模板。")

                # 严格按比例分配后的补齐策略（可选宽松模式）
                if len(selected_questions) < count:
                    remaining_needed = count - len(selected_questions)
                    # 严格同库：缺少即报错
                    raise RuntimeError(f"题库[{bank_name}] 题型[{q_type}] 分配后仍缺少 {remaining_needed} 道题。请补充题库或调整模板。")
                knowledge_filtered_questions = selected_questions
            else:
                knowledge_filtered_questions: List[Question] = []
                for q in available_questions:
                    if q.id in used_question_ids:
                        continue
                    if paper_set_num and paper_set_num > 1 and previous_papers_questions and not ignore_repeat_rate:
                        should_skip = False
                        for prev_paper_questions in previous_papers_questions:
                            if q.id in prev_paper_questions:
                                should_skip = True
                                break
                        if should_skip:
                            continue
                    knowledge_filtered_questions.append(q)
                if len(knowledge_filtered_questions) >= count:
                    selected_questions = random.sample(knowledge_filtered_questions, count)
                else:
                    selected_questions = knowledge_filtered_questions

            # 统一兜底与校正：确保每个题型最终题量达到模板要求
            if len(selected_questions) < count:
                print(f"警告：题库 '{bank_name}' 中题型 '{q_type}' 的符合知识点分布与重复率约束的题目不足。需要 {count} 道，但只有 {len(selected_questions)} 道。")
                if len(selected_questions) == 0:
                    # 最后兜底：在不引入其他题型的前提下，直接从本题型可用题中随机补足（不改变三级代码集合）
                    selected_questions = random.sample(available_questions, min(count, len(available_questions)))
                if effective_knowledge_distribution and len(selected_questions) > 0:
                    need = count - len(selected_questions)
                    if need > 0:
                        if bool(kwargs.get('allow_flexible_fill', True)):
                            print(f"[FALLBACK] 统一兜底：在同题型内不限定三级代码补齐 {need} 道")
                            picked_ids = {q.id for q in selected_questions}
                            fill_candidates = [q for q in available_questions if q.id not in picked_ids and q.id not in used_question_ids]
                            extra = fill_candidates[:need]
                            selected_questions.extend(extra)
                        else:
                            print(f"[WARN] 禁止试卷内重复：保留短缺 {need} 道，不以重复题补足")
                elif len(selected_questions) > count:
                    print(f"[FIX] 最终校正题型 {q_type}：截断多选的 {len(selected_questions) - count} 道")
                    selected_questions = selected_questions[:count]
                print(f"[OK] 题型 {q_type} 最终选择 {len(selected_questions)} / 预期 {count}")
            for q in selected_questions:
                used_question_ids.add(q.id)
                pq = PaperQuestion(
                    paper_id=paper.id,
                    question_id=q.id,
                    question_order=question_order,
                    score=score,
                    section_name=f"{self._get_question_type_name(q_type)}"
                )
                self.db_session.add(pq)
                
                # 始终不在生成阶段标记题目为已使用
                # 说明：题目使用状态由 PaperStatusService 在试卷状态切换到 USED 时统一处理。
                
                question_order += 1

        try:
            self.db_session.commit()
            print(f"试卷 {paper.name} 生成成功，共添加 {question_order - 1} 道题目")
        except Exception as e:
            print(f"数据库提交失败: {str(e)}")
            self.db_session.rollback()
            raise Exception(f"组卷失败：数据库提交错误 - {str(e)}")

        if paper_set_num and paper_set_num > 1 and not ignore_repeat_rate:
            self._verify_paper_repeat_rate(paper.id, base_paper_name, repeat_rate_limit)

        if effective_knowledge_distribution:
            print(f"\n=== 各题型分配验证 ===")
            for code, allocation in global_level3_allocations.items():
                type_sum = sum(allocation['allocated_by_type'].values())
                print(f"  {code}: 全局需求{allocation['total_count']}道, 各题型分配总和{type_sum}道")
                if type_sum != allocation['total_count']:
                    print(f"  [WARN] 分配不匹配! 全局需求{allocation['total_count']}道, 实际分配{type_sum}道")

        print("\n组卷完成统计:")
        print(f"- 试卷名称: {paper.name}")
        print(f"- 总题数: {question_order - 1}")
        bank_names = []
        for r in paper_structure:
            try:
                bank = self.db_session.query(QuestionBank).filter(
                    QuestionBank.题库名称 == r['question_bank_name']
                ).first()
                if bank:
                    bank_names.append(bank.name)
            except Exception as e:
                print(f"获取题库名称错误: {str(e)}")
        print(f"- 使用题库: {', '.join(set(bank_names)) if bank_names else '无'}")
        stats = self.get_level3_code_statistics(str(paper.id))
        for code, percent in stats.get('proportions', {}).items():
            print(f"  - {code}: {percent}%")

        # 持久化本次规则（有效分布与试卷结构），便于统计页展示"组题需求(%)"
        try:
            # 统一到应用上传目录，确保统计页与生成器路径一致
            rules_dir = r"d:\\68-PHRL_question_bank\\uploads\\paper_rules"
            os.makedirs(rules_dir, exist_ok=True)
            rule_path = os.path.join(rules_dir, f"{paper.id}.json")
            print(f"[PaperGenerator] 规则目录: {rules_dir}")
            payload = {
                'paper_id': paper.id,
                'paper_name': paper.name,
                'generated_at': time.strftime('%Y-%m-%d %H:%M:%S'),
                'paper_structure': paper_structure,
                'effective_knowledge_distribution': effective_knowledge_distribution
            }
            with open(rule_path, 'w', encoding='utf-8') as f:
                json.dump(payload, f, ensure_ascii=False, indent=2)
            # 增强日志：记录分布项数与文件大小
            try:
                file_size = os.path.getsize(rule_path)
            except Exception:
                file_size = -1
            print(f"[PaperGenerator] 已写入规则文件: {rule_path} | 分布项数: {len(effective_knowledge_distribution)} | 文件大小: {file_size} 字节")
        except Exception as e:
            print(f"[PaperGenerator] 写入规则JSON失败: {e}")

        return paper

    def _calculate_integer_allocation_fixed(self, 
                                          total_questions: int, 
                                          knowledge_distribution: Dict[str, float],
                                          available_codes: Dict[str, int]) -> Dict[str, int]:
        """
        修复后的整数分配算法 - 确保分配结果为整数，总和等于total_questions
        """
        print(f"[CALC] 使用修复后的整数分配算法")
        print(f"总题数: {total_questions}, 三级代码种类: {len(knowledge_distribution)}")
        
        # 如果没有知识点分布，均匀分配
        if not knowledge_distribution:
            codes = list(available_codes.keys())
            if not codes:
                return {}
            base_count = total_questions // len(codes)
            remainder = total_questions % len(codes)
            
            allocation = {}
            for i, code in enumerate(codes):
                allocation[code] = base_count + (1 if i < remainder else 0)
            
            return allocation
        
        # 标准化比重（确保总和为100）
        total_ratio = sum(knowledge_distribution.values())
        if total_ratio == 0:
            return self._calculate_integer_allocation_fixed(total_questions, {}, available_codes)
        
        normalized_distribution = {
            code: (ratio / total_ratio) * 100 
            for code, ratio in knowledge_distribution.items()
        }
        
        # 第一轮：按比例计算基础分配
        allocation = {}
        exact_allocations = {}  # 保存精确值用于余数分配
        
        for code, percentage in normalized_distribution.items():
            if code in available_codes:
                exact_count = (percentage / 100.0) * total_questions
                base_count = int(exact_count)  # 向下取整
                
                allocation[code] = base_count
                exact_allocations[code] = exact_count
        
        # 计算已分配总数和剩余数
        allocated_total = sum(allocation.values())
        remaining = total_questions - allocated_total
        
        print(f"第一轮分配: {allocated_total}道题，剩余: {remaining}道题")
        
        # 第二轮：分配剩余题目
        if remaining > 0:
            # 按余数大小排序，优先分配给余数大的代码
            remainders = []
            for code in allocation.keys():
                remainder = exact_allocations[code] - allocation[code]
                remainders.append((code, remainder))
            
            # 按余数从大到小排序
            remainders.sort(key=lambda x: x[1], reverse=True)
            
            # 分配剩余题目
            for i in range(remaining):
                if i < len(remainders):
                    code = remainders[i][0]
                    allocation[code] += 1
        
        # 验证分配结果
        final_total = sum(allocation.values())
        print(f"最终整数分配: {final_total}道题")
        
        if final_total != total_questions:
            print(f"[WARN] 分配警告: 分配了{final_total}道题，应为{total_questions}道题")
            # 尝试修正
            diff = total_questions - final_total
            if diff > 0:
                # 需要增加题目
                codes_with_space = [code for code in allocation.keys() if available_codes.get(code, 0) > allocation[code]]
                for i in range(diff):
                    if i < len(codes_with_space):
                        allocation[codes_with_space[i]] += 1
            elif diff < 0:
                # 需要减少题目
                codes_with_questions = [code for code in allocation.keys() if allocation[code] > 0]
                for i in range(-diff):
                    if i < len(codes_with_questions):
                        allocation[codes_with_questions[i]] -= 1
        
        return allocation

    def _compute_type_code_allocation_matrix(self, type_totals: Dict[str, int], global_targets: Dict[str, int], type_level3_availability: Dict[str, Dict[str, int]], enforce_column_exact: bool = False) -> Dict[str, Dict[str, int]]:
        """
        计算类型-三级代码分配矩阵（严格零差异列约束）。

        函数用途:
        - 行约束：每个题型分配总和 == Sheet1中该题型的题量；
        - 列约束：每个三级代码的分配总和 == 校准后的全局整数目标（绝对匹配，禁止±1容错）；
        - 容量约束：受限于题型内该代码的可用容量（使用“全量可用”以支持打破重复率与跨题库补齐）。

        算法说明：
        1) 按各类型可用量占比计算期望值与余数；
        2) 统一贪心分配在有需求的行和列之间，优先余数大的边；
        3) 在保持列目标不变的前提下进行行列迁移修补；
        4) 严格模式下不可行则抛错；非严格模式下允许行优先兜底。

        返回：类型-代码分配的整数矩阵。
        """
        types = list(type_totals.keys())
        codes = list(global_targets.keys())
        # 初始化结构
        frac = {t: {c: 0.0 for c in codes} for t in types}
        base = {t: {c: 0 for c in codes} for t in types}
        rem = {t: {c: 0.0 for c in codes} for t in types}
        # 期望值计算（用于优先级，而非最终分配）
        for c in codes:
            total_c = int(global_targets.get(c, 0))
            if total_c <= 0:
                continue
            avail_sum = sum(max(0, type_level3_availability.get(t, {}).get(c, 0)) for t in types)
            if avail_sum <= 0:
                continue
            for t in types:
                avail_tc = max(0, type_level3_availability.get(t, {}).get(c, 0))
                share = total_c * (avail_tc / avail_sum) if avail_sum > 0 else 0.0
                frac[t][c] = share
                rem[t][c] = share  # 初始余数用于排序参考
        # 统一流式分配
        need_row = {t: int(type_totals[t]) for t in types}
        need_col = {c: int(global_targets[c]) for c in codes}
        cap = {t: {c: max(0, type_level3_availability.get(t, {}).get(c, 0)) for c in codes} for t in types}

        def _edge_priority(t: str, c: str) -> float:
            # 优先考虑余数大的边，其次考虑该行/列剩余需求比例
            r = rem[t][c]
            pr = r + 0.001 * (need_row[t] + need_col[c])
            return pr

        made_progress = True
        while made_progress:
            made_progress = False
            # 构造可分配边集合
            edges = []
            for t in types:
                if need_row[t] <= 0:
                    continue
                for c in codes:
                    if need_col[c] <= 0:
                        continue
                    available = cap[t][c]
                    if available <= 0:
                        continue
                    edges.append((t, c, _edge_priority(t, c)))
            if not edges:
                break
            # 余数优先
            edges.sort(key=lambda x: x[2], reverse=True)
            for t, c, _ in edges:
                if need_row[t] <= 0 or need_col[c] <= 0 or cap[t][c] <= 0:
                    continue
                assign = min(cap[t][c], need_row[t], need_col[c])
                if assign <= 0:
                    continue
                base[t][c] += assign
                cap[t][c] -= assign
                need_row[t] -= assign
                need_col[c] -= assign
                made_progress = True
                # 小幅减少余数，避免同一边被长期锁定（仅优先级用途）
                rem[t][c] = max(0.0, rem[t][c] - assign)
                # 若本轮已满足该行或列需求，继续到下一个边
            # 循环直到无法推进

        # 结果校验与修补
        row_sums = {t: sum(base[t].values()) for t in types}
        col_sums = {c: sum(base[t][c] for t in types) for c in codes}
        print("[MATRIX] 行需求：", type_totals)
        print("[MATRIX] 行分配：", row_sums)
        print("[MATRIX] 列目标：", global_targets)
        print("[MATRIX] 列分配：", col_sums)

        # 若仍存在未满足的行需求，尝试在列已满足的前提下进行微调：
        # 优先保证行约束，尽量从未锁定的代码借位（不打破过多列分配）。
        unresolved_rows = [t for t in types if row_sums[t] != type_totals[t]]
        unresolved_cols = [c for c in codes if col_sums[c] != global_targets[c]]
        if unresolved_rows or unresolved_cols:
            print(f"[MATRIX] 分配不完全匹配，尝试修补。未满足行: {unresolved_rows} 未满足列: {unresolved_cols}")
            # 简易修补：若某行缺额，而某列仍有剩余，则在该行可用的列中尽量补足
            for t in types:
                deficit = type_totals[t] - row_sums[t]
                if deficit <= 0:
                    continue
                for c in sorted(codes, key=lambda k: frac[t][k], reverse=True):
                    col_left = global_targets[c] - col_sums[c]
                    if col_left <= 0:
                        continue
                    extra_cap = cap[t][c]
                    if extra_cap <= 0:
                        continue
                    add = min(deficit, col_left, extra_cap)
                    if add <= 0:
                        continue
                    base[t][c] += add
                    row_sums[t] += add
                    col_sums[c] += add
                    cap[t][c] -= add
                    deficit -= add
                    if deficit <= 0:
                        break

        # 二次行列平衡：在保持列总量不变的前提下，用有盈余的题型为短缺题型让渡同一代码的配额。
        # 思路：对每个短缺题型t，按其在该代码上的容量剩余，向行有盈余的题型s迁移该代码的部分配额，
        #       s减少同代码数量、t增加同代码数量，列约束不变，逐步消除行短缺。
        row_sum = {t: sum(base[t].values()) for t in types}
        deficits = {t: type_totals[t] - row_sum[t] for t in types if type_totals[t] - row_sum[t] > 0}
        surplus = {t: row_sum[t] - type_totals[t] for t in types if row_sum[t] - type_totals[t] > 0}
        if enforce_column_exact and (deficits or surplus):
            for t_def, d_amount in list(deficits.items()):
                if d_amount <= 0:
                    continue
                # 该题型在各代码上的可扩展容量
                expandable = [(c, cap[t_def][c] - base[t_def][c]) for c in codes if cap[t_def][c] - base[t_def][c] > 0]
                # 优先使用可扩展容量大的代码
                expandable.sort(key=lambda kv: kv[1], reverse=True)
                for c, can_add in expandable:
                    if d_amount <= 0:
                        break
                    need = min(d_amount, can_add)
                    # 从有盈余的题型顺序让渡该代码
                    for t_sur in list(surplus.keys()):
                        if need <= 0:
                            break
                        giveable = min(need, surplus[t_sur], base[t_sur].get(c, 0))
                        if giveable <= 0:
                            continue
                        base[t_sur][c] -= giveable
                        base[t_def][c] += giveable
                        surplus[t_sur] -= giveable
                        d_amount -= giveable
                    deficits[t_def] = d_amount
            # 重新计算行和，若仍有短缺，进入下一个阶段
            row_sum = {t: sum(base[t].values()) for t in types}
        
        # 若依然不可行，根据开关选择：
        # - enforce_column_exact=True: 不允许列容错，严格模式下直接报告并抛错；
        # - 否则：进行行优先兜底填充，可能略微偏离列约束。
        for t in types:
            deficit = type_totals[t] - row_sum[t]
            if deficit <= 0:
                continue
            if enforce_column_exact:
                print(f"[MATRIX][ERROR] 类型{t}容量不足，严格列约束下仍剩余缺额{deficit}。")
                print(f"[MATRIX][DIFF] 行目标/分配: 目标={type_totals[t]} 分配={row_sum[t]}；列目标与分配差异如下：")
                for c in codes:
                    cur = col_sums.get(c, 0)
                    tgt = int(global_targets.get(c, 0))
                    if cur != tgt:
                        diff = cur - tgt
                        print(f"  - 代码{c}: 分配{cur} 目标{tgt} 偏差{diff}")
                raise AssertionError(f"严格列约束下类型{t}分配总和不等于需求")
            print(f"[MATRIX][FALLBACK] 类型{t}仍缺额{deficit}，将按该题型剩余容量进行兜底分配，可能略微偏离列目标。")
            available_codes_for_t = [(c, cap[t][c]) for c in codes if cap[t][c] > 0]
            available_codes_for_t.sort(key=lambda kv: (frac[t][kv[0]], kv[1]), reverse=True)
            for c, ccap in available_codes_for_t:
                if deficit <= 0:
                    break
                add = min(deficit, ccap)
                base[t][c] += add
                cap[t][c] -= add
                deficit -= add
            if deficit > 0:
                print(f"[MATRIX][ERROR] 类型{t}容量不足，剩余缺额{deficit}。请检查题库与模板是否一致。")
                raise AssertionError(f"类型{t}分配总和不等于需求")

        # 列约束验证：严格模式下必须绝对匹配；非严格模式给出提示
        if enforce_column_exact:
            for c in codes:
                current = sum(base[t][c] for t in types)
                target = int(global_targets.get(c, 0))
                if current != target:
                    diff = current - target
                    print(f"[MATRIX][ERROR] 代码{c}分配{current}与目标{target}不一致，偏差{diff}")
                    raise AssertionError("严格列约束下矩阵列总量不匹配")
        else:
            for c in codes:
                current = sum(base[t][c] for t in types)
                target = int(global_targets.get(c, 0))
                if current != target:
                    diff = current - target
                    print(f"[MATRIX][WARN] 代码{c}分配{current}与目标{target}不一致，偏差{diff}（已优先满足题型总量）。")

        print("[MATRIX] 类型-代码分配矩阵计算完成。")
        return base

    def _verify_paper_repeat_rate(self, current_paper_id: str, base_paper_name: str, repeat_rate_limit: float):
        """验证当前试卷与已有试卷的重复率"""
        try:
            # 获取当前试卷的题目
            current_questions = self.db_session.query(PaperQuestion).filter(
                PaperQuestion.paper_id == current_paper_id
            ).all()
            current_question_ids = set(pq.question_id for pq in current_questions)
            
            # 获取同名系列的其他试卷
            other_papers = self.db_session.query(Paper).filter(
                Paper.name.like(f"{base_paper_name}%"),
                Paper.id != current_paper_id
            ).all()
            
            print(f"\n=== 试题重复率验证 ===")
            print(f"当前试卷题目数: {len(current_question_ids)}")
            
            for other_paper in other_papers:
                other_questions = self.db_session.query(PaperQuestion).filter(
                    PaperQuestion.paper_id == other_paper.id
                ).all()
                other_question_ids = set(pq.question_id for pq in other_questions)
                
                # 计算重复题目数量
                common_questions = current_question_ids.intersection(other_question_ids)
                repeat_rate = len(common_questions) / len(current_question_ids) if current_question_ids else 0
                
                print(f"与 '{other_paper.name}' 的重复率: {repeat_rate:.2%} ({len(common_questions)}/{len(current_question_ids)})")
                
                if repeat_rate > repeat_rate_limit:
                    print(f"警告: 重复率 {repeat_rate:.2%} 超过限制 {repeat_rate_limit:.2%}")
                else:
                    print(f"✓ 重复率符合要求")
            
            print(f"重复率验证完成")
            
        except Exception as e:
            print(f"重复率验证失败: {e}")
    
    def get_level3_code_statistics(self, paper_data) -> Dict:
        """
        获取试卷中题目的三级代码统计信息
        
        Args:
            paper_data: 可以是试卷ID（字符串）或试卷数据字典
        
        Returns:
            Dict: 包含三级代码统计信息的字典，格式：
            {
                "stats": {"B-C-A": 5, "A-B-C": 3, ...},  # 各三级代码的题目数量
                "total": 25,  # 总题目数
                "proportions": {"B-C-A": 20.0, "A-B-C": 12.0, ...}  # 各三级代码的比例
            }
        """
        
        # 判断输入类型
        if isinstance(paper_data, str):
            # 如果是字符串，作为paper_id处理
            paper_id = paper_data
            paper = self.db_session.query(Paper).filter(Paper.id == paper_id).first()
            if not paper:
                return {"stats": {}, "total": 0, "proportions": {}}
            
            paper_questions = self.db_session.query(PaperQuestion).filter(
                PaperQuestion.paper_id == paper_id
            ).all()
            
            question_ids = [pq.question.id for pq in paper_questions]
            
        elif isinstance(paper_data, dict) and 'questions' in paper_data:
            # 如果是字典，直接从questions字段获取题目ID
            question_ids = [q['id'] for q in paper_data['questions']]
            
        else:
            return {"stats": {}, "total": 0, "proportions": {}}
        
        # 统计三级代码分布
        level3_code_stats = {}
        total_questions = len(question_ids)
        
        for question_id in question_ids:
            try:
                # 解析题目ID，提取三级代码
                # 题目ID格式：SPCT-4-LL-B-B-C-A-002-002
                # 第1-3段为题库名称代码，第4段为题型代码，第5-7段为三级代码，第8段为知识点代码，第9段为顺序号
                parts = question_id.split('-')
                if len(parts) >= 9:
                    # 构建三级代码（第5-7段，例如：B-C-A）
                    level3_code = f"{parts[4]}-{parts[5]}-{parts[6]}"
                    
                    # 更新统计信息
                    if level3_code not in level3_code_stats:
                        level3_code_stats[level3_code] = 0
                    level3_code_stats[level3_code] += 1
                else:
                    print(f"题目ID格式不正确: {question_id}, 段数: {len(parts)}")
            except Exception as e:
                print(f"解析题目ID失败: {question_id}, 错误: {e}")
                continue
        
        # 计算比例
        proportions = {}
        if total_questions > 0:
            for code, count in level3_code_stats.items():
                proportions[code] = round((count / total_questions) * 100, 1)
        
        # 返回详细统计信息
        return {
            "stats": level3_code_stats,  # 计数
            "total": total_questions,  # 总题目数
            "proportions": proportions  # 比例
        }

    def _calibrate_targets(self, total_questions: int, desired_distribution: Dict[str, float], available_counts: Dict[str, int]) -> Tuple[Dict[str, int], Dict[str, Dict[str, float]]]:
        """
        3级代码比例校准（Level 3 code proportion calibration）

        函数用途（Purpose）:
        - 将模板比例转换为每个三级代码的目标题数，并与题库实际容量比较；若存在容量不足，按比例整体下调，生成校准后的整数目标；
        - 输出校准报告（每代码：需求比例、校准后比例、差异、容量），为后续抽题提供严格列目标。

        参数（Args）:
        - total_questions: 本次试卷总题数。
        - desired_distribution: 模板需求比例，键为三级代码，值为百分比或整数计数。
        - available_counts: 题库容量，键为三级代码，值为可用题目数。

        返回（Returns）:
        - calibrated_targets: 校准后的每代码整数目标题数，和为 total_questions。
        - report: 校准报告，包含 per-code 需求比例、校准后比例、差异、容量等。
        """
        # 识别整数计数输入（如各代码直接给题数）
        try:
            vals = list(desired_distribution.values())
            is_ints = all(abs(float(v) - int(float(v))) < 1e-9 for v in vals)
            sum_ints = int(sum(float(v) for v in vals))
        except Exception:
            is_ints = False
            sum_ints = 0

        # 统一得到目标计数的浮点表示
        if is_ints:
            target_float = {c: float(v) for c, v in desired_distribution.items()}
        else:
            total_ratio = sum(desired_distribution.values()) or 0.0
            if total_ratio <= 0:
                # 若模板为空或总比重为0，退化为均分到有容量的代码
                nonzero_codes = [c for c, cap in available_counts.items() if cap > 0]
                if not nonzero_codes:
                    return {}, {}
                per = total_questions / len(nonzero_codes)
                target_float = {c: per for c in nonzero_codes}
            else:
                target_float = {c: (ratio / total_ratio) * total_questions for c, ratio in desired_distribution.items()}

        # 与容量比较，若某代码容量不足，记录缺口
        deficits = {}
        for c, want in target_float.items():
            cap = float(available_counts.get(c, 0))
            if cap < want - 1e-9:
                deficits[c] = want - cap

        # 若存在容量不足，按比例整体缩放所有目标，使所有代码均不超过容量总和；
        # 缩放因子 = min(1.0, 总可用/总目标)
        total_want = sum(target_float.values()) or 0.0
        total_cap = sum(available_counts.get(c, 0) for c in target_float.keys())
        scale = 1.0
        if total_want > 0 and total_cap < total_want:
            scale = total_cap / total_want
        # 同时确保单代码不超过容量
        scaled = {c: min(target_float.get(c, 0.0) * scale, float(available_counts.get(c, 0))) for c in target_float.keys()}

        # 整数化：向下取整，再按余数分配到容量仍有空间的代码，确保总和尽量接近 total_questions
        base_int = {c: int(scaled.get(c, 0.0)) for c in scaled.keys()}
        allocated = sum(base_int.values())
        remaining = max(0, total_questions - allocated)
        # 余数列表，按小数部分从大到小分配
        remainders = sorted(((c, scaled[c] - base_int[c]) for c in base_int.keys()), key=lambda kv: kv[1], reverse=True)
        for i in range(remaining):
            if i < len(remainders):
                c = remainders[i][0]
                # 不超过容量
                if base_int[c] < int(available_counts.get(c, 0)):
                    base_int[c] += 1

        # 若整数和仍与 total_questions 不一致，进行轻微修正：优先给容量充足且余数为正的代码加减
        diff = total_questions - sum(base_int.values())
        if diff != 0:
            if diff > 0:
                # 增加到有容量的代码
                can_add = [c for c in base_int.keys() if base_int[c] < int(available_counts.get(c, 0))]
                for i in range(diff):
                    if i < len(can_add):
                        base_int[can_add[i]] += 1
            else:
                # 减少从题数较多的代码
                for i in range(-diff):
                    cmax = max(base_int.keys(), key=lambda k: base_int[k])
                    if base_int[cmax] > 0:
                        base_int[cmax] -= 1

        # 生成校准报告
        total_alloc = sum(base_int.values()) or 1
        report = {}
        for c in base_int.keys():
            want_ratio = 0.0
            if is_ints:
                want_ratio = (desired_distribution.get(c, 0.0) / total_questions) * 100.0 if total_questions > 0 else 0.0
            else:
                want_ratio = desired_distribution.get(c, 0.0)
            actual_ratio = (base_int[c] / total_alloc) * 100.0
            report[c] = {
                'required_ratio': round(want_ratio, 1),
                'actual_ratio': round(actual_ratio, 1),
                'difference': round(actual_ratio - want_ratio, 1),
                'capacity': int(available_counts.get(c, 0)),
            }
        print("[CALIBRATE] 3级代码比例校准报告 (Level 3 code calibration report):")
        for c in sorted(report.keys()):
            r = report[c]
            print(f"  {c}: 要求{r['required_ratio']}% 实际{r['actual_ratio']}% 差异{r['difference']} 容量{r['capacity']}")

        return base_int, report


    def _calculate_integer_allocation_fixed(self, 
                                          total_questions: int, 
                                          knowledge_distribution: Dict[str, float],
                                          available_codes: Dict[str, int]) -> Dict[str, int]:
        """
        修复后的整数分配算法 - 确保分配结果为整数，总和等于total_questions
        """
        # 使用ASCII日志以兼容GBK控制台编码
        print("[ALLOC] 使用修复后的整数分配算法")
        print(f"总题数: {total_questions}, 三级代码种类: {len(knowledge_distribution)}")
        
        # 若模板分布为整数计数且总和等于总题数，则直接按整数分配
        try:
            values = list(knowledge_distribution.values())
            is_int_counts = all(abs(float(v) - int(float(v))) < 1e-9 for v in values)
            sum_counts = int(sum(float(v) for v in values))
        except Exception:
            is_int_counts = False
            sum_counts = 0
        if is_int_counts and sum_counts == total_questions:
            allocation = {}
            for code, v in knowledge_distribution.items():
                want = int(float(v))
                cap = int(available_codes.get(code, 0))
                allocation[code] = min(want, cap)
            print(f"识别为整数计数分布，直接分配 {sum(allocation.values())}/{total_questions} 道题")
            return allocation
        
        # 如果没有知识点分布，均匀分配
        if not knowledge_distribution:
            codes = list(available_codes.keys())
            if not codes:
                return {}
            base_count = total_questions // len(codes)
            remainder = total_questions % len(codes)
            
            allocation = {}
            for i, code in enumerate(codes):
                allocation[code] = base_count + (1 if i < remainder else 0)
            
            return allocation
        
        # 标准化比重（确保总和为100）
        total_ratio = sum(knowledge_distribution.values())
        if total_ratio == 0:
            return self._calculate_integer_allocation_fixed(total_questions, {}, available_codes)
        
        normalized_distribution = {
            code: (ratio / total_ratio) * 100 
            for code, ratio in knowledge_distribution.items()
        }
        
        # 第一轮：按比例计算基础分配
        allocation = {}
        exact_allocations = {}  # 保存精确值用于余数分配
        
        for code, percentage in normalized_distribution.items():
            if code in available_codes:
                exact_count = (percentage / 100.0) * total_questions
                base_count = int(exact_count)  # 向下取整
                
                allocation[code] = base_count
                exact_allocations[code] = exact_count
        
        # 计算已分配总数和剩余数
        allocated_total = sum(allocation.values())
        remaining = total_questions - allocated_total
        
        print(f"第一轮分配: {allocated_total}道题，剩余: {remaining}道题")
        
        # 第二轮：分配剩余题目
        if remaining > 0:
            # 按余数大小排序，优先分配给余数大的代码
            remainders = []
            for code in allocation.keys():
                remainder = exact_allocations[code] - allocation[code]
                remainders.append((code, remainder))
            
            # 按余数从大到小排序
            remainders.sort(key=lambda x: x[1], reverse=True)
            
            # 分配剩余题目
            for i in range(remaining):
                if i < len(remainders):
                    code = remainders[i][0]
                    allocation[code] += 1
        
        # 验证分配结果
        final_total = sum(allocation.values())
        print(f"最终整数分配: {final_total}道题")
        
        if final_total != total_questions:
            print(f"[WARN] 分配警告: 分配了{final_total}道题，应为{total_questions}道题")
            # 尝试修正
            diff = total_questions - final_total
            if diff > 0:
                # 需要增加题目
                codes_with_space = [code for code in allocation.keys() if available_codes.get(code, 0) > allocation[code]]
                for i in range(diff):
                    if i < len(codes_with_space):
                        allocation[codes_with_space[i]] += 1
            elif diff < 0:
                # 需要减少题目
                codes_with_questions = [code for code in allocation.keys() if allocation[code] > 0]
                for i in range(-diff):
                    if i < len(codes_with_questions):
                        allocation[codes_with_questions[i]] -= 1
        
        return allocation

    def export_paper_to_docx(self, paper_id: str):
        """将试卷导出为 DOCX 格式，包含题型分组和格式化标题"""
        paper = self.db_session.query(Paper).filter(Paper.id == paper_id).first()
        if not paper:
            raise ValueError("试卷未找到")

        doc = Document()
        doc.add_heading(str(paper.name), level=1)
        
        meta_info = f"总分：{paper.total_score or 100.0}分    时长：{paper.duration or 120}分钟    难度：{paper.difficulty_level or '中等'}"
        doc.add_paragraph(meta_info)
        doc.add_paragraph("--------------------------------------------------")

        paper_questions = self.db_session.query(PaperQuestion).filter(PaperQuestion.paper_id == paper.id).order_by(PaperQuestion.question_order).all()

        if not paper_questions:
            doc.add_paragraph("该试卷内没有题目。")
        else:
            # 按题型分组
            sections = {}
            for pq in paper_questions:
                q = pq.question
                q_type_code = q.question_type_code or "UN"
                q_type_name = self._get_question_type_name(q_type_code)
                
                if q_type_name not in sections:
                    sections[q_type_name] = {"questions": [], "total_score": 0.0}
                
                sections[q_type_name]["questions"].append(pq)
                sections[q_type_name]["total_score"] += pq.score

            # 写入每个题型分组
            section_counter = 1
            roman_numerals = {1: '一', 2: '二', 3: '三', 4: '四', 5: '五', 6: '六'}
            
            for section_name, data in sections.items():
                questions_in_section = data["questions"]
                count = len(questions_in_section)
                score_per_question = questions_in_section[0].score if count > 0 else 0
                section_total_score = data["total_score"]
                
                section_title = f"{roman_numerals.get(section_counter, section_counter)}、{section_name}（共{count}题，每题{score_per_question}分，计{section_total_score}分）"
                doc.add_heading(section_title, level=2)

                for pq in questions_in_section:
                    q = pq.question
                    p = doc.add_paragraph()
                    p.add_run(f"第{pq.question_order}题. ").bold = True
                    stem_text = q.question_stem if q.question_stem is not None else None
                    p.add_run(stem_text)

                    # 添加选项，并为单选题排除 E 选项
                    is_single_choice = q.question_type_code and q.question_type_code.startswith('B')
                    
                    if q.option_a is not None: p.add_run(f"\nA. {q.option_a}")
                    if q.option_b is not None: p.add_run(f"\nB. {q.option_b}")
                    if q.option_c is not None: p.add_run(f"\nC. {q.option_c}")
                    if q.option_d is not None: p.add_run(f"\nD. {q.option_d}")
                    if not is_single_choice and q.option_e is not None:
                        p.add_run(f"\nE. {q.option_e}")
                    
                    doc.add_paragraph() # 添加空行
                section_counter += 1

        output = BytesIO()
        doc.save(output)
        output.seek(0)
        return output

    def calculate_papers_repeat_rates(self, paper_ids: list) -> list:
        """
        计算多套试卷之间的重复率
        
        Args:
            paper_ids: 试卷ID列表
            
        Returns:
            list: 包含重复率信息的列表，每个元素包含paper1_name, paper2_name, repeat_rate
        """
        try:
            repeat_rates = []
            
            # 获取所有试卷信息
            papers_info = {}
            for paper_id in paper_ids:
                paper = self.db_session.query(Paper).filter(Paper.id == paper_id).first()
                if paper:
                    # 获取试卷题目ID
                    paper_questions = self.db_session.query(PaperQuestion).filter(
                        PaperQuestion.paper_id == paper_id
                    ).all()
                    question_ids = set(pq.question_id for pq in paper_questions)
                    papers_info[paper_id] = {
                        'name': paper.name,
                        'question_ids': question_ids
                    }
            
            # 计算两两之间的重复率
            paper_ids_list = list(papers_info.keys())
            for i in range(len(paper_ids_list)):
                for j in range(i + 1, len(paper_ids_list)):
                    paper1_id = paper_ids_list[i]
                    paper2_id = paper_ids_list[j]
                    
                    paper1_info = papers_info[paper1_id]
                    paper2_info = papers_info[paper2_id]
                    
                    # 计算重复题目数量
                    common_questions = paper1_info['question_ids'].intersection(paper2_info['question_ids'])
                    
                    # 计算重复率（基于较小试卷的题目数量）
                    min_questions = min(len(paper1_info['question_ids']), len(paper2_info['question_ids']))
                    repeat_rate = len(common_questions) / min_questions if min_questions > 0 else 0
                    
                    repeat_rates.append({
                        'paper1_name': paper1_info['name'],
                        'paper2_name': paper2_info['name'],
                        'repeat_rate': repeat_rate,
                        'common_count': len(common_questions),
                        'paper1_count': len(paper1_info['question_ids']),
                        'paper2_count': len(paper2_info['question_ids'])
                    })
            
            return repeat_rates
            
        except Exception as e:
            print(f"计算试卷重复率失败: {e}")
            return []
    def _strict_allocate_questions(self, 
                                 paper_structure: List[Dict],
                                 knowledge_distribution: Dict[str, float],
                                 paper: Paper) -> bool:
        """
        严格按比例分配题目 - 简化逻辑，确保精确分配
        """
        print("[RULE] 开始严格按比例分配题目")
        
        total_questions = sum(rule['count'] for rule in paper_structure)
        print(f"总题目数: {total_questions}")
        
        # 第一步：计算每个三级代码应该分配的题目数
        target_allocation = {}
        try:
            values = list(knowledge_distribution.values())
            is_int_counts = all(abs(float(v) - int(float(v))) < 1e-9 for v in values)
            sum_counts = int(sum(float(v) for v in values))
        except Exception:
            is_int_counts = False
            sum_counts = 0
        if is_int_counts and sum_counts == total_questions:
            print("识别到整数计数分布，直接按整数分配")
            for code, v in knowledge_distribution.items():
                target_allocation[code] = int(float(v))
        else:
            for code, ratio in knowledge_distribution.items():
                target_count = round((ratio / 100.0) * total_questions)
                target_allocation[code] = target_count
                print(f"  {code}: 目标 {target_count} 道题 ({ratio}%)")
        
        # 第二步：调整分配确保总数等于试卷总题数
        allocated_total = sum(target_allocation.values())
        diff = total_questions - allocated_total
        
        if diff != 0:
            print(f"需要调整 {diff} 道题")
            codes = list(target_allocation.keys())
            if diff > 0:
                # 需要增加题目，按顺序分配
                for i in range(diff):
                    code = codes[i % len(codes)]
                    target_allocation[code] += 1
            else:
                # 需要减少题目，从最多的开始减
                for i in range(-diff):
                    # 找到题目数最多的代码
                    max_code = max(target_allocation.keys(), key=lambda k: target_allocation[k])
                    if target_allocation[max_code] > 0:
                        target_allocation[max_code] -= 1
        
        print("最终分配:")
        for code, count in sorted(target_allocation.items()):
            actual_ratio = round((count / total_questions) * 100)
            required_ratio = knowledge_distribution[code]
            print(f"  {code}: {count}道题 ({actual_ratio}%) [要求:{required_ratio}%]")
        
        # 第三步：直接按最终分配选择题目
        question_order = 1
        used_question_ids = set()
        
        # 获取所有可用题目并按三级代码分组
        all_questions_by_code = {}
        for rule in paper_structure:
            questions = self.db_session.query(Question).join(QuestionBank).filter(
                QuestionBank.题库名称 == str(rule['question_bank_name']),
                Question.question_type_code == rule['question_type'],
                Question.is_used == False
            ).all()
            
            for q in questions:
                try:
                    parts = q.id.split('-')
                    if len(parts) >= 9:
                        level3_code = f"{parts[4]}-{parts[5]}-{parts[6]}"
                        all_questions_by_code.setdefault(level3_code, []).append(q)
                except Exception:
                    continue
        
        # 第四步：按分配直接选择题目
        for code, required_count in target_allocation.items():
            if required_count <= 0:
                continue
                
            available_questions = all_questions_by_code.get(code, [])
            # 过滤已使用的题目
            unused_questions = [q for q in available_questions if q.id not in used_question_ids]
            
            selected_count = 0
            for q in unused_questions:
                if selected_count >= required_count:
                    break
                    
                # 添加到试卷
                pq = PaperQuestion(
                    paper_id=paper.id,
                    question_id=q.id,
                    question_order=question_order,
                    score=10,  # 默认分值
                    section_name=self._get_question_type_name(q.question_type_code)
                )
                self.db_session.add(pq)
                used_question_ids.add(q.id)
                question_order += 1
                selected_count += 1
            
            print(f"  [OK] {code}: 实际选择了 {selected_count}/{required_count} 道题")
        
        return True
    
    def _select_questions_strictly(self, 
                                 rule: Dict, 
                                 allocation: Dict[str, int],
                                 used_question_ids: Set[str]) -> List[Question]:
        """
        严格按分配选择题目

        Args:
            rule: 规则字典
            allocation: 三级代码到题数的分配
            used_question_ids: 当前试卷内已选题目ID集合，用于避免试卷内重复

        Returns:
            严格按分配选择的题目列表

        Notes:
            - 本方法不在生成阶段标记题目为已使用；
              题目使用状态由 PaperStatusService 在试卷状态切换到 USED 时统一处理。
        """
        selected_questions = []
        
        # 获取该题型的所有题目
        questions = self.db_session.query(Question).join(QuestionBank).filter(
            QuestionBank.题库名称 == str(rule['question_bank_name']),
            Question.question_type_code == rule['question_type'],
            Question.is_used == False
        ).all()
        
        # 按三级代码分组
        questions_by_level3 = {}
        for q in questions:
            try:
                parts = q.id.split('-')
                if len(parts) >= 9:
                    level3_code = f"{parts[4]}-{parts[5]}-{parts[6]}"
                    questions_by_level3.setdefault(level3_code, []).append(q)
            except Exception:
                continue
        
        # 严格按分配选择
        for code, required_count in allocation.items():
            if required_count <= 0:
                continue
            
            available_questions = questions_by_level3.get(code, [])
            # 过滤掉已使用的题目
            unused_questions = [q for q in available_questions if q.id not in used_question_ids]
            selected_count = 0
            
            # 严格选择指定数量的题目
            for q in unused_questions:
                if selected_count >= required_count:
                    break
                selected_questions.append(q)
                used_question_ids.add(q.id)  # 立即标记为已使用
                
                # 不在生成阶段标记题目为已使用
                # 说明：题目使用状态由 PaperStatusService 在试卷状态变更为 USED 时统一标记。
                
                selected_count += 1
            
            # 不允许在同一试卷内重复；不足不以重复补足
            if selected_count < required_count:
                print(f"  [WARN] 禁止试卷内重复：代码 {code} 仍短缺 {required_count - selected_count} 道")
            
            if selected_count < required_count:
                print(f"  [WARN] {code}: 需要{required_count}道题，只选择了{selected_count}道题")
            else:
                print(f"  [OK] {code}: 严格选择{required_count}道题")
        
        return selected_questions
