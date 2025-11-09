#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
试卷状态管理服务
提供试卷状态转换和题目使用状态管理功能
"""

from typing import List, Dict, Optional, Tuple
from sqlalchemy.orm import Session
from sqlalchemy import func, and_, or_
from datetime import datetime
import logging

from models import Paper, Question, PaperQuestion, PaperUsageStatus

logger = logging.getLogger(__name__)

class PaperStatusService:
    """试卷状态管理服务类"""
    
    def __init__(self, db_session: Session):
        self.db_session = db_session
    
    def change_paper_status(self, paper_id: str, new_status: PaperUsageStatus, 
                           changed_by: str = "system", reason: str = "") -> Tuple[bool, str]:
        """
        转换试卷状态
        
        Args:
            paper_id: 试卷ID
            new_status: 新状态
            changed_by: 操作人
            reason: 状态变更原因
            
        Returns:
            (成功标志, 消息)
        """
        try:
            paper = self.db_session.query(Paper).filter(Paper.id == paper_id).first()
            if not paper:
                return False, f"试卷 {paper_id} 不存在"
            
            old_status = paper.usage_status
            
            # 验证状态转换的合法性
            if not self._validate_status_transition(old_status, new_status):
                return False, f"不允许从 {old_status} 转换到 {new_status}"
            
            # 执行状态转换相关的业务逻辑
            success, message = self._execute_status_change(paper, old_status, new_status)
            if not success:
                return False, message
            
            # 更新试卷状态
            paper.usage_status = new_status.value if isinstance(new_status, PaperUsageStatus) else str(new_status)
            paper.usage_changed_at = datetime.now()
            paper.usage_changed_by = changed_by
            
            self.db_session.commit()
            
            logger.info(f"试卷 {paper_id} 状态从 {old_status} 变更为 {paper.usage_status}，操作人: {changed_by}，原因: {reason}")
            return True, f"试卷状态已成功变更为 {paper.usage_status}"
            
        except Exception as e:
            self.db_session.rollback()
            logger.error(f"试卷状态变更失败: {str(e)}")
            return False, f"状态变更失败: {str(e)}"
    
    def change_paper_status(self, paper_id: str, new_status: PaperUsageStatus, 
                           changed_by: str = "system", reason: str = "") -> Tuple[bool, str]:
        """
        转换试卷状态
        
        Args:
            paper_id: 试卷ID
            new_status: 新状态
            changed_by: 操作人
            reason: 状态变更原因
            
        Returns:
            (成功标志, 消息)
        """
        try:
            paper = self.db_session.query(Paper).filter(Paper.id == paper_id).first()
            if not paper:
                return False, f"试卷 {paper_id} 不存在"
            
            old_status = paper.usage_status
            
            # 验证状态转换的合法性
            if not self._validate_status_transition(old_status, new_status):
                return False, f"不允许从 {old_status} 转换到 {new_status}"
            
            # 执行状态转换相关的业务逻辑
            success, message = self._execute_status_change(paper, old_status, new_status)
            if not success:
                return False, message
            
            # 更新试卷状态
            paper.usage_status = new_status.value if isinstance(new_status, PaperUsageStatus) else str(new_status)
            paper.usage_changed_at = datetime.now()
            paper.usage_changed_by = changed_by
            
            self.db_session.commit()
            
            logger.info(f"试卷 {paper_id} 状态从 {old_status} 变更为 {paper.usage_status}，操作人: {changed_by}，原因: {reason}")
            return True, f"试卷状态已成功变更为 {paper.usage_status}"
            
        except Exception as e:
            self.db_session.rollback()
            logger.error(f"试卷状态变更失败: {str(e)}")
            return False, f"状态变更失败: {str(e)}"
    
    def _validate_status_transition(self, old_status: str, new_status: PaperUsageStatus) -> bool:
        """验证状态转换的合法性"""
        # 定义允许的状态转换
        allowed_transitions = {
            PaperUsageStatus.DRAFT: [PaperUsageStatus.VALIDATED, PaperUsageStatus.CANCELLED],
            PaperUsageStatus.VALIDATED: [PaperUsageStatus.USED, PaperUsageStatus.CANCELLED],
            PaperUsageStatus.USED: [PaperUsageStatus.CANCELLED],
            PaperUsageStatus.CANCELLED: [PaperUsageStatus.DRAFT]
        }
        
        # 如果旧状态是字符串，转换为枚举
        if isinstance(old_status, str):
            try:
                old_status = PaperUsageStatus(old_status)
            except ValueError:
                # 如果字符串不匹配任何枚举值，允许转换到任何状态
                return True
        
        allowed_new_statuses = allowed_transitions.get(old_status, [])
        return new_status in allowed_new_statuses
    
    def _execute_status_change(self, paper: Paper, old_status: str, new_status: PaperUsageStatus) -> Tuple[bool, str]:
        """执行状态变更的业务逻辑"""
        try:
            if new_status == PaperUsageStatus.USED:
                # 当试卷状态变为已使用时，标记所有题目为已使用
                return self._mark_paper_questions_as_used(paper)
            elif new_status == PaperUsageStatus.CANCELLED:
                # 当试卷状态变为已取消时，释放所有题目
                return self._release_paper_questions(paper)
            elif new_status == PaperUsageStatus.DRAFT:
                # 当试卷状态变为草稿时，可以选择释放题目（根据业务需求）
                # 这里默认不自动释放，保持题目已使用状态
                pass
            
            return True, "状态变更执行成功"
            
        except Exception as e:
            return False, f"执行状态变更失败: {str(e)}"
    
    def _mark_paper_questions_as_used(self, paper: Paper) -> Tuple[bool, str]:
        """标记试卷中的所有题目为已使用"""
        try:
            paper_questions = self.db_session.query(PaperQuestion).filter(
                PaperQuestion.paper_id == paper.id
            ).all()
            
            updated_count = 0
            current_time = datetime.now()
            
            for pq in paper_questions:
                question = self.db_session.query(Question).filter(Question.id == pq.question_id).first()
                if question and not question.is_used:
                    question.is_used = True
                    question.used_first_time = current_time
                    question.used_paper_id = paper.id
                    updated_count += 1
            
            logger.info(f"试卷 {paper.id} 标记为已使用，更新了 {updated_count} 道题目的状态")
            return True, f"成功标记 {updated_count} 道题目为已使用"
            
        except Exception as e:
            return False, f"标记题目状态失败: {str(e)}"
    
    def _release_paper_questions(self, paper: Paper) -> Tuple[bool, str]:
        """释放试卷中的所有题目（标记为未使用）"""
        try:
            paper_questions = self.db_session.query(PaperQuestion).filter(
                PaperQuestion.paper_id == paper.id
            ).all()
            
            released_count = 0
            
            for pq in paper_questions:
                question = self.db_session.query(Question).filter(Question.id == pq.question_id).first()
                if question and question.is_used and question.used_paper_id == paper.id:
                    question.is_used = False
                    question.used_first_time = None
                    question.used_paper_id = None
                    released_count += 1
            
            logger.info(f"试卷 {paper.id} 已取消，释放了 {released_count} 道题目")
            return True, f"成功释放 {released_count} 道题目"
            
        except Exception as e:
            return False, f"释放题目失败: {str(e)}"
    
    def get_paper_status_info(self, paper_id: str) -> Dict:
        """获取试卷状态信息"""
        paper = self.db_session.query(Paper).filter(Paper.id == paper_id).first()
        if not paper:
            return {}
        
        # 获取试卷题目统计
        total_questions = self.db_session.query(PaperQuestion).filter(
            PaperQuestion.paper_id == paper_id
        ).count()
        
        # 获取已使用题目数量
        used_questions = self.db_session.query(PaperQuestion).join(Question).filter(
            PaperQuestion.paper_id == paper_id,
            Question.is_used == True
        ).count()
        
        return {
            'paper_id': paper.id,
            'paper_name': paper.name,
            'current_status': paper.usage_status,
            'status_changed_at': paper.usage_changed_at.isoformat() if paper.usage_changed_at else None,
            'status_changed_by': paper.usage_changed_by,
            'total_questions': total_questions,
            'used_questions': used_questions,
            'usage_percentage': (used_questions / total_questions * 100) if total_questions > 0 else 0
        }
    
    def reset_question_usage_status(self, question_ids: Optional[List[str]] = None, reset_by: str = "system") -> Tuple[bool, str]:
        """
        批量重置题目使用状态
        
        Args:
            question_ids: 要重置的题目ID列表；如为None或空，则重置所有已使用题目
            reset_by: 操作人
            
        Returns:
            (成功标志, 消息)
        """
        try:
            reset_count = 0
            
            if not question_ids:
                # 未提供ID时，重置所有已使用题目
                questions = self.db_session.query(Question).filter(Question.is_used == True).all()
            else:
                # 提供了ID列表时，仅重置指定题目
                questions = self.db_session.query(Question).filter(Question.id.in_(question_ids)).all()
            
            for question in questions:
                if question.is_used:
                    question.is_used = False
                    question.used_first_time = None
                    question.used_paper_id = None
                    reset_count += 1
            
            self.db_session.commit()
            
            logger.info(f"批量重置题目使用状态，操作人: {reset_by}，重置了 {reset_count} 道题目")
            return True, f"成功重置 {reset_count} 道题目的使用状态"
            
        except Exception as e:
            self.db_session.rollback()
            logger.error(f"批量重置题目状态失败: {str(e)}")
            return False, f"批量重置失败: {str(e)}"
    
    def get_all_used_questions(self, limit: Optional[int] = None) -> List[Dict]:
        """获取所有已使用的题目列表"""
        query = self.db_session.query(Question, Paper.name.label('used_in_paper_name')).outerjoin(
            Paper, Question.used_paper_id == Paper.id
        ).filter(Question.is_used == True)
        
        if limit:
            query = query.limit(limit)
        
        results = []
        for question, paper_name in query.all():
            results.append({
                'question_id': question.id,
                'question_content': question.content[:100] + '...' if len(question.content) > 100 else question.content,
                'question_type': question.question_type_code,
                'difficulty': question.difficulty_code,
                'used_first_time': question.used_first_time.isoformat() if question.used_first_time else None,
                'used_in_paper_id': question.used_paper_id,
                'used_in_paper_name': paper_name
            })
        
        return results
    
    def get_usage_statistics(self) -> Dict:
        """获取使用状态统计信息"""
        total_questions = self.db_session.query(func.count(Question.id)).scalar()
        used_questions = self.db_session.query(func.count(Question.id)).filter(Question.is_used == True).scalar()
        
        # 按状态统计试卷数量
        paper_stats = {}
        for status in PaperUsageStatus:
            count = self.db_session.query(func.count(Paper.id)).filter(Paper.usage_status == status.value).scalar()
            paper_stats[status.value] = count
        
        return {
            'total_questions': total_questions,
            'used_questions': used_questions,
            'unused_questions': total_questions - used_questions,
            'usage_rate': (used_questions / total_questions * 100) if total_questions > 0 else 0,
            'paper_stats': paper_stats
        }