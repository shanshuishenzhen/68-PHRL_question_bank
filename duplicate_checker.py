#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
题库查重工具 - 核心算法模块

功能：
- 基于模糊匹配算法检测Excel题库中的重复试题
- 支持题干和选项的相似度检测
- 支持命令行参数配置
- 提供详细的错误处理和日志记录

作者：题库查重工具开发团队
版本：1.3.0
更新时间：2024年
"""

import sys
import os
import argparse
import logging
from pathlib import Path
from typing import List, Tuple, Optional, Dict, Any
from datetime import datetime
import shutil

try:
    import pandas as pd
except ImportError:
    print("错误：未安装pandas库，请运行 'pip install pandas' 进行安装")
    sys.exit(1)

try:
    from rapidfuzz import fuzz
except ImportError:
    print("错误：未安装rapidfuzz库，请运行 'pip install rapidfuzz' 进行安装")
    sys.exit(1)

try:
    import openpyxl
except ImportError:
    print("错误：未安装openpyxl库，请运行 'pip install openpyxl' 进行安装")
    sys.exit(1)

# 配置日志
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler('duplicate_check.log', encoding='utf-8')
    ]
)
logger = logging.getLogger(__name__)

# 默认配置参数
DEFAULT_CONFIG = {
    'file_path': './uploads/find_duplicate_data.xlsx',
    'sheet_name': 0,
    'threshold': 75,
    'type_col': '题型代码',
    'stem_col': '试题（题干）',
    'option_cols': [
        '试题（选项A）', '试题（选项B）', '试题（选项C）', 
        '试题（选项D）', '试题（选项E）'
    ],
    'answer_col': '正确答案',
    'output_suffix': '_with_repeat',
    'mode': 'smart_match'  # full, question_only, options_only, smart_match
}


class DuplicateChecker:
    """
    题库查重检测器
    
    提供基于模糊匹配的题库重复检测功能，支持多种检测模式和自定义配置。
    """
    
    def __init__(self, config: Optional[Dict[str, Any]] = None):
        """
        初始化查重检测器
        
        参数:
            config (dict, optional): 配置参数字典，如果为None则使用默认配置
        """
        self.config = {**DEFAULT_CONFIG, **(config or {})}
        self.df: Optional[pd.DataFrame] = None
        self.results: List[Tuple[int, int, float]] = []
        
    def validate_file(self, file_path: str) -> bool:
        """
        验证输入文件是否存在且格式正确
        
        参数:
            file_path (str): 文件路径
            
        返回:
            bool: 文件验证结果
        """
        try:
            path = Path(file_path)
            if not path.exists():
                logger.error(f"文件不存在: {file_path}")
                return False
                
            if path.suffix.lower() not in ['.xlsx', '.xls']:
                logger.error(f"不支持的文件格式: {path.suffix}")
                return False
                
            # 检查文件是否被占用
            try:
                with open(file_path, 'rb') as f:
                    pass
            except PermissionError:
                logger.error(f"文件被占用，无法访问: {file_path}")
                return False
                
            return True
            
        except Exception as e:
            logger.error(f"文件验证失败: {e}")
            return False
    
    def normalize_column_name(self, col_name: str) -> str:
        """
        标准化列名，去除所有空格以匹配不带空格的字段名
        
        参数:
            col_name (str): 原始列名
            
        返回:
            str: 标准化后的列名（去除所有空格）
        """
        # 去除所有空格
        normalized = str(col_name).replace(' ', '')
        return normalized
    
    def find_matching_column(self, target_col: str, available_cols: List[str]) -> Optional[str]:
        """
        在可用列中查找匹配的列名
        
        参数:
            target_col (str): 目标列名
            available_cols (List[str]): 可用的列名列表
            
        返回:
            Optional[str]: 匹配的列名，如果没有找到则返回None
        """
        # 首先尝试精确匹配
        if target_col in available_cols:
            return target_col
            
        # 尝试标准化匹配
        normalized_target = self.normalize_column_name(target_col)
        for col in available_cols:
            if self.normalize_column_name(col) == normalized_target:
                return col
                
        return None
    
    def load_data(self, file_path: str) -> bool:
        """
        加载Excel数据文件
        
        参数:
            file_path (str): Excel文件路径
            
        返回:
            bool: 加载成功返回True，失败返回False
        """
        try:
            if not self.validate_file(file_path):
                return False
                
            logger.info(f"正在加载文件: {file_path}")
            self.df = pd.read_excel(
                file_path, 
                sheet_name=self.config['sheet_name'],
                engine='openpyxl'
            )
            
            # 创建列名映射字典
            column_mapping = {}
            available_cols = list(self.df.columns)
            
            # 验证并映射必要的列
            required_cols = [self.config['type_col'], self.config['stem_col']] + self.config['option_cols'] + [self.config['answer_col']]
            missing_cols = []
            
            for required_col in required_cols:
                matched_col = self.find_matching_column(required_col, available_cols)
                if matched_col:
                    column_mapping[required_col] = matched_col
                    logger.info(f"列名映射: '{required_col}' -> '{matched_col}'")
                else:
                    missing_cols.append(required_col)
            
            if missing_cols:
                logger.error(f"缺少必要的列: {missing_cols}")
                logger.info(f"可用的列: {available_cols}")
                # 尝试显示相似的列名
                for missing_col in missing_cols:
                    similar_cols = [col for col in available_cols if missing_col.replace('（', '').replace('）', '') in col]
                    if similar_cols:
                        logger.info(f"可能的匹配列 '{missing_col}': {similar_cols}")
                return False
            
            # 更新配置中的列名为实际的列名
            self.config['type_col'] = column_mapping[self.config['type_col']]
            self.config['stem_col'] = column_mapping[self.config['stem_col']]
            self.config['option_cols'] = [column_mapping[col] for col in self.config['option_cols']]
            self.config['answer_col'] = column_mapping[self.config['answer_col']]
                
            logger.info(f"成功加载数据，共 {len(self.df)} 行")
            return True
            
        except Exception as e:
            logger.error(f"加载数据失败: {e}")
            return False
    
    def calculate_similarity(self, row1: pd.Series, row2: pd.Series) -> Tuple[float, List[float]]:
        """
        计算两行数据的相似度
        
        参数:
            row1 (pd.Series): 第一行数据
            row2 (pd.Series): 第二行数据
            
        返回:
            Tuple[float, List[float]]: (题干相似度, 选项相似度列表)
        """
        try:
            # 首先检查题型代码是否相同
            type1 = str(row1[self.config['type_col']]).strip()
            type2 = str(row2[self.config['type_col']]).strip()
            
            # 如果题型代码不同，直接返回0相似度
            if type1 != type2:
                return 0.0, [0.0] * len(self.config['option_cols'])
            
            # 计算题干相似度
            stem1 = str(row1[self.config['stem_col']]).strip()
            stem2 = str(row2[self.config['stem_col']]).strip()
            stem_sim = fuzz.token_set_ratio(stem1, stem2)
            
            # 计算选项相似度 - 使用智能匹配算法
            options_sim = self._calculate_options_similarity_smart(row1, row2)
            
            # 检查正确答案是否相同
            answer1 = str(row1[self.config['answer_col']]).strip()
            answer2 = str(row2[self.config['answer_col']]).strip()
            
            # 智能答案差异处理：如果选项高度相似，减少答案差异的惩罚
            if answer1 != answer2:
                # 检查选项相似度
                valid_options_sim = [sim for sim in options_sim if sim > 0]
                avg_options_sim = sum(valid_options_sim) / len(valid_options_sim) if valid_options_sim else 0
                
                # 如果选项平均相似度很高（>=95%），说明内容基本相同，只是答案不同
                if avg_options_sim >= 95:
                    # 几乎不惩罚，只降低1%
                    stem_sim = stem_sim * 0.99
                elif avg_options_sim >= 90:
                    # 轻微惩罚，降低3%
                    stem_sim = stem_sim * 0.97
                else:
                    # 正常惩罚，降低5%
                    stem_sim = stem_sim * 0.95
            
            return stem_sim, options_sim
            
        except Exception as e:
            logger.warning(f"计算相似度时出错: {e}")
            return 0.0, [0.0] * len(self.config['option_cols'])
    
    def _calculate_options_similarity_smart(self, row1: pd.Series, row2: pd.Series) -> List[float]:
        """
        智能计算选项相似度，支持内容相同但顺序不同的情况
        
        参数:
            row1 (pd.Series): 第一行数据
            row2 (pd.Series): 第二行数据
            
        返回:
            List[float]: 选项相似度列表
        """
        try:
            # 获取两行的所有选项
            options1 = []
            options2 = []
            
            for col in self.config['option_cols']:
                if col in row1.index:
                    opt1 = str(row1[col]).strip()
                    if opt1 and opt1.lower() != 'nan':
                        options1.append(opt1)
                
                if col in row2.index:
                    opt2 = str(row2[col]).strip()
                    if opt2 and opt2.lower() != 'nan':
                        options2.append(opt2)
            
            # 如果选项数量不同，使用传统方法
            if len(options1) != len(options2):
                return self._calculate_options_similarity_traditional(row1, row2)
            
            # 使用最佳匹配算法
            if len(options1) == 0:
                return [0.0] * len(self.config['option_cols'])
            
            # 计算所有可能的匹配组合
            from itertools import permutations
            
            best_total_similarity = 0.0
            best_similarities = [0.0] * len(options1)
            
            # 尝试所有可能的排列组合
            for perm in permutations(range(len(options2))):
                total_sim = 0.0
                current_similarities = []
                
                for i, j in enumerate(perm):
                    sim = fuzz.token_set_ratio(options1[i], options2[j])
                    current_similarities.append(sim)
                    total_sim += sim
                
                # 如果这个排列的总相似度更高，更新最佳匹配
                if total_sim > best_total_similarity:
                    best_total_similarity = total_sim
                    best_similarities = current_similarities[:]
            
            # 补齐到标准长度
            while len(best_similarities) < len(self.config['option_cols']):
                best_similarities.append(0.0)
            
            return best_similarities[:len(self.config['option_cols'])]
            
        except Exception as e:
            logger.warning(f"智能选项相似度计算失败，使用传统方法: {e}")
            return self._calculate_options_similarity_traditional(row1, row2)
    
    def _calculate_options_similarity_traditional(self, row1: pd.Series, row2: pd.Series) -> List[float]:
        """
        传统的按位置计算选项相似度
        
        参数:
            row1 (pd.Series): 第一行数据
            row2 (pd.Series): 第二行数据
            
        返回:
            List[float]: 选项相似度列表
        """
        options_sim = []
        for col in self.config['option_cols']:
            if col in row1.index and col in row2.index:
                opt1 = str(row1[col]).strip()
                opt2 = str(row2[col]).strip()
                sim = fuzz.token_set_ratio(opt1, opt2)
                options_sim.append(sim)
            else:
                options_sim.append(0.0)
        
        return options_sim
    
    def is_duplicate(self, stem_sim: float, options_sim: List[float]) -> bool:
        """
        根据检测模式判断是否为重复
        
        参数:
            stem_sim (float): 题干相似度
            options_sim (List[float]): 选项相似度列表
            
        返回:
            bool: 是否为重复
        """
        threshold = self.config['threshold']
        mode = self.config['mode']
        
        if mode == 'question_only':
            return stem_sim >= threshold
        elif mode == 'options_only':
            return all(sim >= threshold for sim in options_sim)
        elif mode == 'smart_match':
            # 智能匹配模式：优化选项匹配逻辑
            # 过滤掉相似度为0的选项（通常是空选项）
            valid_options_sim = [sim for sim in options_sim if sim > 0]
            
            if len(valid_options_sim) == 0:
                # 如果没有有效选项，只看题干
                return stem_sim >= threshold
            
            avg_options_sim = sum(valid_options_sim) / len(valid_options_sim)
            
            # 检查是否有足够多的高相似度选项
            high_sim_count = sum(1 for sim in valid_options_sim if sim >= 90)
            total_valid_options = len(valid_options_sim)
            
            # 如果大部分选项都高度相似（>=90%），启用智能模式
            if (high_sim_count >= max(1, total_valid_options * 0.6)) and avg_options_sim >= 85:
                # 降低题干阈值到70%或原阈值的80%，取较大值
                smart_threshold = max(70, threshold * 0.8)
                return stem_sim >= smart_threshold
            else:
                # 使用标准阈值，但只要求有效选项达标
                valid_options_ok = all(sim >= threshold for sim in valid_options_sim)
                return stem_sim >= threshold and valid_options_ok
        else:  # full mode
             return stem_sim >= threshold and all(sim >= threshold for sim in options_sim)
    
    def find_matches(self, progress_callback=None) -> bool:
        """
        执行表格匹配，在A表格中标记被B表格选中的行，同时在B表格中标记匹配状态
        
        参数:
            progress_callback (callable, optional): 进度回调函数，接收参数(current, total, message)
        
        返回:
            bool: 匹配成功返回True，失败返回False
        """
        try:
            if self.table_a is None or self.table_b is None:
                logger.error("表格数据未加载，请先调用load_tables方法")
                return False
            
            logger.info("开始表格匹配...")
            
            # 为A表格添加匹配标记列
            match_col = f'匹配标记_{self.config["threshold"]}%'
            self.table_a[match_col] = ''
            
            # 添加匹配详情列
            detail_col = f'匹配详情_{self.config["threshold"]}%'
            self.table_a[detail_col] = ''
            
            # 添加差异分析列
            diff_col = f'差异分析_{self.config["threshold"]}%'
            self.table_a[diff_col] = ''
            
            # 添加修改内容对比列
            comparison_col = f'内容对比_{self.config["threshold"]}%'
            self.table_a[comparison_col] = ''
            
            # 为B表格添加反向标注列
            b_match_col = f'匹配状态_{self.config["threshold"]}%'
            self.table_b[b_match_col] = '未匹配'
            
            b_detail_col = f'匹配详情_{self.config["threshold"]}%'
            self.table_b[b_detail_col] = ''
            
            b_reason_col = f'未匹配原因_{self.config["threshold"]}%'
            self.table_b[b_reason_col] = ''
            
            # 为B表格中的每一行在A表格中寻找最佳匹配
            total_comparisons = len(self.table_b) * len(self.table_a)
            current_comparison = 0
            
            for b_idx in range(len(self.table_b)):
                best_match_idx = -1
                best_similarity = 0.0
                best_stem_sim = 0.0
                best_options_sim = []
                
                # 在A表格中寻找最佳匹配
                for a_idx in range(len(self.table_a)):
                    current_comparison += 1
                    
                    # 进度显示
                    if current_comparison % 1000 == 0:
                        progress = (current_comparison / total_comparisons) * 100
                        progress_msg = f"匹配进度: {progress:.1f}% ({current_comparison}/{total_comparisons})"
                        logger.info(progress_msg)
                        
                        # 调用进度回调函数
                        if progress_callback:
                            try:
                                progress_callback(current_comparison, total_comparisons, progress_msg)
                            except Exception as e:
                                logger.warning(f"进度回调函数调用失败: {e}")
                    
                    # 计算相似度
                    stem_sim, options_sim = self.calculate_similarity(
                        self.table_a.iloc[a_idx], self.table_b.iloc[b_idx]
                    )
                    
                    # 判断是否匹配
                    if self.is_match(stem_sim, options_sim):
                        # 计算综合相似度（题干权重0.4，选项权重0.6）
                        # 只考虑有效选项（相似度>0的选项）
                        valid_options_sim = [sim for sim in options_sim if sim > 0]
                        avg_options_sim = sum(valid_options_sim) / len(valid_options_sim) if valid_options_sim else 0
                        combined_sim = stem_sim * 0.4 + avg_options_sim * 0.6
                        
                        # 更新最佳匹配
                        if combined_sim > best_similarity:
                            best_match_idx = a_idx
                            best_similarity = combined_sim
                            best_stem_sim = stem_sim
                            best_options_sim = options_sim
                
                # 如果找到匹配，标记A表格和B表格中的对应行
                if best_match_idx >= 0:
                    # 标记A表格
                    self.table_a.at[best_match_idx, match_col] = '已选中'
                    
                    # 记录A表格详细信息
                    detail_info = f'B表第{b_idx+1}行 题干:{best_stem_sim:.1f}% 选项:{[f"{s:.1f}%" for s in best_options_sim]}'
                    current_detail = self.table_a.at[best_match_idx, detail_col]
                    if current_detail:
                        self.table_a.at[best_match_idx, detail_col] = current_detail + '; ' + detail_info
                    else:
                        self.table_a.at[best_match_idx, detail_col] = detail_info
                    
                    # 进行差异分析
                    differences, content_comparison = self.analyze_differences(
                        self.table_a.iloc[best_match_idx], self.table_b.iloc[b_idx]
                    )
                    
                    # 记录A表格差异分析结果
                    if differences.get('changed_fields'):
                        diff_summary = f"B表第{b_idx+1}行有修改: {', '.join(differences['changed_fields'])}"
                        self.table_a.at[best_match_idx, diff_col] = diff_summary
                        self.table_a.at[best_match_idx, comparison_col] = content_comparison
                    else:
                        self.table_a.at[best_match_idx, diff_col] = f"B表第{b_idx+1}行内容完全一致"
                        self.table_a.at[best_match_idx, comparison_col] = "无差异"
                    
                    # 标记B表格匹配状态
                    self.table_b.at[b_idx, b_match_col] = '已匹配'
                    self.table_b.at[b_idx, b_detail_col] = f'匹配A表第{best_match_idx+1}行 相似度:{best_similarity:.1f}%'
                    self.table_b.at[b_idx, b_reason_col] = '成功匹配'
                    
                    # 记录匹配结果
                    self.matches.append((best_match_idx, b_idx, best_similarity))
                else:
                    # 未找到匹配，分析原因
                    unmatch_reason = self._analyze_unmatch_reason(b_idx)
                    self.table_b.at[b_idx, b_match_col] = '不在A表中'
                    self.table_b.at[b_idx, b_detail_col] = '未找到匹配项'
                    self.table_b.at[b_idx, b_reason_col] = unmatch_reason
            
            logger.info(f"表格匹配完成，找到 {len(self.matches)} 个匹配项")
            return True
            
        except Exception as e:
            logger.error(f"表格匹配失败: {e}")
            return False
    
    def save_results(self, output_path: str) -> bool:
        """
        保存匹配结果，包括A表格的匹配标记和B表格的反向标注
        
        参数:
            output_path (str): 输出文件路径
            
        返回:
            bool: 保存成功返回True，失败返回False
        """
        try:
            if self.table_a is None or self.table_b is None:
                logger.error("没有表格数据可保存")
                return False
            
            logger.info(f"正在保存匹配结果到: {output_path}")
            
            # 确保输出目录存在
            Path(output_path).parent.mkdir(parents=True, exist_ok=True)
            
            # 使用ExcelWriter保存多个工作表
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                # 保存A表格（带匹配标记）
                self.table_a.to_excel(writer, sheet_name='A表_匹配结果', index=False)
                
                # 保存B表格（带反向标注）
                self.table_b.to_excel(writer, sheet_name='B表_匹配状态', index=False)
                
                # 保存未匹配行的单独报告
                b_match_col = f'匹配状态_{self.config["threshold"]}%'
                unmatched_rows = self.table_b[self.table_b[b_match_col] == '不在A表中']
                if not unmatched_rows.empty:
                    unmatched_rows.to_excel(writer, sheet_name='未匹配行报告', index=False)
                    logger.info(f"发现 {len(unmatched_rows)} 行未匹配数据")
            
            logger.info(f"匹配结果已保存到: {output_path}")
            return True
            
        except Exception as e:
            logger.error(f"保存匹配结果失败: {e}")
            return False
    
    def _get_unique_filename(self, file_path: str) -> str:
        """
        获取唯一的文件名，如果文件已存在则自动添加序号或时间戳
        
        参数:
            file_path (str): 原始文件路径
            
        返回:
            str: 唯一的文件路径
        """
        import os
        from datetime import datetime
        
        path_obj = Path(file_path)
        
        # 如果文件不存在，直接返回原路径
        if not path_obj.exists():
            return file_path
        
        # 分离文件名和扩展名
        stem = path_obj.stem
        suffix = path_obj.suffix
        parent = path_obj.parent
        
        # 方法1: 尝试添加序号 (1), (2), (3)...
        counter = 1
        while counter <= 999:  # 限制最大尝试次数
            new_name = f"{stem}({counter}){suffix}"
            new_path = parent / new_name
            if not new_path.exists():
                logger.info(f"检测到重名文件，自动重命名为: {new_name}")
                return str(new_path)
            counter += 1
        
        # 方法2: 如果序号方法失败，使用时间戳
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        new_name = f"{stem}_{timestamp}{suffix}"
        new_path = parent / new_name
        
        logger.info(f"使用时间戳重命名文件: {new_name}")
        return str(new_path)
    
    def get_summary(self) -> Dict[str, Any]:
        """
        获取匹配结果摘要，包括未匹配行的详细统计
        
        返回:
            Dict[str, Any]: 结果摘要信息
        """
        if self.table_a is None or self.table_b is None:
            return {}
        
        match_col = f'匹配标记_{self.config["threshold"]}%'
        diff_col = f'差异分析_{self.config["threshold"]}%'
        b_match_col = f'匹配状态_{self.config["threshold"]}%'
        b_reason_col = f'未匹配原因_{self.config["threshold"]}%'
        
        matched_count = len(self.table_a[self.table_a[match_col] == '已选中'])
        
        # 统计B表格匹配情况
        b_matched_count = len(self.table_b[self.table_b[b_match_col] == '已匹配'])
        b_unmatched_count = len(self.table_b[self.table_b[b_match_col] == '不在A表中'])
        
        # 统计差异信息
        modified_count = 0
        stem_modified_count = 0
        options_modified_count = 0
        
        if diff_col in self.table_a.columns:
            # 统计有修改的题目数量
            modified_rows = self.table_a[self.table_a[diff_col].str.contains('有修改', na=False)]
            modified_count = len(modified_rows)
            
            # 统计题干修改数量
            stem_modified_count = len(modified_rows[modified_rows[diff_col].str.contains('题干', na=False)])
            
            # 统计选项修改数量
            options_modified_count = len(modified_rows[modified_rows[diff_col].str.contains('选项', na=False)])
        
        # 分析未匹配原因统计
        unmatch_reasons = {}
        if b_reason_col in self.table_b.columns:
            unmatched_rows = self.table_b[self.table_b[b_match_col] == '不在A表中']
            for reason in unmatched_rows[b_reason_col]:
                if reason and reason != '分析失败':
                    unmatch_reasons[reason] = unmatch_reasons.get(reason, 0) + 1
        
        return {
            'table_a_rows': len(self.table_a),
            'table_b_rows': len(self.table_b),
            'matched_rows': matched_count,
            'b_matched_rows': b_matched_count,
            'b_unmatched_rows': b_unmatched_count,
            'match_rate': f"{(b_matched_count / len(self.table_b) * 100):.2f}%" if len(self.table_b) > 0 else "0%",
            'unmatch_rate': f"{(b_unmatched_count / len(self.table_b) * 100):.2f}%" if len(self.table_b) > 0 else "0%",
            'modified_rows': modified_count,
            'stem_modified_count': stem_modified_count,
            'options_modified_count': options_modified_count,
            'modification_rate': f"{(modified_count / matched_count * 100):.2f}%" if matched_count > 0 else "0%",
            'unmatch_reasons': unmatch_reasons,
            'threshold': self.config['threshold'],
            'mode': self.config['mode']
        }
    
    def find_duplicates(self, progress_callback=None) -> bool:
        """
        执行查重检测
        
        参数:
            progress_callback (callable, optional): 进度回调函数，接收参数(current, total, message)
        
        返回:
            bool: 检测成功返回True，失败返回False
        """
        try:
            if self.df is None:
                logger.error("数据未加载，请先调用load_data方法")
                return False
            
            logger.info("开始查重检测...")
            
            # 添加重复标记列
            repeat_col = f'重复标记_{self.config["threshold"]}%'
            self.df[repeat_col] = ''
            
            # 添加重复组号列
            group_col = f'重复组号_{self.config["threshold"]}%'
            self.df[group_col] = ''
            
            # 添加相似度详情列
            detail_col = f'相似度详情_{self.config["threshold"]}%'
            self.df[detail_col] = ''
            
            total_comparisons = len(self.df) * (len(self.df) - 1) // 2
            current_comparison = 0
            
            # 用于存储重复关系的图结构
            duplicate_pairs = []
            
            # 双重循环检测重复
            for i in range(len(self.df)):
                for j in range(i + 1, len(self.df)):
                    current_comparison += 1
                    
                    # 进度显示
                    if current_comparison % 1000 == 0:
                        progress = (current_comparison / total_comparisons) * 100
                        progress_msg = f"检测进度: {progress:.1f}% ({current_comparison}/{total_comparisons})"
                        logger.info(progress_msg)
                        
                        # 调用进度回调函数
                        if progress_callback:
                            try:
                                progress_callback(current_comparison, total_comparisons, progress_msg)
                            except Exception as e:
                                logger.warning(f"进度回调函数调用失败: {e}")
                    
                    # 计算相似度
                    stem_sim, options_sim = self.calculate_similarity(
                        self.df.iloc[i], self.df.iloc[j]
                    )
                    
                    # 判断是否重复
                    if self.is_duplicate(stem_sim, options_sim):
                        # 记录重复对
                        duplicate_pairs.append((i, j))
                        
                        # 标记重复
                        self.df.at[i, repeat_col] = '重复'
                        self.df.at[j, repeat_col] = '重复'
                        
                        # 记录详细信息
                        detail_info = f'题干:{stem_sim:.1f}% 选项:{[f"{s:.1f}%" for s in options_sim]}'
                        self.df.at[i, detail_col] = detail_info
                        self.df.at[j, detail_col] = detail_info
                        
                        # 记录结果
                        self.results.append((i, j, stem_sim))
            
            # 分配重复组号
            self._assign_duplicate_groups(duplicate_pairs, group_col)
            
            logger.info(f"查重检测完成，发现 {len(self.results)} 对重复项")
            return True
            
        except Exception as e:
            logger.error(f"查重检测失败: {e}")
            return False
    
    def _assign_duplicate_groups(self, duplicate_pairs: List[Tuple[int, int]], group_col: str) -> None:
        """
        为重复题目分配组号，使用并查集算法处理连通分量
        
        参数:
            duplicate_pairs (List[Tuple[int, int]]): 重复对列表
            group_col (str): 重复组号列名
        """
        if not duplicate_pairs:
            return
        
        # 获取所有涉及的行索引
        all_indices = set()
        for i, j in duplicate_pairs:
            all_indices.add(i)
            all_indices.add(j)
        
        # 初始化并查集
        parent = {idx: idx for idx in all_indices}
        
        def find(x):
            """查找根节点"""
            if parent[x] != x:
                parent[x] = find(parent[x])  # 路径压缩
            return parent[x]
        
        def union(x, y):
            """合并两个集合"""
            root_x = find(x)
            root_y = find(y)
            if root_x != root_y:
                parent[root_y] = root_x
        
        # 合并重复对
        for i, j in duplicate_pairs:
            union(i, j)
        
        # 收集连通分量
        groups = {}
        for idx in all_indices:
            root = find(idx)
            if root not in groups:
                groups[root] = []
            groups[root].append(idx)
        
        # 分配组号
        group_num = 1
        for group_indices in groups.values():
            if len(group_indices) > 1:  # 只有真正的重复组才分配组号
                group_name = f"重复组{group_num}"
                for idx in group_indices:
                    self.df.at[idx, group_col] = group_name
                group_num += 1
        
        logger.info(f"共分配了 {group_num - 1} 个重复组")
    
    def save_results(self, output_path: Optional[str] = None) -> bool:
        """
        保存查重结果
        
        参数:
            output_path (str, optional): 输出文件路径，如果为None则自动生成
            
        返回:
            bool: 保存成功返回True，失败返回False
        """
        try:
            if self.df is None:
                logger.error("没有数据可保存")
                return False
            
            if output_path is None:
                input_path = Path(self.config['file_path'])
                output_path = input_path.parent / f"{input_path.stem}{self.config['output_suffix']}.xlsx"
            
            # 确保输出文件使用.xlsx扩展名（不支持宏）
            output_path_obj = Path(output_path)
            if output_path_obj.suffix.lower() not in ['.xlsx']:
                output_path = str(output_path_obj.with_suffix('.xlsx'))
            
            # 处理重名文件问题
            final_output_path = self._get_unique_filename(str(output_path))
            logger.info(f"正在保存结果到: {final_output_path}")
            
            # 确保输出目录存在
            Path(final_output_path).parent.mkdir(parents=True, exist_ok=True)
            
            # 保存到Excel文件，明确指定不包含宏的xlsx格式
            with pd.ExcelWriter(final_output_path, engine='openpyxl') as writer:
                self.df.to_excel(writer, index=False)
            
            logger.info(f"结果已保存到: {final_output_path}")
            
            # 如果使用了重命名，提醒用户
            if final_output_path != str(output_path):
                logger.info(f"注意: 由于原文件名已存在，文件已保存为: {Path(final_output_path).name}")
            
            return True
            
        except Exception as e:
            logger.error(f"保存结果失败: {e}")
            return False
    
    def _get_unique_filename(self, file_path: str) -> str:
        """
        获取唯一的文件名，如果文件已存在则自动添加序号或时间戳
        
        参数:
            file_path (str): 原始文件路径
            
        返回:
            str: 唯一的文件路径
        """
        import os
        from datetime import datetime
        
        path_obj = Path(file_path)
        
        # 如果文件不存在，直接返回原路径
        if not path_obj.exists():
            return file_path
        
        # 分离文件名和扩展名
        stem = path_obj.stem
        suffix = path_obj.suffix
        parent = path_obj.parent
        
        # 方法1: 尝试添加序号 (1), (2), (3)...
        counter = 1
        while counter <= 999:  # 限制最大尝试次数
            new_name = f"{stem}({counter}){suffix}"
            new_path = parent / new_name
            if not new_path.exists():
                logger.info(f"检测到重名文件，自动重命名为: {new_name}")
                return str(new_path)
            counter += 1
        
        # 方法2: 如果序号方法失败，使用时间戳
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        new_name = f"{stem}_{timestamp}{suffix}"
        new_path = parent / new_name
        
        logger.info(f"使用时间戳重命名文件: {new_name}")
        return str(new_path)
    
    def get_summary(self) -> Dict[str, Any]:
        """
        获取查重结果摘要
        
        返回:
            Dict[str, Any]: 结果摘要信息
        """
        if self.df is None:
            return {}
        
        repeat_col = f'重复标记_{self.config["threshold"]}%'
        duplicate_count = len(self.df[self.df[repeat_col] == '重复'])
        
        return {
            'total_rows': len(self.df),
            'duplicate_rows': duplicate_count,
            'duplicate_pairs': len(self.results),
            'duplicate_rate': f"{(duplicate_count / len(self.df) * 100):.2f}%" if len(self.df) > 0 else "0%",
            'threshold': self.config['threshold'],
            'mode': self.config['mode']
        }


class TableMatcher:
    """
    表格匹配器
    
    用于比较两个Excel表格，在总表（A表格）中标记出被子表（B表格）选中的行。
    基于题干和选项字段进行相似度匹配判断。
    """
    
    def __init__(self, config: Optional[Dict[str, Any]] = None):
        """
        初始化表格匹配器
        
        参数:
            config (dict, optional): 配置参数字典，如果为None则使用默认配置
        """
        self.config = {**DEFAULT_CONFIG, **(config or {})}
        self.table_a: Optional[pd.DataFrame] = None  # 总表
        self.table_b: Optional[pd.DataFrame] = None  # 子表
        self.matches: List[Tuple[int, int, float]] = []  # 匹配结果 (a_index, b_index, similarity)
    
    def _get_unique_filename(self, file_path: str) -> str:
        """
        获取唯一的文件名，如果文件已存在则自动添加序号或时间戳
        
        参数:
            file_path (str): 原始文件路径
            
        返回:
            str: 唯一的文件路径
        """
        import os
        from datetime import datetime
        
        path_obj = Path(file_path)
        
        # 如果文件不存在，直接返回原路径
        if not path_obj.exists():
            return file_path
        
        # 分离文件名和扩展名
        stem = path_obj.stem
        suffix = path_obj.suffix
        parent = path_obj.parent
        
        # 方法1: 尝试添加序号 (1), (2), (3)...
        counter = 1
        while counter <= 999:  # 限制最大尝试次数
            new_name = f"{stem}({counter}){suffix}"
            new_path = parent / new_name
            if not new_path.exists():
                logger.info(f"检测到重名文件，自动重命名为: {new_name}")
                return str(new_path)
            counter += 1
        
        # 方法2: 如果序号方法失败，使用时间戳
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        new_name = f"{stem}_{timestamp}{suffix}"
        new_path = parent / new_name
        
        logger.info(f"使用时间戳重命名文件: {new_name}")
        return str(new_path)
        
    def load_tables(self, table_a_path: str, table_b_path: str) -> bool:
        """
        加载两个Excel表格文件
        
        参数:
            table_a_path (str): A表格（总表）文件路径
            table_b_path (str): B表格（子表）文件路径
            
        返回:
            bool: 加载成功返回True，失败返回False
        """
        try:
            # 验证文件
            checker = DuplicateChecker(self.config)
            if not checker.validate_file(table_a_path):
                logger.error(f"A表格文件验证失败: {table_a_path}")
                return False
            if not checker.validate_file(table_b_path):
                logger.error(f"B表格文件验证失败: {table_b_path}")
                return False
            
            logger.info(f"正在加载A表格: {table_a_path}")
            self.table_a = pd.read_excel(
                table_a_path, 
                sheet_name=self.config['sheet_name'],
                engine='openpyxl'
            )
            
            logger.info(f"正在加载B表格: {table_b_path}")
            self.table_b = pd.read_excel(
                table_b_path, 
                sheet_name=self.config['sheet_name'],
                engine='openpyxl'
            )
            
            # 验证必要的列是否存在，使用列名映射处理空格问题
            required_cols = [self.config['type_col'], self.config['stem_col']] + self.config['option_cols'] + [self.config['answer_col']]
            
            # 创建列名映射字典（处理空格问题）
            def create_column_mapping(columns):
                mapping = {}
                for col in columns:
                    # 标准化列名：去除多余空格
                    normalized = ' '.join(col.split())
                    mapping[normalized] = col
                return mapping
            
            a_col_mapping = create_column_mapping(self.table_a.columns)
            b_col_mapping = create_column_mapping(self.table_b.columns)
            
            # 检查A表格列
            missing_cols_a = []
            for col in required_cols:
                normalized_col = ' '.join(col.split())
                if normalized_col not in a_col_mapping:
                    missing_cols_a.append(col)
            
            if missing_cols_a:
                logger.error(f"A表格缺少必要的列: {missing_cols_a}")
                logger.info(f"A表格可用的列: {list(self.table_a.columns)}")
                return False
            
            # 检查B表格列
            missing_cols_b = []
            for col in required_cols:
                normalized_col = ' '.join(col.split())
                if normalized_col not in b_col_mapping:
                    missing_cols_b.append(col)
            
            if missing_cols_b:
                logger.error(f"B表格缺少必要的列: {missing_cols_b}")
                logger.info(f"B表格可用的列: {list(self.table_b.columns)}")
                return False
            
            # 重命名列以确保一致性
            a_rename_mapping = {}
            b_rename_mapping = {}
            
            for col in required_cols:
                normalized_col = ' '.join(col.split())
                if normalized_col in a_col_mapping:
                    actual_col = a_col_mapping[normalized_col]
                    if actual_col != col:
                        a_rename_mapping[actual_col] = col
                
                if normalized_col in b_col_mapping:
                    actual_col = b_col_mapping[normalized_col]
                    if actual_col != col:
                        b_rename_mapping[actual_col] = col
            
            if a_rename_mapping:
                self.table_a = self.table_a.rename(columns=a_rename_mapping)
                logger.info(f"A表格列名标准化: {a_rename_mapping}")
            
            if b_rename_mapping:
                self.table_b = self.table_b.rename(columns=b_rename_mapping)
                logger.info(f"B表格列名标准化: {b_rename_mapping}")
            
            logger.info(f"成功加载表格 - A表格: {len(self.table_a)} 行, B表格: {len(self.table_b)} 行")
            return True
            
        except Exception as e:
            logger.error(f"加载表格失败: {e}")
            return False
    
    def calculate_similarity(self, row_a: pd.Series, row_b: pd.Series) -> Tuple[float, List[float]]:
        """
        计算两行数据的相似度（复用DuplicateChecker的逻辑）
        
        参数:
            row_a (pd.Series): A表格中的一行数据
            row_b (pd.Series): B表格中的一行数据
            
        返回:
            Tuple[float, List[float]]: (题干相似度, 选项相似度列表)
        """
        try:
            # 检查题型代码是否相同
            type1 = str(row_a[self.config['type_col']]).strip()
            type2 = str(row_b[self.config['type_col']]).strip()
            if type1 != type2:
                # 题型代码不同，直接返回0相似度
                return 0.0, [0.0] * len(self.config['option_cols'])
            
            # 计算题干相似度
            stem1 = str(row_a[self.config['stem_col']]).strip()
            stem2 = str(row_b[self.config['stem_col']]).strip()
            stem_sim = fuzz.token_set_ratio(stem1, stem2)
            
            # 检查正确答案是否相同
            answer1 = str(row_a[self.config['answer_col']]).strip()
            answer2 = str(row_b[self.config['answer_col']]).strip()
            if answer1 != answer2:
                # 正确答案不同，降低题干相似度
                stem_sim = stem_sim * 0.8
            
            # 计算选项相似度 - 使用智能匹配算法
            options_sim = self._calculate_options_similarity_smart(row_a, row_b)
            
            return stem_sim, options_sim
            
        except Exception as e:
            logger.warning(f"计算相似度时出错: {e}")
            return 0.0, [0.0] * len(self.config['option_cols'])
    
    def _calculate_options_similarity_smart(self, row1: pd.Series, row2: pd.Series) -> List[float]:
        """
        智能计算选项相似度，支持内容相同但顺序不同的情况
        
        参数:
            row1 (pd.Series): 第一行数据
            row2 (pd.Series): 第二行数据
            
        返回:
            List[float]: 选项相似度列表
        """
        try:
            # 获取两行的所有选项
            options1 = []
            options2 = []
            
            for col in self.config['option_cols']:
                if col in row1.index:
                    opt1 = str(row1[col]).strip()
                    if opt1 and opt1.lower() != 'nan':
                        options1.append(opt1)
                
                if col in row2.index:
                    opt2 = str(row2[col]).strip()
                    if opt2 and opt2.lower() != 'nan':
                        options2.append(opt2)
            
            # 如果选项数量不同，使用传统方法
            if len(options1) != len(options2):
                return self._calculate_options_similarity_traditional(row1, row2)
            
            # 使用最佳匹配算法
            if len(options1) == 0:
                return [0.0] * len(self.config['option_cols'])
            
            # 计算所有可能的匹配组合
            from itertools import permutations
            
            best_total_similarity = 0.0
            best_similarities = [0.0] * len(options1)
            
            # 尝试所有可能的排列组合
            for perm in permutations(range(len(options2))):
                total_sim = 0.0
                current_similarities = []
                
                for i, j in enumerate(perm):
                    sim = fuzz.token_set_ratio(options1[i], options2[j])
                    current_similarities.append(sim)
                    total_sim += sim
                
                # 如果这个排列的总相似度更高，更新最佳匹配
                if total_sim > best_total_similarity:
                    best_total_similarity = total_sim
                    best_similarities = current_similarities[:]
            
            # 补齐到标准长度
            while len(best_similarities) < len(self.config['option_cols']):
                best_similarities.append(0.0)
            
            return best_similarities[:len(self.config['option_cols'])]
            
        except Exception as e:
            logger.warning(f"智能选项相似度计算失败，使用传统方法: {e}")
            return self._calculate_options_similarity_traditional(row1, row2)
    
    def _calculate_options_similarity_traditional(self, row1: pd.Series, row2: pd.Series) -> List[float]:
        """
        传统的按位置计算选项相似度
        
        参数:
            row1 (pd.Series): 第一行数据
            row2 (pd.Series): 第二行数据
            
        返回:
            List[float]: 选项相似度列表
        """
        options_sim = []
        for col in self.config['option_cols']:
            if col in row1.index and col in row2.index:
                opt1 = str(row1[col]).strip()
                opt2 = str(row2[col]).strip()
                sim = fuzz.token_set_ratio(opt1, opt2)
                options_sim.append(sim)
            else:
                options_sim.append(0.0)
        
        return options_sim
    
    def is_match(self, stem_sim: float, options_sim: List[float]) -> bool:
        """
        根据检测模式判断是否匹配（复用DuplicateChecker的逻辑）
        
        参数:
            stem_sim (float): 题干相似度
            options_sim (List[float]): 选项相似度列表
            
        返回:
            bool: 是否匹配
        """
        threshold = self.config['threshold']
        mode = self.config['mode']
        
        if mode == 'question_only':
            return stem_sim >= threshold
        elif mode == 'options_only':
            # 只考虑有效选项（相似度>0的选项）
            valid_options_sim = [sim for sim in options_sim if sim > 0]
            if not valid_options_sim:
                return False  # 没有有效选项
            return all(sim >= threshold for sim in valid_options_sim)
        elif mode == 'smart_match':
            # 智能匹配模式：只考虑有效选项，忽略空选项
            valid_options_sim = [sim for sim in options_sim if sim > 0]
            
            if not valid_options_sim:
                # 如果没有有效选项（如判断题），只看题干
                return stem_sim >= threshold
            
            # 计算有效选项的平均相似度
            avg_valid_options_sim = sum(valid_options_sim) / len(valid_options_sim)
            
            # 检查有效选项中高相似度选项的比例
            high_sim_count = sum(1 for sim in valid_options_sim if sim >= 90)
            total_valid_options = len(valid_options_sim)
            
            # 如果大部分有效选项都高度相似（>=90%），启用智能模式
            if (high_sim_count >= max(1, total_valid_options * 0.6)) and avg_valid_options_sim >= 85:
                # 降低题干阈值到70%或原阈值的80%，取较大值
                smart_threshold = max(70, threshold * 0.8)
                return stem_sim >= smart_threshold
            else:
                # 使用标准阈值，但只要求有效选项达标
                valid_options_ok = all(sim >= threshold for sim in valid_options_sim)
                return stem_sim >= threshold and valid_options_ok
        else:  # full mode
            # 只考虑有效选项
            valid_options_sim = [sim for sim in options_sim if sim > 0]
            if not valid_options_sim:
                return stem_sim >= threshold  # 没有有效选项时只看题干
            return stem_sim >= threshold and all(sim >= threshold for sim in valid_options_sim)
    
    def analyze_differences(self, row_a: pd.Series, row_b: pd.Series) -> Tuple[Dict[str, Any], str]:
        """
        分析两行数据的具体差异
        
        参数:
            row_a (pd.Series): A表格中的一行数据
            row_b (pd.Series): B表格中的一行数据
            
        返回:
            Tuple[Dict[str, Any], str]: (差异分析结果, 内容对比字符串)
        """
        try:
            differences = {
                'stem_changed': False,
                'options_changed': [],
                'changed_fields': [],
                'similarity_scores': {},
                'match_reason': ''  # 新增匹配原因字段
            }
            
            comparison_parts = []
            
            # 分析题干差异
            stem_a = str(row_a[self.config['stem_col']]).strip()
            stem_b = str(row_b[self.config['stem_col']]).strip()
            stem_sim = fuzz.token_set_ratio(stem_a, stem_b)
            
            differences['similarity_scores']['stem'] = stem_sim
            
            if stem_sim < 100:  # 题干有差异
                differences['stem_changed'] = True
                differences['changed_fields'].append('题干')
                comparison_parts.append(f"题干: A表[{stem_a[:50]}...] vs B表[{stem_b[:50]}...]")
            
            # 分析选项差异
            option_labels = ['A', 'B', 'C', 'D', 'E']
            options_similarities = []
            for i, col in enumerate(self.config['option_cols']):
                if col in row_a.index and col in row_b.index:
                    opt_a = str(row_a[col]).strip()
                    opt_b = str(row_b[col]).strip()
                    opt_sim = fuzz.token_set_ratio(opt_a, opt_b)
                    
                    differences['similarity_scores'][f'option_{option_labels[i]}'] = opt_sim
                    options_similarities.append(opt_sim)
                    
                    if opt_sim < 100:  # 选项有差异
                        differences['options_changed'].append(option_labels[i])
                        differences['changed_fields'].append(f'选项{option_labels[i]}')
                        comparison_parts.append(f"选项{option_labels[i]}: A表[{opt_a[:30]}...] vs B表[{opt_b[:30]}...]")
            
            # 检查正确答案是否不同
            answer_col = self.config.get('answer_col', '正确答案')
            answer_different = False
            if answer_col in row_a.index and answer_col in row_b.index:
                answer_a = str(row_a[answer_col]).strip().upper()
                answer_b = str(row_b[answer_col]).strip().upper()
                answer_different = (answer_a != answer_b)
            
            # 计算平均选项相似度
            avg_options_sim = sum(options_similarities) / len(options_similarities) if options_similarities else 0
            
            # 检测是否为"答案位置不同"的情况
            # 条件：题干相似度>90%，平均选项相似度>90%，但正确答案不同
            if stem_sim > 90 and avg_options_sim > 90 and answer_different:
                differences['match_reason'] = '答案位置不同'
                # 如果只是答案不同，不算作内容修改
                if not differences['changed_fields']:
                    differences['changed_fields'] = ['正确答案']
                elif '正确答案' not in differences['changed_fields']:
                    differences['changed_fields'].append('正确答案')
            else:
                differences['match_reason'] = '常规匹配'
            
            # 生成差异摘要
            if differences['changed_fields']:
                diff_summary = f"修改字段: {', '.join(differences['changed_fields'])}"
            else:
                diff_summary = "内容完全一致"
            
            # 生成内容对比字符串
            if comparison_parts:
                content_comparison = " | ".join(comparison_parts)
            else:
                content_comparison = "内容完全一致，无差异"
            
            # 如果是答案位置不同的情况，在对比字符串中添加说明
            if differences['match_reason'] == '答案位置不同':
                if answer_different:
                    answer_comparison = f"正确答案: A表[{answer_a}] vs B表[{answer_b}]"
                    if content_comparison == "内容完全一致，无差异":
                        content_comparison = answer_comparison
                    else:
                        content_comparison += f" | {answer_comparison}"
            
            return differences, f"{diff_summary} | {content_comparison}"
            
        except Exception as e:
            logger.warning(f"分析差异时出错: {e}")
            return {}, "差异分析失败"
    
    def _analyze_unmatch_reason(self, b_idx: int) -> str:
        """
        分析B表格中某行未匹配的原因
        
        参数:
            b_idx (int): B表格中的行索引
            
        返回:
            str: 未匹配的原因描述
        """
        try:
            b_row = self.table_b.iloc[b_idx]
            best_similarities = []
            
            # 计算与A表格所有行的最高相似度
            for a_idx in range(min(len(self.table_a), 100)):  # 限制检查前100行以提高性能
                stem_sim, options_sim = self.calculate_similarity(
                    self.table_a.iloc[a_idx], b_row
                )
                avg_options_sim = sum(options_sim) / len(options_sim) if options_sim else 0
                combined_sim = stem_sim * 0.4 + avg_options_sim * 0.6
                best_similarities.append((stem_sim, avg_options_sim, combined_sim))
            
            if not best_similarities:
                return "A表格为空或无法计算相似度"
            
            # 找到最高相似度
            best_stem, best_options, best_combined = max(best_similarities, key=lambda x: x[2])
            
            threshold = self.config['threshold']
            mode = self.config['mode']
            
            # 分析具体原因
            reasons = []
            
            if mode in ['full', 'question_only'] and best_stem < threshold:
                reasons.append(f"题干相似度不足({best_stem:.1f}%<{threshold}%)")
            
            if mode in ['full', 'options_only'] and best_options < threshold:
                reasons.append(f"选项相似度不足({best_options:.1f}%<{threshold}%)")
            
            if not reasons:
                reasons.append(f"综合相似度不足({best_combined:.1f}%<{threshold}%)")
            
            return "; ".join(reasons)
            
        except Exception as e:
            logger.warning(f"分析未匹配原因时出错: {e}")
            return "分析失败"
    
    def find_matches(self, progress_callback=None) -> bool:
        """
        执行表格匹配，在A表格中标记被B表格选中的行
        
        参数:
            progress_callback (callable, optional): 进度回调函数，接收参数(current, total, message)
        
        返回:
            bool: 匹配成功返回True，失败返回False
        """
        try:
            if self.table_a is None or self.table_b is None:
                logger.error("表格数据未加载，请先调用load_tables方法")
                return False
            
            logger.info("开始表格匹配...")
            
            # 添加匹配标记列
            match_col = f'匹配标记_{self.config["threshold"]}%'
            self.table_a[match_col] = ''
            
            # 添加匹配详情列
            detail_col = f'匹配详情_{self.config["threshold"]}%'
            self.table_a[detail_col] = ''
            
            # 添加差异分析列
            diff_col = f'差异分析_{self.config["threshold"]}%'
            self.table_a[diff_col] = ''
            
            # 添加修改内容对比列
            comparison_col = f'内容对比_{self.config["threshold"]}%'
            self.table_a[comparison_col] = ''
            
            # 添加匹配原因列
            reason_col = f'匹配原因_{self.config["threshold"]}%'
            self.table_a[reason_col] = ''
            
            # 为B表格中的每一行在A表格中寻找最佳匹配
            total_comparisons = len(self.table_b) * len(self.table_a)
            current_comparison = 0
            
            for b_idx in range(len(self.table_b)):
                best_match_idx = -1
                best_similarity = 0.0
                best_stem_sim = 0.0
                best_options_sim = []
                
                # 在A表格中寻找最佳匹配
                for a_idx in range(len(self.table_a)):
                    current_comparison += 1
                    
                    # 进度显示
                    if current_comparison % 1000 == 0:
                        progress = (current_comparison / total_comparisons) * 100
                        progress_msg = f"匹配进度: {progress:.1f}% ({current_comparison}/{total_comparisons})"
                        logger.info(progress_msg)
                        
                        # 调用进度回调函数
                        if progress_callback:
                            try:
                                progress_callback(current_comparison, total_comparisons, progress_msg)
                            except Exception as e:
                                logger.warning(f"进度回调函数调用失败: {e}")
                    
                    # 计算相似度
                    stem_sim, options_sim = self.calculate_similarity(
                        self.table_a.iloc[a_idx], self.table_b.iloc[b_idx]
                    )
                    
                    # 判断是否匹配
                    if self.is_match(stem_sim, options_sim):
                        # 计算综合相似度（题干权重0.4，选项权重0.6）
                        # 只考虑有效选项（相似度>0的选项）
                        valid_options_sim = [sim for sim in options_sim if sim > 0]
                        avg_options_sim = sum(valid_options_sim) / len(valid_options_sim) if valid_options_sim else 0
                        combined_sim = stem_sim * 0.4 + avg_options_sim * 0.6
                        
                        # 更新最佳匹配
                        if combined_sim > best_similarity:
                            best_match_idx = a_idx
                            best_similarity = combined_sim
                            best_stem_sim = stem_sim
                            best_options_sim = options_sim
                
                # 如果找到匹配，标记A表格中的对应行
                if best_match_idx >= 0:
                    self.table_a.at[best_match_idx, match_col] = '已选中'
                    
                    # 记录详细信息
                    detail_info = f'B表第{b_idx+1}行 题干:{best_stem_sim:.1f}% 选项:{[f"{s:.1f}%" for s in best_options_sim]}'
                    current_detail = self.table_a.at[best_match_idx, detail_col]
                    if current_detail:
                        self.table_a.at[best_match_idx, detail_col] = current_detail + '; ' + detail_info
                    else:
                        self.table_a.at[best_match_idx, detail_col] = detail_info
                    
                    # 进行差异分析
                    differences, content_comparison = self.analyze_differences(
                        self.table_a.iloc[best_match_idx], self.table_b.iloc[b_idx]
                    )
                    
                    # 记录差异分析结果
                    if differences.get('changed_fields'):
                        diff_summary = f"B表第{b_idx+1}行有修改: {', '.join(differences['changed_fields'])}"
                        self.table_a.at[best_match_idx, diff_col] = diff_summary
                        self.table_a.at[best_match_idx, comparison_col] = content_comparison
                    else:
                        self.table_a.at[best_match_idx, diff_col] = f"B表第{b_idx+1}行内容完全一致"
                        self.table_a.at[best_match_idx, comparison_col] = "无差异"
                    
                    # 记录匹配原因
                    match_reason = differences.get('match_reason', '常规匹配')
                    self.table_a.at[best_match_idx, reason_col] = match_reason
                    
                    # 记录匹配结果
                    self.matches.append((best_match_idx, b_idx, best_similarity))
            
            logger.info(f"表格匹配完成，找到 {len(self.matches)} 个匹配项")
            return True
            
        except Exception as e:
            logger.error(f"表格匹配失败: {e}")
            return False
    
    def save_results(self, output_path: str) -> bool:
        """
        保存匹配结果，输出两个表格：
        1. 主表A标记匹配到的项目
        2. 子表B标记未匹配到的项目
        
        参数:
            output_path (str): 输出文件路径
            
        返回:
            bool: 保存成功返回True，失败返回False
        """
        try:
            if self.table_a is None or self.table_b is None:
                logger.error("没有表格数据可保存")
                return False
            
            # 确保输出文件使用.xlsx扩展名（不支持宏）
            output_path_obj = Path(output_path)
            if output_path_obj.suffix.lower() not in ['.xlsx']:
                output_path = str(output_path_obj.with_suffix('.xlsx'))
            
            # 处理重名文件问题
            final_output_path = self._get_unique_filename(output_path)
            logger.info(f"正在保存匹配结果到: {final_output_path}")
            
            # 确保输出目录存在
            Path(final_output_path).parent.mkdir(parents=True, exist_ok=True)
            
            # 创建临时文件用于缓存结果，避免保存失败后数据丢失
            temp_dir = Path(final_output_path).parent / "temp_results"
            temp_dir.mkdir(exist_ok=True)
            temp_file = temp_dir / f"temp_{Path(final_output_path).stem}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            
            logger.info(f"创建临时文件: {temp_file}")
            
            # 准备B表格的匹配状态标记
            match_col = f'匹配标记_{self.config["threshold"]}%'
            b_table_with_status = self.table_b.copy()
            b_table_with_status[f'匹配状态_{self.config["threshold"]}%'] = '未匹配'
            b_table_with_status[f'未匹配原因_{self.config["threshold"]}%'] = ''
            
            # 标记B表格中已匹配的行
            matched_b_indices = set()
            for a_idx, b_idx, similarity in self.matches:
                matched_b_indices.add(b_idx)
                b_table_with_status.at[b_idx, f'匹配状态_{self.config["threshold"]}%'] = '已匹配'
                b_table_with_status.at[b_idx, f'未匹配原因_{self.config["threshold"]}%'] = f'在A表第{a_idx+1}行找到匹配(相似度:{similarity:.1f}%)'
            
            # 为未匹配的B表格行分析原因
            for b_idx in range(len(self.table_b)):
                if b_idx not in matched_b_indices:
                    reason = self._analyze_unmatch_reason(b_idx)
                    b_table_with_status.at[b_idx, f'未匹配原因_{self.config["threshold"]}%'] = reason
            
            # 创建未匹配行报告（仅包含未匹配的B表格行）
            unmatched_b_table = b_table_with_status[b_table_with_status[f'匹配状态_{self.config["threshold"]}%'] == '未匹配'].copy()
            
            # 先保存到临时文件
            logger.info("开始保存到临时文件...")
            try:
                # 使用openpyxl引擎，明确指定不包含宏的xlsx格式
                with pd.ExcelWriter(temp_file, engine='openpyxl') as writer:
                    # 保存主表A（带匹配标记）
                    logger.info("保存A表匹配结果...")
                    self.table_a.to_excel(writer, sheet_name='A表_匹配结果', index=False)
                    
                    # 保存子表B（带匹配状态）
                    logger.info("保存B表匹配状态...")
                    b_table_with_status.to_excel(writer, sheet_name='B表_匹配状态', index=False)
                    
                    # 保存未匹配行报告
                    logger.info("保存未匹配行报告...")
                    if len(unmatched_b_table) > 0:
                        unmatched_b_table.to_excel(writer, sheet_name='未匹配行报告', index=False)
                    else:
                        # 如果没有未匹配行，创建一个空的工作表说明
                        empty_df = pd.DataFrame({'说明': ['B表格中的所有行都在A表格中找到了匹配']})
                        empty_df.to_excel(writer, sheet_name='未匹配行报告', index=False)
                
                logger.info(f"临时文件保存成功: {temp_file}")
                
                # 尝试将临时文件移动到最终位置，支持重试机制
                max_retries = 3
                for attempt in range(max_retries):
                    try:
                        logger.info(f"尝试移动到最终位置 (第{attempt + 1}次): {final_output_path}")
                        
                        # 如果目标文件存在，先删除
                        if Path(final_output_path).exists():
                            Path(final_output_path).unlink()
                        
                        # 移动临时文件到最终位置
                        import shutil
                        shutil.move(str(temp_file), str(final_output_path))
                        
                        logger.info(f"匹配结果已保存到: {final_output_path}")
                        logger.info(f"输出包含3个工作表: A表_匹配结果, B表_匹配状态, 未匹配行报告")
                        
                        # 如果使用了重命名，提醒用户
                        if final_output_path != output_path:
                            logger.info(f"注意: 由于原文件名已存在，文件已保存为: {Path(final_output_path).name}")
                        
                        # 清理临时目录
                        try:
                            if temp_dir.exists() and not any(temp_dir.iterdir()):
                                temp_dir.rmdir()
                        except:
                            pass  # 忽略清理错误
                        
                        return True
                        
                    except Exception as move_error:
                        logger.warning(f"移动文件失败 (第{attempt + 1}次): {move_error}")
                        if attempt == max_retries - 1:
                            # 最后一次尝试失败，保留临时文件
                            logger.error(f"无法移动到最终位置，结果已保存在临时文件: {temp_file}")
                            logger.error(f"请手动将文件从 {temp_file} 复制到 {final_output_path}")
                            return False
                        else:
                            import time
                            time.sleep(1)  # 等待1秒后重试
                
            except Exception as temp_save_error:
                logger.error(f"临时文件保存失败: {temp_save_error}")
                # 如果临时文件保存失败，尝试直接保存到最终位置
                logger.info("尝试直接保存到最终位置...")
                
                # 使用openpyxl引擎，明确指定不包含宏的xlsx格式
                with pd.ExcelWriter(final_output_path, engine='openpyxl') as writer:
                    # 保存主表A（带匹配标记）
                    self.table_a.to_excel(writer, sheet_name='A表_匹配结果', index=False)
                    
                    # 保存子表B（带匹配状态）
                    b_table_with_status.to_excel(writer, sheet_name='B表_匹配状态', index=False)
                    
                    # 保存未匹配行报告
                    if len(unmatched_b_table) > 0:
                        unmatched_b_table.to_excel(writer, sheet_name='未匹配行报告', index=False)
                    else:
                        # 如果没有未匹配行，创建一个空的工作表说明
                        empty_df = pd.DataFrame({'说明': ['B表格中的所有行都在A表格中找到了匹配']})
                        empty_df.to_excel(writer, sheet_name='未匹配行报告', index=False)
                
                logger.info(f"匹配结果已保存到: {final_output_path}")
                logger.info(f"输出包含3个工作表: A表_匹配结果, B表_匹配状态, 未匹配行报告")
                
                # 如果使用了重命名，提醒用户
                if final_output_path != output_path:
                    logger.info(f"注意: 由于原文件名已存在，文件已保存为: {Path(final_output_path).name}")
                
                return True
            
        except Exception as e:
            logger.error(f"保存匹配结果失败: {e}")
            return False
    
    def get_summary(self) -> Dict[str, Any]:
        """
        获取匹配结果摘要
        
        返回:
            Dict[str, Any]: 结果摘要信息
        """
        if self.table_a is None or self.table_b is None:
            return {}
        
        match_col = f'匹配标记_{self.config["threshold"]}%'
        diff_col = f'差异分析_{self.config["threshold"]}%'
        
        # A表格中被匹配的行数
        a_matched_count = len(self.table_a[self.table_a[match_col] == '已选中'])
        
        # B表格中匹配的行数（基于matches列表）
        b_matched_count = len(self.matches)
        b_unmatched_count = len(self.table_b) - b_matched_count
        
        # 统计差异信息
        modified_count = 0
        stem_modified_count = 0
        options_modified_count = 0
        
        if diff_col in self.table_a.columns:
            # 统计有修改的题目数量
            modified_rows = self.table_a[self.table_a[diff_col].str.contains('有修改', na=False)]
            modified_count = len(modified_rows)
            
            # 统计题干修改数量
            stem_modified_count = len(modified_rows[modified_rows[diff_col].str.contains('题干', na=False)])
            
            # 统计选项修改数量
            options_modified_count = len(modified_rows[modified_rows[diff_col].str.contains('选项', na=False)])
        
        # 统计未匹配原因
        unmatch_reasons = {}
        for b_idx in range(len(self.table_b)):
            if b_idx not in [match[1] for match in self.matches]:
                reason = self._analyze_unmatch_reason(b_idx)
                # 简化原因描述用于统计
                if '题干相似度不足' in reason:
                    key = '题干相似度不足'
                elif '选项相似度不足' in reason:
                    key = '选项相似度不足'
                elif '综合相似度不足' in reason:
                    key = '综合相似度不足'
                else:
                    key = '其他原因'
                
                unmatch_reasons[key] = unmatch_reasons.get(key, 0) + 1
        
        return {
            'table_a_rows': len(self.table_a),
            'table_b_rows': len(self.table_b),
            'matched_rows': a_matched_count,  # A表格中被匹配的行数
            'b_matched_rows': b_matched_count,  # B表格中匹配的行数
            'b_unmatched_rows': b_unmatched_count,  # B表格中未匹配的行数
            'match_rate': f"{(b_matched_count / len(self.table_b) * 100):.2f}%" if len(self.table_b) > 0 else "0%",
            'unmatch_rate': f"{(b_unmatched_count / len(self.table_b) * 100):.2f}%" if len(self.table_b) > 0 else "0%",
            'modified_rows': modified_count,
            'stem_modified_count': stem_modified_count,
            'options_modified_count': options_modified_count,
            'modification_rate': f"{(modified_count / b_matched_count * 100):.2f}%" if b_matched_count > 0 else "0%",
            'unmatch_reasons': unmatch_reasons,
            'threshold': self.config['threshold'],
            'mode': self.config.get('mode', 'smart_match')
        }


def parse_arguments() -> argparse.Namespace:
    """
    解析命令行参数
    
    返回:
        argparse.Namespace: 解析后的参数
    """
    parser = argparse.ArgumentParser(
        description='题库查重工具 - 检测Excel文件中的重复试题',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
使用示例:
  python find_duplicate.py
  python find_duplicate.py --input data.xlsx --threshold 90
  python find_duplicate.py --mode question_only --output results.xlsx
        """
    )
    
    parser.add_argument(
        '--input', '-i',
        default=DEFAULT_CONFIG['file_path'],
        help=f'输入Excel文件路径 (默认: {DEFAULT_CONFIG["file_path"]})'
    )
    
    parser.add_argument(
        '--output', '-o',
        help='输出文件路径 (默认: 自动生成)'
    )
    
    parser.add_argument(
        '--threshold', '-t',
        type=int,
        default=DEFAULT_CONFIG['threshold'],
        choices=range(60, 101),
        metavar='[60-100]',
        help=f'相似度阈值，范围60-100 (默认: {DEFAULT_CONFIG["threshold"]})'
    )
    
    parser.add_argument(
        '--mode', '-m',
        choices=['full', 'question_only', 'options_only'],
        default=DEFAULT_CONFIG['mode'],
        help=f'检测模式: full(题干+选项), question_only(仅题干), options_only(仅选项) (默认: {DEFAULT_CONFIG["mode"]})'
    )
    
    parser.add_argument(
        '--sheet',
        type=int,
        default=DEFAULT_CONFIG['sheet_name'],
        help=f'Excel工作表索引 (默认: {DEFAULT_CONFIG["sheet_name"]})'
    )
    
    parser.add_argument(
        '--verbose', '-v',
        action='store_true',
        help='显示详细日志信息'
    )
    
    return parser.parse_args()


def main():
    """
    主函数 - 程序入口点
    """
    try:
        # 解析命令行参数
        args = parse_arguments()
        
        # 设置日志级别
        if args.verbose:
            logging.getLogger().setLevel(logging.DEBUG)
        
        # 构建配置
        config = {
            'file_path': args.input,
            'sheet_name': args.sheet,
            'threshold': args.threshold,
            'mode': args.mode,
            **DEFAULT_CONFIG
        }
        
        logger.info("=" * 50)
        logger.info("题库查重工具启动")
        logger.info(f"输入文件: {config['file_path']}")
        logger.info(f"相似度阈值: {config['threshold']}%")
        logger.info(f"检测模式: {config['mode']}")
        logger.info("=" * 50)
        
        # 创建查重检测器
        checker = DuplicateChecker(config)
        
        # 加载数据
        if not checker.load_data(config['file_path']):
            logger.error("数据加载失败，程序退出")
            sys.exit(1)
        
        # 执行查重
        if not checker.find_duplicates():
            logger.error("查重检测失败，程序退出")
            sys.exit(1)
        
        # 保存结果
        if not checker.save_results(args.output):
            logger.error("结果保存失败，程序退出")
            sys.exit(1)
        
        # 显示摘要
        summary = checker.get_summary()
        logger.info("=" * 50)
        logger.info("查重结果摘要:")
        logger.info(f"总行数: {summary['total_rows']}")
        logger.info(f"重复行数: {summary['duplicate_rows']}")
        logger.info(f"重复对数: {summary['duplicate_pairs']}")
        logger.info(f"重复率: {summary['duplicate_rate']}")
        logger.info("=" * 50)
        
        logger.info("查重任务完成！")
        
    except KeyboardInterrupt:
        logger.info("用户中断程序执行")
        sys.exit(0)
    except Exception as e:
        logger.error(f"程序执行出错: {e}")
        sys.exit(1)


if __name__ == '__main__':
    main()
