#!/usr/bin/env python3
"""
数据库迁移脚本：添加题目使用状态和试卷状态管理功能
"""

import os
import sys
import datetime
from sqlalchemy import create_engine, text
from sqlalchemy.orm import sessionmaker

# 添加项目根目录到Python路径
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from models import Base, Question, Paper

def backup_database(db_path):
    """备份数据库"""
    backup_path = f"{db_path}.backup_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}"
    try:
        import shutil
        shutil.copy2(db_path, backup_path)
        print(f"数据库已备份到: {backup_path}")
        return backup_path
    except Exception as e:
        print(f"备份数据库失败: {e}")
        return None

def check_column_exists(engine, table_name, column_name):
    """检查字段是否存在"""
    try:
        with engine.connect() as conn:
            result = conn.execute(text(f"PRAGMA table_info({table_name});")).fetchall()
            existing_columns = [row[1] for row in result]
            return column_name in existing_columns
    except Exception as e:
        print(f"检查字段存在性失败: {e}")
        return False

def migrate_add_usage_status_fields(engine):
    """添加使用状态相关字段"""
    try:
        with engine.connect() as conn:
            # 添加题目表字段
            if not check_column_exists(engine, 'questions', 'is_used'):
                conn.execute(text("""
                    ALTER TABLE questions 
                    ADD COLUMN is_used BOOLEAN DEFAULT FALSE;
                """))
                print("已添加字段: questions.is_used")
            
            if not check_column_exists(engine, 'questions', 'used_first_time'):
                conn.execute(text("""
                    ALTER TABLE questions 
                    ADD COLUMN used_first_time DATETIME;
                """))
                print("已添加字段: questions.used_first_time")
            
            if not check_column_exists(engine, 'questions', 'used_paper_id'):
                conn.execute(text("""
                    ALTER TABLE questions 
                    ADD COLUMN used_paper_id VARCHAR(36);
                """))
                print("已添加字段: questions.used_paper_id")
            
            # 添加试卷表字段
            if not check_column_exists(engine, 'papers', 'usage_status'):
                conn.execute(text("""
                    ALTER TABLE papers 
                    ADD COLUMN usage_status VARCHAR(20) DEFAULT 'draft';
                """))
                print("已添加字段: papers.usage_status")
            
            if not check_column_exists(engine, 'papers', 'usage_changed_at'):
                conn.execute(text("""
                    ALTER TABLE papers 
                    ADD COLUMN usage_changed_at DATETIME;
                """))
                print("已添加字段: papers.usage_changed_at")
            
            if not check_column_exists(engine, 'papers', 'usage_changed_by'):
                conn.execute(text("""
                    ALTER TABLE papers 
                    ADD COLUMN usage_changed_by VARCHAR(100);
                """))
                print("已添加字段: papers.usage_changed_by")
            
            # 创建索引
            conn.commit()
            
            # 单独创建索引（SQLite不支持IF NOT EXISTS）
            try:
                conn.execute(text("""
                    CREATE INDEX idx_questions_is_used ON questions(is_used);
                """))
                print("已创建索引: idx_questions_is_used")
            except Exception as e:
                if "already exists" in str(e):
                    print("索引已存在: idx_questions_is_used")
                else:
                    raise
            
            try:
                conn.execute(text("""
                    CREATE INDEX idx_papers_usage_status ON papers(usage_status);
                """))
                print("已创建索引: idx_papers_usage_status")
            except Exception as e:
                if "already exists" in str(e):
                    print("索引已存在: idx_papers_usage_status")
                else:
                    raise
            
            conn.commit()
            
        print("数据库字段添加成功")
        return True
        
    except Exception as e:
        print(f"添加字段失败: {e}")
        return False

def rollback_usage_status_fields(engine):
    """回滚使用状态相关字段"""
    try:
        with engine.connect() as conn:
            # 删除题目表字段（只删除存在的字段）
            if check_column_exists(engine, 'questions', 'is_used'):
                conn.execute(text("""
                    ALTER TABLE questions DROP COLUMN is_used;
                """))
                print("已删除字段: questions.is_used")
            
            if check_column_exists(engine, 'questions', 'used_first_time'):
                conn.execute(text("""
                    ALTER TABLE questions DROP COLUMN used_first_time;
                """))
                print("已删除字段: questions.used_first_time")
            
            if check_column_exists(engine, 'questions', 'used_paper_id'):
                conn.execute(text("""
                    ALTER TABLE questions DROP COLUMN used_paper_id;
                """))
                print("已删除字段: questions.used_paper_id")
            
            # 删除试卷表字段
            if check_column_exists(engine, 'papers', 'usage_status'):
                conn.execute(text("""
                    ALTER TABLE papers DROP COLUMN usage_status;
                """))
                print("已删除字段: papers.usage_status")
            
            if check_column_exists(engine, 'papers', 'usage_changed_at'):
                conn.execute(text("""
                    ALTER TABLE papers DROP COLUMN usage_changed_at;
                """))
                print("已删除字段: papers.usage_changed_at")
            
            if check_column_exists(engine, 'papers', 'usage_changed_by'):
                conn.execute(text("""
                    ALTER TABLE papers DROP COLUMN usage_changed_by;
                """))
                print("已删除字段: papers.usage_changed_by")
            
            # 删除索引
            try:
                conn.execute(text("""
                    DROP INDEX idx_questions_is_used;
                """))
                print("已删除索引: idx_questions_is_used")
            except Exception as e:
                if "no such index" in str(e):
                    print("索引不存在: idx_questions_is_used")
                else:
                    raise
            
            try:
                conn.execute(text("""
                    DROP INDEX idx_papers_usage_status;
                """))
                print("已删除索引: idx_papers_usage_status")
            except Exception as e:
                if "no such index" in str(e):
                    print("索引不存在: idx_papers_usage_status")
                else:
                    raise
            
            conn.commit()
            
        print("数据库字段回滚成功")
        return True
        
    except Exception as e:
        print(f"回滚字段失败: {e}")
        return False

def check_migration_status(engine):
    """检查迁移状态"""
    try:
        with engine.connect() as conn:
            # 检查题目表字段
            result = conn.execute(text("""
                PRAGMA table_info(questions);
            """)).fetchall()
            
            question_fields = [row[1] for row in result]
            
            # 检查试卷表字段
            result = conn.execute(text("""
                PRAGMA table_info(papers);
            """)).fetchall()
            
            paper_fields = [row[1] for row in result]
            
            print("当前数据库结构:")
            print(f"题目表字段: {question_fields}")
            print(f"试卷表字段: {paper_fields}")
            
            # 检查是否已迁移
            is_migrated = (
                'is_used' in question_fields and
                'used_first_time' in question_fields and
                'used_paper_id' in question_fields and
                'usage_status' in paper_fields and
                'usage_changed_at' in paper_fields and
                'usage_changed_by' in paper_fields
            )
            
            return is_migrated
            
    except Exception as e:
        print(f"检查迁移状态失败: {e}")
        return False

def main():
    """主函数"""
    # 数据库路径 - 使用app.py中的路径逻辑
    if os.path.exists("data/phrl.db"):
        db_path = "data/phrl.db"
    elif os.path.exists("local_dev.db"):
        db_path = "local_dev.db"
    else:
        # 开发环境下的固定路径
        db_path = "d:\\68-PHRL_question_bank\\data\\phrl.db"
    
    if not os.path.exists(db_path):
        print(f"数据库文件 {db_path} 不存在")
        # 尝试创建data目录
        os.makedirs("data", exist_ok=True)
        # 创建空数据库
        open(db_path, 'w').close()
        print(f"已创建空数据库文件: {db_path}")
    
    # 创建引擎
    engine = create_engine(f'sqlite:///{db_path}')
    
    print("=== 数据库迁移工具 ===")
    print("1. 检查当前状态")
    print("2. 执行迁移")
    print("3. 回滚迁移")
    print("4. 备份数据库")
    print("0. 退出")
    
    while True:
        choice = input("\n请选择操作 (0-4): ").strip()
        
        if choice == '0':
            break
        elif choice == '1':
            is_migrated = check_migration_status(engine)
            print(f"\n迁移状态: {'已迁移' if is_migrated else '未迁移'}")
            
        elif choice == '2':
            print("\n执行数据库迁移...")
            is_migrated = check_migration_status(engine)
            if is_migrated:
                print("数据库已经迁移过了")
                continue
                
            if migrate_add_usage_status_fields(engine):
                print("迁移执行成功！")
            else:
                print("迁移执行失败！")
                
        elif choice == '3':
            print("\n回滚数据库迁移...")
            confirm = input("确定要回滚迁移吗？这将删除所有使用状态数据 (y/N): ").strip().lower()
            if confirm == 'y':
                if rollback_usage_status_fields(engine):
                    print("回滚执行成功！")
                else:
                    print("回滚执行失败！")
            else:
                print("取消回滚操作")
                
        elif choice == '4':
            print("\n备份数据库...")
            backup_path = backup_database(db_path)
            if backup_path:
                print(f"备份成功: {backup_path}")
            else:
                print("备份失败")
        else:
            print("无效的选择，请重试")

if __name__ == "__main__":
    main()