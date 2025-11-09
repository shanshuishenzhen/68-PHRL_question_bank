from flask import Flask, request, render_template_string, redirect, url_for, flash, jsonify, send_file, send_from_directory
from werkzeug.exceptions import HTTPException
from sqlalchemy import create_engine, text, func
from sqlalchemy.orm import sessionmaker, joinedload
from werkzeug.utils import secure_filename
from flask_wtf.csrf import CSRFProtect
import os
import logging
import traceback
import pandas as pd
from io import BytesIO
import sqlite3
import mimetypes
import re
import time
from models import Base, Question, Paper, PaperQuestion, QuestionGroup, QuestionBank, PaperUsageStatus
from excel_importer import import_questions_from_excel, REQUIRED_FIELDS as EXPECTED_COLUMNS
from excel_exporter import export_db_questions_to_excel
from paper_generator import PaperGenerator
from paper_status_service import PaperStatusService
import datetime
import json
from openpyxl import Workbook
from docx import Document
from json_importer import import_questions_from_json
import sys
from pathlib import Path

app = Flask(__name__)
# 使用固定的secret_key，避免重启后会话失效导致的错误
app.secret_key = 'phrl_question_bank_fixed_secret_key'
# 暂时禁用 CSRF 保护以测试
# csrf = CSRFProtect(app)
# 使用EXE同目录或开发固定路径作为上传目录
app.config['UPLOAD_FOLDER'] = r"d:\\68-PHRL_question_bank\\uploads"
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
print(f"[Config] UPLOAD_FOLDER set to {app.config['UPLOAD_FOLDER']}")

# 统一最新模板路径，避免硬编码具体文件名（SPCT/RLZY）
LATEST_TEMPLATE = os.path.join(app.config['UPLOAD_FOLDER'], 'latest_template.xlsx')
# 记录最近一次上传的模板绝对路径与修改时间，防止读错表
TEMPLATE_INFO_FILE = os.path.join(app.config['UPLOAD_FOLDER'], '.template_info.json')
# 当前会话最新上传模板（绝对路径），用于服务端进程内的即时读取
CURRENT_TEMPLATE: str | None = None

# 简易日志器配置（INFO级别），记录模板变更与读取行为
logging.basicConfig(level=logging.INFO, format='[%(asctime)s] %(levelname)s: %(message)s')
# 错误日志文件配置：将未处理异常写入 error_500.log
error_log_path = os.path.join(os.getcwd(), 'error_500.log')
try:
    file_handler = logging.FileHandler(error_log_path, mode='a', encoding='utf-8')
    file_handler.setLevel(logging.ERROR)
    file_handler.setFormatter(logging.Formatter('[%(asctime)s] %(levelname)s: %(message)s'))
    logging.getLogger().addHandler(file_handler)
    print(f"[Logging] ERROR 级别将写入: {error_log_path}")
except Exception as _fh_err:
    print(f"[Logging] 初始化错误文件处理器失败: {_fh_err}")
logger = logging.getLogger(__name__)

# 不做文件名黑名单限制，支持 RLZY/SPCT 等命名；仅校验结构
FORBIDDEN_PATTERNS = []

# 全局异常处理：打印完整Traceback到控制台与文件，便于定位500错误
@app.errorhandler(Exception)
def _global_error_handler(e):
    """函数：全局异常捕获与记录。

    - 控制台打印完整 Traceback，便于现场快速定位；
    - 写入 `error_500.log` 与 `error_reports/last_error.log` 双通道；
    - 返回简易错误页面，避免白屏。
    """
    # 若是 HTTPException（例如 404/401 等），保持原始响应，不做 500 包裹
    if isinstance(e, HTTPException):
        return e
    tb = traceback.format_exc()
    print('!!!500异常!!!\n' + tb)
    # 记录到统一错误日志文件
    logging.error('500 异常', exc_info=True)
    # 额外写入历史文件，方便逐次对比
    try:
        os.makedirs('error_reports', exist_ok=True)
        with open(os.path.join('error_reports', 'last_error.log'), 'a', encoding='utf-8') as f:
            f.write(tb + "\n")
    except Exception as _log_err:
        print(f"[ErrorHandler] 写错误日志失败: {_log_err}")
    return render_template_string('<h2>服务器内部错误</h2><p>{{msg}}</p>', msg=str(e)), 500

# 补充 favicon，避免浏览器默认请求失败造成噪音或异常
@app.route('/favicon.ico')
def favicon():
    """函数：返回网站图标（若无，则返回一个空白PNG）。"""
    try:
        icon_path = os.path.join('static', 'favicon.ico')
        if os.path.exists(icon_path):
            return send_file(icon_path)
        # 生成一个 1x1 空白 PNG 作为占位，避免 404
        from PIL import Image
        img = Image.new('RGBA', (1, 1), (0, 0, 0, 0))
        buf = BytesIO()
        img.save(buf, format='PNG')
        buf.seek(0)
        return send_file(buf, mimetype='image/png')
    except Exception:
        logging.error('favicon 生成失败', exc_info=True)
        # 最后退回一个 204 No Content
        return ('', 204)

def log_level3(message: str):
    """写入 [Level3Stats] 调试日志到文件并同步打印到控制台。"""
    try:
        base_dir = app.config.get('UPLOAD_FOLDER', 'uploads')
        os.makedirs(base_dir, exist_ok=True)
        log_path = os.path.join(base_dir, 'level3_stats.log')
        timestamp = time.strftime('%Y-%m-%d %H:%M:%S')
        with open(log_path, 'a', encoding='utf-8') as f:
            f.write(f"[{timestamp}] [Level3Stats] {message}\n")
        print(f"[Level3Stats] {message}")
    except Exception as e:
        print(f"[Level3Stats] 写日志失败: {e}")

def get_latest_template_path() -> str:
    """返回当前最新模板的绝对路径（函数级注释）。

    选择优先级：
    - 优先使用服务端进程内的 `CURRENT_TEMPLATE`（最近一次上传）。
    - 其次读取 `uploads/.template_info.json` 中记录的 `path`（跨进程共享）。
    - 再次回退到 `uploads/latest_template.xlsx`（兼容旧逻辑）。
    - 都不可用则抛出 `FileNotFoundError`。
    """
    try:
        # 1) 首选：服务端会话内记录
        if CURRENT_TEMPLATE and os.path.exists(CURRENT_TEMPLATE):
            return CURRENT_TEMPLATE
        # 2) 其次：持久化记录文件（兼容 UTF-8 BOM）
        if os.path.exists(TEMPLATE_INFO_FILE):
            try:
                with open(TEMPLATE_INFO_FILE, 'r', encoding='utf-8-sig') as f:
                    info = json.load(f)
                tpl_path = info.get('path')
                if tpl_path and os.path.exists(tpl_path):
                    return tpl_path
            except Exception as _json_err:
                logger.warning(f"读取模板信息文件失败: {_json_err}")
        # 3) 回退：latest_template.xlsx
        if os.path.exists(LATEST_TEMPLATE):
            return LATEST_TEMPLATE
        raise FileNotFoundError('未找到组卷模板文件，请先通过页面上传Excel模板。')
    except Exception:
        if os.path.exists(LATEST_TEMPLATE):
            return LATEST_TEMPLATE
        raise

# 添加CSRF token到模板上下文
@app.context_processor
def inject_csrf_token():
    from flask_wtf.csrf import generate_csrf
    return dict(csrf_token=lambda: generate_csrf())

# 数据库配置
# 优先使用环境变量；否则使用固定的绝对路径，并自动创建目录

def get_fixed_db_url():
    """获取SQLite数据库URL（打包与开发模式分离）
    - 打包为 EXE 时：使用 EXE 同目录下 data/phrl.db
    - 开发环境下：使用固定路径 d:\\68-PHRL_question_bank\\data\\phrl.db
    - 若设置了环境变量 DATABASE_URL，则优先使用（用于便携或自定义路径）
    """
    try:
        if getattr(sys, 'frozen', False):
            # 打包环境：EXE 同目录作为基准路径
            base_dir = os.path.dirname(sys.executable)
        else:
            # 开发环境：固定项目根目录
            base_dir = r"d:\\68-PHRL_question_bank"
    except Exception:
        base_dir = r"d:\\68-PHRL_question_bank"
    data_dir = os.path.join(base_dir, "data")
    os.makedirs(data_dir, exist_ok=True)
    db_path = os.path.join(data_dir, "phrl.db")
    return f"sqlite:///{db_path}"

# 环境变量优先，其次根据打包/开发模式选择数据库路径
IS_FROZEN = getattr(sys, 'frozen', False)
DATABASE_URL = os.environ.get('DATABASE_URL') or get_fixed_db_url()

try:
    # 配置SQLite连接参数以避免数据库锁定问题
    engine = create_engine(
        DATABASE_URL,
        pool_pre_ping=True,
        pool_recycle=300,
        connect_args={
            'timeout': 30,
            'check_same_thread': False
        },
        echo=False
    )
    with engine.connect() as connection:
        # 记录数据库URL与文件路径，便于排查持久化问题
        try:
            db_file_path = DATABASE_URL.replace('sqlite:///', '')
            print(f"Database connection successful. URL={DATABASE_URL}, file={db_file_path}")
        except Exception:
            print("Database connection successful")
    Base.metadata.create_all(engine)
    SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)
except Exception as e:
    print(f"Database connection failed: {e}")
    raise

# 文件上传白名单
ALLOWED_EXTENSIONS = {'xlsx'}
ALLOWED_MIME_TYPES = {
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
}

# 文件大小限制 (10MB)
MAX_FILE_SIZE = 10 * 1024 * 1024

def allowed_file(filename):
    """检查文件扩展名和MIME类型是否在允许列表中"""
    return ('.' in filename and 
            filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS)

def cleanup_old_files():
    """清理超过24小时的上传文件"""
    upload_folder = app.config['UPLOAD_FOLDER']
    if not os.path.exists(upload_folder):
        return
    
    current_time = time.time()
    for filename in os.listdir(upload_folder):
        filepath = os.path.join(upload_folder, filename)
        if os.path.isfile(filepath):
            # 检查文件是否超过24小时
            if current_time - os.path.getmtime(filepath) > 24 * 3600:
                try:
                    os.remove(filepath)
                    print(f"已清理旧文件: {filename}")
                except Exception as e:
                    print(f"清理文件失败 {filename}: {e}")

def get_db():
    """获取数据库会话"""
    db = SessionLocal()
    try:
        return db
    except Exception as e:
        db.close()
        raise e

def close_db(db):
    """关闭数据库会话"""
    if db:
        db.close()

# SQL注入防护
def sanitize_input(input_str):
    """基本输入清理函数"""
    if not input_str:
        return ""
    # 移除潜在的SQL注入字符
    sanitized = re.sub(r'[;\'"\\]', '', input_str)
    return sanitized.strip()

# 定义内联模板
index_template = """
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>题库管理系统</title>
    <style>
        body { 
            font-family: 'Microsoft YaHei', sans-serif; 
            margin: 20px; 
            background-color: #f5f5f5;
        }
        .container {
            max-width: 1200px;
            margin: 0 auto;
            background: white;
            padding: 20px;
            border-radius: 8px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        }
        .header {
            text-align: center;
            margin-bottom: 30px;
            padding-bottom: 20px;
            border-bottom: 2px solid #007bff;
        }
        .flashes { 
            list-style-type: none; 
            padding: 0; 
            margin-bottom: 20px;
        }
        .flashes li { 
            margin-bottom: 10px; 
            padding: 12px; 
            border-radius: 6px; 
            border-left: 4px solid;
        }
        .flashes .error { 
            background-color: #f8d7da; 
            color: #721c24; 
            border-color: #dc3545;
        }
        .flashes .success { 
            background-color: #d4edda; 
            color: #155724; 
            border-color: #28a745;
        }
        .flashes .warning { 
            background-color: #fff3cd; 
            color: #856404; 
            border-color: #ffc107;
        }
        .btn {
            display: inline-block;
            padding: 10px 20px;
            background-color: #007bff;
            color: white;
            text-decoration: none;
            border-radius: 5px;
            margin: 5px;
            transition: background-color 0.3s;
        }
        .btn:hover {
            background-color: #0056b3;
        }
        .btn-success {
            background-color: #28a745;
        }
        .btn-success:hover {
            background-color: #1e7e34;
        }
        .btn-danger {
            background-color: #dc3545;
        }
        .btn-danger:hover {
            background-color: #c82333;
        }
        .btn-warning {
            background-color: #ffc107;
            color: #212529;
        }
        .btn-warning:hover {
            background-color: #e0a800;
        }
        .btn-info {
            background-color: #17a2b8;
        }
        .btn-info:hover {
            background-color: #138496;
        }
        .btn-primary {
            background-color: #007bff;
        }
        .btn-primary:hover {
            background-color: #0069d9;
        }
        .btn-danger {
            background-color: #dc3545;
        }
        .btn-danger:hover {
            background-color: #c82333;
        }
        table { 
            width: 100%; 
            border-collapse: collapse; 
            margin-top: 20px; 
            background: white;
        }
        th, td { 
            border: 1px solid #ddd; 
            padding: 12px; 
            text-align: left; 
        }
        th { 
            background-color: #f8f9fa; 
            font-weight: bold;
        }
        tr:nth-child(even) {
            background-color: #f8f9fa;
        }
        tr:hover {
            background-color: #e9ecef;
        }
        .stats {
            display: flex;
            justify-content: space-around;
            margin: 20px 0;
            padding: 20px;
            background: #f8f9fa;
            border-radius: 8px;
        }
        .stat-item {
            text-align: center;
        }
        .stat-number {
            font-size: 2em;
            font-weight: bold;
            color: #007bff;
        }
        .stat-label {
            color: #6c757d;
            margin-top: 5px;
        }
        .nav-tabs {
            display: flex;
            justify-content: center;
            margin-bottom: 30px;
            border-bottom: 1px solid #dee2e6;
        }
        .nav-tabs .nav-item {
            margin-bottom: -1px;
        }
        .nav-tabs .nav-link {
            border: 1px solid transparent;
            border-top-left-radius: 0.25rem;
            border-top-right-radius: 0.25rem;
            padding: 0.5rem 1rem;
            margin-right: 5px;
            color: #495057;
            text-decoration: none;
            font-weight: 500;
        }
        .nav-tabs .nav-link:hover {
            border-color: #e9ecef #e9ecef #dee2e6;
        }
        .nav-tabs .nav-link.active {
            color: #007bff;
            background-color: #fff;
            border-color: #dee2e6 #dee2e6 #fff;
        }
        .module-section {
            margin-bottom: 30px;
            padding: 20px;
            background-color: #fff;
            border-radius: 8px;
            box-shadow: 0 2px 5px rgba(0,0,0,0.05);
        }
        .module-title {
            font-size: 1.5em;
            margin-bottom: 15px;
            color: #343a40;
            border-bottom: 2px solid #007bff;
            padding-bottom: 10px;
        }
        .module-actions {
            display: flex;
            flex-wrap: wrap;
            gap: 10px;
            margin-bottom: 20px;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>📚 题库管理系统</h1>
            <p>专业的题库导入和管理平台</p>
        </div>
        
        <div class="nav-tabs">
            <a href="/" class="nav-link active">🏠 首页</a>
            <a href="/papers" class="nav-link">📋 试卷管理</a>
            <a href="/upload-paper-rule" class="nav-link">📤 上传组卷规则</a>
            <a href="/banks" class="nav-link">📚 题库管理</a>
            <a href="/database-admin" class="nav-link">🗄️ 数据库管理</a>
            <a href="/knowledge-stats" class="nav-link">🧠 知识点统计</a>
            <a href="/duplicate" class="nav-link">🔍 查重管理</a>
            <form method="post" action="{{ url_for('restart_system') }}" style="display: inline-block; margin-left: 20px;" 
                   onsubmit="return confirm('确定要重启系统吗？这将重新加载所有配置。')">
                <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
                <button type="submit" class="nav-link" style="background: #dc3545; color: white; border: none; cursor: pointer;">🔄 系统重启</button>
            </form>
        </div>
        
        <!-- 题库管理模块 -->
        <div class="module-section">
            <h2 class="module-title">📚 题库管理</h2>
            <div class="module-actions">
                <a href="{{ url_for('download_template') }}" class="btn">📋 下载题库模板</a>
                <a href="{{ url_for('handle_import_excel') }}" class="btn btn-info">📥 导入题库</a>
                <a href="{{ url_for('handle_export_excel') }}" class="btn btn-success">📤 导出题库</a>
            </div>
            
            <table>
                <thead>
                    <tr>
                        <th>题库名称</th>
                        <th>题目数量</th>
                        <th>操作</th>
                    </tr>
                </thead>
                <tbody>
                    {% if banks %}
                        {% for bank in banks %}
                            <tr>
                                <td><a href="{{ url_for('manage_bank_questions', bank_id=bank['id']) }}" style="color: #007bff; text-decoration: none;">{{ bank['name'] }}</a></td>
                                <td>{{ bank['question_count'] }}</td>
                                <td>
                                    <a href="{{ url_for('manage_bank_questions', bank_id=bank['id']) }}" class="btn btn-primary" style="padding: 4px 12px; font-size: 0.9em; margin-right: 5px;">📝 管理试题</a>
                                    <form method="post" action="{{ url_for('delete_bank', bank_id=bank['id']) }}" style="display: inline-block;" 
                                          onsubmit="return confirm('确定要删除题库【{{ bank['name'] }}】吗？此操作会同时删除该题库下所有题目！')">
                                        <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
                                        <button type="submit" class="btn btn-danger" style="padding: 4px 12px; font-size: 0.9em; border: none; border-radius: 4px; cursor: pointer;">🗑️ 删除</button>
                                    </form>
                                </td>
                            </tr>
                        {% endfor %}
                    {% else %}
                        <tr>
                            <td colspan="3" style="text-align: center; color: #666;">暂无题库</td>
                        </tr>
                    {% endif %}
                </tbody>
            </table>
        </div>
        
        <!-- 试卷管理模块 -->
        <div class="module-section">
            <h2 class="module-title">📝 试卷管理</h2>
            <div class="module-actions">
                <a href="/upload-paper-rule" class="btn btn-info">🗂️ 上传组卷规则</a>
                <a href="/import-paper" class="btn btn-success">📥 导入试卷</a>
                <a href="/papers" class="btn">📋 查看所有试卷</a>
            </div>
        </div>

        <!-- 独立组卷生成器模块 -->
        <div class="module-section">
            <h2 class="module-title">🎲 独立组卷生成器</h2>
            <div style="margin-bottom: 15px;">
                <label>📁 题库文件（Excel）：</label><br>
                <input type="file" id="poolFile" accept=".xlsx" style="margin-top:5px;">
            </div>
            <div style="margin-bottom: 15px;">
                <label>📋 规则文件（Excel，含“题型分布”“知识点分布”两页）：</label><br>
                <input type="file" id="ruleFile" accept=".xlsx" style="margin-top:5px;">
            </div>
            <div style="margin-bottom: 15px;">
          <label>📂 输出目录：</label><br>
          <input type="text" id="outDir" value="{{ downloads_dir }}" placeholder="如：D:\\unique_papers" style="width: 60%; padding: 6px; margin-top:5px;">
      </div>
            <div style="margin-bottom: 15px;">
                <label>🔢 生成组数：</label><br>
                <input type="number" id="groupCount" value="1" min="1" max="99" style="width: 80px; padding: 6px; margin-top:5px;">
            </div>
            <div style="margin-bottom: 15px; display: flex; gap: 20px; align-items: center;">
                <label style="display: inline-flex; align-items: center; gap: 6px;">
                    <input type="checkbox" id="autoMax" />
                    自动最大套数（忽略上方组数，按库存计算）
                </label>
                <label style="display: inline-flex; align-items: center; gap: 6px;">
                    <input type="checkbox" id="includeHistory" />
                    包含历史占用（统计输出目录已有 group_*.xlsx）
                </label>
            </div>
            <div class="module-actions">
                <button id="generateBtn" class="btn btn-success">🚀 生成试卷</button>
                <span id="genMsg" style="margin-left: 15px; color: #666;"></span>
            </div>
            <div style="margin-top: 20px;">
                <h3 class="module-title" style="font-size: 1.2em; border-bottom: none; padding-bottom: 0;">🧩 合并导出</h3>
                <div style="margin-bottom: 10px;">
                    <label>🧾 合并后文件名：</label><br>
                    <input type="text" id="combinedName" value="all_groups_single.xlsx" placeholder="如：all_groups_single.xlsx" style="width: 40%; padding: 6px; margin-top:5px;">
                </div>
                <div class="module-actions">
                    <button id="mergeBtn" class="btn btn-primary">📦 合并导出单页Excel</button>
                    <span id="mergeMsg" style="margin-left: 15px; color: #666;"></span>
                </div>
            </div>
        </div>
    
    {% with messages = get_flashed_messages(with_categories=true) %}
      {% if messages %}
        <ul class=flashes>
        {% for category, message in messages %}
          <li class="{{ category }}">{{ message }}</li>
        {% endfor %}
        </ul>
      {% endif %}
    {% endwith %}

        <div class="stats">
            <div class="stat-item">
                <div class="stat-number">{{ total_questions }}</div>
                <div class="stat-label">总题目数</div>
            </div>
            <div class="stat-item">
                <div class="stat-number">{{ total_papers }}</div>
                <div class="stat-label">总试卷数</div>
            </div>
            <div class="stat-item">
                <div class="stat-number">{{ total_banks }}</div>
                <div class="stat-label">总题库数</div>
            </div>
        </div>
    </div>
    
    <!-- 状态管理模态框 -->
    <div id="statusModal" style="display: none; position: fixed; top: 0; left: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.5); z-index: 1000;">
        <div style="position: absolute; top: 50%; left: 50%; transform: translate(-50%, -50%); background: white; padding: 30px; border-radius: 10px; box-shadow: 0 10px 30px rgba(0,0,0,0.3); min-width: 400px;">
            <h3 style="margin-top: 0; color: #333;">📋 试卷状态管理</h3>
            <div style="margin: 20px 0;">
                <label style="display: block; margin-bottom: 10px; font-weight: 500;">选择新状态:</label>
                <select id="newStatus" style="width: 100%; padding: 10px; border: 1px solid #ddd; border-radius: 5px; font-size: 16px;">
                    <option value="DRAFT">草稿 - 可编辑修改</option>
                    <option value="VALIDATED">已验证 - 内容确认无误</option>
                    <option value="USED">已使用 - 正式考试使用</option>
                    <option value="CANCELLED">已作废 - 不再使用</option>
                </select>
            </div>
            <div style="margin: 20px 0;">
                <label style="display: block; margin-bottom: 10px; font-weight: 500;">状态变更说明:</label>
                <textarea id="statusReason" placeholder="请输入状态变更的原因或说明..." style="width: 100%; padding: 10px; border: 1px solid #ddd; border-radius: 5px; resize: vertical; min-height: 80px;"></textarea>
            </div>
            <div style="text-align: right; margin-top: 20px;">
                <button onclick="closeStatusModal()" style="padding: 10px 20px; margin-right: 10px; border: 1px solid #ddd; background: #f8f9fa; border-radius: 5px; cursor: pointer;">取消</button>
                <button onclick="confirmStatusChange()" style="padding: 10px 20px; background: #667eea; color: white; border: none; border-radius: 5px; cursor: pointer;">确认变更</button>
            </div>
        </div>
    </div>
    
    <script>
        let currentPaperId = null;
        
        function changePaperStatus(paperId) {
            currentPaperId = paperId;
            document.getElementById('statusModal').style.display = 'block';
            // 设置当前状态为选中项（首页没有传入后端变量，默认 DRAFT）
            const currentStatus = 'DRAFT';
            document.getElementById('newStatus').value = currentStatus;
        }
        
        function closeStatusModal() {
            document.getElementById('statusModal').style.display = 'none';
            document.getElementById('statusReason').value = '';
        }
        
        function confirmStatusChange() {
            const newStatus = document.getElementById('newStatus').value;
            const reason = document.getElementById('statusReason').value;
            
            if (!newStatus) {
                alert('请选择新状态');
                return;
            }
            
            fetch('/api/paper/' + currentPaperId + '/status', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                },
                body: JSON.stringify({
                    status: newStatus,
                    reason: reason
                })
            })
            .then(function(response) { return response.json(); })
            .then(function(data) {
                if (data.success) {
                    alert('状态变更成功');
                    location.reload();
                } else {
                    alert('状态变更失败: ' + (data.error || '未知错误'));
                }
            })
            .catch(function(error) {
                console.error('Error:', error);
                alert('状态变更失败: 网络错误');
            });
        }
        
        function resetPaperQuestions(paperId) {
            if (!confirm('确定要重置这个试卷的所有题目使用状态吗？这将释放所有题目，使其可以重新使用。')) {
                return;
            }
            
            fetch('/api/paper/' + paperId + '/reset-questions', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                }
            })
            .then(function(response) { return response.json(); })
            .then(function(data) {
                if (data.success) {
                    alert('题目重置成功');
                    location.reload();
                } else {
                    alert('题目重置失败: ' + (data.error || '未知错误'));
                }
            })
            .catch(function(error) {
                console.error('Error:', error);
                alert('题目重置失败: 网络错误');
            });
        }
        
        // 点击模态框外部关闭
        document.getElementById('statusModal').addEventListener('click', function(e) {
            if (e.target === this) {
                closeStatusModal();
            }
        });
    </script>

    <script>
    document.getElementById('generateBtn').addEventListener('click', async () => {
      const pool = document.getElementById('poolFile').files[0];
      const rule = document.getElementById('ruleFile').files[0];
      const outDir = document.getElementById('outDir').value.trim();
      const groupCount = parseInt(document.getElementById('groupCount').value) || 1;
      const autoMax = document.getElementById('autoMax').checked;
      const includeHistory = document.getElementById('includeHistory').checked;
      const msg = document.getElementById('genMsg');
      if (!pool || !rule || !outDir) {
        msg.textContent = '❌ 请完整填写题库、规则文件与输出目录！';
        msg.style.color = '#d00';
        return;
      }
      const form = new FormData();
      form.append('pool_file', pool);
      form.append('rule_file', rule);
      form.append('output_dir', outDir);
      form.append('group_count', groupCount);
      form.append('auto_max', autoMax ? '1' : '0');
      form.append('include_history', includeHistory ? '1' : '0');
      msg.textContent = '⏳ 正在生成，请稍候…';
      msg.style.color = '#666';
      try {
        const res = await fetch('/api/generate_paper_set', { method: 'POST', body: form });
        const data = await res.json();
        if (data.success) {
          // 根据返回值拼接更详细的成功信息（函数级注释：展示自动最大套数与限制因子）
          let info = `✅ 生成成功！文件已保存至：${data.output_dir}`;
          if (autoMax && typeof data.max_groups !== 'undefined') {
            info += ` | 自动最大套数：${data.max_groups}`;
            if (data.limit_reason) {
              info += `（限制因子：${data.limit_reason}）`;
            }
          }
          if (Array.isArray(data.files)) {
            info += ` | 实际生成组数：${data.files.length}`;
          }
          msg.textContent = info;
          msg.style.color = '#080';
        } else {
          msg.textContent = '❌ 生成失败：' + data.error;
          msg.style.color = '#d00';
        }
      } catch (e) {
        msg.textContent = '❌ 网络/系统错误：' + e.message;
        msg.style.color = '#d00';
      }
    });

    document.getElementById('mergeBtn').addEventListener('click', async () => {
      const outDir = document.getElementById('outDir').value.trim();
      const combinedName = document.getElementById('combinedName').value.trim() || 'all_groups_single.xlsx';
      const msg = document.getElementById('mergeMsg');
      if (!outDir) {
        msg.textContent = '❌ 请先填写输出目录！';
        msg.style.color = '#d00';
        return;
      }
      const form = new FormData();
      form.append('output_dir', outDir);
      form.append('combined_name', combinedName);
      msg.textContent = '⏳ 正在合并导出，请稍候…';
      msg.style.color = '#666';
      try {
        const res = await fetch('/api/merge_groups', { method: 'POST', body: form });
        const data = await res.json();
        if (data.success) {
          msg.textContent = '✅ 合并成功！文件已保存至：' + data.output_path;
          msg.style.color = '#080';
        } else {
          msg.textContent = '❌ 合并失败：' + data.error;
          msg.style.color = '#d00';
        }
      } catch (e) {
        msg.textContent = '❌ 网络/系统错误：' + e.message;
        msg.style.color = '#d00';
      }
    });
    </script>
</body>
</html>
"""

import_form_template = """
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>导入Excel题库</title>
    <style>
        body { 
            font-family: 'Microsoft YaHei', sans-serif; 
            margin: 20px; 
            background-color: #f5f5f5;
        }
        .container {
            max-width: 600px;
            margin: 0 auto;
            background: white;
            padding: 30px;
            border-radius: 8px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        }
        .header {
            text-align: center;
            margin-bottom: 30px;
            padding-bottom: 20px;
            border-bottom: 2px solid #007bff;
        }
        .form-group {
            margin-bottom: 20px;
        }
        label {
            display: block;
            margin-bottom: 8px;
            font-weight: bold;
            color: #333;
        }
        input[type="file"] {
            width: 100%;
            padding: 10px;
            border: 2px dashed #ddd;
            border-radius: 5px;
            background: #f8f9fa;
        }
        input[type="submit"] {
            width: 100%;
            padding: 12px;
            background-color: #007bff;
            color: white;
            border: none;
            border-radius: 5px;
            font-size: 16px;
            cursor: pointer;
            transition: background-color 0.3s;
        }
        input[type="submit"]:hover {
            background-color: #0056b3;
        }
        .btn {
            display: inline-block;
            padding: 10px 20px;
            background-color: #6c757d;
            color: white;
            text-decoration: none;
            border-radius: 5px;
            margin-top: 20px;
            transition: background-color 0.3s;
        }
        .btn:hover {
            background-color: #545b62;
        }
        .info {
            background: #e7f3ff;
            border: 1px solid #b3d9ff;
            border-radius: 5px;
            padding: 15px;
            margin-bottom: 20px;
        }
        .info h4 {
            margin-top: 0;
            color: #0056b3;
        }
        .nav-tabs {
            display: flex;
            justify-content: center;
            margin-bottom: 30px;
            border-bottom: 1px solid #dee2e6;
        }
        .nav-tabs .nav-item {
            margin-bottom: -1px;
        }
        .nav-tabs .nav-link {
            border: 1px solid transparent;
            border-top-left-radius: 0.25rem;
            border-top-right-radius: 0.25rem;
            padding: 0.5rem 1rem;
            margin-right: 5px;
            color: #495057;
            text-decoration: none;
            font-weight: 500;
        }
        .nav-tabs .nav-link:hover {
            border-color: #e9ecef #e9ecef #dee2e6;
        }
        .nav-tabs .nav-link.active {
            color: #007bff;
            background-color: #fff;
            border-color: #dee2e6 #dee2e6 #fff;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>📥 导入Excel题库</h1>
            <p>请选择要导入的Excel文件</p>
        </div>
        
        <div class="info">
            <h4>📋 文件要求：</h4>
            <ul>
                <li>文件格式：.xlsx (Excel 2007及以上版本)</li>
                <li>文件大小：不超过10MB</li>
                <li>必需列：题库名称, 题型代码, 试题（题干）, 正确答案（ID可缺省，系统自动生成；难度/一致性为可选）</li>
            </ul>
            <p style="margin-top: 15px;">
                <strong>💡 提示：</strong>如果您不确定Excel文件格式，请先 
                <a href="{{ url_for('download_template') }}" style="color: #007bff; text-decoration: underline;">下载题库模板</a> 
                作为参考。
            </p>
        </div>
        
    <form method="post" enctype="multipart/form-data" action="{{ url_for('handle_import_excel') }}">
            <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
            <div class="form-group">
                <label for="file">选择Excel文件 (.xlsx):</label>
                <input type="file" id="file" name="file" accept=".xlsx" required>
            </div>
            <div class="form-group">
                <label>
                    <input type="checkbox" name="overwrite_duplicates" value="1" style="margin-right: 8px;">
                    🔄 覆盖重复题目 (如果题目ID已存在，则更新该题目)
                </label>
                <p style="font-size: 0.9em; color: #666; margin-top: 5px;">
                    💡 默认情况下，重复的题目ID会被跳过。勾选此选项将覆盖已存在的题目。
                </p>
            </div>
            <input type="submit" value="📤 上传并导入">
    </form>
        
        <div class="nav-tabs">
            <a href="{{ url_for('index') }}" class="nav-link">🏠 首页</a>
            <a href="/papers" class="nav-link">📋 试卷管理</a>
            <a href="/import-excel" class="nav-link active">📥 导入题库</a>
            <a href="/upload-paper-rule" class="nav-link">📤 上传组卷规则</a>
            <a href="/banks" class="nav-link">📚 题库管理</a>
        </div>
    </div>
</body>
</html>
"""

banks_template = """
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <title>题库管理</title>
    <style>
        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            margin: 0;
            padding: 20px;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            min-height: 100vh;
        }
        .container {
            max-width: 1200px;
            margin: 0 auto;
            background: white;
            border-radius: 15px;
            box-shadow: 0 10px 30px rgba(0,0,0,0.2);
            padding: 30px;
        }
        h1, h2 {
            color: #333;
            margin-bottom: 20px;
        }
        a {
            color: #007bff;
            text-decoration: none;
        }
        a:hover {
            text-decoration: underline;
        }
        form {
            margin-bottom: 20px;
        }
        input[type="text"] {
            padding: 8px;
            border: 1px solid #ddd;
            border-radius: 4px;
            width: 300px;
            margin-right: 10px;
        }
        button {
            padding: 8px 16px;
            border: none;
            border-radius: 4px;
            background-color: #007bff;
            color: white;
            cursor: pointer;
            transition: background-color 0.3s;
        }
        button:hover {
            background-color: #0056b3;
        }
        table {
            width: 100%;
            border-collapse: collapse;
            margin-top: 20px;
        }
        th, td {
            padding: 12px;
            text-align: left;
            border: 1px solid #ddd;
        }
        th {
            background-color: #f8f9fa;
        }
        tr:hover {
            background-color: #f5f5f5;
        }
        .delete-btn {
            background-color: #dc3545;
        }
        .delete-btn:hover {
            background-color: #c82333;
        }
        .view-btn {
            background-color: #28a745;
        }
        .view-btn:hover {
            background-color: #218838;
        }
        .messages {
            margin-bottom: 20px;
        }
        .messages li {
            padding: 10px;
            margin-bottom: 10px;
            border-radius: 4px;
            list-style: none;
        }
        .success {
            background-color: #d4edda;
            color: #155724;
            border: 1px solid #c3e6cb;
        }
        .error {
            background-color: #f8d7da;
            color: #721c24;
            border: 1px solid #f5c6cb;
        }
        .warning {
            background-color: #fff3cd;
            color: #856404;
            border: 1px solid #ffeeba;
        }
        .nav-tabs {
            display: flex;
            justify-content: center;
            margin-bottom: 30px;
            border-bottom: 1px solid #dee2e6;
        }
        .nav-tabs .nav-item {
            margin-bottom: -1px;
        }
        .nav-tabs .nav-link {
            border: 1px solid transparent;
            border-top-left-radius: 0.25rem;
            border-top-right-radius: 0.25rem;
            padding: 0.5rem 1rem;
            margin-right: 5px;
            color: #495057;
            text-decoration: none;
            font-weight: 500;
        }
        .nav-tabs .nav-link:hover {
            border-color: #e9ecef #e9ecef #dee2e6;
        }
        .nav-tabs .nav-link.active {
            color: #007bff;
            background-color: #fff;
            border-color: #dee2e6 #dee2e6 #fff;
        }
    </style>
</head>
<body>
    <div class="container">
        <h1>题库管理</h1>
        <div class="nav-tabs">
            <a href="{{ url_for('index') }}" class="nav-link">🏠 首页</a>
            <a href="/papers" class="nav-link">📋 试卷管理</a>
            <a href="/banks" class="nav-link active">📚 题库管理</a>
            <a href="/import-excel" class="nav-link">📥 导入题库</a>
        </div>
        <div class="module-actions" style="margin-bottom: 20px;">
            <a href="/import-excel" style="display:inline-block;padding:12px 20px;margin-right:15px;background-color:#28a745;color:white;text-decoration:none;border-radius:6px;font-weight:bold;border:2px solid #28a745;">📥 导入题库</a>
            <a href="{{ url_for('download_template') }}" class="btn" style="display:inline-block;padding:8px 16px;margin-right:10px;background-color:#007bff;color:white;text-decoration:none;border-radius:4px;">📋 下载题库模板</a>
            <a href="{{ url_for('handle_export_excel') }}" class="btn btn-success" style="display:inline-block;padding:8px 16px;margin-right:10px;background-color:#28a745;color:white;text-decoration:none;border-radius:4px;">📤 导出题库</a>
        </div>
        <h2>新增题库</h2>
        <form method="post" action="{{ url_for('manage_banks') }}">
            <input type="text" name="bank_name" required placeholder="输入新题库名称">
            <button type="submit">创建</button>
        </form>
        <h2>现有题库</h2>
        {% with messages = get_flashed_messages(with_categories=true) %}
            {% if messages %}
                <ul class="messages">
                    {% for category, message in messages %}
                        <li class="{{ category }}">{{ message|safe }}</li>
                    {% endfor %}
                </ul>
            {% endif %}
        {% endwith %}
        {% if banks %}
            <table>
                <tr>
                    <th>题库名称</th>
                    <th>题目数量</th>
                    <th>操作</th>
                </tr>
                {% for bank in banks %}
                <tr>
                    <td><a href="{{ url_for('manage_bank_questions', bank_id=bank['id']) }}">{{ bank['name'] }}</a></td>
                    <td>{{ bank['question_count'] }}</td>
                    <td>
                        <a href="{{ url_for('manage_bank_questions', bank_id=bank['id']) }}" class="view-btn" style="display:inline-block;margin-right:5px;">📝 管理试题</a>
                        <form method="post" action="{{ url_for('delete_bank', bank_id=bank['id']) }}" style="display:inline;margin:0;" onsubmit="return confirm('确定要删除该题库吗？此操作会同时删除该题库下所有题目！');">
                            <input type="hidden" name="csrf_token" value="{{ csrf_token() }}"/>
                            <button type="submit" class="delete-btn">🗑️ 删除</button>
                        </form>
                    </td>
                </tr>
                {% endfor %}
            </table>
        {% else %}
            <p>暂无题库。</p>
        {% endif %}
    </div>
</body>
</html>
"""

database_admin_template = """
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <title>数据库管理 / Database Admin</title>
    <style>
        body { font-family: 'Microsoft YaHei', Arial, sans-serif; background-color: #f5f7fb; margin: 20px; }
        .container { max-width: 1200px; margin: 0 auto; background: #fff; border-radius: 10px; box-shadow: 0 2px 12px rgba(0,0,0,0.08); padding: 24px; }
        .header { text-align: center; margin-bottom: 20px; }
        .header h1 { margin: 0; color: #333; }
        .nav-tabs { display: flex; justify-content: center; margin-bottom: 20px; border-bottom: 1px solid #dee2e6; }
        .nav-tabs .nav-link { border: 1px solid transparent; border-top-left-radius: 0.25rem; border-top-right-radius: 0.25rem; padding: 0.5rem 1rem; margin-right: 5px; color: #495057; text-decoration: none; font-weight: 500; }
        .nav-tabs .nav-link:hover { border-color: #e9ecef #e9ecef #dee2e6; }
        .nav-tabs .nav-link.active { color: #007bff; background-color: #fff; border-color: #dee2e6 #dee2e6 #fff; }
        .search-bar { display: flex; gap: 10px; align-items: center; margin: 10px 0 20px; }
        .search-input { flex: 1; padding: 10px; border: 1px solid #ddd; border-radius: 6px; }
        .btn { display: inline-block; padding: 8px 14px; background-color: #007bff; color: #fff; text-decoration: none; border-radius: 6px; border: none; cursor: pointer; }
        .btn-secondary { background-color: #6c757d; }
        table { width: 100%; border-collapse: collapse; margin-top: 10px; }
        th, td { border: 1px solid #eee; padding: 10px; text-align: left; }
        th { background: #f8f9fa; font-weight: 600; }
        tr:nth-child(even) { background-color: #fcfcfc; }
        .bank-name { color: #007bff; cursor: pointer; text-decoration: none; }
        .type-table { margin: 8px 0 16px; }
        .muted { color: #6c757d; }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>🗄️ 数据库管理 / Database Admin</h1>
            <p class="muted">查看题库统计、题型分布以及使用情况</p>
        </div>

        <div class="nav-tabs">
            <a href="/" class="nav-link">🏠 首页</a>
            <a href="/papers" class="nav-link">📋 试卷管理</a>
            <a href="/upload-paper-rule" class="nav-link">📤 上传组卷规则</a>
            <a href="/banks" class="nav-link">📚 题库管理</a>
            <a href="/database-admin" class="nav-link active">🗄️ 数据库管理</a>
            <a href="/knowledge-stats" class="nav-link">🧠 知识点统计</a>
            <a href="/duplicate" class="nav-link">🔍 查重管理</a>
        </div>

        <form method="get" action="{{ url_for('database_admin') }}" class="search-bar">
            <input type="text" name="q" value="{{ search_query }}" placeholder="按题库名称搜索 / Search by bank name" class="search-input">
            <button type="submit" class="btn">🔎 搜索 / Search</button>
            {% if search_query %}
                <a href="{{ url_for('database_admin') }}" class="btn btn-secondary">清除 / Clear</a>
            {% endif %}
        </form>

        <table>
            <thead>
                <tr>
                    <th>题库名称 / Bank Name</th>
                    <th>总题量 / Total</th>
                    <th>已用 / Used</th>
                    <th>未用 / Unused</th>
                    <th>题型数 / Type Kinds</th>
                </tr>
            </thead>
            <tbody>
                {% if banks_stats %}
                    {% for item in banks_stats %}
                        <tr>
                            <td>
                                <a class="bank-name" onclick="toggleTypes('types-{{ item.bank.id }}')">{{ item.bank.name }}</a>
                            </td>
                            <td>{{ item.bank.total }}</td>
                            <td>{{ item.bank.used }}</td>
                            <td>{{ item.bank.unused }}</td>
                            <td>{{ item.types|length }}</td>
                        </tr>
                        <tr id="types-{{ item.bank.id }}" style="display: none;">
                            <td colspan="5">
                                {% if item.types %}
                                <table class="type-table">
                                    <thead>
                                        <tr>
                                            <th>题型代码 / Type Code</th>
                                            <th>总题量 / Total</th>
                                            <th>已用 / Used</th>
                                            <th>未用 / Unused</th>
                                        </tr>
                                    </thead>
                                    <tbody>
                                        {% for t in item.types %}
                                            <tr>
                                                <td>{{ t.code }}</td>
                                                <td>{{ t.total }}</td>
                                                <td>{{ t.used }}</td>
                                                <td>{{ t.unused }}</td>
                                            </tr>
                                        {% endfor %}
                                    </tbody>
                                </table>
                                {% else %}
                                    <div class="muted">该题库暂无题型 / No question types in this bank</div>
                                {% endif %}
                            </td>
                        </tr>
                    {% endfor %}
                {% else %}
                    <tr>
                        <td colspan="5" class="muted">没有找到题库 / No banks found</td>
                    </tr>
                {% endif %}
            </tbody>
        </table>
    </div>

    <script>
        function toggleTypes(id) {
            var el = document.getElementById(id);
            if (!el) return;
            if (el.style.display === 'none') {
                el.style.display = 'table-row';
            } else {
                el.style.display = 'none';
            }
        }
    </script>
</body>
</html>
"""


# 题库试题管理模板
bank_questions_template = """
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <title>{{ bank.name }} - 试题管理</title>
    <style>
        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            margin: 0;
            padding: 20px;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            min-height: 100vh;
        }
        .container {
            max-width: 1200px;
            margin: 0 auto;
            background: white;
            border-radius: 15px;
            box-shadow: 0 10px 30px rgba(0,0,0,0.2);
            padding: 30px;
        }
        h1, h2 {
            color: #333;
            margin-bottom: 20px;
        }
        a {
            color: #007bff;
            text-decoration: none;
        }
        a:hover {
            text-decoration: underline;
        }
        table {
            width: 100%;
            border-collapse: collapse;
            margin-top: 20px;
        }
        th, td {
            padding: 12px;
            text-align: left;
            border: 1px solid #ddd;
        }
        th {
            background-color: #f8f9fa;
        }
        tr:hover {
            background-color: #f5f5f5;
        }
        .messages {
            margin-bottom: 20px;
        }
        .messages li {
            padding: 10px;
            margin-bottom: 10px;
            border-radius: 4px;
            list-style: none;
        }
        .success {
            background-color: #d4edda;
            color: #155724;
            border: 1px solid #c3e6cb;
        }
        .error {
            background-color: #f8d7da;
            color: #721c24;
            border: 1px solid #f5c6cb;
        }
        .warning {
            background-color: #fff3cd;
            color: #856404;
            border: 1px solid #ffeeba;
        }
        .nav-tabs {
            display: flex;
            justify-content: center;
            margin-bottom: 30px;
            border-bottom: 1px solid #dee2e6;
        }
        .nav-tabs .nav-item {
            margin-bottom: -1px;
        }
        .nav-tabs .nav-link {
            border: 1px solid transparent;
            border-top-left-radius: 0.25rem;
            border-top-right-radius: 0.25rem;
            padding: 0.5rem 1rem;
            margin-right: 5px;
            color: #495057;
            text-decoration: none;
            font-weight: 500;
        }
        .nav-tabs .nav-link:hover {
            border-color: #e9ecef #e9ecef #dee2e6;
        }
        .nav-tabs .nav-link.active {
            color: #007bff;
            background-color: #fff;
            border-color: #dee2e6 #dee2e6 #fff;
        }
        .btn {
            padding: 8px 16px;
            border: none;
            border-radius: 4px;
            cursor: pointer;
            text-decoration: none;
            display: inline-block;
            margin-right: 5px;
        }
        .btn-primary {
            background-color: #007bff;
            color: white;
        }
        .btn-danger {
            background-color: #dc3545;
            color: white;
        }
        .btn-outline-primary {
            background-color: transparent;
            border: 1px solid #007bff;
            color: #007bff;
            text-decoration: none;
            display: inline-block;
            margin: 0 2px;
        }
        .btn-outline-primary:hover {
            background-color: #007bff;
            color: white;
        }
        .pagination {
            display: flex;
            justify-content: center;
            align-items: center;
            margin-top: 20px;
            flex-wrap: wrap;
        }
        .pagination-info {
            font-size: 14px;
            color: #666;
            margin-bottom: 15px;
        }
    </style>
</head>
<body>
    <div class="container">
        <h1>{{ bank.name }} - 试题管理</h1>
        <div class="nav-tabs">
            <a href="{{ url_for('index') }}" class="nav-link">🏠 首页</a>
            <a href="/papers" class="nav-link">📋 试卷管理</a>
            <a href="/banks" class="nav-link">📚 题库管理</a>
        </div>
        
        {% with messages = get_flashed_messages(with_categories=true) %}
            {% if messages %}
                <ul class="messages">
                    {% for category, message in messages %}
                        <li class="{{ category }}">{{ message|safe }}</li>
                    {% endfor %}
                </ul>
            {% endif %}
        {% endwith %}
        
        <p><a href="{{ url_for('manage_banks') }}" class="btn btn-primary">← 返回题库列表</a></p>
        
        <h2>试题列表 (共 {{ pagination.total }} 道题目)</h2>
        {% if questions %}
            <div class="pagination-info" style="margin-bottom: 15px; color: #666;">
                显示第 {{ (pagination.page - 1) * pagination.per_page + 1 }} - {{ (pagination.page - 1) * pagination.per_page + questions|length }} 条，共 {{ pagination.total }} 条记录
            </div>
            <table>
                <tr>
                    <th>题目ID</th>
                    <th>题型</th>
                    <th>题干</th>
                    <th>正确答案</th>
                    <th>操作</th>
                </tr>
                {% for question in questions %}
                <tr>
                    <td>{{ question.id }}</td>
                    <td>{{ question.question_type_code }}</td>
                <td>{{ question.question_stem[:100] }}{% if question.question_stem|length > 100 %}...{% endif %}</td>
                <td>{{ question.correct_answer }}</td>
                    <td>
                        <a href="{{ url_for('view_question', bank_id=bank.id, question_id=question.id) }}" class="btn btn-primary">查看详情</a>
                    </td>
                </tr>
                {% endfor %}
            </table>
            
            <!-- 分页导航 -->
            {% if pagination.total_pages > 1 %}
            <div class="pagination" style="margin-top: 20px; text-align: center;">
                {% if pagination.has_prev %}
                    <a href="{{ url_for('manage_bank_questions', bank_id=bank.id, page=1) }}" class="btn btn-outline-primary">首页</a>
                    <a href="{{ url_for('manage_bank_questions', bank_id=bank.id, page=pagination.prev_num) }}" class="btn btn-outline-primary">上一页</a>
                {% endif %}
                
                {% for page_num in range(1, pagination.total_pages + 1) %}
                    {% if page_num == pagination.page %}
                        <span class="btn btn-primary" style="margin: 0 2px;">{{ page_num }}</span>
                    {% elif page_num <= pagination.page + 2 and page_num >= pagination.page - 2 %}
                        <a href="{{ url_for('manage_bank_questions', bank_id=bank.id, page=page_num) }}" class="btn btn-outline-primary" style="margin: 0 2px;">{{ page_num }}</a>
                    {% elif page_num == 1 or page_num == pagination.total_pages %}
                        <a href="{{ url_for('manage_bank_questions', bank_id=bank.id, page=page_num) }}" class="btn btn-outline-primary" style="margin: 0 2px;">{{ page_num }}</a>
                    {% elif page_num == pagination.page - 3 or page_num == pagination.page + 3 %}
                        <span style="margin: 0 5px;">...</span>
                    {% endif %}
                {% endfor %}
                
                {% if pagination.has_next %}
                    <a href="{{ url_for('manage_bank_questions', bank_id=bank.id, page=pagination.next_num) }}" class="btn btn-outline-primary">下一页</a>
                    <a href="{{ url_for('manage_bank_questions', bank_id=bank.id, page=pagination.total_pages) }}" class="btn btn-outline-primary">末页</a>
                {% endif %}
            </div>
            {% endif %}
        {% else %}
            <p>该题库暂无试题。</p>
        {% endif %}
    </div>
</body>
</html>
"""

# 试题详情模板
question_detail_template = """
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <title>试题详情 - {{ question.id }}</title>
    <style>
        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            margin: 0;
            padding: 20px;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            min-height: 100vh;
        }
        .container {
            max-width: 800px;
            margin: 0 auto;
            background: white;
            border-radius: 15px;
            box-shadow: 0 10px 30px rgba(0,0,0,0.2);
            padding: 30px;
        }
        h1, h2 {
            color: #333;
            margin-bottom: 20px;
        }
        a {
            color: #007bff;
            text-decoration: none;
        }
        a:hover {
            text-decoration: underline;
        }
        .question-info {
            background-color: #f8f9fa;
            padding: 20px;
            border-radius: 8px;
            margin-bottom: 20px;
        }
        .question-info p {
            margin: 10px 0;
        }
        .question-info strong {
            color: #495057;
        }
        .btn {
            padding: 8px 16px;
            border: none;
            border-radius: 4px;
            cursor: pointer;
            text-decoration: none;
            display: inline-block;
            margin-right: 5px;
        }
        .btn-primary {
            background-color: #007bff;
            color: white;
        }
        .nav-tabs {
            display: flex;
            justify-content: center;
            margin-bottom: 30px;
            border-bottom: 1px solid #dee2e6;
        }
        .nav-tabs .nav-link {
            border: 1px solid transparent;
            border-top-left-radius: 0.25rem;
            border-top-right-radius: 0.25rem;
            padding: 0.5rem 1rem;
            margin-right: 5px;
            color: #495057;
            text-decoration: none;
            font-weight: 500;
        }
        .nav-tabs .nav-link:hover {
            border-color: #e9ecef #e9ecef #dee2e6;
        }
    </style>
</head>
<body>
    <div class="container">
        <h1>试题详情</h1>
        <div class="nav-tabs">
            <a href="{{ url_for('index') }}" class="nav-link">🏠 首页</a>
            <a href="/papers" class="nav-link">📋 试卷管理</a>
            <a href="/banks" class="nav-link">📚 题库管理</a>
        </div>
        
        <p>
            <a href="{{ url_for('manage_banks') }}" class="btn btn-primary">← 返回题库列表</a>
            <a href="{{ url_for('manage_bank_questions', bank_id=bank.id) }}" class="btn btn-primary">← 返回 {{ bank.name }}</a>
        </p>
        
        <div class="question-info">
            <h2>{{ question.id }}</h2>
            <p><strong>题库：</strong>{{ bank.name }}</p>
            <p><strong>题型代码：</strong>{{ question.question_type_code }}</p>
            <p><strong>题干：</strong>{{ question.question_stem }}</p>
            {% if question.option_a %}
                <p><strong>选项A：</strong>{{ question.option_a }}</p>
            {% endif %}
            {% if question.option_b %}
                <p><strong>选项B：</strong>{{ question.option_b }}</p>
            {% endif %}
            {% if question.option_c %}
                <p><strong>选项C：</strong>{{ question.option_c }}</p>
            {% endif %}
            {% if question.option_d %}
                <p><strong>选项D：</strong>{{ question.option_d }}</p>
            {% endif %}
            {% if question.option_e %}
                <p><strong>选项E：</strong>{{ question.option_e }}</p>
            {% endif %}
            <p><strong>正确答案：</strong>{{ question.correct_answer }}</p>
            {% if question.analysis %}
                <p><strong>解析：</strong>{{ question.analysis }}</p>
            {% endif %}
            {% if question.difficulty_code %}
                <p><strong>难度代码：</strong>{{ question.difficulty_code }}</p>
            {% endif %}
            {% if question.image_location %}
                <p><strong>图片信息：</strong>{{ question.image_location }}</p>
            {% endif %}
        </div>
    </div>
</body>
</html>
"""

@app.route('/', methods=['GET'])
def index():
    """主页，显示题库统计和题库列表"""
    # 默认下载目录（统一为 D:\\Downloads，以避免用户目录权限问题）
    downloads_dir = r"D:\\Downloads"
    db = get_db()
    try:
        # 获取基本统计信息
        total_questions = db.query(Question).count()
        total_papers = db.query(Paper).count()
        total_banks = db.query(QuestionBank).count()
        
        # 获取题库列表及其统计信息
        banks = []
        for bank in db.query(QuestionBank).order_by(QuestionBank.题库名称).all():
            # 获取该题库的题目数量
            question_count = db.query(Question).filter(Question.question_bank_id == bank.id).count()
            
            # 获取该题库的题型种类
            question_types = db.query(Question.question_type_code).filter(
                Question.question_bank_id == bank.id
            ).distinct().all()
            question_types = [qt[0] for qt in question_types]
            
            banks.append({
                'id': bank.id,
                'name': bank.题库名称,
                'question_count': question_count,
                'question_types': question_types
            })
        
        return render_template_string(
            index_template, 
            total_questions=total_questions,
            total_papers=total_papers,
            total_banks=total_banks,
            banks=banks,
            downloads_dir=downloads_dir
        )
    except Exception as e:
        flash(f"加载页面失败：{e}", "error")
        return render_template_string(
            index_template,
            total_questions=0,
            total_papers=0,
            total_banks=0,
            banks=[],
            downloads_dir=downloads_dir
        )
    finally:
        close_db(db)

# 内联模板：认定点统计
knowledge_stats_template = """
<!DOCTYPE html>
<html lang=\"zh-CN\">
<head>
    <meta charset=\"UTF-8\">
    <title>认定点统计 / Recognition Stats</title>
    <style>
        body { font-family: 'Microsoft YaHei', Arial, sans-serif; background-color: #f5f7fb; margin: 20px; }
        .container { max-width: 1200px; margin: 0 auto; background: #fff; border-radius: 10px; box-shadow: 0 2px 12px rgba(0,0,0,0.08); padding: 24px; }
        .header { text-align: center; margin-bottom: 20px; }
        .header h1 { margin: 0; color: #333; }
        .nav-tabs { display: flex; justify-content: center; margin-bottom: 20px; border-bottom: 1px solid #dee2e6; }
        .nav-tabs .nav-link { border: 1px solid transparent; border-top-left-radius: 0.25rem; border-top-right-radius: 0.25rem; padding: 0.5rem 1rem; margin-right: 5px; color: #495057; text-decoration: none; font-weight: 500; }
        .nav-tabs .nav-link:hover { border-color: #e9ecef #e9ecef #dee2e6; }
        .nav-tabs .nav-link.active { color: #007bff; background-color: #fff; border-color: #dee2e6 #dee2e6 #fff; }
        .search-bar { display: flex; gap: 10px; align-items: center; margin: 10px 0 20px; }
        .search-input { flex: 1; padding: 10px; border: 1px solid #ddd; border-radius: 6px; }
        .btn { display: inline-block; padding: 8px 14px; background-color: #007bff; color: #fff; text-decoration: none; border-radius: 6px; border: none; cursor: pointer; }
        .btn-secondary { background-color: #6c757d; }
        .btn-toggle { background-color: #17a2b8; margin-left: 6px; }
        .btn-warning { background-color: #ffc107; color: #212529; }
        table { width: 100%; border-collapse: collapse; margin-top: 10px; }
        th, td { border: 1px solid #eee; padding: 10px; text-align: left; }
        th { background: #f8f9fa; font-weight: 600; }
        tr:nth-child(even) { background-color: #fcfcfc; }
        .bank-name { color: #007bff; cursor: pointer; text-decoration: none; }
        .kp-table { margin: 8px 0 16px; }
        .muted { color: #6c757d; }
        .view-switch { display:flex; align-items:center; gap:8px; margin-top:10px; }
        .type-table { width: 100%; border-collapse: collapse; }
        .type-table th, .type-table td { border: 1px solid #eee; padding: 8px; text-align: center; }
        .type-table th { background: #f8f9fa; }
        .scroll-x { overflow-x: auto; }
        .total-row { font-weight: 600; background: #eef4ff; }
    </style>
    <script>
        // 切换展开（认定点或3级代码）
        function toggleKP(id) {
            const el = document.getElementById('kp-' + id);
            if (el) {
                el.style.display = (el.style.display === 'none') ? 'table' : 'none';
            }
        }
        function toggleL3(id) {
            const el = document.getElementById('l3-' + id);
            if (el) {
                el.style.display = (el.style.display === 'none') ? 'table' : 'none';
            }
        }
        // 视图切换：recognition 或 level3
        function switchView(view) {
            const recog = document.getElementById('view-recognition');
            const l3 = document.getElementById('view-level3');
            if (!recog || !l3) return;
            if (view === 'level3') {
                recog.style.display = 'none';
                l3.style.display = 'block';
            } else {
                recog.style.display = 'block';
                l3.style.display = 'none';
            }
        }
        // 导出当前视图为Excel（函数级注释）
        // - 读取当前显示的表格，判断视图：recognition 或 level3
        // - 携带当前搜索词 q，跳转到后端导出路由进行下载
        function exportExcel() {
            const recog = document.getElementById('view-recognition');
            const view = (recog && recog.style.display !== 'none') ? 'recognition' : 'level3';
            const base = "{{ url_for('export_knowledge_stats') }}";
            const q = encodeURIComponent("{{ search_query }}" || "");
            const url = `${base}?view=${view}&q=${q}`;
            window.location.href = url;
        }
    </script>
    </head>
    <body>
        <div class=\"container\">
            <div class=\"header\">
                <h1>🧠 认定点统计 / Recognition Stats</h1>
                <p class=\"muted\">按题库查看认定点代码（assessment_code）与题型分布；支持切换至“3级代码”视图；空值归类为“其他”</p>
            </div>

            <div class=\"nav-tabs\">
                <a href=\"/\" class=\"nav-link\">🏠 首页</a>
                <a href=\"/papers\" class=\"nav-link\">📋 试卷管理</a>
                <a href=\"/upload-paper-rule\" class=\"nav-link\">📤 上传组卷规则</a>
                <a href=\"/banks\" class=\"nav-link\">📚 题库管理</a>
                
                <a href=\"/knowledge-stats\" class=\"nav-link active\">🧠 认定点统计</a>
                <a href=\"/duplicate\" class=\"nav-link\">🔍 查重管理</a>
            </div>

            <form method=\"get\" action=\"{{ url_for('knowledge_stats') }}\" class=\"search-bar\">
                <input type=\"text\" name=\"q\" value=\"{{ search_query }}\" placeholder=\"按题库名称搜索 / Search by bank name\" class=\"search-input\">
                <button type=\"submit\" class=\"btn\">🔎 搜索 / Search</button>
                {% if search_query %}
                    <a href=\"{{ url_for('knowledge_stats') }}\" class=\"btn btn-secondary\">清除 / Clear</a>
                {% endif %}
            </form>

            <div class=\"view-switch\">
                <span class=\"muted\">视图 / View:</span>
                <button type=\"button\" class=\"btn btn-toggle\" onclick=\"switchView('recognition')\">认定点代码 / Recognition</button>
                <button type=\"button\" class=\"btn btn-toggle\" onclick=\"switchView('level3')\">3级代码 / Level 3</button>
                <button type=\"button\" class=\"btn btn-warning\" style=\"margin-left:auto\" onclick=\"exportExcel()\">📤 导出Excel（当前视图） / Export Excel</button>
            </div>

            <!-- 认定点视图 -->
            <table id=\"view-recognition\" style=\"display:block\">
                <thead>
                    <tr>
                        <th>题库名称 / Bank Name</th>
                        <th>总题量 / Total</th>
                        <th>认定点与题型分布 / Recognition & Types</th>
                    </tr>
                </thead>
                <tbody>
                    {% if banks_stats %}
                        {% for item in banks_stats %}
                        <tr>
                            <td>
                                <a class=\"bank-name\" onclick=\"toggleKP('{{ item.bank.id }}')\">{{ item.bank.name }}</a>
                            </td>
                            <td>{{ item.bank.total }}</td>
                            <td>
                                <span class=\"muted\">点击题库查看更多认定点与题型分布 / Click bank to expand</span>
                                <div id=\"kp-{{ item.bank.id }}\" class=\"kp-table scroll-x\" style=\"display:none\">
                                    <table class=\"type-table\">
                                        <thead>
                                            <tr>
                                                <th>认定点代码 / Recognition Code</th>
                                                <th>总题量 / Total</th>
                                                {% for th in type_headers %}
                                                    <th>{{ th.label }}</th>
                                                {% endfor %}
                                            </tr>
                                        </thead>
                                        <tbody>
                                            {% if item.recognitions %}
                                                <tr class=\"total-row\">
                                                    <td>合计 / Total</td>
                                                    <td>{{ item.recognition_totals.total }}</td>
                                                    {% for th in type_headers %}
                                                        <td>{{ item.recognition_totals.counts_by_type.get(th.code, 0) }}</td>
                                                    {% endfor %}
                                                </tr>
                                                {% for rp in item.recognitions %}
                                                <tr>
                                                    <td>{{ rp.code or '其他' }}</td>
                                                    <td>{{ rp.total }}</td>
                                                    {% for th in type_headers %}
                                                        <td>{{ rp.counts_by_type.get(th.code, 0) }}</td>
                                                    {% endfor %}
                                                </tr>
                                                {% endfor %}
                                            {% else %}
                                                <tr>
                                                    <td colspan=\"{{ 2 + (type_headers|length) }}\" class=\"muted\">暂无数据 / No data</td>
                                                </tr>
                                            {% endif %}
                                        </tbody>
                                    </table>
                                </div>
                            </td>
                        </tr>
                        {% endfor %}
                    {% else %}
                        <tr>
                            <td colspan=\"3\" style=\"text-align:center;color:#666\">暂无题库 / No banks</td>
                        </tr>
                    {% endif %}
                </tbody>
            </table>

            <!-- 3级代码视图 -->
            <table id=\"view-level3\" style=\"display:none\">
                <thead>
                    <tr>
                        <th>题库名称 / Bank Name</th>
                        <th>总题量 / Total</th>
                        <th>3级代码与题型分布 / Level 3 & Types</th>
                    </tr>
                </thead>
                <tbody>
                    {% if banks_level3_stats %}
                        {% for item in banks_level3_stats %}
                        <tr>
                            <td>
                                <a class=\"bank-name\" onclick=\"toggleL3('{{ item.bank.id }}')\">{{ item.bank.name }}</a>
                            </td>
                            <td>{{ item.bank.total }}</td>
                            <td>
                                <span class=\"muted\">点击题库查看更多3级代码与题型分布 / Click bank to expand</span>
                                <div id=\"l3-{{ item.bank.id }}\" class=\"kp-table scroll-x\" style=\"display:none\">
                                    <table class=\"type-table\">
                                        <thead>
                                            <tr>
                                                <th>3级代码 / Level 3 Code</th>
                                                <th>总题量 / Total</th>
                                                {% for th in type_headers %}
                                                    <th>{{ th.label }}</th>
                                                {% endfor %}
                                            </tr>
                                        </thead>
                                        <tbody>
                                            {% if item.level3 %}
                                                <tr class=\"total-row\">
                                                    <td>合计 / Total</td>
                                                    <td>{{ item.level3_totals.total }}</td>
                                                    {% for th in type_headers %}
                                                        <td>{{ item.level3_totals.counts_by_type.get(th.code, 0) }}</td>
                                                    {% endfor %}
                                                </tr>
                                                {% for l3 in item.level3 %}
                                                <tr>
                                                    <td>{{ l3.code or '其他' }}</td>
                                                    <td>{{ l3.total }}</td>
                                                    {% for th in type_headers %}
                                                        <td>{{ l3.counts_by_type.get(th.code, 0) }}</td>
                                                    {% endfor %}
                                                </tr>
                                                {% endfor %}
                                            {% else %}
                                                <tr>
                                                    <td colspan=\"{{ 2 + (type_headers|length) }}\" class=\"muted\">暂无数据 / No data</td>
                                                </tr>
                                            {% endif %}
                                        </tbody>
                                    </table>
                                </div>
                            </td>
                        </tr>
                        {% endfor %}
                    {% else %}
                        <tr>
                            <td colspan=\"3\" style=\"text-align:center;color:#666\">暂无题库 / No banks</td>
                        </tr>
                    {% endif %}
                </tbody>
            </table>
        </div>
    </body>
    </html>
"""

@app.route('/knowledge-stats', methods=['GET'])
def knowledge_stats():
    """认定点与3级代码统计页面（中文/English）
    - 展示各题库下：
      1) 按认定点代码（assessment_code）的题量与题型分布；
      2) 按3级代码（认定点代码前三段字母）的题量与题型分布；
    - 为空或清洗后为空的认定点统一归类为“其他”，3级代码亦有同样兜底；
    - 支持按题库名称搜索（GET 参数 q）；
    - 统计通过在 Python 层进行规范化、聚合后渲染模板；
    """
    db = get_db()
    try:
        # 获取搜索关键词并清理
        raw_q = request.args.get('q', '')
        search_query = sanitize_input(raw_q)

        # 题库列表（按名称过滤）
        banks_query = db.query(QuestionBank)
        if search_query:
            banks_query = banks_query.filter(QuestionBank.题库名称.like(f"%{search_query}%"))
        banks_list = banks_query.order_by(QuestionBank.题库名称).all()

        # 预初始化，避免空列表情况下未定义变量（函数级注释）
        banks_stats = []
        banks_level3_stats = []
        type_headers = []

        if banks_list:
            bank_ids = [b.id for b in banks_list]

            # 在 Python 中规范化认定点代码，避免数据库函数对不同空白字符处理不一致导致全部归为“其他”
            # 说明：SQLite 的 TRIM 对全角空格及某些空白字符不敏感，这里统一在 Python 层做清洗
            def normalize_recognition_code(val, qid=None):
                """将认定点代码进行清洗规范化
                - 去除不可见字符：零宽空格(\u200B-\u200D)、BOM(\uFEFF)、不间断空格(\u00A0)、全角空格(\u3000)等
                - 去除常见空白字符（空格、Tab、回车、换行）
                - 保留连字符与字母数字结构
                - 若为空或清洗后为空字符串：尝试从题目ID解析“认定点代码（三级代码+认定点）”，支持6段或9段ID；失败则统一返回“其他”
                """
                def parse_recognition_from_id(id_str):
                    """从题目ID解析认定点代码
                    - 6段格式示例：B-A-A-A-001-002 -> 认定点 A-A-A-001
                    - 9段格式示例：BWGL-3-LL-B-A-A-A-001-001 -> 认定点 A-A-A-001
                    """
                    try:
                        parts = str(id_str).strip().split('-')
                        if len(parts) == 6:
                            return '-'.join(parts[1:5])
                        if len(parts) == 9:
                            return '-'.join(parts[4:8])
                    except Exception:
                        pass
                    return None
                if val is None:
                    # 尝试从题目ID解析
                    if qid:
                        rp = parse_recognition_from_id(qid)
                        if rp:
                            return rp
                    return '其他'
                s = str(val)
                # 移除不可见字符
                s = re.sub(r"[\u200B-\u200D\uFEFF\u00A0]", "", s)
                # 去除常见空白字符与全角空格，但不移除连字符
                s = re.sub(r"[\u3000\t\r\n ]+", "", s)
                s = s.strip()
                if s:
                    return s
                # 清洗后仍为空，尝试从题目ID解析
                if qid:
                    rp = parse_recognition_from_id(qid)
                    if rp:
                        return rp
                return '其他'

            # 读取原始行后在 Python 层分组：题库 + 认定点 + 题型
            raw_rows = (
                db.query(
                    Question.question_bank_id,
                    Question.assessment_code,
                    Question.question_type_code,
                    Question.id
                )
                .filter(Question.question_bank_id.in_(bank_ids))
                .all()
            )

            # 调试打印：展示前10条原始与清洗后的认定点代码样本
            try:
                sample = []
                for i, (_, rp_raw, _, qid) in enumerate(raw_rows[:10]):
                    sample.append({'raw': rp_raw, 'norm': normalize_recognition_code(rp_raw, qid)})
                print('[knowledge-stats] recognition samples:', sample)
            except Exception as _:
                pass

            # 题型代码规范化：取字母前缀（如 'B（单选题）' -> 'B'）
            def normalize_type_code(val):
                """规范化题型代码
                - 取字母前缀，移除括号及后缀说明，例如 'B（单选题）' -> 'B'
                - 兼容半角/全角括号，及带中文描述的类型代码
                """
                if val is None:
                    return 'UN'
                s = str(val).strip()
                # 以中文括号或英文括号分割
                s = s.split('（')[0]
                s = s.split('(')[0]
                s = s.strip()
                return s or 'UN'

            by_bank_rp_types = {}
            for bid, rp_raw, qt, qid in raw_rows:
                rp = normalize_recognition_code(rp_raw, qid)
                bank_map = by_bank_rp_types.setdefault(bid, {})
                type_map = bank_map.setdefault(rp, {})
                clean_qt = normalize_type_code(qt)
                type_map[clean_qt] = type_map.get(clean_qt, 0) + 1

            # 提取3级代码（认定点代码的前三段字母），并按题型聚合
            def extract_level3(code):
                """提取3级代码（中文/English）
                - 从认定点代码如 'A-A-A-001' 提取前三段字母 'A-A-A'
                - 若代码不足3段或为'其他'或为空，则返回'其他'
                """
                if not code or str(code).strip() == '其他':
                    return '其他'
                try:
                    parts = str(code).strip().split('-')
                    if len(parts) >= 3:
                        return '-'.join(parts[:3])
                except Exception:
                    pass
                return '其他'

            by_bank_l3_types = {}
            for bid, rp_map in by_bank_rp_types.items():
                l3_bank_map = by_bank_l3_types.setdefault(bid, {})
                for rp_code, type_counts in rp_map.items():
                    l3_code = extract_level3(rp_code)
                    l3_type_map = l3_bank_map.setdefault(l3_code, {})
                    for qt, cnt in type_counts.items():
                        l3_type_map[qt] = l3_type_map.get(qt, 0) + cnt

            # 各题库总题量
            total_rows = (
                db.query(Question.question_bank_id, func.count(Question.id).label('cnt'))
                .filter(Question.question_bank_id.in_(bank_ids))
                .group_by(Question.question_bank_id)
                .all()
            )
            total_map = {bid: int(cnt or 0) for (bid, cnt) in total_rows}

            # 各题库下各认定点总题量（可由题型计数汇总得到）
            # 计算各题库下认定点总题量（由类型计数累计得出，更稳健）
            rp_total_map_by_bank = {}
            for bid, rp_map in by_bank_rp_types.items():
                bank_totals = rp_total_map_by_bank.setdefault(bid, {})
                for rp_code, type_counts in rp_map.items():
                    bank_totals[rp_code] = sum(type_counts.values())

            # 各题库下3级代码总题量
            l3_total_map_by_bank = {}
            for bid, l3_map in by_bank_l3_types.items():
                bank_totals = l3_total_map_by_bank.setdefault(bid, {})
                for l3_code, type_counts in l3_map.items():
                    bank_totals[l3_code] = sum(type_counts.values())

            # 统一题型列头：收集所有题库在两种视图下出现过的题型代码
            def type_label(code):
                """将题型代码映射为展示标签（函数级注释）
                - 输入如 'B'、'C' 等代码，输出如 'B（单选题）'
                - 未知代码使用 '未知题型' 文案
                """
                names = {
                    'B': '单选题',
                    'G': '多选题',
                    'C': '判断题',
                    'T': '填空题',
                    'D': '简答题',
                    'U': '计算题',
                    'W': '论述题',
                    'E': '案例分析',
                    'F': '综合题',
                    'H': '案例分析题'
                }
                n = names.get(str(code), '未知题型')
                return f"{code}（{n}）"

            all_type_codes = set()
            # 从认定点视图聚合的类型收集
            for _, rp_map in by_bank_rp_types.items():
                for _, type_counts in rp_map.items():
                    for qt in type_counts.keys():
                        if qt:
                            all_type_codes.add(str(qt))
            # 从三级代码视图聚合的类型收集
            for _, l3_map in by_bank_l3_types.items():
                for _, type_counts in l3_map.items():
                    for qt in type_counts.keys():
                        if qt:
                            all_type_codes.add(str(qt))

            # 生成统一的列头（按代码字母序）
            type_headers = [{ 'code': c, 'label': type_label(c) } for c in sorted(all_type_codes)]

            # 组装页面数据
            for b in banks_list:
                # 认定点视图数据
                rp_types = by_bank_rp_types.get(b.id, {})
                # 认定点：计算合计行（函数级注释）
                # - total：该题库下所有认定点的总题量（各题型之和）
                # - counts_by_type：该题库下所有认定点的各题型数量总和，列头与 type_headers 对齐
                rp_total_counts_by_type = { th['code']: 0 for th in type_headers }
                for _, type_map in rp_types.items():
                    for th in type_headers:
                        rp_total_counts_by_type[th['code']] += int(type_map.get(th['code'], 0) or 0)
                rp_total_sum = sum(rp_total_counts_by_type.values())
                recognitions = []
                for rp_code in sorted(rp_types.keys(), key=lambda x: (x is None, x)):
                    type_map = rp_types.get(rp_code, {})
                    types_list = [
                        { 'type_code': qt, 'count': type_map.get(qt, 0) }
                        for qt in sorted(type_map.keys(), key=lambda x: (x is None, x))
                    ]
                    counts_by_type = { th['code']: type_map.get(th['code'], 0) for th in type_headers }
                    recognitions.append({
                        'code': rp_code,
                        'total': rp_total_map_by_bank.get(b.id, {}).get(rp_code, sum(type_map.values()) if type_map else 0),
                        'types': types_list,
                        'counts_by_type': counts_by_type
                    })
                recognition_totals = {
                    'total': rp_total_sum,
                    'counts_by_type': rp_total_counts_by_type
                }

                # 3级代码视图数据
                l3_types = by_bank_l3_types.get(b.id, {})
                # 3级代码：计算合计行
                l3_total_counts_by_type = { th['code']: 0 for th in type_headers }
                for _, type_map in l3_types.items():
                    for th in type_headers:
                        l3_total_counts_by_type[th['code']] += int(type_map.get(th['code'], 0) or 0)
                l3_total_sum = sum(l3_total_counts_by_type.values())
                level3_list = []
                for l3_code in sorted(l3_types.keys(), key=lambda x: (x is None, x)):
                    type_map = l3_types.get(l3_code, {})
                    types_list = [
                        { 'type_code': qt, 'count': type_map.get(qt, 0) }
                        for qt in sorted(type_map.keys(), key=lambda x: (x is None, x))
                    ]
                    counts_by_type = { th['code']: type_map.get(th['code'], 0) for th in type_headers }
                    level3_list.append({
                        'code': l3_code,
                        'total': l3_total_map_by_bank.get(b.id, {}).get(l3_code, sum(type_map.values()) if type_map else 0),
                        'types': types_list,
                        'counts_by_type': counts_by_type
                    })
                level3_totals = {
                    'total': l3_total_sum,
                    'counts_by_type': l3_total_counts_by_type
                }

                banks_stats.append({
                    'bank': {
                        'id': b.id,
                        'name': b.题库名称,
                        'total': total_map.get(b.id, 0)
                    },
                    'recognitions': recognitions,
                    'recognition_totals': recognition_totals
                })
                banks_level3_stats.append({
                    'bank': {
                        'id': b.id,
                        'name': b.题库名称,
                        'total': total_map.get(b.id, 0)
                    },
                    'level3': level3_list,
                    'level3_totals': level3_totals
                })

        return render_template_string(
            knowledge_stats_template,
            banks_stats=banks_stats,
            banks_level3_stats=banks_level3_stats,
            type_headers=type_headers,
            search_query=search_query
        )
    except Exception as e:
        flash(f"加载知识点统计页面失败：{e}", "error")
        return render_template_string(
            knowledge_stats_template,
            banks_stats=[],
            banks_level3_stats=[],
            type_headers=[],
            search_query=""
        )
    finally:
        close_db(db)

@app.route('/knowledge-stats/export', methods=['GET'])
def export_knowledge_stats():
    """导出认定点或3级代码统计为Excel（函数级注释）
    - 参数：view=recognition 或 level3，q 搜索题库名称过滤
    - 输出：Excel文件，表头包含题库名称、代码（认定点或3级）、总题量及各题型列；含每个题库的合计行
    - 样式：复用 excel_exporter.apply_excel_template_style，保持中文表头与列宽风格
    """
    from excel_exporter import apply_excel_template_style  # 局部导入，复用现有样式
    db = get_db()
    try:
        # 读取参数
        raw_q = request.args.get('q', '')
        search_query = sanitize_input(raw_q)
        view = request.args.get('view', 'recognition')
        if view not in ('recognition', 'level3'):
            view = 'recognition'

        # 题库过滤
        banks_query = db.query(QuestionBank)
        if search_query:
            banks_query = banks_query.filter(QuestionBank.题库名称.like(f"%{search_query}%"))
        banks_list = banks_query.order_by(QuestionBank.题库名称).all()

        # 若无题库，返回空文件以便用户知晓
        if not banks_list:
            import pandas as pd
            df = pd.DataFrame([{'提示': '暂无题库 / No banks'}])
            root_dir = os.path.dirname(__file__)
            exports_dir = os.path.join(root_dir, 'exports')
            os.makedirs(exports_dir, exist_ok=True)
            timestamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
            outfile = os.path.join(exports_dir, f'knowledge_stats_{view}_{timestamp}.xlsx')
            apply_excel_template_style(df, outfile, sheet_name='提示')
            return send_file(outfile, as_attachment=True, download_name=f'知识点统计_{view}_{timestamp}.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

        # 读取原始数据（与页面统计一致）
        raw_rows = (
            db.query(
                Question.question_bank_id,
                Question.assessment_code,
                Question.question_type_code,
                Question.id
            )
            .filter(Question.question_bank_id.in_([b.id for b in banks_list]))
            .all()
        )

        # 规范化函数（与页面一致）
        def normalize_recognition_code(val, qid=None):
            """认定点代码清洗与兜底"""
            def parse_recognition_from_id(id_str):
                try:
                    parts = str(id_str).strip().split('-')
                    if len(parts) == 6:
                        return '-'.join(parts[1:5])
                    if len(parts) == 9:
                        return '-'.join(parts[4:8])
                except Exception:
                    pass
                return None
            if val is None:
                if qid:
                    rp = parse_recognition_from_id(qid)
                    if rp:
                        return rp
                return '其他'
            s = str(val)
            s = re.sub(r"[\u200B-\u200D\uFEFF\u00A0]", "", s)
            s = re.sub(r"[\u3000\t\r\n ]+", "", s)
            s = s.strip()
            if s:
                return s
            if qid:
                rp = parse_recognition_from_id(qid)
                if rp:
                    return rp
            return '其他'

        def normalize_type_code(val):
            """题型代码取字母前缀（如 'B（单选题）' -> 'B'）"""
            if val is None:
                return 'UN'
            s = str(val).strip()
            s = s.split('（')[0]
            s = s.split('(')[0]
            s = s.strip()
            return s or 'UN'

        def extract_level3(code):
            """提取3级代码，认定点前三段字母，不足则返回'其他'"""
            if not code or str(code).strip() == '其他':
                return '其他'
            try:
                parts = str(code).strip().split('-')
                if len(parts) >= 3:
                    return '-'.join(parts[:3])
            except Exception:
                pass
            return '其他'

        # 聚合：银行->认定点->类型计数
        by_bank_rp_types = {}
        for bid, rp_raw, qt, qid in raw_rows:
            rp = normalize_recognition_code(rp_raw, qid)
            bank_map = by_bank_rp_types.setdefault(bid, {})
            type_map = bank_map.setdefault(rp, {})
            clean_qt = normalize_type_code(qt)
            type_map[clean_qt] = type_map.get(clean_qt, 0) + 1

        # 聚合：银行->3级代码->类型计数
        by_bank_l3_types = {}
        for bid, rp_map in by_bank_rp_types.items():
            l3_bank_map = by_bank_l3_types.setdefault(bid, {})
            for rp_code, type_counts in rp_map.items():
                l3_code = extract_level3(rp_code)
                l3_type_map = l3_bank_map.setdefault(l3_code, {})
                for qt, cnt in type_counts.items():
                    l3_type_map[qt] = l3_type_map.get(qt, 0) + cnt

        # 列头：统一题型代码集合
        def type_label(code):
            """题型代码转展示标签，如 'B' -> 'B（单选题）'"""
            names = {
                'B': '单选题',
                'G': '多选题',
                'C': '判断题',
                'T': '填空题',
                'D': '简答题',
                'U': '计算题',
                'W': '论述题',
                'E': '案例分析',
                'F': '综合题',
                'H': '案例分析题'
            }
            n = names.get(str(code), '未知题型')
            return f"{code}（{n}）"

        all_type_codes = set()
        for _, rp_map in by_bank_rp_types.items():
            for _, type_counts in rp_map.items():
                for qt in type_counts.keys():
                    if qt:
                        all_type_codes.add(str(qt))
        for _, l3_map in by_bank_l3_types.items():
            for _, type_counts in l3_map.items():
                for qt in type_counts.keys():
                    if qt:
                        all_type_codes.add(str(qt))
        type_headers = [{'code': c, 'label': type_label(c)} for c in sorted(all_type_codes)]

        # 组装导出数据
        import pandas as pd
        rows = []
        if view == 'recognition':
            # 表头：题库名称、认定点代码、总题量 + 各题型列
            for b in banks_list:
                rp_types = by_bank_rp_types.get(b.id, {})
                # 合计行
                total_by_type = {th['code']: 0 for th in type_headers}
                for _, tmap in rp_types.items():
                    for th in type_headers:
                        total_by_type[th['code']] += int(tmap.get(th['code'], 0) or 0)
                total_sum = sum(total_by_type.values())
                row_total = {
                    '题库名称 / Bank': b.题库名称,
                    '认定点代码 / Recognition Code': '合计 / Total',
                    '总题量 / Total': total_sum
                }
                for th in type_headers:
                    row_total[th['label']] = total_by_type.get(th['code'], 0)
                rows.append(row_total)
                # 各认定点行
                for rp_code in sorted(rp_types.keys(), key=lambda x: (x is None, x)):
                    tmap = rp_types.get(rp_code, {})
                    row = {
                        '题库名称 / Bank': b.题库名称,
                        '认定点代码 / Recognition Code': rp_code or '其他',
                        '总题量 / Total': sum(tmap.values()) if tmap else 0
                    }
                    for th in type_headers:
                        row[th['label']] = tmap.get(th['code'], 0)
                    rows.append(row)
            sheet_name = '认定点统计'
        else:
            for b in banks_list:
                l3_types = by_bank_l3_types.get(b.id, {})
                total_by_type = {th['code']: 0 for th in type_headers}
                for _, tmap in l3_types.items():
                    for th in type_headers:
                        total_by_type[th['code']] += int(tmap.get(th['code'], 0) or 0)
                total_sum = sum(total_by_type.values())
                row_total = {
                    '题库名称 / Bank': b.题库名称,
                    '3级代码 / Level 3 Code': '合计 / Total',
                    '总题量 / Total': total_sum
                }
                for th in type_headers:
                    row_total[th['label']] = total_by_type.get(th['code'], 0)
                rows.append(row_total)
                for l3_code in sorted(l3_types.keys(), key=lambda x: (x is None, x)):
                    tmap = l3_types.get(l3_code, {})
                    row = {
                        '题库名称 / Bank': b.题库名称,
                        '3级代码 / Level 3 Code': l3_code or '其他',
                        '总题量 / Total': sum(tmap.values()) if tmap else 0
                    }
                    for th in type_headers:
                        row[th['label']] = tmap.get(th['code'], 0)
                    rows.append(row)
            sheet_name = '3级代码统计'

        df = pd.DataFrame(rows)
        # 保存到项目根下 exports 目录
        root_dir = os.path.dirname(__file__)
        exports_dir = os.path.join(root_dir, 'exports')
        os.makedirs(exports_dir, exist_ok=True)
        timestamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
        outfile = os.path.join(exports_dir, f'knowledge_stats_{view}_{timestamp}.xlsx')
        apply_excel_template_style(df, outfile, sheet_name=sheet_name)

        return send_file(
            outfile,
            as_attachment=True,
            download_name=f'知识点统计_{("认定点" if view=="recognition" else "3级代码")}_{timestamp}.xlsx',
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
    except Exception as e:
        flash(f"导出失败：{e}", "error")
        return redirect(url_for('knowledge_stats'))
    finally:
        close_db(db)

@app.route('/import-json', methods=['GET'])
def handle_import_json():
    """处理从JSON文件导入样例题库的请求"""
    db = get_db()
    json_file_path = os.path.join(os.path.dirname(__file__), 'questions_sample.json')
    
    if not os.path.exists(json_file_path):
        flash(f"错误：样例题库文件 'questions_sample.json' 不存在。", 'error')
        return redirect(url_for('index'))
    
    try:
        success_count, fail_count = import_questions_from_json(json_file_path, db)
        if success_count > 0:
            flash(f"成功导入 {success_count} 道新的样例题目！", 'success')
        else:
            flash("没有新的样例题目需要导入，或所有题目ID已存在。", 'warning')
        if fail_count > 0:
            flash(f"有 {fail_count} 道题目导入失败，请检查服务器日志。", 'error')

    except Exception as e:
        flash(f"导入过程中发生未知错误: {e}", 'error')
    finally:
        close_db(db)
        
    return redirect(url_for('index'))

@app.route('/import-sample', methods=['GET'])
def handle_import_sample():
    """重定向到导入Excel页面，因为功能已整合"""
    return redirect(url_for('handle_import_excel'))


@app.route('/import-excel', methods=['GET', 'POST'])
def handle_import_excel():
    """处理Excel导入"""
    if request.method == 'POST':
        if 'file' not in request.files:
            flash('没有文件部分', 'error')
            return redirect(request.url)
        file = request.files['file']
        if not file or not file.filename:
            flash('未选择文件', 'warning')
            return redirect(request.url)
        
        if allowed_file(file.filename):
            filename = secure_filename(file.filename)
            filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
            
            # 获取覆盖选项
            overwrite_duplicates = request.form.get('overwrite_duplicates') == '1'
            
            db_session = get_db()
            try:
                file.save(filepath)
                # 现在这个函数会直接处理数据库提交
                success, message, count, errors = import_questions_from_excel(filepath, db_session, overwrite_duplicates=overwrite_duplicates)
                
                # 将导入器返回的message纳入提示，便于诊断
                if message:
                    flash(message, 'info')
                
                if errors:
                    # 生成错误报告文件
                    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
                    base_filename = os.path.splitext(filename)[0]
                    error_filename = f"error_report_{base_filename}_{timestamp}.txt"
                    error_dir = os.path.join(os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else r"d:\\68-PHRL_question_bank", 'error_reports')
                    os.makedirs(error_dir, exist_ok=True)
                    error_filepath = os.path.join(error_dir, error_filename)
                    
                    # 创建详细的错误报告内容
                    error_content = f"""Excel导入错误报告
===========================================
文件名: {filename}
导入时间: {datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
总行数: {len(errors) + count}
成功导入: {count} 条
失败条目: {len(errors)} 条

错误详情:
===========================================
"""
                    for i, error in enumerate(errors, 1):
                        error_content += f"{i}. {error}\n"
                    
                    # 保存错误报告文件
                    try:
                        with open(error_filepath, 'w', encoding='utf-8') as f:
                            f.write(error_content)
                        
                        # 生成下载链接
                        download_link = f'<a href="/download_error_report/{error_filename}" target="_blank">点击查看报告</a>'
                        
                        # 在页面同时显示前5条错误摘要，便于快速定位
                        preview_errors = '<br>'.join(errors[:5]) if errors else ''
                        if count > 0:
                            flash(f'成功导入 {count} 条题目，但有 {len(errors)} 条数据出错。{download_link}<br>部分错误：<br>{preview_errors}', 'warning')
                        else:
                            flash(f'导入失败，所有条目均有问题。{download_link}<br>部分错误：<br>{preview_errors}', 'error')
                    except Exception as e:
                        # 如果无法创建错误报告文件，回退到原来的方式
                        error_report = "\n".join(errors)
                        if count > 0:
                            flash(f'成功导入 {count} 条题目，但有部分数据出错。错误详情：{error_report[:200]}...', 'warning')
                        else:
                            flash(f'导入失败，所有条目均有问题。错误详情：{error_report[:200]}...', 'error')

                elif count > 0:
                    flash(f'成功导入 {count} 条题目！', 'success')
                else:
                    flash('未在文件中找到可导入的新题目。', 'info')
                
            except Exception as e:
                # 现在的导入函数会自己回滚，这里主要捕获文件保存等其他错误
                flash(f'处理文件时发生严重错误: {e}', 'error')
            finally:
                close_db(db_session)
            
            return redirect(url_for('index'))

    return render_template_string(import_form_template)

@app.route('/download-template', methods=['GET'])
def download_template():
    """下载题库模板"""
    try:
        # 检查模板文件是否存在
        template_path = os.path.join(os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else r"d:\\68-PHRL_question_bank", 'templates', '题库模板.xlsx')
        
        if not os.path.exists(template_path):
            # 如果模板文件不存在，则生成一个
            from create_template import create_question_bank_template
            template_path = create_question_bank_template()
        
        # 返回文件
        return send_file(
            template_path,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name='题库模板.xlsx'
        )
        
    except Exception as e:
        flash(f'下载模板文件失败: {e}', 'error')
        return redirect(url_for('index'))

@app.route('/download_error_report/<filename>')
def download_error_report(filename):
    """下载错误报告"""
    if not filename:
        flash("无效的文件名。", "error")
        return redirect(url_for('index'))
    try:
        # 安全地构建文件路径
        safe_filename = secure_filename(filename)
        # 错误报告存储在error_reports目录
        error_reports_dir = os.path.join(os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else r"d:\\68-PHRL_question_bank", 'error_reports')
        return send_from_directory(error_reports_dir, safe_filename, as_attachment=True)
    except FileNotFoundError:
        flash("错误报告文件未找到。", "error")
        return redirect(url_for('index'))
    except Exception as e:
        flash(f"下载错误报告失败: {e}", "error")
        return redirect(url_for('index'))

# 组卷功能路由
@app.route('/papers')
def papers():
    """试卷列表页面"""
    db_session = None
    papers_list = []
    
    try:
        db_session = get_db()
        papers_list = db_session.query(Paper).order_by(Paper.name).all()
    except Exception as e:
        flash(f"获取试卷列表失败: {e}", "error")
    finally:
        close_db(db_session)
    
    return render_template_string(papers_template, papers=papers_list)



@app.route('/paper/<paper_id>')
def view_paper(paper_id):
    """查看试卷详情"""
    db_session = None
    paper = None
    paper_questions = []
    stats = {}
    status_info = {}
    
    try:
        db_session = get_db()
        paper = db_session.query(Paper).filter(Paper.id == paper_id).first()
        
        if not paper:
            flash("试卷不存在", "error")
            return redirect(url_for('papers'))
        
        # 获取试卷题目
        paper_questions = db_session.query(PaperQuestion).filter(
            PaperQuestion.paper_id == paper_id
        ).order_by(PaperQuestion.question_order).all()
        
        # 获取统计信息
        generator = PaperGenerator(db_session)
        stats = generator.get_paper_statistics(paper_id)
        
        # 获取状态信息
        status_service = PaperStatusService(db_session)
        status_info = status_service.get_paper_status_info(paper_id)
        
    except Exception as e:
        flash(f"获取试卷详情失败: {e}", "error")
    finally:
        close_db(db_session)
    
    return render_template_string(
        view_paper_template, 
        paper=paper, 
        paper_questions=paper_questions,
        stats=stats,
        status_info=status_info
    )

@app.route('/paper/<paper_id>/level3_code_stats')
def paper_level3_code_stats(paper_id):
    """显示试卷的三级代码统计信息

    说明：
    - 优先从最新上传的组卷规则Excel读取知识点分布；
    - 取消对旧版 RLZY 模板的硬编码，优先选择 `uploads/Paper-Compilation-Template_SPCT-4-LL.xlsx`；
    - 在日志中打印选用规则文件的绝对路径与修改时间，方便定位来源。
    """
    db_session = None
    paper = None
    level3_stats = {}
    
    try:
        db_session = get_db()
        paper = db_session.query(Paper).filter(Paper.id == paper_id).first()
        
        if not paper:
            flash("试卷不存在", "error")
            return redirect(url_for('papers'))
        
        # 获取三级代码统计信息
        generator = PaperGenerator(db_session)
        level3_result = generator.get_level3_code_statistics(paper_id)
        level3_stats = level3_result.get("stats", {})  # 兼容旧格式
        
    except Exception as e:
        flash(f"获取三级代码统计失败: {e}", "error")
    finally:
        close_db(db_session)
    
    # 优先从规则JSON读取知识点分布（PaperGenerator已在生成后写入）
    knowledge_distribution = {}
    source_info = {"source": "", "path": ""}
    try:
        # 如果用户已上传指定Excel（SPCT-4-LL），强制优先使用Excel，跳过JSON
        preferred_excel = get_latest_template_path()
        if not os.path.exists(preferred_excel):
            # 先尝试绝对路径，再尝试应用配置路径，避免冻结EXE或工作目录差异
            rules_dir_abs = r"d:\\68-PHRL_question_bank\\uploads\\paper_rules"
            candidate_paths = [
                os.path.join(rules_dir_abs, f"{paper.id}.json"),
                os.path.join(app.config.get('UPLOAD_FOLDER', 'uploads'), 'paper_rules', f"{paper.id}.json")
            ]
            for rules_path in candidate_paths:
                log_level3(f"尝试读取规则JSON: {rules_path}")
                if os.path.exists(rules_path):
                    with open(rules_path, 'r', encoding='utf-8') as f:
                        payload = json.load(f)
                    eff = payload.get('effective_knowledge_distribution', {})
                    for k, v in eff.items():
                        try:
                            knowledge_distribution[str(k).strip()] = float(v)
                        except Exception:
                            continue
                    source_info["source"] = "JSON"
                    source_info["path"] = rules_path
                    try:
                        total_weight = sum(float(v) for v in knowledge_distribution.values())
                    except Exception:
                        total_weight = None
                    log_level3(f"规则JSON加载成功，共 {len(knowledge_distribution)} 条三级代码要求 | 总比重: {total_weight}")
                    try:
                        preview_items = list(knowledge_distribution.items())[:20]
                        log_level3(f"JSON分布预览: {preview_items}")
                    except Exception:
                        pass
                    break
        else:
            log_level3(f"检测到上传Excel，优先使用Excel: {preferred_excel}")
        if not knowledge_distribution:
            log_level3("规则JSON未命中或被跳过，将回退到Excel读取")
    except Exception as e:
        log_level3(f"读取规则JSON失败: {e}")
    
    # 若JSON未命中，则回退从Excel读取知识点分布配置
    if not knowledge_distribution:
        try:
            import pandas as pd
            import glob
            template_file = 'templates/题库模板.xlsx'
            if os.path.exists(template_file):
                latest_file = template_file
            else:
                rule_files = [f for f in glob.glob('uploads/*.xlsx') + glob.glob('templates/*.xlsx') if not os.path.basename(f).startswith('~$')]
                latest_file = max(rule_files, key=os.path.getctime) if rule_files else None
            
            # 优先使用用户上传的指定文件（若存在），否则回退最新文件
            preferred = get_latest_template_path()
            if os.path.exists(preferred):
                latest_file = preferred
                try:
                    log_level3(f"选用指定规则文件: {latest_file}")
                    log_level3(f"规则文件绝对路径: {os.path.abspath(latest_file)} | mtime: {os.path.getmtime(latest_file)}")
                    # 记录来源信息（用于页面展示）
                    source_info["source"] = "Excel"
                    source_info["path"] = os.path.abspath(latest_file)
                except Exception as _e_time:
                    log_level3(f"规则文件时间读取失败: {latest_file} | err: {_e_time}")
            if latest_file:
                try:
                    if '题库模板.xlsx' in latest_file:
                        df2 = pd.read_excel(latest_file, sheet_name='题库', dtype=str, engine='openpyxl')
                        if '认定点代码' in df2.columns:
                            unique_codes = df2['认定点代码'].dropna().unique()
                            for code in unique_codes:
                                if code and str(code).strip():
                                    knowledge_distribution[str(code).strip()] = float(100.0 / max(len(unique_codes), 1))
                            print(f"[Level3Stats] 模板文件均分分布，代码数: {len(unique_codes)}")
                    else:
                        # 记录规则文件的绝对路径与修改时间
                        try:
                            log_level3(f"规则文件绝对路径: {os.path.abspath(latest_file)} | mtime: {os.path.getmtime(latest_file)}")
                        except Exception as _e_time2:
                            log_level3(f"规则文件时间读取失败: {latest_file} | err: {_e_time2}")
                        # 读取Sheet2（知识点分布），兼容中英双行表头（按\n截断保留中文）
                        try:
                            df2 = pd.read_excel(latest_file, sheet_name='知识点分布', dtype=str, engine='openpyxl')
                            chosen_sheet = '知识点分布'
                        except Exception:
                            xls = pd.ExcelFile(latest_file, engine='openpyxl')
                            chosen_sheet = None
                            for cand in ['Sheet2', 'sheet2', 'SHEET2']:
                                if cand in xls.sheet_names:
                                    chosen_sheet = cand
                                    break
                            if not chosen_sheet:
                                chosen_sheet = xls.sheet_names[1] if len(xls.sheet_names) >= 2 else xls.sheet_names[0]
                            df2 = pd.read_excel(xls, sheet_name=chosen_sheet, dtype=str)
                        log_level3(f"选用规则Sheet: {chosen_sheet} | 文件: {latest_file}")
                        # 页面展示来源信息（Excel）
                        try:
                            source_info["source"] = "Excel"
                            source_info["path"] = os.path.abspath(latest_file)
                        except Exception:
                            pass
                        df2.columns = [col.split('\n')[0].strip().replace(' ', '').replace('　', '') if isinstance(col, str) and '\n' in col else str(col).strip().replace(' ', '').replace('　', '') for col in df2.columns]
                        header_map = {
                            '1级代码': ['1级代码', '一级代码', '1级代码Level1Code', 'Level1Code', '1级 代码'],
                            '1级比重(%)': ['1级比重(%)', '一级比重(%)', 'Level1Proportion(%)', '1级比重%', '一级比重%'],
                            '2级代码': ['2级代码', '二级代码', '2级代码Level2Code', 'Level2Code', '2级 代码'],
                            '2级比重(%)': ['2级比重(%)', '二级比重(%)', 'Level2Proportion(%)', '2级比重%', '二级比重%'],
                            '3级代码': ['3级代码', '三级代码', '3级代码Level3Code', 'Level3Code', '3级 代码'],
                            '3级比重(%)': ['3级比重(%)', '三级比重(%)', 'Level3Proportion(%)', '3级比重%', '三级比重%'],
                        }
                        new_columns = {}
                        for std_col, aliases in header_map.items():
                            for col in df2.columns:
                                if col in aliases:
                                    new_columns[col] = std_col
                        df2 = df2.rename(columns=new_columns)
                        log_level3(f"规范列头: {list(df2.columns)}")

                        # 本地辅助：解析百分比字符串为浮点
                        def _parse_ratio(val):
                            """将Excel中的比重值解析为浮点数，支持 '50', '50%', ' 50 % ' 等格式"""
                            try:
                                if val is None:
                                    return None
                                if isinstance(val, str):
                                    s = val.strip().replace('％', '%')
                                    if s.endswith('%'):
                                        s = s[:-1]
                                    s = s.replace(' ', '')
                                    return float(s) if s != '' and s.lower() not in ['nan', 'none'] else None
                                # pandas可能返回numpy类型，这里统一处理NaN
                                import math
                                return float(val) if not (isinstance(val, float) and math.isnan(val)) else None
                            except Exception:
                                return None

                        # 将Excel中的3级代码需求直接解析为分布，继承上下文的1/2级代码以组装不完整项
                        # 说明：新版模板为中文单表头，3级代码通常为完整形式，例如“A-B-C”。为兼容少数不给完整路径的情况，
                        # 我们在遍历时继承最近一次出现的“1级代码/2级代码”，用于拼接成完整三级代码。
                        raw_distribution = {}
                        raw_order = []  # 保留出现顺序用于展示
                        rows_count = 0
                        current_l1 = None
                        current_l2 = None
                        if not df2.empty:
                            for idx, row in df2.iterrows():
                                if row.isnull().all():
                                    continue
                                rows_count += 1
                                try:
                                    l1 = str(row.get('1级代码', '')).strip()
                                    l2 = str(row.get('2级代码', '')).strip()
                                    l3 = str(row.get('3级代码', '')).strip()
                                    l3w = _parse_ratio(row.get('3级比重(%)', None))

                                    # 维护上下文：遇到非空值则更新当前L1/L2
                                    if l1 and l1.lower() != 'nan':
                                        current_l1 = l1
                                    if l2 and l2.lower() != 'nan':
                                        current_l2 = l2

                                    # 优先使用完整3级代码，其次用上下文组装
                                    full_l3 = None
                                    if l3:
                                        parts = l3.split('-')
                                        if len(parts) == 3:
                                            full_l3 = l3
                                        else:
                                            if current_l1 and current_l2:
                                                if '-' in current_l2:
                                                    p = current_l2.split('-')
                                                    c1 = p[0] if len(p) >= 1 else current_l1
                                                    c2 = p[1] if len(p) >= 2 else current_l2
                                                    full_l3 = f"{c1}-{c2}-{l3}"
                                                else:
                                                    full_l3 = f"{current_l1}-{current_l2}-{l3}"
                                    log_level3(f"Sheet2行{idx+1}: L1={l1 or current_l1}, L2={l2 or current_l2}, L3={l3}, L3W={l3w} -> FULL={full_l3}")

                                    # 仅在比重有效时记录
                                    if full_l3 and l3w is not None and l3w > 0:
                                        raw_distribution[full_l3] = raw_distribution.get(full_l3, 0.0) + l3w
                                        if full_l3 not in raw_order:
                                            raw_order.append(full_l3)
                                except Exception as e_row:
                                    print(f"[Level3Stats] 解析Sheet2行失败: {e_row}")
                                    continue
                        log_level3(f"Excel规则加载: {latest_file} | 行数: {rows_count} | 原始分布条目: {len(raw_distribution)}")
                        try:
                            log_level3(f"原始分布条目列表: {[(k, raw_distribution[k]) for k in raw_order]}")
                        except Exception:
                            pass

                        # 直接采用Sheet2定义的顺序与比重，不做通配符加权展开
                        if raw_order:
                            knowledge_distribution = {code: raw_distribution[code] for code in raw_order}
                            source_info["source"] = "Excel"
                            source_info["path"] = latest_file
                            total_ratio = sum(knowledge_distribution.values())
                            log_level3(f"Excel分布构建完成: {len(knowledge_distribution)} | 总比重: {total_ratio}")
                except Exception as e:
                    print(f"读取组卷规则文件失败: {e}")
        except Exception as e:
            print(f"查找组卷规则文件失败: {e}")
    
    # 构建展示代码列表：若有规则则严格按规则顺序展示，否则仅展示试卷实际出现的代码
    stats_table = []
    total_questions = sum(level3_stats.values()) if level3_stats else 1
    if knowledge_distribution:
        codes_to_display = list(knowledge_distribution.keys())  # 保持Excel或JSON中的原始顺序
        log_level3(f"展示代码来自规则，共 {len(codes_to_display)} 项 | 来源: {source_info}")
    else:
        codes_to_display = sorted(level3_stats.keys())
        print(f"[Level3Stats] 无规则，展示实际代码，共 {len(codes_to_display)} 项")
    
    for full_l3_code in codes_to_display:
        l3_actual_count = level3_stats.get(full_l3_code, 0)
        # 修复：比重应该基于整数计算，确保无小数
        l3_actual_proportion = round((l3_actual_count / total_questions) * 100) if total_questions > 0 else 0
        l3_required_proportion = float(knowledge_distribution.get(full_l3_code, 0)) if full_l3_code in knowledge_distribution else 0
        
        stats_table.append({
            "code": full_l3_code,
            "actual_proportion": l3_actual_proportion,
            "required_proportion": l3_required_proportion,
            "has_requirement": l3_required_proportion > 0
        })
    
    return render_template_string(
        """
        <!DOCTYPE html>
        <html lang="zh-CN">
        <head>
            <meta charset="UTF-8">
            <meta name="viewport" content="width=device-width, initial-scale=1.0">
            <title>三级代码统计 - {{ paper.name }} - 题库管理系统</title>
            <style>
                body {
                    font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
                    margin: 0;
                    padding: 20px;
                    background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
                    min-height: 100vh;
                }
                .container {
                    max-width: 1200px;
                    margin: 0 auto;
                    background: white;
                    border-radius: 15px;
                    box-shadow: 0 10px 30px rgba(0,0,0,0.2);
                    overflow: hidden;
                    padding: 30px;
                }
                .header {
                    background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
                    color: white;
                    padding: 30px;
                    text-align: center;
                    margin: -30px -30px 30px -30px;
                }
                .header h1 {
                    margin: 0;
                    font-size: 2.5em;
                    font-weight: 300;
                }
                .nav {
                    background: #f8f9fa;
                    padding: 15px 30px;
                    border-bottom: 1px solid #e9ecef;
                    margin: -30px -30px 30px -30px;
                }
                .nav a {
                    color: #495057;
                    text-decoration: none;
                    margin-right: 20px;
                    padding: 8px 16px;
                    border-radius: 20px;
                    transition: all 0.3s ease;
                }
                .nav a:hover {
                    background: #007bff;
                    color: white;
                }
                .card {
                    border: 1px solid #e9ecef;
                    border-radius: 10px;
                    margin-bottom: 20px;
                }
                .card-header {
                    background: #f8f9fa;
                    padding: 15px 20px;
                    border-bottom: 1px solid #e9ecef;
                    display: flex;
                    justify-content: space-between;
                    align-items: center;
                }
                .card-body {
                    padding: 20px;
                }
                .btn {
                    padding: 8px 16px;
                    border: none;
                    border-radius: 20px;
                    cursor: pointer;
                    text-decoration: none;
                    display: inline-block;
                    transition: all 0.3s ease;
                }
                .btn-primary {
                    background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
                    color: white;
                }
                .btn-outline-secondary {
                    background: transparent;
                    border: 1px solid #6c757d;
                    color: #6c757d;
                }
                .btn-outline-secondary:hover {
                    background: #6c757d;
                    color: white;
                }
                table {
                    width: 100%;
                    border-collapse: collapse;
                    margin-top: 20px;
                }
                th, td {
                    border: 1px solid #e9ecef;
                    padding: 12px;
                    text-align: left;
                }
                th {
                    background: #f8f9fa;
                    font-weight: 600;
                }
                tr:nth-child(even) {
                    background: #f8f9fa;
                }
                tr:hover {
                    background: #e9ecef;
                }
                .requirement-row {
                    background-color: #f8f9fa;
                }
                .requirement-cell {
                    background-color: #e3f2fd;
                    font-weight: 600;
                    color: #1976d2;
                }
                .positive-diff {
                    background-color: #e8f5e8;
                    color: #2e7d32;
                    font-weight: 600;
                }
                .negative-diff {
                    background-color: #ffebee;
                    color: #c62828;
                    font-weight: 600;
                }
                .zero-diff {
                    background-color: #f3e5f5;
                    color: #7b1fa2;
                    font-weight: 600;
                }
            </style>
        </head>
        <body>
            <div class="container">
                <div class="header">
                    <h1>📊 三级代码统计</h1>
                    <p>{{ paper.name }}</p>
                </div>
                
                <div class="nav">
                    <a href="/">🏠 首页</a>
                    <a href="/papers">📋 试卷管理</a>
                    <a href="/paper/{{ paper.id }}">📝 返回试卷详情</a>
                </div>
                
                <div class="content">
                    <h2>试卷三级代码统计 - {{ paper.name }}</h2>
                    <p>此页面显示试卷中题目的三级代码分布情况，可用于与组卷模板进行比对。</p>
                    
                    <div class="alert alert-info" style="background: #e3f2fd; border: 1px solid #bbdefb; padding: 15px; border-radius: 8px; margin-bottom: 20px;">
                        <h4 style="margin: 0 0 10px 0; color: #1976d2;">📊 颜色说明</h4>
                        <ul style="margin: 0; padding-left: 20px;">
                            <li><span style="background: #e3f2fd; color: #1976d2; padding: 2px 6px; border-radius: 3px; font-weight: 600;">蓝色背景</span>：组题需求的三级代码值</li>
                            <li><span style="background: #e8f5e8; color: #2e7d32; padding: 2px 6px; border-radius: 3px; font-weight: 600;">绿色</span>：实际比重高于需求比重</li>
                            <li><span style="background: #ffebee; color: #c62828; padding: 2px 6px; border-radius: 3px; font-weight: 600;">红色</span>：实际比重低于需求比重</li>
                            <li><span style="background: #f3e5f5; color: #7b1fa2; padding: 2px 6px; border-radius: 3px; font-weight: 600;">紫色</span>：实际比重等于需求比重</li>
                        </ul>
                    </div>
                    
                    <div class="card">
                        <div class="card-header">
                            <h3 style="margin: 0;">三级代码分布</h3>
                            <a href="/paper/{{ paper.id }}" class="btn btn-outline-secondary">返回试卷详情</a>
                        </div>
                        <div class="card-body">
                            <div class="table-responsive">
                                <table>
                                    <thead>
                                        <tr>
                                            <th>3级代码<br>Level 3 Code</th>
                                            <th>实际比重(%)<br>Actual Proportion (%)</th>
                                            <th>组题需求(%)<br>Required Proportion (%)</th>
                                            <th>差异<br>Difference</th>
                                        </tr>
                                    </thead>
                                    <tbody>
                                        {% for item in stats_table %}
                                        <tr {% if item.has_requirement %}class="requirement-row"{% endif %}>
                                            <td>{{ item.code }}</td>
                                            <td>{{ item.actual_proportion }}</td>
                                            <td {% if item.has_requirement %}class="requirement-cell"{% endif %}>
                                                {% if item.required_proportion > 0 %}
                                                    {{ item.required_proportion }}
                                                {% else %}
                                                    0
                                                {% endif %}
                                            </td>
                                            <td class="{% if item.required_proportion > 0 %}{% if item.actual_proportion > item.required_proportion %}positive-diff{% elif item.actual_proportion < item.required_proportion %}negative-diff{% else %}zero-diff{% endif %}{% endif %}">
                                                {% if item.required_proportion > 0 %}
                                                    {{ "%.1f"|format(item.actual_proportion - item.required_proportion) }}
                                                {% else %}
                                                    -
                                                {% endif %}
                                            </td>
                                        </tr>
                                        {% endfor %}
                                    </tbody>
                                </table>
                            </div>
                        </div>
                    </div>
                </div>
            </div>
        </body>
        </html>
        """, 
        paper=paper,
        stats_table=stats_table
    )

@app.route('/paper/<paper_id>/export', methods=['GET', 'POST'])
def export_paper(paper_id):
    """导出试卷为 Word 文档"""
    db_session = None
    try:
        db_session = get_db()
        generator = PaperGenerator(db_session)
        
        docx_buffer = generator.export_paper_to_docx(paper_id)
        
        paper = db_session.query(Paper).filter(Paper.id == paper_id).first()
        
        # 确保即使paper_name为空，也能提供一个安全的文件名
        if paper is not None and paper.name is not None:
            paper_name = str(paper.name)
        else:
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            paper_name = f"无标题试卷_{timestamp}"

        safe_paper_name = secure_filename(paper_name)

        return send_file(
            docx_buffer,
            as_attachment=True,
            download_name=f'{safe_paper_name}.docx',
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        )
    except Exception as e:
        flash(f"导出试卷失败: {e}", "error")
        return redirect(url_for('view_paper', paper_id=paper_id))
    finally:
        close_db(db_session)

@app.route('/paper/<paper_id>/delete', methods=['POST'])
def delete_paper(paper_id):
    """删除试卷"""
    db_session = None
    
    try:
        db_session = get_db()
        paper = db_session.query(Paper).filter(Paper.id == paper_id).first()
        
        if not paper:
            flash("试卷不存在", "error")
            return redirect(url_for('papers'))
        
        db_session.delete(paper)
        db_session.commit()
        flash(f"试卷 '{paper.name}' 删除成功", "success")
        
    except Exception as e:
        flash(f"删除试卷失败: {e}", "error")
    finally:
        close_db(db_session)
    
    return redirect(url_for('papers'))



@app.route('/upload-paper-rule', methods=['GET', 'POST'])
def upload_paper_rule():
    """
    上传试卷规则Excel并自动组卷

    功能概述/Overview:
    - 解析Sheet1题型分布与Sheet2三级代码分布；
    - 对Sheet2的分布进行整数化目标计算并在上传阶段预检容量；
    - 若发现某三级代码或题型容量不足，给出明确的双语提示；
    - 生成试卷后输出分布核对报告（Excel），比较模板目标与实际抽题数量。
    """
    import pandas as pd
    from werkzeug.utils import secure_filename
    if request.method == 'POST':
        file = request.files.get('file')
        if not file or not file.filename:
            flash('请上传Excel文件或文件无名称', 'error')
            return redirect(url_for('upload_paper_rule'))
        # 无论上传文件名为何，统一保存为 latest_template.xlsx，彻底消除硬编码风险
        try:
            safe_tmp_name = secure_filename(file.filename)
            tmp_path = os.path.join(app.config['UPLOAD_FOLDER'], safe_tmp_name)
            file.save(tmp_path)
            import shutil
            shutil.copyfile(tmp_path, LATEST_TEMPLATE)
            # 内容校验：不合规直接拒绝
            if not validate_template_content(LATEST_TEMPLATE):
                try:
                    os.remove(LATEST_TEMPLATE)
                except Exception:
                    pass
                return '模板内容校验失败：请上传包含 Sheet1/Sheet2 且列头完整的规则模板', 400
            # 写入模板信息文件，防止读错表
            try:
                info = {
                    'path': os.path.abspath(LATEST_TEMPLATE),
                    'mtime': os.path.getmtime(LATEST_TEMPLATE)
                }
                with open(TEMPLATE_INFO_FILE, 'w', encoding='utf-8') as f:
                    json.dump(info, f, ensure_ascii=False)
                logger.info(f"模板锁定: {info['path']} | 修改时间: {time.ctime(info['mtime'])}")
                log_level3(f"模板锁定: {info['path']} | mtime_ts: {info['mtime']}")
                # 同步更新进程内的 CURRENT_TEMPLATE
                global CURRENT_TEMPLATE
                CURRENT_TEMPLATE = info['path']
            except Exception as _e_info:
                logger.warning(f"记录模板信息失败: {_e_info}")
                log_level3(f"记录模板信息失败: {_e_info}")
        except Exception as _e_copy:
            log_level3(f"最新模板写入失败: {safe_tmp_name} -> {LATEST_TEMPLATE} | err: {_e_copy}")
        
        # 新增：获取多套组卷参数
        # 处理多套组卷参数：限制生成套数在1-50之间
        num_sets = int(request.form.get('num_sets', 1))
        if num_sets < 1:
            num_sets = 1
        if num_sets > 50:
            num_sets = 50
            
        # 获取试题ID重复率限制参数
        repeat_rate_limit = float(request.form.get('repeat_rate_limit', 0.09))
        if repeat_rate_limit < 0:
            repeat_rate_limit = 0
        if repeat_rate_limit > 1:
            repeat_rate_limit = 1
        
        try:
            # 解析Sheet1（题型分布）- 兼容中文名与Sheet1回退
            def _read_sheet_with_candidates(xlsx_path, candidates, header=None):
                """函数：按候选工作表名读取，避免硬编码导致Worksheet not found。

                - 参数：xlsx_path为Excel路径；candidates为候选Sheet名列表；header为表头设置。
                - 行为：依次尝试候选名读取，命中则返回DataFrame；失败则抛出清晰异常。
                """
                import pandas as _pd
                _xls = _pd.ExcelFile(xlsx_path, engine='openpyxl')
                last_err = None
                for cand in candidates:
                    try:
                        return _xls.parse(cand, header=header)
                    except Exception as e:
                        last_err = e
                        continue
                raise ValueError(f"Worksheet not found. 需包含任一工作表: {', '.join(candidates)}")

            # 使用双行表头读取，并展开为中文列名，兼容模板的中英文双语表头
            df1 = _read_sheet_with_candidates(get_latest_template_path(), ['题型分布', 'Sheet1', 'sheet1', 'SHEET1'], header=[0,1])
            # 函数级注释：展开多级表头，仅保留中文行；去除换行与空格以提高匹配鲁棒性。
            def _flatten_header(col):
                try:
                    base = col[0] if isinstance(col, (tuple, list)) else col
                except Exception:
                    base = col
                base = str(base)
                base = base.split("\n")[0]
                base = base.split('（')[0].split('(')[0]
                return base.strip().replace(" ", "").replace("　", "")
            df1.columns = [_flatten_header(c) for c in df1.columns]
            print(f"[LOG] upload-paper-rule sheet1 columns: {list(df1.columns)}")

            # 定义标准列名和可能的别名（不含空格换行，后续统一标准化再比较）
            column_aliases = {
                "题库名称": ["题库名称", "题库名称QuestionBankName", "QuestionBankName", "题库代码", "题库代码/BankCode", "BankCode"],
                "题型": ["题型", "题型QuestionTypeCode", "QuestionTypeCode", "题型代码", "题型代码/QuestionType", "题型QuestionType", "题型代码QuestionTypeCode"],
                "题量": ["题量", "题量QuestionCount", "QuestionCount", "题目数量", "题目数量/QuestionCount", "题目数量QuestionCount"],
                "分值": ["分值", "分值ScoreValue", "ScoreValue", "分数", "分数/Score", "分数Score"]
            }

            # 构建列名映射（双侧标准化后比较）
            column_mapping = {}
            for std_col, aliases in column_aliases.items():
                # 函数级注释：标准化别名集合与现有列，支持中文/英文/带说明的变体列名。
                def _norm(h):
                    h = str(h)
                    h = h.split('\n')[0]
                    h = h.split('（')[0].split('(')[0]
                    h = h.replace(' ', '').replace('　', '').strip().lower()
                    return h
                norm_aliases = {_norm(a) for a in aliases}
                for col in df1.columns:
                    if _norm(col) in norm_aliases:
                        column_mapping[col] = std_col

            # 重命名列
            if column_mapping:
                df1 = df1.rename(columns=column_mapping)

            # 检查必需的列
            # 函数级注释：Sheet1（题型分布）解析需要保障数值列可被正确解析为数字，
            # 兼容用户可能上传为字符串（含空格、中文百分号等）的情况，这里统一做清洗。
            # 同时兼容“题型”与“题型代码”两种列名。
            required_cols_s1 = {'题库名称', '题量', '分值'}
            # 若缺失“题型”但存在“题型代码”，自动补齐一列，避免报错
            if '题型' not in df1.columns and '题型代码' in df1.columns:
                # 函数级注释：此处将题型代码复制为题型，以兼容用户“模板不改”的需求
                df1['题型'] = df1['题型代码']

            # 在解析前统一清洗“题型代码”列，兼容如“B（单选题）”的格式
            def _normalize_type_code_series(series):
                """清洗题型代码列

                函数用途:
                - 将类似“B（单选题）/C（判断题）”的值统一规范为单个大写字母（如 'B'、'C'）；
                - 保留首字符并转为大写，避免因为模板长期不变而导致匹配失败；
                - 打印清洗后的列表，便于排查模板内容与解析结果是否一致。

                参数:
                - series: pandas Series，题型代码原始列

                返回:
                - 规范化后的 Series
                """
                try:
                    s = series.astype(str).str.strip().str[0].str.upper()
                    try:
                        print('[题型代码清洗] 后:', s.tolist())
                    except Exception:
                        pass
                    return s
                except Exception as e:
                    print(f"[题型代码清洗] 失败: {e}")
                    return series

            if '题型代码' in df1.columns:
                df1['题型代码'] = _normalize_type_code_series(df1['题型代码'])
            # 新增上传阶段统计日志：清洗后行数与总题量
            try:
                _row_count = len(df1)
                _total_questions_upload = df1['题量'].apply(lambda x: int(float(str(x).strip())) if str(x).strip() not in ('', 'nan', 'None') else 0).sum() if '题量' in df1.columns else None
                print('[上传] 清洗后题型分布行数:', _row_count)
                if _total_questions_upload is not None:
                    print('[上传] 总题量:', _total_questions_upload)
            except Exception as _e_upload_log:
                print('[上传] 行数/总题量日志打印失败:', _e_upload_log)
            if not required_cols_s1.issubset(df1.columns):
                missing_cols = required_cols_s1 - set(df1.columns)
                # 函数级注释：放宽为软警告，继续解析；在后续行读取时会自动跳过缺值行，尽量保障流程可用。
                flash(f'题型分布表缺少必需列（已降级为警告，尝试继续）：{", ".join(missing_cols)}', 'warning')

            paper_structure = []

            # 函数级注释：逐行读取题型分布，数值列采用稳健清洗；
            # - 题量支持形如 "30"、"30.0"、" 30 "、"30题"、"约30题" 等（提取首个数字片段）；
            # - 分值支持形如 "1"、"1.0"、" 1 "、"1分" 等（同样提取首个数字片段）；
            # - 题型统一按 "括号前代码" 规范化，避免统计时被合并成单一类型。
            def _parse_int_safe(v, default=None):
                """
                解析整数型数量（题量）。
                - 从字符串中提取首个数字（支持小数），再取整；
                - 自动去除末尾百分号与噪声字符；
                - 无法解析时返回默认值。
                """
                try:
                    s = str(v).strip().replace('％', '%')
                    if s == '' or s.lower() in ('nan', 'none'):
                        return default
                    # 优先处理百分号
                    if s.endswith('%'):
                        s = s[:-1]
                    # 提取第一个数字片段（支持小数）
                    import re as _re
                    m = _re.search(r'(-?\d+(?:\.\d+)?)', s)
                    if not m:
                        return default
                    return int(float(m.group(1)))
                except Exception:
                    return default

            def _parse_float_safe(v, default=None):
                """
                解析浮点型分值。
                - 从字符串中提取首个数字（支持小数）；
                - 自动去除末尾百分号与噪声字符；
                - 无法解析时返回默认值。
                """
                try:
                    s = str(v).strip().replace('％', '%')
                    if s == '' or s.lower() in ('nan', 'none'):
                        return default
                    if s.endswith('%'):
                        s = s[:-1]
                    import re as _re
                    m = _re.search(r'(-?\d+(?:\.\d+)?)', s)
                    if not m:
                        return default
                    return float(m.group(1))
                except Exception:
                    return default

            # 选择题型列：优先“题型”，否则回退“题型代码”（已在上方进行过清洗）
            qtype_col = '题型' if '题型' in df1.columns else ('题型代码' if '题型代码' in df1.columns else None)
            if qtype_col is None:
                flash('Sheet1缺少“题型/题型代码”列，无法解析题型分布。', 'error')
                raise ValueError('题型分布表缺少题型列（题型/题型代码）')

            # 函数级注释：常见模板只在首行填写题库名称，后续为空；此处进行前向填充，避免因空值而跳过有效行。
            try:
                if '题库名称' in df1.columns:
                    _bn = df1['题库名称'].astype(str).str.strip()
                    # 将空字符串归为缺失以便前向填充
                    _bn = _bn.mask(_bn == '', pd.NA).ffill()
                    df1['题库名称'] = _bn
            except Exception as _e_ffill:
                print('[Sheet1] 题库名称前向填充失败:', _e_ffill)

            for idx, row in df1.iterrows():
                qtype_raw = row.get(qtype_col)
                qcount_raw = row.get('题量')
                qscore_raw = row.get('分值')
                bank_raw = row.get('题库名称')
                # 当分值缺失时，默认按 1.0 处理，避免总分显示异常
                if pd.isna(qscore_raw):
                    qscore_raw = 1.0
                if pd.isna(qtype_raw) or pd.isna(qcount_raw) or pd.isna(bank_raw):
                    continue
                qtype = str(qtype_raw).split('（')[0].strip()
                count_val = _parse_int_safe(qcount_raw)
                score_val = _parse_float_safe(qscore_raw)
                if score_val is None:
                    score_val = 1.0
                if count_val is None:
                    # 跳过无法解析的行并打印日志，便于定位模板问题
                    try:
                        print(f"[Sheet1] 跳过无法解析的行(idx={idx}): 题型列={qtype_col}, 题型={qtype_raw}, 题量={qcount_raw}, 分值={qscore_raw}, 题库名称={bank_raw}")
                    except Exception:
                        pass
                    continue
                paper_structure.append({
                    'question_bank_name': str(bank_raw).strip(),
                    'question_type': qtype,
                    'count': count_val,
                    'score_per_question': score_val
                })

            try:
                total_cnt = sum(item['count'] for item in paper_structure)
                type_set = sorted({item['question_type'] for item in paper_structure})
                print(f"[Sheet1] 解析完成: 行数={len(df1)}, 有效记录={len(paper_structure)}, 总题量={total_cnt}, 题型集合={type_set}")
            except Exception:
                pass

            # 解析Sheet2（知识点分布）- 兼容中文名与Sheet2回退
            # 使用双行表头读取，并展开为中文列名，兼容模板的中英文双语表头
            df2 = _read_sheet_with_candidates(get_latest_template_path(), ['知识点分布', 'Sheet2', 'sheet2', 'SHEET2'], header=[0,1])
            # 函数级注释：展开多级表头，仅保留中文行；去除换行与空格，以提升别名映射成功率。
            df2.columns = [_flatten_header(c) for c in df2.columns]
            print(f"[LOG] upload-paper-rule sheet2 columns: {list(df2.columns)}")
            
            # 定义标准列名和可能的别名
            knowledge_column_aliases = {
                "1级代码": ["1级代码", "1级代码\nLevel 1 Code", "Level 1 Code"],
                "1级比重(%)": ["1级比重(%)", "1级比重(%)\nLevel 1 Proportion (%)", "Level 1 Proportion (%)"],
                "2级代码": ["2级代码", "2级代码\nLevel 2 Code", "Level 2 Code"],
                "2级比重(%)": ["2级比重(%)", "2级比重(%)\nLevel 2 Proportion (%)", "Level 2 Proportion (%)"],
                "3级代码": ["3级代码", "3级代码\nLevel 3 Code", "Level 3 Code"],
                "3级比重(%)": ["3级比重(%)", "3级比重(%)\nLevel 3 Proportion (%)", "Level 3 Proportion (%)"]
            }
            
            # 构建列名映射
            knowledge_column_mapping = {}
            # 函数级注释：同样采用标准化比较，支持多语言列头映射。
            def _norm2(h):
                h = str(h)
                h = h.split('\n')[0]
                h = h.split('（')[0].split('(')[0]
                h = h.replace(' ', '').replace('　', '').strip().lower()
                return h
            for std_col, aliases in knowledge_column_aliases.items():
                alias_norm = {_norm2(a) for a in aliases}
                for col in df2.columns:
                    if _norm2(col) in alias_norm:
                        knowledge_column_mapping[col] = std_col
            
            # 重命名列
            if knowledge_column_mapping:
                df2 = df2.rename(columns=knowledge_column_mapping)
            knowledge_distribution = {}
            if not df2.empty:
                # 最小必需列改为：3级代码、3级比重(%)；1/2级作为可选列，仅用于显示与层级上下文
                required_cols_s2_min = {'3级代码', '3级比重(%)'}
                optional_cols_s2 = {'1级代码', '1级比重(%)', '2级代码', '2级比重(%)'}
                if not required_cols_s2_min.issubset(df2.columns):
                    missing_min = required_cols_s2_min - set(df2.columns)
                    flash(f'知识点分布表缺少关键列（需包含3级代码与3级比重）：{", ".join(missing_min)}', 'error')
                    return redirect(url_for('upload_paper_rule'))
                missing_opt = optional_cols_s2 - set(df2.columns)
                if missing_opt:
                    flash(f'知识点分布表缺少可选列（不阻断流程）：{", ".join(missing_opt)}', 'warning')

                # 用于跟踪当前的1级和2级代码
                current_l1 = None
                current_l1r = None
                current_l2 = None
                current_l2r = None
                
                for _, row in df2.iterrows():
                    if row.isnull().all():
                        continue
                    
                    # 更新当前1级代码和比重（可选）
                    if '1级代码' in df2.columns and '1级比重(%)' in df2.columns:
                        if pd.notna(row.get('1级代码')) and pd.notna(row.get('1级比重(%)')):
                            current_l1 = str(row['1级代码']).strip()
                            try:
                                current_l1r = float(row['1级比重(%)'])
                            except (ValueError, TypeError):
                                pass
                    
                    # 更新当前2级代码和比重（可选）
                    if '2级代码' in df2.columns and '2级比重(%)' in df2.columns:
                        if pd.notna(row.get('2级代码')) and pd.notna(row.get('2级比重(%)')):
                            current_l2 = str(row['2级代码']).strip()
                            try:
                                current_l2r = float(row['2级比重(%)'])
                            except (ValueError, TypeError):
                                pass
                    
                    # 处理3级代码（必须有值）- 直接使用Excel中的完整三级代码
                    if pd.notna(row['3级代码']) and pd.notna(row['3级比重(%)']):
                        level3_code = str(row['3级代码']).strip()
                        try:
                            level3_ratio = float(row['3级比重(%)'])
                        except (ValueError, TypeError):
                            continue
                        
                        # 直接使用三级代码作为键值，不构建嵌套结构
                        knowledge_distribution[level3_code] = level3_ratio

            # ======================================
            # 预检：整数化目标与题库容量校验（三级代码→题型→容量）
            # ======================================
            def _build_type_level3_capacity(db_session, paper_structure_local):
                """
                构建题型×三级代码容量矩阵（包含所有题库或指定题库）。

                Returns:
                - type_level3_availability_all: Dict[str, Dict[str, int]] 题型内各三级代码的总容量（含历史已用题）。
                - global_level3_available: Dict[str, int] 全局每个三级代码的总容量。
                """
                from models import Question, QuestionBank
                type_level3_availability_all = {}
                global_level3_available = {}
                for rule in paper_structure_local:
                    bank_name = str(rule['question_bank_name']).strip()
                    q_type = str(rule['question_type']).split('（')[0].strip()
                    base_query_all = db_session.query(Question).join(QuestionBank).filter(
                        QuestionBank.题库名称 == bank_name,
                        Question.question_type_code.like(f"{q_type}%")
                    )
                    code_counts_for_type_all = type_level3_availability_all.get(rule['question_type'], {}).copy()
                    for q in base_query_all.all():
                        parts = str(q.id).split('-')
                        if len(parts) >= 9:
                            l3_code = f"{parts[4]}-{parts[5]}-{parts[6]}"
                            code_counts_for_type_all[l3_code] = code_counts_for_type_all.get(l3_code, 0) + 1
                            global_level3_available[l3_code] = global_level3_available.get(l3_code, 0) + 1
                    type_level3_availability_all[rule['question_type']] = code_counts_for_type_all
                return type_level3_availability_all, global_level3_available

            def _integerize_targets(generator, total_questions_local, knowledge_distribution_local, global_available_local):
                """
                将Sheet2分布整数化为各三级代码目标题量。

                规则/Rules:
                - 若模板值为整数计数且总和等于总题量，则直接使用整数计数；
                - 否则按比例计算并进行余数分配，保证总和==总题量。
                """
                return generator._calculate_integer_allocation_fixed(
                    total_questions_local,
                    knowledge_distribution_local,
                    global_available_local
                )

            def _calibrate_targets(total_questions_local, integer_targets_local, global_capacity_local):
                """
                三级代码比例校准/Level-3 proportion calibration.

                功能/Function:
                - 若某3级代码的全局可用题量<目标题量，则将该代码的目标下调至可用题量；
                - 将产生的缺口按同一级代码组（同L1字母，如'A-*'或'B-*'）的剩余容量比例进行均摊；
                - 输出校准后的整数目标，尽量保持与原模板接近，同时保证可行性。

                返回/Return:
                - adjusted_targets: Dict[str,int] 校准后的目标计数（总和==total_questions_local）；
                - calibration_logs: List[str] 摊派与下调说明日志。
                """
                from collections import defaultdict
                # 初始化
                adjusted = dict(integer_targets_local)
                logs = []
                # 第一阶段：对每个代码进行硬约束下调
                deficits_by_group = defaultdict(int)
                for code, tgt in list(adjusted.items()):
                    cap = int(global_capacity_local.get(code, 0))
                    if tgt > cap:
                        drop = tgt - cap
                        adjusted[code] = cap
                        l1 = code.split('-')[0] if '-' in code else code
                        deficits_by_group[l1] += drop
                        logs.append(f"[CAL] 代码{code}目标{tgt}超过容量{cap}，下调{drop}；\n[CAL-EN] Code {code} target {tgt} > capacity {cap}, reduced by {drop}.")
                # 第二阶段：按组均摊缺口到同组剩余容量大的代码
                for l1, deficit in deficits_by_group.items():
                    if deficit <= 0:
                        continue
                    # 组内候选与剩余容量
                    candidates = []
                    for code, cap in global_capacity_local.items():
                        if not code.startswith(l1 + '-'):
                            continue
                        cur = adjusted.get(code, 0)
                        left = int(cap) - int(cur)
                        if left > 0:
                            # 候选优先级：剩余容量、模板原始目标（若存在）、代码名稳定排序
                            orig = int(integer_targets_local.get(code, 0))
                            candidates.append((code, left, orig))
                    # 按剩余容量与原目标排序
                    candidates.sort(key=lambda kv: (kv[1], kv[2], kv[0]), reverse=True)
                    for code, left, _ in candidates:
                        if deficit <= 0:
                            break
                        add = min(left, deficit)
                        adjusted[code] = adjusted.get(code, 0) + add
                        deficit -= add
                        logs.append(f"[CAL] 组{l1}缺口摊派到{code}+{add}；\n[CAL-EN] Group {l1} deficit reassigned to {code} +{add}.")
                    if deficit > 0:
                        logs.append(f"[CAL][WARN] 组{l1}仍有未摊派缺口{deficit}，将跨组均衡填充。\n[CAL-EN] Group {l1} still has deficit {deficit}, filling across groups.")
                        # 跨组最后均衡
                        others = []
                        for code, cap in global_capacity_local.items():
                            left = int(cap) - int(adjusted.get(code, 0))
                            if left > 0:
                                orig = int(integer_targets_local.get(code, 0))
                                others.append((code, left, orig))
                        others.sort(key=lambda kv: (kv[1], kv[2], kv[0]), reverse=True)
                        for code, left, _ in others:
                            if deficit <= 0:
                                break
                            add = min(left, deficit)
                            adjusted[code] = adjusted.get(code, 0) + add
                            deficit -= add
                            logs.append(f"[CAL] 跨组摊派到{code}+{add}；\n[CAL-EN] Cross-group reassigned to {code} +{add}.")
                # 第三阶段：总和修正至总题量
                s = sum(adjusted.values())
                if s != total_questions_local:
                    diff = total_questions_local - s
                    # 若需要增加：按剩余容量从大到小补齐；若需要减少：按当前分配从大到小回收
                    if diff > 0:
                        fillers = []
                        for code, cap in global_capacity_local.items():
                            left = int(cap) - int(adjusted.get(code, 0))
                            if left > 0:
                                orig = int(integer_targets_local.get(code, 0))
                                fillers.append((code, left, orig))
                        fillers.sort(key=lambda kv: (kv[1], kv[2], kv[0]), reverse=True)
                        for code, left, _ in fillers:
                            if diff <= 0:
                                break
                            add = min(left, diff)
                            adjusted[code] = adjusted.get(code, 0) + add
                            diff -= add
                            logs.append(f"[CAL] 总量补齐到{code}+{add}。\n[CAL-EN] Total balanced via {code} +{add}.")
                    elif diff < 0:
                        take = sorted(((code, adjusted.get(code, 0), integer_targets_local.get(code, 0)) for code in adjusted.keys()), key=lambda kv: (kv[1], kv[2], kv[0]), reverse=True)
                        for code, cur, _ in take:
                            if diff >= 0:
                                break
                            dec = min(cur, -diff)
                            adjusted[code] = cur - dec
                            diff += dec
                            logs.append(f"[CAL] 总量回收自{code}-{dec}。\n[CAL-EN] Total reduced from {code} -{dec}.")
                return adjusted, logs

            def _precheck_and_warn(type_totals_local, integer_targets_local, type_capacity_local, global_capacity_local):
                """
                预检容量并输出双语提示，并返回是否存在问题的标记。

                - 校验每个三级代码的全局目标是否超过全局容量；
                - 校验每个题型内的代码目标是否超过该题型的容量；
                - 打印类型C的目标与可用容量明细，帮助定位瓶颈；
                返回：
                - allocation_matrix: 若严格列约束可行则返回矩阵，否则为None；
                - has_issues: bool，是否存在不足或不可行（用于决定是否降级为软列约束）。
                """
                global_warnings = []
                # 全局容量校验
                for code, target in integer_targets_local.items():
                    cap = int(global_capacity_local.get(code, 0))
                    if target > cap:
                        global_warnings.append(f"三级代码 {code} 需求 {target} 超过全局容量 {cap}；\nLevel-3 code {code} requires {target} but only {cap} available globally.")
                # 题型容量校验
                type_warnings = []
                # 调试输出：类型C的目标与容量
                if 'C' in type_totals_local or any(str(k).startswith('C') for k in type_totals_local.keys()):
                    # 找到题型C的键（兼容 'C' 与 'C（判断题）'）
                    c_keys = [k for k in type_totals_local.keys() if str(k).split('（')[0].strip() == 'C']
                    for ck in c_keys:
                        print(f"[PRECHECK] 类型C需求总量: {type_totals_local.get(ck)}")
                        caps = type_capacity_local.get(ck, {})
                        print("[PRECHECK] 类型C各3级代码可用量前30项:")
                        for idx, (code, cap) in enumerate(sorted(caps.items(), key=lambda kv: kv[1], reverse=True)):
                            if idx >= 30:
                                break
                            print(f"  - {code}: {cap}")
                # 为了得到题型内目标，需要一个矩阵分配；在严格模式下优先满足列约束
                has_issues = False
                try:
                    allocation_matrix = generator._compute_type_code_allocation_matrix(
                        type_totals_local,
                        integer_targets_local,
                        type_capacity_local,
                        enforce_column_exact=True
                    )
                    for t, per_code in allocation_matrix.items():
                        for c, need in per_code.items():
                            cap_tc = int(type_capacity_local.get(t, {}).get(c, 0))
                            if need > cap_tc:
                                type_warnings.append(
                                    f"题型 {t} 内代码 {c} 目标 {need} 超过容量 {cap_tc}；\nType {t} for code {c} needs {need} but capacity is {cap_tc}."
                                )
                                has_issues = True
                except Exception as e:
                    type_warnings.append(f"类型-代码分配矩阵计算失败: {e}; 请检查模板与题库的一致性。\nFailed to compute type-code allocation matrix: {e}.")
                    allocation_matrix = None
                    has_issues = True
                # 汇总提示
                if global_warnings:
                    flash("全局容量预检警告：\n" + "\n".join(global_warnings), 'warning')
                    has_issues = True
                if type_warnings:
                    flash("题型容量预检警告：\n" + "\n".join(type_warnings), 'warning')
                    has_issues = True
                return allocation_matrix, has_issues
            
            # 从表单或Excel获取试卷名称
            paper_name = request.form.get('paper_name')
            if not paper_name:
                if paper_structure:
                    paper_name = f"{paper_structure[0]['question_bank_name']} - 自动组卷"
                else:
                    paper_name = f"自动组卷_{int(time.time())}"

            db_session = get_db()
            try:
                generator = PaperGenerator(db_session)
                paper_ids = []
                
                print(f"开始生成 {num_sets} 套试卷...")
                total_questions = sum(r['count'] for r in paper_structure)
                type_breakdown = {r['question_type']: 0 for r in paper_structure}
                for r in paper_structure:
                    type_breakdown[r['question_type']] = type_breakdown.get(r['question_type'], 0) + r['count']
                print(f"[生成] 总题数={total_questions}，题型明细={type_breakdown}")
                print(f"试卷结构: {paper_structure}")
                print(f"知识点分布: {knowledge_distribution}")
                # 新增：生成前参数确认日志
                try:
                    print('[生成] 传入总题数:', total_questions)
                    print('[生成] 传入题型结构:', paper_structure)
                except Exception as _e_gen_log:
                    print('[生成] 参数打印失败:', _e_gen_log)

                # 组合整数化目标与容量预检
                total_questions = sum(r['count'] for r in paper_structure)
                type_totals = {}
                for r in paper_structure:
                    t = r['question_type']
                    type_totals[t] = type_totals.get(t, 0) + r['count']
                type_capacity_all, global_capacity = _build_type_level3_capacity(db_session, paper_structure)
                integer_targets = _integerize_targets(generator, total_questions, knowledge_distribution, global_capacity)
                print(f"整数化后的全局目标: {integer_targets}")
                allocation_matrix_preview, has_issues = _precheck_and_warn(type_totals, integer_targets, type_capacity_all, global_capacity)
                # 判断是否存在硬容量不足（按3级代码维度）
                hard_shortage = any(int(integer_targets.get(c, 0)) > int(global_capacity.get(c, 0)) for c in integer_targets.keys())
                # 若存在硬不足，进行比例校准并使用校准后的严格列约束；否则维持严格列约束并按±1容错
                calibrated_targets = integer_targets
                if hard_shortage:
                    calibrated_targets, cal_logs = _calibrate_targets(total_questions, integer_targets, global_capacity)
                    flash("已执行3级代码比例校准，部分代码按题库容量下调并对同组代码均摊缺口。\nLevel-3 proportion calibrated: some targets reduced to capacity and deficit reassigned.", 'warning')
                    for msg in cal_logs[:12]:  # 避免过长
                        print(msg)
                    # 将校准结果回写为比例以驱动生成器（以100为基准）
                    knowledge_distribution = {code: round((cnt / total_questions) * 100, 4) for code, cnt in calibrated_targets.items()}
                    print(f"[CAL] 校准后整数目标: {calibrated_targets}")
                    print(f"[CAL] 校准后比例: {knowledge_distribution}")
                
                for i in range(num_sets):
                    this_paper_name = paper_name if num_sets == 1 else f"{paper_name}_第{i+1}套"
                    print(f"正在生成第 {i+1} 套试卷: {this_paper_name}")
                    # 说明（函数级注释）：
                    # 为降低“题量不足导致500”和“套卷重复率100%”的风险，
                    # 当生成多套试卷时启用跨套重复率控制（ignore_repeat_rate=False），
                    # 并放宽严格列约束（strict_level3_zero_diff=False）与允许同题型灵活补齐（allow_flexible_fill=True）。
                    # 单套试卷仍保持忽略重复率以提升可选容量。
                    ignore_rr = (num_sets <= 1)
                    paper = generator.generate_paper_by_knowledge_distribution(
                        paper_name=this_paper_name,
                        paper_structure=paper_structure,
                        knowledge_distribution=knowledge_distribution,
                        repeat_rate_limit=repeat_rate_limit,
                        ignore_repeat_rate=ignore_rr,
                        strict_level3_zero_diff=False,
                        allow_flexible_fill=True
                    )
                    paper_ids.append(paper.id)
                    print(f"第 {i+1} 套试卷生成成功，ID: {paper.id}")

                # 生成分布核对报告（模板 vs 实际）
                try:
                    from openpyxl import Workbook
                    report_wb = Workbook()
                    ws = report_wb.active
                    ws.title = '模板vs实际'
                    # 标题
                    ws.append(['Level-3 Code', 'Required (Count)', 'Required (%)', 'Paper ID', 'Actual (Count)', 'Actual (%)', 'Diff (Count)', 'Diff (%)'])
                    # 若未提前计算整数化目标，则重算一次
                    if not integer_targets:
                        integer_targets = _integerize_targets(generator, total_questions, knowledge_distribution, global_capacity)
                    # 为每套试卷写入对比
                    for pid in paper_ids:
                        stats = generator.get_level3_code_statistics(str(pid))
                        actual_counts = stats.get('stats', {})
                        # 合并所有涉及代码
                        all_codes = set(integer_targets.keys()) | set(actual_counts.keys())
                        for code in sorted(all_codes):
                            req = int(integer_targets.get(code, 0))
                            req_pct = round((req / total_questions) * 100, 1) if total_questions > 0 else 0.0
                            act = int(actual_counts.get(code, 0))
                            act_total = int(stats.get('total', 0))
                            act_pct = round((act / act_total) * 100, 1) if act_total > 0 else 0.0
                            diff_cnt = act - req
                            diff_pct = round(act_pct - req_pct, 1)
                            ws.append([code, req, req_pct, str(pid), act, act_pct, diff_cnt, diff_pct])
                    # 保存到uploads/reports
                    reports_dir = os.path.join(app.config['UPLOAD_FOLDER'], 'reports')
                    os.makedirs(reports_dir, exist_ok=True)
                    ts = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
                    safe_paper_name = secure_filename(paper_name or '自动组卷')
                    report_path = os.path.join(reports_dir, f"分布核对报告_{safe_paper_name}_{ts}.xlsx")
                    report_wb.save(report_path)
                    flash(f"已生成分布核对报告（模板 vs 实际）：{report_path}", 'success')
                except Exception as e:
                    flash(f"生成分布核对报告失败: {e}", 'error')
                
                # 如果生成了多套试卷，计算并显示重复率信息
                if num_sets > 1:
                    repeat_rates = generator.calculate_papers_repeat_rates(paper_ids)
                    repeat_info = "各套试卷重复率统计：\n"
                    for rate_info in repeat_rates:
                        repeat_info += f"• {rate_info['paper1_name']} 与 {rate_info['paper2_name']}: {rate_info['repeat_rate']:.2%}\n"
                    flash(f'成功生成 {num_sets} 套试卷！\n\n{repeat_info}', 'success')
                else:
                    flash(f'成功生成 {num_sets} 套试卷！', 'success')
                return redirect(url_for('papers'))
                
            except Exception as e:
                import traceback
                print("组卷过程中发生错误:\n" + traceback.format_exc())
                flash(f'组卷失败: {str(e)}', 'error')
                return redirect(url_for('upload_paper_rule'))
            finally:
                close_db(db_session)
        except FileNotFoundError:
            flash("上传的文件未找到，请重试。", "error")
        except ValueError as e:
            flash(f"组卷失败，请检查规则配置：{e}", "error")
        except KeyError as e:
            flash(f"Excel文件中缺少必需的列名: {e}，请使用模板文件。", "error")
        except Exception as e:
            flash(f"处理文件时发生未知错误: {e}", "error")
        return redirect(url_for('upload_paper_rule'))

    # GET请求返回上传页面，增加多套组卷输入框和重复率限制输入框
    return render_template_string('''
    <h2>上传组卷规则Excel</h2>
    <div class="nav-tabs">
        <a href="/" class="nav-link">🏠 首页</a>
        <a href="/papers" class="nav-link">📋 试卷管理</a>
        <a href="/upload-paper-rule" class="nav-link active">🗂️ 上传组卷规则</a>
        <a href="/banks" class="nav-link">📚 题库管理</a>
    </div>
    <div style="margin-bottom: 20px;">
        <a href="/download-paper-rule-template" class="btn btn-success" style="margin-bottom:16px;display:inline-block;">📥 下载组卷规则模板</a>
    </div>
    <style>
        .nav-tabs {
            display: flex;
            justify-content: center;
            margin-bottom: 30px;
            border-bottom: 1px solid #dee2e6;
        }
        .nav-tabs .nav-item {
            margin-bottom: -1px;
        }
        .nav-tabs .nav-link {
            border: 1px solid transparent;
            border-top-left-radius: 0.25rem;
            border-top-right-radius: 0.25rem;
            padding: 0.5rem 1rem;
            margin-right: 5px;
            color: #495057;
            text-decoration: none;
            font-weight: 500;
        }
        .nav-tabs .nav-link:hover {
            border-color: #e9ecef #e9ecef #dee2e6;
        }
        .nav-tabs .nav-link.active {
            color: #007bff;
            background-color: #fff;
            border-color: #dee2e6 #dee2e6 #fff;
        }
    </style>
    <form method="post" enctype="multipart/form-data">
        <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
        <div class="form-group" style="margin-bottom: 1rem;">
            <label for="paper_name">试卷名称 (可选, 默认为题库名)</label>
            <input type="text" id="paper_name" name="paper_name" class="form-control" style="width:100%; padding:8px; border-radius:4px; border:1px solid #ccc;">
        </div>
        <div class="form-group" style="margin-bottom: 1rem;">
            <label for="num_sets">生成套数</label>
            <input type="number" id="num_sets" name="num_sets" min="1" max="50" value="1" style="width:100px;">
        </div>
        <div class="form-group" style="margin-bottom: 1rem;">
            <label for="repeat_rate_limit">试题ID重复率限制 (0-1之间，默认0.09)</label>
             <input type="number" id="repeat_rate_limit" name="repeat_rate_limit" min="0" max="1" step="0.01" value="0.09" style="width:100px;">
             <small style="display:block;color:#666;margin-top:5px;">基于试题ID计算重复率，确保任意两套试卷之间的题目重复率低于设定阈值。设置为0表示不允许重复，设置为1表示允许完全重复</small>
        </div>
        <div class="form-group">
            <label for="file">上传组卷规则文件</label>
            <input type="file" id="file" name="file" accept=".xlsx" required>
        </div>
        <button type="submit" style="padding:10px 20px; border-radius:5px; border:none; background-color:#007bff; color:white; cursor:pointer; margin-top:10px;">上传并自动组卷</button>
    </form>
    ''')

# 组卷功能模板
papers_template = """
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>试卷管理 - 题库管理系统</title>
    <style>
        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            margin: 0;
            padding: 20px;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            min-height: 100vh;
        }
        .container {
            max-width: 1200px;
            margin: 0 auto;
            background: white;
            border-radius: 15px;
            box-shadow: 0 10px 30px rgba(0,0,0,0.2);
            overflow: hidden;
        }
        .header {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 30px;
            text-align: center;
        }
        .header h1 {
            margin: 0;
            font-size: 2.5em;
            font-weight: 300;
        }
        .nav-tabs {
            display: flex;
            justify-content: center;
            margin-bottom: 30px;
            border-bottom: 1px solid #dee2e6;
        }
        .nav-tabs .nav-item {
            margin-bottom: -1px;
        }
        .nav-tabs .nav-link {
            border: 1px solid transparent;
            border-top-left-radius: 0.25rem;
            border-top-right-radius: 0.25rem;
            padding: 0.5rem 1rem;
            margin-right: 5px;
            color: #495057;
            text-decoration: none;
            font-weight: 500;
        }
        .nav-tabs .nav-link:hover {
            border-color: #e9ecef #e9ecef #dee2e6;
        }
        .nav-tabs .nav-link.active {
            color: #007bff;
            background-color: #fff;
            border-color: #dee2e6 #dee2e6 #fff;
        }
        .content {
            padding: 30px;
        }
        .actions {
            margin-bottom: 30px;
            display: flex;
            gap: 15px;
            flex-wrap: wrap;
        }
        .btn {
            padding: 12px 24px;
            border: none;
            border-radius: 25px;
            cursor: pointer;
            font-size: 16px;
            font-weight: 500;
            text-decoration: none;
            display: inline-block;
            transition: all 0.3s ease;
            text-align: center;
        }
        .btn-primary {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
        }
        .btn-success {
            background: linear-gradient(135deg, #56ab2f 0%, #a8e6cf 100%);
            color: white;
        }
        .btn-danger {
            background: linear-gradient(135deg, #ff416c 0%, #ff4b2b 100%);
            color: white;
        }
        .btn:hover {
            transform: translateY(-2px);
            box-shadow: 0 5px 15px rgba(0,0,0,0.2);
        }
        .papers-grid {
            display: grid;
            grid-template-columns: repeat(auto-fill, minmax(350px, 1fr));
            gap: 20px;
        }
        .paper-card {
            background: white;
            border: 1px solid #e9ecef;
            border-radius: 10px;
            padding: 20px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
            transition: all 0.3s ease;
        }
        .paper-card:hover {
            transform: translateY(-5px);
            box-shadow: 0 10px 25px rgba(0,0,0,0.15);
        }
        .paper-title {
            font-size: 1.3em;
            font-weight: 600;
            color: #333;
            margin-bottom: 10px;
        }
        .paper-info {
            color: #666;
            font-size: 0.9em;
            margin-bottom: 15px;
        }
        .paper-stats {
            display: flex;
            justify-content: space-between;
            margin-bottom: 15px;
            font-size: 0.9em;
        }
        .paper-actions {
            display: flex;
            gap: 10px;
        }
        .btn-sm {
            padding: 6px 12px;
            font-size: 14px;
        }
        .empty-state {
            text-align: center;
            padding: 60px 20px;
            color: #6c757d;
        }
        .empty-state h3 {
            margin-bottom: 10px;
            color: #495057;
        }
        .flash-messages {
            margin-bottom: 20px;
        }
        .flash-message {
            padding: 12px 20px;
            border-radius: 8px;
            margin-bottom: 10px;
        }
        .flash-success {
            background: #d4edda;
            color: #155724;
            border: 1px solid #c3e6cb;
        }
        .flash-error {
            background: #f8d7da;
            color: #721c24;
            border: 1px solid #f5c6cb;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>📋 试卷管理</h1>
            <p>管理和生成试卷</p>
        </div>
        
        <div class="nav-tabs">
            <a href="/" class="nav-link">🏠 首页</a>
            <a href="/papers" class="nav-link active">📋 试卷管理</a>
            <a href="/upload-paper-rule" class="nav-link">📤 上传组卷规则</a>
            <a href="/banks" class="nav-link">📚 题库管理</a>
        </div>
        
        <div class="content">
            <div class="flash-messages">
                {% with messages = get_flashed_messages(with_categories=true) %}
                    {% if messages %}
                        {% for category, message in messages %}
                            <div class="flash-message flash-{{ category }}">{{ message }}</div>
                        {% endfor %}
                    {% endif %}
                {% endwith %}
            </div>
            
            <div class="actions">
                <form id="batchForm" method="post" style="display:inline;">
                    <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
                    <input type="hidden" name="paper_ids" id="batchPaperIds">
                    
                    <!-- 导出格式选择器 -->
                    <div style="display: inline-block; margin-right: 15px; padding: 10px; background: #f8f9fa; border-radius: 5px; border: 1px solid #dee2e6;">
                        <label style="font-weight: bold; margin-right: 10px;">📤 批量导出选项:</label>
                        
                        <!-- Excel导出选项 -->
                        <div style="display: inline-block; margin-right: 15px;">
                            <label style="margin-right: 5px;">Excel:</label>
                            <select id="excelFormat" name="excel_format" style="padding: 5px; border-radius: 3px; border: 1px solid #ccc;">
                                <option value="multi">多页面 (每套试卷一个Sheet)</option>
                                <option value="single">单页面 (所有数据顺序排列)</option>
                            </select>
                            <button type="button" class="btn btn-success btn-sm" onclick="batchExportExcel()" style="margin-left: 5px;">📊 导出Excel</button>
                        </div>
                        
                        <!-- Word导出选项 -->
                        <div style="display: inline-block; margin-right: 15px;">
                            <label style="margin-right: 5px;">Word:</label>
                            <select id="wordFormat" name="word_format" style="padding: 5px; border-radius: 3px; border: 1px solid #ccc;">
                                <option value="merge">合并为一个Word文件</option>
                                <option value="separate">多个独立Word文件</option>
                            </select>
                            <button type="button" class="btn btn-primary btn-sm" onclick="batchExportWord()" style="margin-left: 5px;">📄 导出Word</button>
                        </div>
                        
                        <!-- 重复率报告导出选项 -->
                        <div style="display: inline-block; margin-right: 15px;">
                            <label style="margin-right: 5px;">重复率报告:</label>
                            <input type="number" id="repeatLimit" name="repeat_limit" min="0" max="1" step="0.01" value="0.08" style="padding: 5px; border-radius: 3px; border: 1px solid #ccc; width: 100px;">
                            <button type="button" class="btn btn-warning btn-sm" onclick="batchExportRepeatReport()" style="margin-left: 5px;">📈 导出重复率报告</button>
                        </div>
                    </div>
                    
                    <button type="button" class="btn btn-danger" onclick="batchDelete()">🗑️ 批量删除</button>
                </form>
            </div>
            <script>
            function getCheckedPaperIds() {
                let ids = [];
                document.querySelectorAll('.paper-checkbox:checked').forEach(cb => ids.push(cb.value));
                return ids;
            }
            function batchExportExcel() {
                let ids = getCheckedPaperIds();
                if(ids.length===0){alert('请先选择试卷');return;}
                let form = document.getElementById('batchForm');
                form.action = '/export_papers_excel';
                document.getElementById('batchPaperIds').value = ids.join(',');
                // 添加Excel格式参数
                let excelFormat = document.getElementById('excelFormat').value;
                let formatInput = document.createElement('input');
                formatInput.type = 'hidden';
                formatInput.name = 'format';
                formatInput.value = excelFormat;
                form.appendChild(formatInput);
                form.submit();
                // 清理临时添加的输入
                setTimeout(() => form.removeChild(formatInput), 1000);
            }
            function batchExportWord() {
                let ids = getCheckedPaperIds();
                if(ids.length===0){alert('请先选择试卷');return;}
                let form = document.getElementById('batchForm');
                form.action = '/export_papers_word';
                document.getElementById('batchPaperIds').value = ids.join(',');
                // 添加Word格式参数
                let wordFormat = document.getElementById('wordFormat').value;
                let formatInput = document.createElement('input');
                formatInput.type = 'hidden';
                formatInput.name = 'format';
                formatInput.value = wordFormat;
                form.appendChild(formatInput);
                form.submit();
                // 清理临时添加的输入
                setTimeout(() => form.removeChild(formatInput), 1000);
            }
            function batchDelete() {
                let ids = getCheckedPaperIds();
                if(ids.length===0){alert('请先选择试卷');return;}
                if(!confirm('确定要批量删除选中的试卷吗？'))return;
                let form = document.getElementById('batchForm');
                form.action = '/delete_papers';
                document.getElementById('batchPaperIds').value = ids.join(',');
                form.submit();
            }
            function batchExportRepeatReport(){
                let ids = getCheckedPaperIds();
                if(ids.length===0){alert('请先选择试卷');return;}
                let form = document.getElementById('batchForm');
                form.action = '/export_papers_repeat_report';
                document.getElementById('batchPaperIds').value = ids.join(',');
                let repeatLimit = document.getElementById('repeatLimit').value;
                let limitInput = document.createElement('input');
                limitInput.type = 'hidden';
                limitInput.name = 'repeat_limit';
                limitInput.value = repeatLimit;
                form.appendChild(limitInput);
                form.submit();
                setTimeout(() => form.removeChild(limitInput), 1000);
            }
            function toggleAllPapers(cb){
                document.querySelectorAll('.paper-checkbox').forEach(x=>x.checked=cb.checked);
            }
            </script>
            <div style="margin-bottom:10px;text-align:right;">
                <input type="checkbox" id="checkAll" onclick="toggleAllPapers(this)"> <label for="checkAll">全选</label>
            </div>
            {% if papers %}
            <div class="papers-grid">
                {% for paper in papers %}
                <div class="paper-card">
                    <input type="checkbox" class="paper-checkbox" value="{{ paper.id }}" style="float:right;transform:scale(1.3);margin-top:2px;">
                    <div class="paper-title">{{ paper.name }}</div>
                    <div class="paper-info">
                        {{ paper.description or '暂无描述' }}
                    </div>
                    <div class="paper-stats">
                        <span>📊 总分: {{ paper.total_score }}分</span>
                        <span>⏱️ 时长: {{ paper.duration }}分钟</span>
                    </div>
                    <div class="paper-stats">
                        <span>🎯 难度: {{ paper.difficulty_level or '未设置' }}</span>
                    </div>
                    <div class="paper-stats">
                        <span>📋 状态: 
                            {% if paper.usage_status == 'DRAFT' %}
                                <span style="color: #6c757d; font-weight: bold;">草稿</span>
                            {% elif paper.usage_status == 'VALIDATED' %}
                                <span style="color: #007bff; font-weight: bold;">已验证</span>
                            {% elif paper.usage_status == 'USED' %}
                                <span style="color: #28a745; font-weight: bold;">已使用</span>
                            {% elif paper.usage_status == 'CANCELLED' %}
                                <span style="color: #dc3545; font-weight: bold;">已作废</span>
                            {% else %}
                                <span style="color: #6c757d;">未知</span>
                            {% endif %}
                        </span>
                        <span>🔄 更新时间: {{ paper.usage_changed_at.strftime('%Y-%m-%d %H:%M') if paper.usage_changed_at else '未更新' }}</span>
                    </div>
                    <div class="paper-actions">
                        <a href="/paper/{{ paper.id }}" class="btn btn-primary btn-sm">👁️ 查看</a>
                        <form method="GET" action="/paper/{{ paper.id }}/export" style="display: inline;">
                            <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
                            <button type="submit" class="btn btn-success btn-sm">📥 导出</button>
                        </form>
                        <form method="GET" action="/paper/{{ paper.id }}/export_excel" style="display: inline;">
                            <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
                            <button type="submit" class="btn btn-success btn-sm">📊 Excel导出</button>
                        </form>
                        <button type="button" class="btn btn-warning btn-sm" onclick="changePaperStatus({{ paper.id }}, '{{ paper.name }}', '{{ paper.usage_status }}')">🔄 状态</button>
                        <button type="button" class="btn btn-info btn-sm" onclick="resetPaperQuestions({{ paper.id }}, '{{ paper.name }}')">🔄 重置</button>
                        <form method="POST" action="/paper/{{ paper.id }}/delete" style="display: inline;" onsubmit="return confirm('确定要删除这个试卷吗？')">
                            <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
                            <button type="submit" class="btn btn-danger btn-sm">🗑️ 删除</button>
                        </form>
                    </div>
                </div>
                {% endfor %}
            </div>
            {% else %}
            <div class="empty-state">
                <h3>📭 暂无试卷</h3>
                <p>还没有生成任何试卷，点击上方按钮开始创建吧！</p>
            </div>
            {% endif %}
        </div>
    </div>
    
    <!-- 状态变更模态框 -->
    <div id="statusModal" style="display: none; position: fixed; z-index: 1000; left: 0; top: 0; width: 100%; height: 100%; background-color: rgba(0,0,0,0.5);">
        <div style="background-color: white; margin: 15% auto; padding: 20px; border-radius: 10px; width: 400px; box-shadow: 0 4px 20px rgba(0,0,0,0.3);">
            <h3 id="statusModalTitle">变更试卷状态</h3>
            <p>试卷: <span id="statusPaperName"></span></p>
            <p>当前状态: <span id="currentStatus"></span></p>
            <div style="margin: 20px 0;">
                <label for="newStatus">新状态:</label>
                <select id="newStatus" style="width: 100%; padding: 8px; border: 1px solid #ccc; border-radius: 4px;">
                    <option value="DRAFT">草稿</option>
                    <option value="VALIDATED">已验证</option>
                    <option value="USED">已使用</option>
                    <option value="CANCELLED">已作废</option>
                </select>
            </div>
            <div style="margin: 20px 0;">
                <label for="changedBy">操作人:</label>
                <input type="text" id="changedBy" placeholder="请输入操作人姓名" style="width: 100%; padding: 8px; border: 1px solid #ccc; border-radius: 4px;">
            </div>
            <div style="text-align: right; margin-top: 20px;">
                <button onclick="closeStatusModal()" style="padding: 8px 16px; margin-right: 10px; border: 1px solid #ccc; border-radius: 4px; background: white; cursor: pointer;">取消</button>
                <button onclick="confirmStatusChange()" style="padding: 8px 16px; border: none; border-radius: 4px; background: #007bff; color: white; cursor: pointer;">确认</button>
            </div>
        </div>
    </div>
    
    <script>
    let currentPaperId = null;
    
    function changePaperStatus(paperId, paperName, currentStatus) {
        currentPaperId = paperId;
        document.getElementById('statusPaperName').textContent = paperName;
        document.getElementById('currentStatus').textContent = getStatusText(currentStatus);
        document.getElementById('newStatus').value = currentStatus;
        document.getElementById('statusModal').style.display = 'block';
    }
    
    function getStatusText(status) {
        const statusMap = {
            'DRAFT': '草稿',
            'VALIDATED': '已验证',
            'USED': '已使用',
            'CANCELLED': '已作废'
        };
        return statusMap[status] || status;
    }
    
    function closeStatusModal() {
        document.getElementById('statusModal').style.display = 'none';
        currentPaperId = null;
    }
    
    function confirmStatusChange() {
        const newStatus = document.getElementById('newStatus').value;
        const changedBy = document.getElementById('changedBy').value || 'system';
        
        if (!newStatus) {
            alert('请选择新状态');
            return;
        }
        
        fetch('/api/paper/' + currentPaperId + '/status', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
            },
            body: JSON.stringify({
                status: newStatus,
                changed_by: changedBy
            })
        })
        .then(response => response.json())
        .then(data => {
            if (data.message) {
                alert(data.message);
                location.reload(); // 刷新页面
            } else {
                alert(data.error || '操作失败');
            }
        })
        .catch(error => {
            console.error('Error:', error);
            alert('操作失败: ' + error.message);
        });
    }
    
    function resetPaperQuestions(paperId, paperName) {
        if (!confirm('确定要重置试卷"' + paperName + '"关联的所有题目的使用状态吗？\n这将会把所有被标记为已使用的题目重新标记为未使用。')) {
            return;
        }
        
        fetch('/api/paper/' + paperId + '/reset-questions', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
            }
        })
        .then(response => response.json())
        .then(data => {
            if (data.message) {
                alert(data.message);
                location.reload(); // 刷新页面
            } else {
                alert(data.error || '操作失败');
            }
        })
        .catch(error => {
            console.error('Error:', error);
            alert('操作失败: ' + error.message);
        });
    }
    
    // 点击模态框外部关闭
    window.onclick = function(event) {
        const modal = document.getElementById('statusModal');
        if (event.target == modal) {
            closeStatusModal();
        }
    }
    </script>
</body>
</html>
"""



view_paper_template = """
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{{ paper.name }} - 题库管理系统</title>
    <style>
        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            margin: 0;
            padding: 20px;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            min-height: 100vh;
        }
        .container {
            max-width: 1200px;
            margin: 0 auto;
            background: white;
            border-radius: 15px;
            box-shadow: 0 10px 30px rgba(0,0,0,0.2);
            overflow: hidden;
        }
        .header {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 30px;
            text-align: center;
        }
        .header h1 {
            margin: 0;
            font-size: 2.5em;
            font-weight: 300;
        }
        .nav-tabs {
            background: #f8f9fa;
            padding: 15px 30px;
            border-bottom: 1px solid #e9ecef;
            display: flex;
            flex-wrap: wrap;
            gap: 10px;
        }
        .nav-tabs a {
            color: #495057;
            text-decoration: none;
            padding: 10px 20px;
            border-radius: 5px 5px 0 0;
            transition: all 0.3s ease;
            border: 1px solid transparent;
            border-bottom: none;
            position: relative;
            background-color: #f8f9fa;
        }
        .nav-tabs a:hover {
            background: #e9ecef;
            color: #007bff;
            border-color: #dee2e6;
        }
        .nav-tabs a.active {
            background: #fff;
            color: #007bff;
            border-color: #dee2e6;
            border-bottom: 2px solid #fff;
            margin-bottom: -1px;
            font-weight: 500;
        }
        .content {
            padding: 30px;
        }
        .paper-info {
            background: #f8f9fa;
            border-radius: 10px;
            padding: 20px;
            margin-bottom: 30px;
        }
        .paper-title {
            font-size: 2em;
            font-weight: 600;
            color: #333;
            margin-bottom: 10px;
        }
        .paper-meta {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
            gap: 15px;
            margin-bottom: 15px;
        }
        .meta-item {
            display: flex;
            align-items: center;
            gap: 8px;
            color: #666;
        }
        .status-badge {
            padding: 4px 12px;
            border-radius: 15px;
            font-size: 0.9em;
            font-weight: 500;
            display: inline-block;
        }
        .status-draft { background: #e2e3e5; color: #495057; }
        .status-validated { background: #d1ecf1; color: #0c5460; }
        .status-used { background: #d4edda; color: #155724; }
        .status-cancelled { background: #f8d7da; color: #721c24; }
        .status-unknown { background: #fff3cd; color: #856404; }
        .paper-description {
            color: #666;
            font-style: italic;
        }
        .stats-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(250px, 1fr));
            gap: 20px;
            margin-bottom: 30px;
        }
        .stat-card {
            background: white;
            border: 1px solid #e9ecef;
            border-radius: 10px;
            padding: 20px;
            text-align: center;
        }
        .stat-number {
            font-size: 2em;
            font-weight: 600;
            color: #667eea;
            margin-bottom: 5px;
        }
        .stat-label {
            color: #666;
            font-size: 0.9em;
        }
        .questions-section {
            margin-bottom: 30px;
        }
        .section-title {
            font-size: 1.5em;
            font-weight: 600;
            color: #333;
            margin-bottom: 20px;
            padding-bottom: 10px;
            border-bottom: 2px solid #e9ecef;
        }
        .question-item {
            background: white;
            border: 1px solid #e9ecef;
            border-radius: 10px;
            padding: 20px;
            margin-bottom: 15px;
        }
        .question-header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 15px;
        }
        .question-number {
            font-weight: 600;
            color: #667eea;
            font-size: 1.1em;
        }
        .question-score {
            background: #28a745;
            color: white;
            padding: 4px 12px;
            border-radius: 15px;
            font-size: 0.9em;
        }
        .question-stem {
            color: #333;
            line-height: 1.6;
            margin-bottom: 15px;
        }
        .question-options {
            margin-left: 20px;
        }
        .option {
            margin-bottom: 8px;
            color: #666;
        }
        .actions {
            display: flex;
            gap: 15px;
            margin-top: 30px;
        }
        .btn {
            padding: 12px 24px;
            border: none;
            border-radius: 25px;
            cursor: pointer;
            font-size: 16px;
            font-weight: 500;
            text-decoration: none;
            display: inline-block;
            transition: all 0.3s ease;
            text-align: center;
        }
        .btn-primary {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
        }
        .btn-success {
            background: linear-gradient(135deg, #56ab2f 0%, #a8e6cf 100%);
            color: white;
        }
        .btn-danger {
            background: linear-gradient(135deg, #ff416c 0%, #ff4b2b 100%);
            color: white;
        }
        .btn:hover {
            transform: translateY(-2px);
            box-shadow: 0 5px 15px rgba(0,0,0,0.2);
        }
        .flash-messages {
            margin-bottom: 20px;
        }
        .flash-message {
            padding: 12px 20px;
            border-radius: 8px;
            margin-bottom: 10px;
        }
        .flash-success {
            background: #d4edda;
            color: #155724;
            border: 1px solid #c3e6cb;
        }
        .flash-error {
            background: #f8d7da;
            color: #721c24;
            border: 1px solid #f5c6cb;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>📋 {{ paper.name }}</h1>
            <p>试卷详情</p>
        </div>
        
        <div class="nav-tabs">
            <a href="/">🏠 首页</a>
            <a href="/papers">📋 试卷管理</a>
            <a href="/view_paper" class="active">📄 查看试卷</a>
        </div>
        
        <div class="content">
            <div class="flash-messages">
                {% with messages = get_flashed_messages(with_categories=true) %}
                    {% if messages %}
                        {% for category, message in messages %}
                            <div class="flash-message flash-{{ category }}">{{ message }}</div>
                        {% endfor %}
                    {% endif %}
                {% endwith %}
            </div>
            
            <div class="actions" style="margin-bottom: 20px;">
                <a href="/paper/{{ paper.id }}/export" class="btn btn-success">📥 导出试卷</a>
                <a href="/paper/{{ paper.id }}/verification-report" class="btn btn-success">📋 下载校核报告</a>
                <a href="/paper/{{ paper.id }}/level3_code_stats" class="btn btn-primary">📊 查看三级代码统计</a>
                <a href="/papers" class="btn btn-primary">📋 返回列表</a>
                <button type="button" class="btn btn-primary" onclick="changePaperStatus({{ paper.id }})">📋 状态管理</button>
                <button type="button" class="btn btn-warning" onclick="resetPaperQuestions({{ paper.id }})">🔄 重置题目</button>
                <form method="POST" action="/paper/{{ paper.id }}/delete" style="display: inline;" onsubmit="return confirm('确定要删除这个试卷吗？')">
                    <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
                    <button type="submit" class="btn btn-danger">🗑️ 删除试卷</button>
                </form>
            </div>
            
            <div class="paper-info">
                <div class="paper-title">{{ paper.name }}</div>
                <div class="paper-meta">
                    <div class="meta-item">
                        <span>📊 总分:</span>
                        <span>{{ paper.total_score }}分</span>
                    </div>
                    <div class="meta-item">
                        <span>⏱️ 时长:</span>
                        <span>{{ paper.duration }}分钟</span>
                    </div>
                    <div class="meta-item">
                        <span>🎯 难度:</span>
                        <span>{{ paper.difficulty_level or '未设置' }}</span>
                    </div>
                    <div class="meta-item">
                        <span>📋 状态:</span>
                        <span class="status-badge status-{{ status_info.status|lower or 'unknown' }}">
                            {% if status_info.status_text %}{{ status_info.status_text }}{% else %}未知{% endif %}
                        </span>
                    </div>
                    {% if status_info.changed_at %}
                    <div class="meta-item">
                        <span>🕐 状态更新时间:</span>
                        <span>{{ status_info.changed_at }}</span>
                    </div>
                    {% endif %}
                </div>
                {% if paper.description %}
                <div class="paper-description">{{ paper.description }}</div>
                {% endif %}
            </div>
            
            <div class="stats-grid">
                <div class="stat-card">
                    <div class="stat-number">{{ stats.total_questions or 0 }}</div>
                    <div class="stat-label">总题目数</div>
                </div>
                <div class="stat-card">
                    <div class="stat-number">{{ stats.total_score or 0 }}</div>
                    <div class="stat-label">实际总分</div>
                </div>
                <div class="stat-card">
                    <div class="stat-number">{{ stats.question_types|length or 0 }}</div>
                    <div class="stat-label">题型种类</div>
                </div>
                <div class="stat-card">
                    <div class="stat-number">{{ stats.sections|length or 0 }}</div>
                    <div class="stat-label">章节数量</div>
                </div>
                {% if status_info.used_questions_count is defined %}
                <div class="stat-card">
                    <div class="stat-number">{{ status_info.used_questions_count }}</div>
                    <div class="stat-label">已使用题目数</div>
                </div>
                {% endif %}
                {% if status_info.total_used_questions is defined %}
                <div class="stat-card">
                    <div class="stat-number">{{ status_info.total_used_questions }}</div>
                    <div class="stat-label">题库中已使用题目</div>
                </div>
                {% endif %}
            </div>
            
            <div class="questions-section">
                <div class="section-title">📝 题目列表</div>
                {% if paper_questions %}
                    {% for pq in paper_questions %}
                    <div class="question-item">
                        <div class="question-header">
                            <span class="question-number">第{{ pq.question_order }}题</span>
                            <span class="question-score">{{ pq.score }}分</span>
                        </div>
                        <div class="question-stem">{{ pq.question.question_stem }}</div>
                        {% if pq.question.option_a or pq.question.option_b or pq.question.option_c or pq.question.option_d or pq.question.option_e %}
                        <div class="question-options">
                            {% if pq.question.option_a %}<div class="option">A. {{ pq.question.option_a }}</div>{% endif %}
                            {% if pq.question.option_b %}<div class="option">B. {{ pq.question.option_b }}</div>{% endif %}
                            {% if pq.question.option_c %}<div class="option">C. {{ pq.question.option_c }}</div>{% endif %}
                            {% if pq.question.option_d %}<div class="option">D. {{ pq.question.option_d }}</div>{% endif %}
                            {% if pq.question.option_e %}<div class="option">E. {{ pq.question.option_e }}</div>{% endif %}
                        </div>
                        {% endif %}
                        <div style="margin-top: 10px; color: #666; font-size: 0.9em;">
                            <span>题型: {{ pq.question.question_type_code }}</span> | 
                            <span>难度: {{ pq.question.difficulty_code }}</span>
                            {% if pq.section_name %} | <span>章节: {{ pq.section_name }}</span>{% endif %}
                        </div>
                    </div>
                    {% endfor %}
                {% else %}
                    <div style="text-align: center; padding: 40px; color: #6c757d;">
                        <h3>📭 暂无题目</h3>
                        <p>这个试卷还没有添加任何题目。</p>
                    </div>
                {% endif %}
            </div>
        </div>
    </div>
</body>
</html>
"""





@app.route('/download-paper-rule-template', methods=['GET'])
def download_paper_rule_template():
    """生成并下载组卷规则Excel模板"""
    import pandas as pd
    output = BytesIO()
    # Sheet1: 题型分布
    df1 = pd.DataFrame([
        ['BWGL-3-LL', 'B（单选题）', 10, 2]
    ])
    df1.columns = ['题库名称', '题型代码', '题量', '分值']
    # Sheet2: 知识点分布
    df2 = pd.DataFrame([
        ['A', 50, 'B', 60, 'C', 100]
    ])
    df2.columns = ['1级代码\nlevel_1_code', '1级比重(%)\nlevel_1_weight', '2级代码\nlevel_2_code', '2级比重(%)\nlevel_2_weight', '3级代码\nlevel_3_code', '3级比重(%)\nlevel_3_weight']
    with pd.ExcelWriter(output, engine='openpyxl') as writer: # type: ignore
        df1.to_excel(writer, index=False, sheet_name='题型分布')
        df2.to_excel(writer, index=False, sheet_name='知识点分布')
    output.seek(0)
    return send_file(output, as_attachment=True, download_name='组卷规则模板.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/paper/<paper_id>/verification-report', methods=['GET'])
def generate_paper_verification_report(paper_id):
    """
    生成试卷校核报告（仅3级代码）/ Generate verification report (Level 3 only)

    函数说明 / Function Description:
    - 仅统计并导出三级代码分布，不再包含1/2级维度；
    - Sheet1 保持题型分布；Sheet2 精简为“3级代码 / 实际比重(%) / 组题需求(%) / 差异”；
    - 读取 PaperGenerator 持久化的规则JSON以获取“需求比例(%)”。
    """
    import pandas as pd
    from utils import parse_question_id
    
    db_session = None
    try:
        db_session = get_db()
        
        # 获取试卷信息
        paper = db_session.query(Paper).filter(Paper.id == paper_id).first()
        if not paper:
            flash("试卷不存在", "error")
            return redirect(url_for('papers'))
        
        # 获取试卷题目
        paper_questions = db_session.query(PaperQuestion).filter(
            PaperQuestion.paper_id == paper_id
        ).order_by(PaperQuestion.question_order).all()
        
        if not paper_questions:
            flash("试卷中没有题目", "warning")
            return redirect(url_for('paper_detail', paper_id=paper_id))
        
        # 统计题型分布
        question_type_stats = {}
        total_score = 0
        
        for pq in paper_questions:
            q = pq.question
            qtype = q.question_type_code or 'Unknown'
            score = pq.score or 0
            
            if qtype not in question_type_stats:
                question_type_stats[qtype] = {'count': 0, 'total_score': 0, 'score_per_question': score}
            
            question_type_stats[qtype]['count'] += 1
            question_type_stats[qtype]['total_score'] += score
            total_score += score
        
        # 构建题型分布数据
        type_distribution_data = []
        for qtype, stats in question_type_stats.items():
            # 获取题型名称
            type_name_map = {
                'A': 'A（判断题）',
                'B': 'B（单选题）', 
                'C': 'C（多选题）',
                'D': 'D（填空题）',
                'E': 'E（简答题）',
                'F': 'F（论述题）',
                'G': 'G（计算题）',
                'H': 'H（案例分析题）'
            }
            type_display = type_name_map.get(qtype, f'{qtype}（未知题型）')
            
            type_distribution_data.append([
                paper.name,  # 使用试卷名称作为题库名称
                type_display,
                stats['count'],
                stats['score_per_question']
            ])
        
        # 统计三级代码分布（仅3级）
        level3_code_stats = {}
        total_questions = len(paper_questions)
        
        for pq in paper_questions:
            question = pq.question
            try:
                # 解析题目ID，提取层级代码
                parsed = parse_question_id(question.id)
                level_codes = parsed.get("level_codes", [])
                
                if len(level_codes) >= 3:
                    l3 = level_codes[2]
                    if l3 not in level3_code_stats:
                        level3_code_stats[l3] = 0
                    level3_code_stats[l3] += 1
                    
            except Exception as e:
                print(f"解析题目ID失败: {question.id}, 错误: {e}")
                continue
        
        # 读取规则JSON中的“3级代码需求比例(%)”
        required_distribution = {}
        try:
            rules_dir_abs = r"d:\\68-PHRL_question_bank\\uploads\\paper_rules"
            candidate_paths = [
                os.path.join(rules_dir_abs, f"{paper.id}.json"),
                os.path.join(app.config.get('UPLOAD_FOLDER', 'uploads'), 'paper_rules', f"{paper.id}.json")
            ]
            for rules_path in candidate_paths:
                if os.path.exists(rules_path):
                    with open(rules_path, 'r', encoding='utf-8') as f:
                        payload = json.load(f)
                    eff = payload.get('effective_knowledge_distribution', {})
                    for k, v in eff.items():
                        try:
                            required_distribution[str(k).strip()] = float(v)
                        except Exception:
                            continue
                    break
        except Exception as e:
            print(f"[Verification] 读取规则JSON失败: {e}")

        # 构建仅三级代码的核对数据：3级代码 / 实际比重(%) / 组题需求(%) / 差异
        verification_rows = []
        for code, count in level3_code_stats.items():
            actual_ratio = round((count / total_questions) * 100, 1) if total_questions > 0 else 0.0
            required_ratio = float(required_distribution.get(code, 0.0))
            diff = round(actual_ratio - required_ratio, 1)
            verification_rows.append([code, actual_ratio, required_ratio, diff])

        # 同步加入规则中但试卷未出现的代码，实际比重为0
        for code in required_distribution.keys():
            if code not in level3_code_stats:
                verification_rows.append([code, 0.0, float(required_distribution.get(code, 0.0)), round(0.0 - float(required_distribution.get(code, 0.0)), 1)])
        
        # 如果没有数据，添加一行示例数据以保持格式一致（仅3级）
        if not verification_rows:
            verification_rows.append(['A-A-A', 0.0, 0.0, 0.0])
        
        # 创建Excel文件
        output = BytesIO()
        
        # 创建题型分布DataFrame
        df1 = pd.DataFrame(type_distribution_data)
        df1.columns = ['题库名称', '题型代码', '题量', '分值']
        
        # 创建三级代码核对DataFrame（仅3级）
        df2 = pd.DataFrame(verification_rows)
        df2.columns = ['3级代码', '实际比重(%)', '组题需求(%)', '差异']
        
        # 写入Excel文件
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df1.to_excel(writer, index=False, sheet_name='题型分布')
            df2.to_excel(writer, index=False, sheet_name='知识点分布')
        
        output.seek(0)
        
        # 生成文件名
        filename = f'{paper.name}_校核报告.xlsx'
        
        return send_file(
            output, 
            as_attachment=True, 
            download_name=filename, 
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
    except Exception as e:
        flash(f"生成校核报告失败: {e}", "error")
        return redirect(url_for('paper_detail', paper_id=paper_id))
    finally:
        close_db(db_session)

@app.route('/paper/<paper_id>/export_excel', methods=['GET', 'POST'])
def export_paper_excel(paper_id):
    """导出单套试卷为Excel，结构与题库导入模板一致"""
    import pandas as pd
    db_session = None
    try:
        db_session = get_db()
        paper = db_session.query(Paper).filter(Paper.id == paper_id).first()
        if not paper:
            flash("试卷不存在", "error")
            return redirect(url_for('papers'))
        paper_questions = db_session.query(PaperQuestion).filter(PaperQuestion.paper_id == paper_id).order_by(PaperQuestion.question_order).all()
        # 构造DataFrame
        data = []
        for pq in paper_questions:
            q = pq.question
            data.append({
                '题库名称\nquestion_bank_name': q.question_bank.name if q.question_bank else '',
                '试题ID\nquestion_id': q.id,
                '序号\nserial_number': str(pq.question_order) if pq.question_order else '',
                '认定点代码\nidentification_point_code': '',
                '题型代码\nquestion_type_code': q.question_type_code,
                '题号\nquestion_number': '',
                '试题（题干）\nquestion_stem': q.question_stem,
                '试题（选项 A）\nquestion_option_a': q.option_a,
                '试题（选项 B）\nquestion_option_b': q.option_b,
                '试题（选项 C）\nquestion_option_c': q.option_c,
                '试题（选项 D）\nquestion_option_d': q.option_d,
                '试题（选项 E）\nquestion_option_e': q.option_e,
                '【图】及位置\nimage_and_position': q.image_location,
                '正确答案\ncorrect_answer': q.correct_answer,
                '难度代码\ndifficulty_code': q.difficulty_code,
                '一致性代码\nconsistency_code': q.consistency_code,
                '解析\nexplanation': q.analysis,
                '分值\nscore_value': pq.score
            })
        df = pd.DataFrame(data)
        
        # 创建一个临时文件来存储Excel
        temp_dir = os.path.join(app.config['UPLOAD_FOLDER'], 'temp_export')
        os.makedirs(temp_dir, exist_ok=True)
        temp_file = os.path.join(temp_dir, 'temp_paper.xlsx')
        
        # 使用统一的样式模板
        from excel_exporter import apply_excel_template_style
        wb = apply_excel_template_style(df, temp_file, sheet_name='题库模板')
        
        # 读取文件内容到内存
        with open(temp_file, 'rb') as f:
            output = BytesIO(f.read())
        
        # 删除临时文件
        os.remove(temp_file)
        
        # 返回文件
        output.seek(0)
        paper_name_str = str(paper.name) if paper.name is not None else ''
        safe_paper_name = secure_filename(paper_name_str if paper_name_str else f"试卷_{paper_id}")
        return send_file(
            output,
            as_attachment=True,
            download_name=f'{safe_paper_name}.xlsx',
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
    except Exception as e:
        flash(f"导出Excel失败: {e}", "error")
        return redirect(url_for('view_paper', paper_id=paper_id))
    finally:
        close_db(db_session)

@app.route('/import-paper', methods=['GET', 'POST'])
def import_paper():
    """从Excel文件导入试卷"""
    if request.method == 'POST':
        if 'file' not in request.files:
            flash('没有文件部分', 'error')
            return redirect(request.url)
        file = request.files['file']
        if not file or not file.filename:
            flash('未选择文件', 'warning')
            return redirect(request.url)
        
        if allowed_file(file.filename):
            filename = secure_filename(file.filename)
            filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
            
            db_session = get_db()
            try:
                file.save(filepath)
                # 导入试卷
                paper_name = request.form.get('paper_name', '')
                if not paper_name:
                    paper_name = os.path.splitext(filename)[0]  # 使用文件名作为试卷名称
                
                # 创建新试卷
                paper = Paper(
                    name=paper_name,
                    description=request.form.get('description', ''),
                    total_score=float(request.form.get('total_score', 100)),
                    duration=int(request.form.get('duration', 120)),
                    difficulty_level=request.form.get('difficulty_level', '中等')
                )
                db_session.add(paper)
                db_session.flush()  # 获取paper.id
                
                # 读取Excel文件
                import pandas as pd
                try:
                    # 读取单行中文表头
                    df = pd.read_excel(filepath, dtype=str, engine='openpyxl')
                    df = df.fillna('')
                    
                    # 清理列名中的空格
                    df.columns = [col.strip() for col in df.columns]
                    
                    # 过滤掉第一行数据（可能是列名重复）
                    if not df.empty:
                        first_row = df.iloc[0]
                        # 检查第一行是否包含列名信息（中英文都检查）
                        invalid_values = ['question_bank_name', 'question_id', 'question_type_code', 
                                        '题库名称', '试题ID', '题型代码', 'bank_name', 'question_content', '题目内容']
                        # 检查第一行的所有值
                        first_row_values = [str(val).strip().lower() for val in first_row.values if str(val).strip()]
                        invalid_values_lower = [v.lower() for v in invalid_values]
                        
                        if any(val in invalid_values_lower for val in first_row_values):
                            df = df.iloc[1:].reset_index(drop=True)
                            print(f"检测到并跳过了第一行数据（包含列名信息）: {first_row_values}")
                    
                    # 标准化列名
                    standardized_columns = {}
                    for col in df.columns:
                        for std_col, aliases in EXPECTED_COLUMNS.items():
                            if col in aliases:
                                standardized_columns[col] = std_col
                                break
                    
                    # 重命名列
                    df = df.rename(columns=standardized_columns)
                    
                    # 导入题目
                    question_count = 0
                    for idx, row in df.iterrows():
                        question_id = row.get('试题ID\nQuestion ID', '')
                        if not question_id:
                            continue
                        
                        # 查找题目
                        question = db_session.query(Question).filter(Question.id == question_id).first()
                        if not question:
                            # 如果题目不存在，创建新题目
                            bank_name = row.get('题库名称\nQuestion Bank Name', '导入试卷题库')
                            # 查找或创建题库
                            bank = db_session.query(QuestionBank).filter(QuestionBank.题库名称 == bank_name).first()
                            if not bank:
                                bank = QuestionBank(题库名称=bank_name)
                                db_session.add(bank)
                                db_session.flush()
                            
                            # 创建新题目
                            question = Question(
                                id=question_id,
                                question_bank_id=bank.id,
                                question_type_code=row.get('题型代码\nQuestion Type Code', ''),
                                stem=row.get('试题（题干）\nQuestion Stem', ''),
                                option_a=row.get('试题（选项A）\nOption A', ''),
                                option_b=row.get('试题（选项B）\nOption B', ''),
                                option_c=row.get('试题（选项C）\nOption C', ''),
                                option_d=row.get('试题（选项D）\nOption D', ''),
                                option_e=row.get('试题（选项E）\nOption E', ''),
                                image_info=row.get('【图】及位置\nImage Location', ''),
                                correct_answer=row.get('正确答案\nCorrect Answer', ''),
                                difficulty_code=row.get('难度代码\nDifficulty Code', '3'),
                                consistency_code=row.get('一致性代码\nConsistency Code', ''),
                                analysis=row.get('解析\nAnalysis', '')
                            )
                            db_session.add(question)
                        
                        # 添加到试卷
                        question_order = int(row.get('序号\nSerial Number', question_count + 1))
                        paper_question = PaperQuestion(
                            paper_id=paper.id,
                            question_id=question.id,
                            question_order=question_order,
                            score=5.0,  # 默认分值
                            section_name=''
                        )
                        db_session.add(paper_question)
                        question_count += 1
                    
                    db_session.commit()
                    flash(f'成功导入试卷，包含 {question_count} 道题目！', 'success')
                    return redirect(url_for('view_paper', paper_id=paper.id))
                except Exception as e:
                    db_session.rollback()
                    flash(f'解析Excel文件失败: {e}', 'error')
            except Exception as e:
                flash(f'处理文件时发生错误: {e}', 'error')
            finally:
                close_db(db_session)
            
            return redirect(url_for('papers'))
    
    # GET请求，显示导入表单
    import_paper_template = """
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>导入试卷</title>
    <style>
        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            line-height: 1.6;
            color: #333;
            margin: 0;
            padding: 20px;
            background-color: #f5f7fa;
        }
        .container {
            max-width: 800px;
            margin: 0 auto;
            background: white;
            padding: 30px;
            border-radius: 10px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        }
        h1 {
            color: #2c3e50;
            margin-bottom: 20px;
            text-align: center;
        }
        .form-group {
            margin-bottom: 20px;
        }
        label {
            display: block;
            margin-bottom: 8px;
            font-weight: 600;
        }
        input[type="text"],
        input[type="number"],
        textarea,
        select {
            width: 100%;
            padding: 10px;
            border: 1px solid #ddd;
            border-radius: 4px;
            font-size: 16px;
        }
        .btn {
            display: inline-block;
            background: #3498db;
            color: white;
            border: none;
            padding: 10px 20px;
            border-radius: 4px;
            cursor: pointer;
            font-size: 16px;
            text-decoration: none;
        }
        .btn:hover {
            background: #2980b9;
        }
        .btn-secondary {
            background: #95a5a6;
        }
        .btn-secondary:hover {
            background: #7f8c8d;
        }
        .alert {
            padding: 15px;
            margin-bottom: 20px;
            border-radius: 4px;
        }
        .alert-info {
            background-color: #d9edf7;
            border-color: #bce8f1;
            color: #31708f;
        }
        .alert-warning {
            background-color: #fcf8e3;
            border-color: #faebcc;
            color: #8a6d3b;
        }
        .nav {
            display: flex;
            justify-content: center;
            margin-bottom: 30px;
        }
        .nav a {
            margin: 0 10px;
            text-decoration: none;
            color: #3498db;
            font-weight: 600;
        }
    </style>
</head>
<body>
    <div class="container">
        <h1>📥 导入试卷</h1>
        
        <div class="nav">
            <a href="/">🏠 返回首页</a>
            <a href="/papers">📋 试卷管理</a>
        </div>
        
        {% with messages = get_flashed_messages(with_categories=true) %}
            {% if messages %}
                {% for category, message in messages %}
                    <div class="alert alert-{{ category }}">{{ message }}</div>
                {% endfor %}
            {% endif %}
        {% endwith %}
        
        <div class="alert alert-info">
            <p>请上传符合格式的Excel文件，文件结构应与题库导入模板相同。</p>
            <p>您可以先<a href="{{ url_for('download_template') }}" target="_blank">下载题库模板</a>查看格式，或者从<a href="{{ url_for('papers') }}">试卷管理</a>页面导出现有试卷作为参考。</p>
        </div>
        
        <form method="POST" enctype="multipart/form-data">
            <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
            
            <div class="form-group">
                <label for="file">选择Excel文件 *</label>
                <input type="file" id="file" name="file" accept=".xlsx,.xls" required>
            </div>
            
            <div class="form-group">
                <label for="paper_name">试卷名称</label>
                <input type="text" id="paper_name" name="paper_name" placeholder="留空将使用文件名">
            </div>
            
            <div class="form-group">
                <label for="description">试卷描述</label>
                <textarea id="description" name="description" rows="3"></textarea>
            </div>
            
            <div class="form-group">
                <label for="total_score">总分</label>
                <input type="number" id="total_score" name="total_score" value="100" min="0" step="0.5">
            </div>
            
            <div class="form-group">
                <label for="duration">考试时长（分钟）</label>
                <input type="number" id="duration" name="duration" value="120" min="1">
            </div>
            
            <div class="form-group">
                <label for="difficulty_level">难度等级</label>
                <select id="difficulty_level" name="difficulty_level">
                    <option value="简单">简单</option>
                    <option value="中等" selected>中等</option>
                    <option value="困难">困难</option>
                </select>
            </div>
            
            <div style="text-align: center; margin-top: 30px;">
                <button type="submit" class="btn">📥 导入试卷</button>
                <a href="/" class="btn btn-secondary">取消</a>
            </div>
        </form>
    </div>
</body>
</html>
"""
    return render_template_string(import_paper_template)

@app.route('/export_papers_excel', methods=['POST'])
def export_papers_excel():
    """批量导出多套试卷到Excel文件，支持单sheet和多sheet格式"""
    import pandas as pd
    from excel_exporter import apply_excel_template_style
    db_session = None
    try:
        db_session = get_db()
        paper_ids = request.form.get('paper_ids', '')
        export_format = request.form.get('format', 'multi')  # multi: 多sheet, single: 单sheet
        
        if not paper_ids:
            flash('未选择试卷', 'error')
            return redirect(url_for('papers'))
        paper_ids = [pid.strip() for pid in paper_ids.split(',') if pid.strip()]
        if not paper_ids:
            flash('未选择试卷', 'error')
            return redirect(url_for('papers'))
        
        # 创建临时目录
        temp_dir = os.path.join(app.config['UPLOAD_FOLDER'], 'temp_export')
        os.makedirs(temp_dir, exist_ok=True)
        
        if export_format == 'single':
            # 单sheet模式：所有试卷数据合并到一个sheet，按顺序排列
            all_data = []
            
            for pid in paper_ids:
                paper = db_session.query(Paper).filter(Paper.id == pid).first()
                if not paper:
                    continue
                    
                paper_questions = db_session.query(PaperQuestion).filter(
                    PaperQuestion.paper_id == pid
                ).order_by(PaperQuestion.question_order).all()
                
                # 添加试卷标题行
                all_data.append({
                    '题库名称': f"=== {paper.name} ===",
                    '试题ID': '',
                    '序号': '',
                    '认定点代码': '',
                    '题型代码': '',
                    '题号': '',
                    '试题（题干）': f"总分：{paper.total_score}分，时长：{paper.duration}分钟",
                    '试题（选项A）': '',
                    '试题（选项B）': '',
                    '试题（选项C）': '',
                    '试题（选项D）': '',
                    '试题（选项E）': '',
                    '【图】及位置': '',
                    '正确答案': '',
                    '难度代码': '',
                    '一致性代码': '',
                    '解析': '',
                    '分值': ''
                })
                
                # 添加题目数据（每套试卷序号从1开始）
                for idx, pq in enumerate(paper_questions, start=1):
                    q = pq.question
                    all_data.append({
                        '题库名称': q.question_bank.name if q.question_bank else '',
                        '试题ID': q.id,
                        '序号': str(idx),
                        '认定点代码': '',
                        '题型代码': q.question_type_code,
                        '题号': '',
                        '试题（题干）': q.question_stem,
                        '试题（选项A）': q.option_a,
                        '试题（选项B）': q.option_b,
                        '试题（选项C）': q.option_c,
                        '试题（选项D）': q.option_d,
                        '试题（选项E）': q.option_e,
                        '【图】及位置': q.image_location,
                        '正确答案': q.correct_answer,
                        '难度代码': q.difficulty_code,
                        '一致性代码': q.consistency_code,
                        '解析': q.analysis,
                        '分值': pq.score
                    })
                
                # 添加空行分隔
                all_data.append({
                    '题库名称': '',
                    '试题ID': '',
                    '序号': '',
                    '认定点代码': '',
                    '题型代码': '',
                    '题号': '',
                    '试题（题干）': '',
                    '试题（选项A）': '',
                    '试题（选项B）': '',
                    '试题（选项C）': '',
                    '试题（选项D）': '',
                    '试题（选项E）': '',
                    '【图】及位置': '',
                    '正确答案': '',
                    '难度代码': '',
                    '一致性代码': '',
                    '解析': '',
                    '分值': ''
                })
            
            # 应用Excel模板样式并导出
            df = pd.DataFrame(all_data)
            temp_file = os.path.join(temp_dir, 'batch_papers_single.xlsx')
            apply_excel_template_style(df, temp_file, sheet_name="批量导出试卷")
            
            # 读取文件内容到内存
            with open(temp_file, 'rb') as f:
                output = BytesIO(f.read())
            
            # 删除临时文件
            os.remove(temp_file)
            
            # 返回文件
            output.seek(0)
            return send_file(
                output,
                as_attachment=True,
                download_name='批量导出试卷_单页面.xlsx',
                mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            )
        
        else:
            # 多sheet模式：每套试卷一个工作表（原有逻辑）
            temp_file = os.path.join(temp_dir, 'temp_papers.xlsx')
            wb = None
            
            for idx, pid in enumerate(paper_ids):
                paper = db_session.query(Paper).filter(Paper.id == pid).first()
                if not paper:
                    continue
                paper_questions = db_session.query(PaperQuestion).filter(PaperQuestion.paper_id == pid).order_by(PaperQuestion.question_order).all()
                data = []
                for idx, pq in enumerate(paper_questions, start=1):
                    q = pq.question
                    seq = pq.question_order if pq.question_order else idx
                    data.append({
                        '题库名称': q.question_bank.name if q.question_bank else '',
                        '试题ID': q.id,
                        '序号': str(seq),
                        '认定点代码': '',
                        '题型代码': q.question_type_code,
                        '题号': '',
                        '试题（题干）': q.question_stem,
                        '试题（选项A）': q.option_a,
                        '试题（选项B）': q.option_b,
                        '试题（选项C）': q.option_c,
                        '试题（选项D）': q.option_d,
                        '试题（选项E）': q.option_e,
                        '【图】及位置': q.image_location,
                        '正确答案': q.correct_answer,
                        '难度代码': q.difficulty_code,
                        '一致性代码': q.consistency_code,
                        '解析': q.analysis,
                        '分值': pq.score
                    })
                if data:
                    df = pd.DataFrame(data)
                    sheet_name = paper.name if paper.name else f"试卷{idx+1}"
                    
                    # 确保sheet名称唯一，避免重复
                    base_name = sheet_name[:25]  # 预留空间给后缀
                    unique_name = base_name
                    counter = 1
                    
                    # 检查工作簿中是否已存在同名sheet
                    if wb:
                        existing_sheets = wb.sheetnames
                        while unique_name in existing_sheets:
                            unique_name = f"{base_name}_{counter}"
                            counter += 1
                            if len(unique_name) > 31:
                                base_name = base_name[:31-len(f"_{counter}")-1]
                                unique_name = f"{base_name}_{counter}"
                    
                    # Excel sheet名不能超过31字符
                    unique_name = unique_name[:31]
                    
                    # 使用统一的样式模板，复用同一个工作簿
                    wb = apply_excel_template_style(df, None, sheet_name=unique_name, workbook=wb)
            
            if wb:
                # 保存到临时文件
                wb.save(temp_file)
                
                # 读取文件内容到内存
                with open(temp_file, 'rb') as f:
                    output = BytesIO(f.read())
                
                # 删除临时文件
                os.remove(temp_file)
                
                # 返回文件
                output.seek(0)
                return send_file(
                    output,
                    as_attachment=True,
                    download_name='批量导出试卷_多页面.xlsx',
                    mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                )
            else:
                flash('没有可导出的试卷数据', 'error')
                return redirect(url_for('papers'))
            
    except Exception as e:
        flash(f'批量导出Excel失败: {e}', 'error')
        return redirect(url_for('papers'))
    finally:
        close_db(db_session)

@app.route('/export_papers_repeat_report', methods=['POST'])
def export_papers_repeat_report():
    """导出多套试卷的重复率验证报告为Excel文件（汇总、详细、矩阵）
    - 输入：`paper_ids`（逗号分隔的试卷ID列表），`repeat_limit`（重复率限制，默认0.08）
    - 输出：Excel文件，包含三张工作表：
      1) 汇总：总套数、重复率限制、是否全部满足、最大重复率、不满足对数、生成时间
      2) 详细：逐对试卷的重复率统计（试卷A、试卷B、重复题数、A题数、B题数、重复率、是否符合）
      3) 矩阵：试卷名称为行列，单元格显示两两重复率百分比
    """
    db_session = None
    try:
        db_session = get_db()
        paper_ids_str = request.form.get('paper_ids', '').strip()
        repeat_limit_str = request.form.get('repeat_limit', '0.08').strip()
        try:
            repeat_limit = float(repeat_limit_str)
        except Exception:
            repeat_limit = 0.08
        if not paper_ids_str:
            flash('未选择试卷', 'error')
            return redirect(url_for('papers'))
        paper_ids = [pid.strip() for pid in paper_ids_str.split(',') if pid.strip()]
        if not paper_ids:
            flash('未选择试卷', 'error')
            return redirect(url_for('papers'))

        # 计算重复率
        generator = PaperGenerator(db_session)
        repeat_rates = generator.calculate_papers_repeat_rates(paper_ids)

        # 试卷名称列表（保持选择顺序）
        papers = []
        for pid in paper_ids:
            paper = db_session.query(Paper).filter(Paper.id == pid).first()
            if paper:
                papers.append({'id': pid, 'name': paper.name})

        # 汇总统计
        total_sets = len(papers)
        max_rate = max((r['repeat_rate'] for r in repeat_rates), default=0)
        not_ok_pairs = [r for r in repeat_rates if r['repeat_rate'] > repeat_limit]
        all_ok = len(not_ok_pairs) == 0

        # 生成Excel
        wb = Workbook()
        # 汇总表
        ws_summary = wb.active
        ws_summary.title = '汇总'
        ws_summary.append(['总套数', '重复率限制', '是否全部满足', '最大重复率', '不满足对数', '生成时间'])
        ws_summary.append([
            total_sets,
            f"{repeat_limit:.2%}",
            '是' if all_ok else '否',
            f"{max_rate:.2%}",
            len(not_ok_pairs),
            datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        ])
        ws_summary.append([])
        ws_summary.append(['试卷列表'])
        for p in papers:
            ws_summary.append([p['name']])

        # 详细表
        ws_detail = wb.create_sheet('详细对比')
        ws_detail.append(['试卷A', '试卷B', '重复题数', 'A题数', 'B题数', '重复率', '是否符合'])
        for r in repeat_rates:
            ws_detail.append([
                r['paper1_name'],
                r['paper2_name'],
                r.get('common_count', 0),
                r.get('paper1_count', 0),
                r.get('paper2_count', 0),
                f"{r['repeat_rate']:.2%}",
                '是' if r['repeat_rate'] <= repeat_limit else '否'
            ])

        # 矩阵表
        ws_matrix = wb.create_sheet('重复率矩阵')
        names = [p['name'] for p in papers]
        # 表头
        ws_matrix.append([''] + names)
        # 构建速查字典
        rate_map = {}
        for r in repeat_rates:
            k1 = (r['paper1_name'], r['paper2_name'])
            k2 = (r['paper2_name'], r['paper1_name'])
            rate_map[k1] = r['repeat_rate']
            rate_map[k2] = r['repeat_rate']
        # 填充矩阵
        for i, name_i in enumerate(names):
            row = [name_i]
            for j, name_j in enumerate(names):
                if i == j:
                    row.append('-')
                else:
                    rate = rate_map.get((name_i, name_j), 0.0)
                    row.append(f"{rate:.2%}")
            ws_matrix.append(row)

        # 列宽简调整
        for ws in [ws_summary, ws_detail, ws_matrix]:
            for col in ['A','B','C','D','E','F','G','H','I','J']:
                if col in ws.column_dimensions:
                    ws.column_dimensions[col].width = 18

        # 输出文件
        output = BytesIO()
        wb.save(output)
        output.seek(0)
        filename = f"试卷重复率验证报告_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        return send_file(
            output,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
    except Exception as e:
        flash(f'导出重复率报告失败: {e}', 'error')
        return redirect(url_for('papers'))
    finally:
        close_db(db_session)

@app.route('/banks', methods=['GET', 'POST'])
def manage_banks():
    """题库管理页面，显示题库列表和处理新增题库"""
    db_session = get_db()
    try:
        if request.method == 'POST':
            bank_name = request.form.get('bank_name', '').strip()
            if not bank_name:
                flash('题库名称不能为空', 'error')
            else:
                # 检查题库名称是否已存在
                existing_bank = db_session.query(QuestionBank).filter_by(题库名称=bank_name).first()
                if existing_bank:
                    flash(f'题库名称 "{bank_name}" 已存在', 'error')
                else:
                    # 创建新题库
                    new_bank = QuestionBank(题库名称=bank_name)
                    db_session.add(new_bank)
                    db_session.commit()
                    flash(f'题库 "{bank_name}" 创建成功', 'success')
        
        # 获取题库列表及其统计信息
        banks = []
        for bank in db_session.query(QuestionBank).order_by(QuestionBank.题库名称).all():
            # 获取该题库的题目数量
            question_count = db_session.query(Question).filter(Question.question_bank_id == bank.id).count()
            
            # 构建题库信息字典
            bank_info = {
                'id': bank.id,
                'name': bank.题库名称,
                'question_count': question_count
            }
            banks.append(bank_info)
        
        return render_template_string(banks_template, banks=banks)
    except Exception as e:
        db_session.rollback()
        flash(f'操作失败：{e}', 'error')
        return render_template_string(banks_template, banks=[])
    finally:
        close_db(db_session)

@app.route('/bank/<bank_id>/delete', methods=['POST'])
def delete_bank(bank_id):
    """删除题库及其下所有题目"""
    db_session = get_db()
    try:
        bank = db_session.query(QuestionBank).filter_by(id=bank_id).first()
        if not bank:
            flash('题库不存在。', 'error')
        else:
            db_session.delete(bank)
            db_session.commit()
            flash(f'题库 "{bank.题库名称}" 及其下所有题目已删除。', 'success')
    except Exception as e:
        db_session.rollback()
        flash(f'删除题库失败：{e}', 'error')
    finally:
        close_db(db_session)
    return redirect(url_for('manage_banks'))

@app.route('/bank/<bank_id>/questions', methods=['GET', 'POST'])
def manage_bank_questions(bank_id):
    """管理题库中的试题，包括查看、添加、编辑和删除试题"""
    db_session = get_db()
    try:
        # 查找题库
        bank = db_session.query(QuestionBank).filter_by(id=bank_id).first()
        if not bank:
            flash('题库不存在', 'error')
            return redirect(url_for('manage_banks'))
        
        if request.method == 'POST':
            action = request.form.get('action')
            
            if action == 'add':
                # 添加新试题
                question_type_code = request.form.get('题型代码')
                question_type_name = request.form.get('question_type_name')
                question_content = request.form.get('question_content')
                question_answer = request.form.get('question_answer')
                question_analysis = request.form.get('question_analysis')
                knowledge_point = request.form.get('knowledge_point')
                difficulty = request.form.get('difficulty')
                
                if not all([question_type_code, question_type_name, question_content]):
                    flash('题型代码、题型名称和题目内容不能为空', 'error')
                else:
                    new_question = Question(
                        question_bank_id=bank_id,
                        question_type_code=question_type_code,
                        question_type_name=question_type_name,
                        question_content=question_content,
                        question_answer=question_answer,
                        question_analysis=question_analysis,
                        knowledge_point=knowledge_point,
                        difficulty=difficulty
                    )
                    db_session.add(new_question)
                    db_session.commit()
                    flash('试题添加成功', 'success')
            
            elif action == 'edit':
                # 编辑试题
                question_id = request.form.get('question_id')
                question = db_session.query(Question).filter_by(id=question_id, question_bank_id=bank_id).first()
                
                if not question:
                    flash('试题不存在', 'error')
                else:
                    question.question_type_code = request.form.get('题型代码')
                    question.question_type_name = request.form.get('question_type_name')
                    question.question_content = request.form.get('question_content')
                    question.question_answer = request.form.get('question_answer')
                    question.question_analysis = request.form.get('question_analysis')
                    question.knowledge_point = request.form.get('knowledge_point')
                    question.difficulty = request.form.get('difficulty')
                    
                    db_session.commit()
                    flash('试题更新成功', 'success')
            
            elif action == 'delete':
                # 删除试题
                question_id = request.form.get('question_id')
                question = db_session.query(Question).filter_by(id=question_id, question_bank_id=bank_id).first()
                
                if not question:
                    flash('试题不存在', 'error')
                else:
                    db_session.delete(question)
                    db_session.commit()
                    flash('试题删除成功', 'success')
        
        # 分页参数
        page = request.args.get('page', 1, type=int)
        per_page = 10  # 每页显示10道题目
        
        # 获取该题库下的试题总数
        total_questions = db_session.query(Question).filter_by(question_bank_id=bank_id).count()
        
        # 计算分页信息
        total_pages = (total_questions + per_page - 1) // per_page
        offset = (page - 1) * per_page
        
        # 获取当前页的试题
        questions = db_session.query(Question).filter_by(question_bank_id=bank_id).offset(offset).limit(per_page).all()
        
        # 分页信息
        pagination = {
            'page': page,
            'per_page': per_page,
            'total': total_questions,
            'total_pages': total_pages,
            'has_prev': page > 1,
            'has_next': page < total_pages,
            'prev_num': page - 1 if page > 1 else None,
            'next_num': page + 1 if page < total_pages else None
        }
        
        return render_template_string(bank_questions_template, bank=bank, questions=questions, pagination=pagination)
    except Exception as e:
        db_session.rollback()
        flash(f'操作失败：{e}', 'error')
        return redirect(url_for('manage_banks'))
    finally:
        close_db(db_session)

@app.route('/bank/<bank_id>/question/<question_id>', methods=['GET'])
def view_question(bank_id, question_id):
    """查看单个试题详情"""
    db_session = get_db()
    try:
        # 查找题库和试题
        bank = db_session.query(QuestionBank).filter_by(id=bank_id).first()
        question = db_session.query(Question).filter_by(id=question_id, question_bank_id=bank_id).first()
        
        if not bank or not question:
            flash('题库或试题不存在', 'error')
            return redirect(url_for('manage_banks'))
        
        return render_template_string(question_detail_template, bank=bank, question=question)
    except Exception as e:
        flash(f'操作失败：{e}', 'error')
        return redirect(url_for('manage_bank_questions', bank_id=bank_id))
    finally:
        close_db(db_session)


@app.route('/database-admin', methods=['GET'])
def database_admin():
    """数据库管理页面（中文/English）
    - 列出所有题库名称、总题量、已用/未用题量
    - 展开查看题库下各题型的数量（总/已用/未用）
    - 支持按题库名称搜索（GET 参数 q）
    - 所有统计通过 SQLAlchemy ORM 聚合查询完成
    """
    db = get_db()
    try:
        # 搜索关键词（按题库名称模糊匹配）
        raw_q = request.args.get('q', '')
        search_query = sanitize_input(raw_q)

        banks_query = db.query(QuestionBank)
        if search_query:
            banks_query = banks_query.filter(QuestionBank.题库名称.like(f"%{search_query}%"))
        banks_list = banks_query.order_by(QuestionBank.题库名称).all()

        banks_stats = []
        if banks_list:
            bank_ids = [b.id for b in banks_list]

            # 预取聚合统计，减少 N+1 查询
            total_rows = db.query(Question.question_bank_id, func.count(Question.id).label('cnt')) \
                .filter(Question.question_bank_id.in_(bank_ids)) \
                .group_by(Question.question_bank_id).all()
            used_rows = db.query(Question.question_bank_id, func.count(Question.id).label('cnt')) \
                .filter(Question.question_bank_id.in_(bank_ids), Question.is_used == True) \
                .group_by(Question.question_bank_id).all()
            type_total_rows = db.query(Question.question_bank_id, Question.question_type_code, func.count(Question.id).label('cnt')) \
                .filter(Question.question_bank_id.in_(bank_ids)) \
                .group_by(Question.question_bank_id, Question.question_type_code).all()
            type_used_rows = db.query(Question.question_bank_id, Question.question_type_code, func.count(Question.id).label('cnt')) \
                .filter(Question.question_bank_id.in_(bank_ids), Question.is_used == True) \
                .group_by(Question.question_bank_id, Question.question_type_code).all()

            # 构建快速索引字典
            total_map = {bid: cnt for (bid, cnt) in total_rows}
            used_map = {bid: cnt for (bid, cnt) in used_rows}

            type_total_map = {}
            for bid, tcode, cnt in type_total_rows:
                type_total_map.setdefault(bid, {})[tcode] = cnt

            type_used_map = {}
            for bid, tcode, cnt in type_used_rows:
                type_used_map.setdefault(bid, {})[tcode] = cnt

            # 构建页面展示数据
            for b in banks_list:
                total = int(total_map.get(b.id, 0) or 0)
                used = int(used_map.get(b.id, 0) or 0)
                unused = total - used

                # 题型明细
                types_detail = []
                type_codes = sorted(list((type_total_map.get(b.id, {}) or {}).keys()))
                for code in type_codes:
                    t_total = int(type_total_map[b.id].get(code, 0) or 0)
                    t_used = int((type_used_map.get(b.id, {}) or {}).get(code, 0) or 0)
                    t_unused = t_total - t_used
                    types_detail.append({
                        'code': code,
                        'total': t_total,
                        'used': t_used,
                        'unused': t_unused
                    })

                banks_stats.append({
                    'bank': {
                        'id': b.id,
                        'name': b.题库名称,
                        'total': total,
                        'used': used,
                        'unused': unused
                    },
                    'types': types_detail
                })

        return render_template_string(
            database_admin_template,
            banks_stats=banks_stats,
            search_query=search_query
        )
    except Exception as e:
        flash(f"加载数据库管理页面失败：{e}", "error")
        return render_template_string(
            database_admin_template,
            banks_stats=[],
            search_query=""
        )
    finally:
        close_db(db)

@app.route('/export_papers_word', methods=['POST'])
def export_papers_word():
    """批量导出多套试卷到Word文件，支持合并和独立文件格式"""
    from docx import Document
    import zipfile
    db_session = None
    try:
        db_session = get_db()
        paper_ids = request.form.get('paper_ids', '')
        export_format = request.form.get('format', 'merge')  # merge: 合并, separate: 独立文件
        
        if not paper_ids:
            flash('未选择试卷', 'error')
            return redirect(url_for('papers'))
        paper_ids = [pid.strip() for pid in paper_ids.split(',') if pid.strip()]
        if not paper_ids:
            flash('未选择试卷', 'error')
            return redirect(url_for('papers'))
        
        # 创建临时目录
        temp_dir = os.path.join(app.config['UPLOAD_FOLDER'], 'temp_export')
        os.makedirs(temp_dir, exist_ok=True)
        
        if export_format == 'separate':
            # 独立文件模式：每套试卷一个独立的Word文件，打包成ZIP下载
            zip_filename = os.path.join(temp_dir, 'batch_papers_word.zip')
            
            with zipfile.ZipFile(zip_filename, 'w', zipfile.ZIP_DEFLATED) as zipf:
                for pid in paper_ids:
                    paper = db_session.query(Paper).filter(Paper.id == pid).first()
                    if not paper:
                        continue
                    
                    generator = PaperGenerator(db_session)
                    try:
                        # 生成单个Word文件
                        doc_buffer = generator.export_paper_to_docx(pid)
                        doc_buffer.seek(0)
                        
                        # 创建安全的文件名
                        safe_name = "".join(c for c in paper.name if c.isalnum() or c in (' ', '-', '_')).rstrip()
                        if not safe_name:
                            safe_name = f"试卷_{pid}"
                        word_filename = f"{safe_name}.docx"
                        
                        # 将Word文件添加到ZIP中
                        zipf.writestr(word_filename, doc_buffer.getvalue())
                        
                    except Exception as e:
                        flash(f'导出试卷 {paper.name if paper else pid} 失败: {e}', 'error')
            
            # 读取ZIP文件内容到内存
            with open(zip_filename, 'rb') as f:
                zip_output = BytesIO(f.read())
            
            # 删除临时ZIP文件
            os.remove(zip_filename)
            
            # 返回ZIP文件
            zip_output.seek(0)
            return send_file(
                zip_output,
                as_attachment=True,
                download_name='批量导出试卷_独立文件.zip',
                mimetype='application/zip'
            )
        
        else:
            # 合并模式：所有试卷合并到一个Word文件（原有逻辑）
            doc = Document()
            for idx, pid in enumerate(paper_ids):
                generator = PaperGenerator(db_session)
                try:
                    sub_doc = generator.export_paper_to_docx(pid)
                    sub_doc.seek(0)
                    sub = Document(sub_doc)
                    if idx > 0:
                        doc.add_page_break()
                    for element in sub.element.body:
                        doc.element.body.append(element)
                except Exception as e:
                    flash(f'导出试卷 {pid} 失败: {e}', 'error')
            
            output = BytesIO()
            doc.save(output)
            output.seek(0)
            return send_file(
                output,
                as_attachment=True,
                download_name='批量导出试卷_合并文件.docx',
                mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
            )
            
    except Exception as e:
        flash(f'批量导出Word失败: {e}', 'error')
        return redirect(url_for('papers'))
    finally:
        close_db(db_session)

@app.route('/delete_papers', methods=['POST'])
def delete_papers():
    """批量删除试卷"""
    db_session = None
    try:
        db_session = get_db()
        paper_ids = request.form.get('paper_ids', '')
        if not paper_ids:
            flash('未选择试卷', 'error')
            return redirect(url_for('papers'))
        paper_ids = [pid.strip() for pid in paper_ids.split(',') if pid.strip()]
        if not paper_ids:
            flash('未选择试卷', 'error')
            return redirect(url_for('papers'))
        deleted = 0
        for pid in paper_ids:
            paper = db_session.query(Paper).filter(Paper.id == pid).first()
            if paper:
                db_session.delete(paper)
                deleted += 1
        db_session.commit()
        flash(f'成功删除 {deleted} 套试卷', 'success')
    except Exception as e:
        flash(f'批量删除失败: {e}', 'error')
    finally:
        close_db(db_session)
    return redirect(url_for('papers'))

@app.route('/export-excel', methods=['GET'])
def handle_export_excel():
    """导出题库为Excel文件"""
    db = get_db()
    try:
        # 生成唯一的文件名
        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = os.path.join(app.config['UPLOAD_FOLDER'], f'questions_export_{timestamp}.xlsx')
        
        # 导出题库
        count = export_db_questions_to_excel(db, output_path)
        
        if count > 0:
            # 返回文件下载
            return send_file(
                output_path,
                mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                as_attachment=True,
                download_name=f'题库导出_{timestamp}.xlsx'
            )
        else:
            flash("题库中没有题目可导出。", "warning")
            return redirect(url_for('index'))
            
    except Exception as e:
        flash(f"导出题库失败: {e}", "error")
        return redirect(url_for('index'))
    finally:
        close_db(db)

@app.route('/restart_system', methods=['POST'])
def restart_system():
    """系统重启路由"""
    try:
        import os
        import sys
        flash("系统正在重启，请稍候...", "success")
        # 使用os.execv重启当前进程
        os.execv(sys.executable, ['python'] + sys.argv)
    except Exception as e:
        flash(f"重启失败: {e}", "error")
        return redirect(url_for('index'))

# ==================== 运行环境调试路由 ====================
@app.route('/debug/env')
def debug_env():
    """显示当前运行时的关键路径配置，便于核对持久化是否正确"""
    try:
        db_url = DATABASE_URL
        db_file = db_url.replace('sqlite:///', '')
        exe_dir = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else r"d:\\68-PHRL_question_bank"
        upload_dir = app.config.get('UPLOAD_FOLDER')
        error_dir = os.path.join(exe_dir, 'error_reports')
        template_path = os.path.join(exe_dir, 'templates', '题库模板.xlsx')
        html = f"""
        <html><body>
        <h2>运行环境调试</h2>
        <p><strong>IS_FROZEN:</strong> {getattr(sys, 'frozen', False)}</p>
        <p><strong>EXE目录:</strong> {exe_dir}</p>
        <p><strong>数据库URL:</strong> {db_url}</p>
        <p><strong>数据库文件:</strong> {db_file} (存在: {os.path.exists(db_file)})</p>
        <p><strong>uploads目录:</strong> {upload_dir} (存在: {os.path.exists(upload_dir)})</p>
        <p><strong>error_reports目录:</strong> {error_dir} (存在: {os.path.exists(error_dir)})</p>
        <p><strong>模板文件:</strong> {template_path} (存在: {os.path.exists(template_path)})</p>
        </body></html>
        """
        return html
    except Exception as e:
        return f"调试环境读取失败: {e}", 500

# ==================== 查重功能路由 ====================
from duplicate_service import DuplicateService

# 全局查重服务实例
_duplicate_service = None

def get_duplicate_service():
    """获取查重服务实例，传入数据库会话"""
    global _duplicate_service
    if _duplicate_service is None:
        db = SessionLocal()
        _duplicate_service = DuplicateService(app.config['UPLOAD_FOLDER'], db_session=db)
    return _duplicate_service

@app.route('/duplicate')
def duplicate_management():
    """查重管理页面"""
    return render_template_string(duplicate_template)

@app.route('/duplicate/upload', methods=['POST'])
def duplicate_upload():
    """文件上传接口"""
    try:
        if 'file' not in request.files:
            return jsonify({'success': False, 'message': '未选择文件'})
        
        file = request.files['file']
        if file.filename == '':
            return jsonify({'success': False, 'message': '未选择文件'})
        
        if not allowed_file(file.filename):
            return jsonify({'success': False, 'message': '文件格式不支持，请上传Excel文件'})
        
        # 保存文件
        filename = secure_filename(file.filename)
        timestamp = int(time.time())
        unique_filename = f"{timestamp}_{filename}"
        file_path = os.path.join(app.config['UPLOAD_FOLDER'], unique_filename)
        file.save(file_path)
        
        return jsonify({
            'success': True, 
            'message': '文件上传成功',
            'file_path': file_path,
            'filename': unique_filename
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'上传失败: {str(e)}'})

@app.route('/duplicate/check', methods=['POST'])
def duplicate_check():
    """执行查重检测"""
    try:
        data = request.get_json()
        file_path = data.get('file_path')
        check_mode = data.get('check_mode', 'single')  # single 或 double
        detection_mode = data.get('detection_mode', 'smart')  # stem_only, options_only, complete, smart
        stem_threshold = float(data.get('stem_threshold', 0.8))
        options_threshold = float(data.get('options_threshold', 0.8))
        
        if not file_path or not os.path.exists(file_path):
            return jsonify({'success': False, 'message': '文件不存在'})
        
        # 启动异步查重任务
        duplicate_service = get_duplicate_service()
        task_id = duplicate_service.start_duplicate_check(
            file_path=file_path,
            check_mode=check_mode,
            detection_mode=detection_mode,
            stem_threshold=stem_threshold,
            options_threshold=options_threshold
        )
        
        return jsonify({
            'success': True,
            'message': '查重任务已启动',
            'task_id': task_id
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'启动查重失败: {str(e)}'})

@app.route('/duplicate/progress/<task_id>')
def duplicate_progress(task_id):
    """查询进度"""
    try:
        duplicate_service = get_duplicate_service()
        progress = duplicate_service.get_progress(task_id)
        return jsonify(progress)
    except Exception as e:
        return jsonify({'success': False, 'message': f'获取进度失败: {str(e)}'})

@app.route('/duplicate/download/<task_id>')
def duplicate_download(task_id):
    """下载结果"""
    try:
        duplicate_service = get_duplicate_service()
        result_file = duplicate_service.get_result_file(task_id)
        if result_file and os.path.exists(result_file):
            return send_file(result_file, as_attachment=True)
        else:
            flash('结果文件不存在或已被删除', 'error')
            return redirect(url_for('duplicate_management'))
    except Exception as e:
        flash(f'下载失败: {str(e)}', 'error')
        return redirect(url_for('duplicate_management'))

@app.route('/duplicate/stop/<task_id>', methods=['POST'])
def duplicate_stop(task_id):
    """停止查重任务"""
    try:
        duplicate_service = get_duplicate_service()
        result = duplicate_service.stop_task(task_id)
        return jsonify(result)
    except Exception as e:
        return jsonify({'success': False, 'message': f'停止任务失败: {str(e)}'})

@app.route('/duplicate/compare-upload', methods=['POST'])
def duplicate_compare_upload():
    """AB表对比文件上传接口"""
    try:
        if 'file_a' not in request.files or 'file_b' not in request.files:
            return jsonify({'success': False, 'message': '请选择A表和B表文件'})
        
        file_a = request.files['file_a']
        file_b = request.files['file_b']
        
        if file_a.filename == '' or file_b.filename == '':
            return jsonify({'success': False, 'message': '请选择A表和B表文件'})
        
        if not allowed_file(file_a.filename) or not allowed_file(file_b.filename):
            return jsonify({'success': False, 'message': '文件格式不支持，请上传Excel文件'})
        
        # 保存A表文件
        filename_a = secure_filename(file_a.filename)
        timestamp = int(time.time())
        unique_filename_a = f"{timestamp}_A_{filename_a}"
        file_path_a = os.path.join(app.config['UPLOAD_FOLDER'], unique_filename_a)
        file_a.save(file_path_a)
        
        # 保存B表文件
        filename_b = secure_filename(file_b.filename)
        unique_filename_b = f"{timestamp}_B_{filename_b}"
        file_path_b = os.path.join(app.config['UPLOAD_FOLDER'], unique_filename_b)
        file_b.save(file_path_b)
        
        return jsonify({
            'success': True, 
            'message': 'A表和B表文件上传成功',
            'file_path_a': file_path_a,
            'file_path_b': file_path_b,
            'filename_a': unique_filename_a,
            'filename_b': unique_filename_b
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'上传失败: {str(e)}'})

@app.route('/duplicate/compare', methods=['POST'])
def duplicate_compare():
    """执行AB表对比查重"""
    try:
        data = request.get_json()
        file_path_a = data.get('file_path_a')
        file_path_b = data.get('file_path_b')
        detection_mode = data.get('detection_mode', 'smart')
        stem_threshold = float(data.get('stem_threshold', 0.8))
        options_threshold = float(data.get('options_threshold', 0.8))
        
        if not file_path_a or not file_path_b:
            return jsonify({'success': False, 'message': 'A表和B表文件路径不能为空'})
        
        if not os.path.exists(file_path_a) or not os.path.exists(file_path_b):
            return jsonify({'success': False, 'message': 'A表或B表文件不存在'})
        
        # 启动异步AB表对比任务
        duplicate_service = get_duplicate_service()
        task_id = duplicate_service.start_table_compare(
            file_path_a=file_path_a,
            file_path_b=file_path_b,
            detection_mode=detection_mode,
            stem_threshold=stem_threshold,
            options_threshold=options_threshold
        )
        
        return jsonify({
            'success': True,
            'message': 'AB表对比任务已启动',
            'task_id': task_id
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'启动AB表对比失败: {str(e)}'})

@app.route('/duplicate/banks')
def duplicate_banks():
    """获取题库列表"""
    try:
        db = get_db()
        banks = db.query(QuestionBank).all()
        
        bank_list = []
        for bank in banks:
            question_count = db.query(Question).filter(Question.question_bank_id == bank.id).count()
            bank_list.append({
                'id': bank.id,
                'name': bank.name,
                'question_count': question_count
            })
        
        return jsonify({
            'success': True,
            'banks': bank_list
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'获取题库列表失败: {str(e)}'})
    finally:
        if 'db' in locals():
            db.close()

@app.route('/duplicate/bank-check', methods=['POST'])
def duplicate_bank_check():
    """执行题库查重"""
    try:
        data = request.get_json()
        bank_id = data.get('bank_id')
        detection_mode = data.get('detection_mode', 'smart')
        stem_threshold = float(data.get('stem_threshold', 0.8))
        options_threshold = float(data.get('options_threshold', 0.8))
        
        if not bank_id:
            return jsonify({'success': False, 'message': '题库ID不能为空'})
        
        # 启动异步题库查重任务
        duplicate_service = get_duplicate_service()
        task_id = duplicate_service.start_bank_check(
            bank_id=bank_id,
            detection_mode=detection_mode,
            stem_threshold=stem_threshold,
            options_threshold=options_threshold
        )
        
        return jsonify({
            'success': True,
            'message': '题库查重任务已启动',
            'task_id': task_id
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'启动题库查重失败: {str(e)}'})

# 查重管理页面模板
duplicate_template = """
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>查重管理 - 题库管理系统 - 测试版本</title>
    <style>
        body { 
            font-family: 'Microsoft YaHei', sans-serif; 
            margin: 20px; 
            background-color: #f5f5f5;
        }
        .container {
            max-width: 1200px;
            margin: 0 auto;
            background: white;
            padding: 20px;
            border-radius: 8px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        }
        .header {
            text-align: center;
            margin-bottom: 30px;
            padding-bottom: 20px;
            border-bottom: 2px solid #007bff;
        }
        .nav-tabs {
            display: flex;
            justify-content: center;
            margin-bottom: 30px;
            border-bottom: 1px solid #dee2e6;
        }
        .nav-tabs .nav-link {
            border: 1px solid transparent;
            border-top-left-radius: 0.25rem;
            border-top-right-radius: 0.25rem;
            padding: 0.5rem 1rem;
            margin-right: 5px;
            color: #495057;
            text-decoration: none;
            font-weight: 500;
        }
        .nav-tabs .nav-link:hover {
            border-color: #e9ecef #e9ecef #dee2e6;
        }
        .nav-tabs .nav-link.active {
            color: #007bff;
            background-color: #fff;
            border-color: #dee2e6 #dee2e6 #fff;
        }
        .upload-section {
            background: #f8f9fa;
            padding: 20px;
            border-radius: 8px;
            margin-bottom: 30px;
        }
        .form-group {
            margin-bottom: 20px;
        }
        .form-label {
            display: block;
            margin-bottom: 5px;
            font-weight: bold;
            color: #333;
        }
        .form-control {
            width: 100%;
            padding: 10px;
            border: 1px solid #ddd;
            border-radius: 4px;
            font-size: 14px;
        }
        .btn {
            display: inline-block;
            padding: 10px 20px;
            background-color: #007bff;
            color: white;
            text-decoration: none;
            border-radius: 5px;
            border: none;
            cursor: pointer;
            transition: background-color 0.3s;
        }
        .btn:hover {
            background-color: #0056b3;
        }
        .btn-success {
            background-color: #28a745;
        }
        .btn-success:hover {
            background-color: #1e7e34;
        }
        .progress-section {
            display: none;
            background: #e9ecef;
            padding: 20px;
            border-radius: 8px;
            margin-bottom: 20px;
        }
        .progress-bar {
            width: 100%;
            height: 20px;
            background-color: #f8f9fa;
            border-radius: 10px;
            overflow: hidden;
            margin-bottom: 10px;
        }
        .progress-fill {
            height: 100%;
            background-color: #007bff;
            transition: width 0.3s ease;
        }
        .log-output {
            background: #f8f9fa;
            border: 1px solid #ddd;
            border-radius: 4px;
            padding: 10px;
            height: 200px;
            overflow-y: auto;
            font-family: monospace;
            font-size: 12px;
        }
        .alert {
            padding: 12px;
            margin-bottom: 20px;
            border-radius: 4px;
        }
        .alert-success {
            background-color: #d4edda;
            color: #155724;
            border: 1px solid #c3e6cb;
        }
        .alert-error {
            background-color: #f8d7da;
            color: #721c24;
            border: 1px solid #f5c6cb;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>🔍 查重管理</h1>
            <p>题库查重检测工具</p>
        </div>
        
        <div class="nav-tabs">
            <a href="/" class="nav-link">🏠 首页</a>
            <a href="/papers" class="nav-link">📋 试卷管理</a>
            <a href="/upload-paper-rule" class="nav-link">📤 上传组卷规则</a>
            <a href="/banks" class="nav-link">📚 题库管理</a>
            <a href="/duplicate" class="nav-link active">🔍 查重管理</a>
        </div>
        
        <div id="alert-container"></div>

        <!-- 查重模式选择 -->
        <div class="upload-section">
            <h3>🔍 查重模式选择</h3>
            <div class="form-group">
                <label class="form-label">选择查重类型:</label>
                <div style="display: flex; gap: 15px; margin-top: 10px;">
                    <label style="display: flex; align-items: center; cursor: pointer;">
                        <input type="radio" name="duplicate-type" value="single-file" checked style="margin-right: 8px;">
                        <span>📄 单文件查重</span>
                    </label>
                    <label style="display: flex; align-items: center; cursor: pointer;">
                        <input type="radio" name="duplicate-type" value="compare-tables" style="margin-right: 8px;">
                        <span>🔄 AB表对比</span>
                    </label>
                    <label style="display: flex; align-items: center; cursor: pointer;">
                        <input type="radio" name="duplicate-type" value="bank-check" style="margin-right: 8px;">
                        <span>🏦 题库查重</span>
                    </label>
                </div>
            </div>
        </div>

        <!-- 单文件查重 -->
        <div class="upload-section" id="single-file-section">
            <h3>📤 单文件查重</h3>
            <form id="upload-form" enctype="multipart/form-data">
                <div class="form-group">
                    <label class="form-label" for="file">选择Excel文件:</label>
                    <input type="file" id="file" name="file" class="form-control" accept=".xlsx" required>
                </div>
                <button type="submit" class="btn">上传文件</button>
            </form>
        </div>

        <!-- AB表对比 -->
        <div class="upload-section" id="compare-tables-section" style="display: none;">
            <h3>🔄 AB表对比查重 - 已更新版本</h3>
            <div class="alert alert-info" style="background-color: #e3f2fd; border: 1px solid #2196f3; border-radius: 4px; padding: 15px; margin-bottom: 20px;">
                <h4 style="color: #1976d2; margin: 0 0 10px 0;">📋 AB表对比说明</h4>
                <p style="margin: 5px 0; color: #424242;"><strong>A表（总表）</strong>：包含所有题目的完整题库文件</p>
                <p style="margin: 5px 0; color: #424242;"><strong>B表（子表）</strong>：需要检查是否在A表中存在的题目文件</p>
                <p style="margin: 5px 0; color: #666;"><em>系统将检查B表中的每道题目是否在A表中存在相似或重复的题目</em></p>
            </div>
            <form id="compare-upload-form" enctype="multipart/form-data">
                <div class="form-group">
                    <label class="form-label" for="file-a">
                        <span style="color: #1976d2; font-weight: bold;">📊 选择A表（总表）Excel文件:</span>
                        <small style="display: block; color: #666; font-weight: normal; margin-top: 5px;">完整的题库文件，作为对比基准</small>
                    </label>
                    <input type="file" id="file-a" name="file_a" class="form-control" accept=".xlsx" required>
                </div>
                <div class="form-group">
                    <label class="form-label" for="file-b">
                        <span style="color: #f57c00; font-weight: bold;">📋 选择B表（子表）Excel文件:</span>
                        <small style="display: block; color: #666; font-weight: normal; margin-top: 5px;">需要检查的题目文件，将与A表进行对比</small>
                    </label>
                    <input type="file" id="file-b" name="file_b" class="form-control" accept=".xlsx" required>
                </div>
                <button type="submit" class="btn">上传文件</button>
            </form>
        </div>

        <!-- 题库查重 -->
        <div class="upload-section" id="bank-check-section" style="display: none;">
            <h3>🏦 题库查重</h3>
            <div class="form-group">
                <label class="form-label" for="bank-select">选择要查重的题库:</label>
                <select id="bank-select" class="form-control">
                    <option value="">请选择题库...</option>
                </select>
            </div>
            <button id="bank-check-btn" class="btn">开始题库查重</button>
        </div>

        <div class="upload-section" id="config-section" style="display: none;">
            <h3>⚙️ 查重配置</h3>
            <div class="form-group">
                <label class="form-label" for="detection-mode">匹配模式:</label>
                <select id="detection-mode" class="form-control">
                    <option value="smart">智能匹配（推荐）</option>
                    <option value="stem_only">仅题干匹配</option>
                    <option value="options_only">仅选项匹配</option>
                    <option value="complete">完整匹配</option>
                </select>
            </div>
            <div class="form-group">
                <label class="form-label" for="stem-threshold">题干相似度阈值:</label>
                <input type="range" id="stem-threshold" min="0.5" max="1.0" step="0.05" value="0.8" class="form-control">
                <span id="stem-threshold-value">0.8</span>
            </div>
            <div class="form-group">
                <label class="form-label" for="options-threshold">选项相似度阈值:</label>
                <input type="range" id="options-threshold" min="0.5" max="1.0" step="0.05" value="0.8" class="form-control">
                <span id="options-threshold-value">0.8</span>
            </div>
            <button id="start-check" class="btn btn-success">开始查重</button>
        </div>
        
        <div class="progress-section" id="progress-section">
            <h3>📊 查重进度</h3>
            <div class="progress-bar">
                <div class="progress-fill" id="progress-fill" style="width: 0%"></div>
            </div>
            <div id="progress-text">准备中...</div>
            <div class="log-output" id="log-output"></div>
            <div style="margin-top: 15px;">
                <button id="stop-check" class="btn btn-danger" style="display: none;">⏹️ 停止查重</button>
            </div>
            <div id="download-section" style="display: none; margin-top: 20px;">
                <button id="download-btn" class="btn btn-success">📥 下载结果</button>
            </div>
        </div>
    </div>
    
    <script>
        let currentTaskId = null;
        let currentFilePath = null;
        let currentFilePathA = null;
        let currentFilePathB = null;
        let currentDuplicateType = 'single-file';
        
        // 页面加载时初始化
        document.addEventListener('DOMContentLoaded', function() {
            // 加载题库列表
            loadBankList();
            
            // 设置模式切换事件
            const duplicateTypeRadios = document.querySelectorAll('input[name="duplicate-type"]');
            duplicateTypeRadios.forEach(radio => {
                radio.addEventListener('change', function() {
                    currentDuplicateType = this.value;
                    switchDuplicateMode(this.value);
                });
            });
        });
        
        // 切换查重模式
        function switchDuplicateMode(mode) {
            // 停止当前的进度轮询
            if (progressInterval) {
                clearInterval(progressInterval);
                progressInterval = null;
            }
            
            // 隐藏所有模式的界面
            document.getElementById('single-file-section').style.display = 'none';
            document.getElementById('compare-tables-section').style.display = 'none';
            document.getElementById('bank-check-section').style.display = 'none';
            document.getElementById('config-section').style.display = 'none';
            document.getElementById('progress-section').style.display = 'none';
            
            // 隐藏停止按钮
            document.getElementById('stop-check').style.display = 'none';
            
            // 重置状态
            currentTaskId = null;
            currentFilePath = null;
            currentFilePathA = null;
            currentFilePathB = null;
            
            // 显示对应模式的界面
            switch(mode) {
                case 'single-file':
                    document.getElementById('single-file-section').style.display = 'block';
                    break;
                case 'compare-tables':
                    document.getElementById('compare-tables-section').style.display = 'block';
                    break;
                case 'bank-check':
                    document.getElementById('bank-check-section').style.display = 'block';
                    break;
            }
        }
        
        // 加载题库列表
        function loadBankList() {
            fetch('/duplicate/banks')
            .then(response => response.json())
            .then(data => {
                if (data.success) {
                    const bankSelect = document.getElementById('bank-select');
                    bankSelect.innerHTML = '<option value="">请选择题库...</option>';
                    data.banks.forEach(bank => {
                        const option = document.createElement('option');
                        option.value = bank.id;
                        option.textContent = bank.name + ' (' + bank.question_count + '题)';
                        bankSelect.appendChild(option);
                    });
                }
            })
            .catch(error => {
                console.error('加载题库列表失败:', error);
            });
        }
        
        // 阈值滑块事件
        document.getElementById('stem-threshold').addEventListener('input', function() {
            document.getElementById('stem-threshold-value').textContent = this.value;
        });
        
        document.getElementById('options-threshold').addEventListener('input', function() {
            document.getElementById('options-threshold-value').textContent = this.value;
        });
        
        // 单文件上传
        document.getElementById('upload-form').addEventListener('submit', function(e) {
            e.preventDefault();
            
            const formData = new FormData();
            const fileInput = document.getElementById('file');
            formData.append('file', fileInput.files[0]);
            
            fetch('/duplicate/upload', {
                method: 'POST',
                body: formData
            })
            .then(response => response.json())
            .then(data => {
                if (data.success) {
                    showAlert('文件上传成功！', 'success');
                    currentFilePath = data.file_path;
                    document.getElementById('config-section').style.display = 'block';
                } else {
                    showAlert(data.message, 'error');
                }
            })
            .catch(error => {
                showAlert('上传失败: ' + error.message, 'error');
            });
        });
        
        // AB表对比上传
        document.getElementById('compare-upload-form').addEventListener('submit', function(e) {
            e.preventDefault();
            
            const formData = new FormData();
            const fileInputA = document.getElementById('file-a');
            const fileInputB = document.getElementById('file-b');
            formData.append('file_a', fileInputA.files[0]);
            formData.append('file_b', fileInputB.files[0]);
            
            fetch('/duplicate/compare-upload', {
                method: 'POST',
                body: formData
            })
            .then(response => response.json())
            .then(data => {
                if (data.success) {
                    showAlert('文件上传成功！', 'success');
                    currentFilePathA = data.file_path_a;
                    currentFilePathB = data.file_path_b;
                    document.getElementById('config-section').style.display = 'block';
                } else {
                    showAlert(data.message, 'error');
                }
            })
            .catch(error => {
                showAlert('上传失败: ' + error.message, 'error');
            });
        });
        
        // 题库查重
        document.getElementById('bank-check-btn').addEventListener('click', function() {
            const bankId = document.getElementById('bank-select').value;
            if (!bankId) {
                showAlert('请选择要查重的题库', 'error');
                return;
            }
            
            // 设置当前查重类型为题库查重
            currentDuplicateType = 'bank-check';
            document.getElementById('config-section').style.display = 'block';
        });
        
        // 开始查重
        document.getElementById('start-check').addEventListener('click', function() {
            console.log('开始查重按钮被点击，当前查重类型:', currentDuplicateType);
            
            let config = {
                detection_mode: document.getElementById('detection-mode').value,
                stem_threshold: document.getElementById('stem-threshold').value,
                options_threshold: document.getElementById('options-threshold').value
            };
            
            let endpoint = '';
            
            switch(currentDuplicateType) {
                case 'single-file':
                    if (!currentFilePath) {
                        showAlert('请先上传文件', 'error');
                        return;
                    }
                    config.file_path = currentFilePath;
                    endpoint = '/duplicate/check';
                    break;
                    
                case 'compare-tables':
                    if (!currentFilePathA || !currentFilePathB) {
                        showAlert('请先上传A表和B表文件', 'error');
                        return;
                    }
                    config.file_path_a = currentFilePathA;
                    config.file_path_b = currentFilePathB;
                    endpoint = '/duplicate/compare';
                    break;
                    
                case 'bank-check':
                    const bankId = document.getElementById('bank-select').value;
                    console.log('题库查重，选择的题库ID:', bankId);
                    if (!bankId) {
                        showAlert('请选择要查重的题库', 'error');
                        return;
                    }
                    config.bank_id = bankId;
                    endpoint = '/duplicate/bank-check';
                    console.log('题库查重配置:', config);
                    break;
                    
                default:
                    showAlert('未知的查重模式', 'error');
                    return;
            }
            
            console.log('发送请求到:', endpoint, '配置:', config);
            
            fetch(endpoint, {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify(config)
            })
            .then(response => {
                console.log('收到响应:', response.status);
                return response.json();
            })
            .then(data => {
                console.log('响应数据:', data);
                if (data.success) {
                    currentTaskId = data.task_id;
                    console.log('任务ID:', currentTaskId);
                    document.getElementById('progress-section').style.display = 'block';
                    document.getElementById('stop-check').style.display = 'inline-block';
                    document.getElementById('download-section').style.display = 'none';
                    startProgressPolling();
                } else {
                    showAlert(data.message, 'error');
                }
            })
            .catch(error => {
                console.error('请求失败:', error);
                showAlert('启动查重失败: ' + error.message, 'error');
            });
        });
        
        // 进度轮询
        let progressInterval = null;
        function startProgressPolling() {
            progressInterval = setInterval(() => {
                fetch('/duplicate/progress/' + currentTaskId)
                .then(response => response.json())
                .then(data => {
                    if (data.success) {
                        updateProgress(data);
                        if (data.status === 'completed' || data.status === 'failed' || data.status === 'stopped') {
                            clearInterval(progressInterval);
                            progressInterval = null;
                            document.getElementById('stop-check').style.display = 'none';
                            if (data.status === 'completed') {
                                document.getElementById('download-section').style.display = 'block';
                            }
                        }
                    }
                })
                .catch(error => {
                    console.error('获取进度失败:', error);
                });
            }, 1000);
        }
        
        // 更新进度显示
        function updateProgress(data) {
            const progressFill = document.getElementById('progress-fill');
            const progressText = document.getElementById('progress-text');
            const logOutput = document.getElementById('log-output');
            
            progressFill.style.width = data.progress + '%';
            progressText.textContent = data.message || '处理中...';
            
            if (data.logs) {
                logOutput.innerHTML = data.logs.map(function(log) { return '<div>' + log + '</div>'; }).join('');
                logOutput.scrollTop = logOutput.scrollHeight;
            }
        }
        
        // 下载结果
        document.getElementById('download-btn').addEventListener('click', function() {
            if (currentTaskId) {
                window.location.href = '/duplicate/download/' + currentTaskId;
            }
        });
        
        // 停止查重
        document.getElementById('stop-check').addEventListener('click', function() {
            if (currentTaskId && confirm('确定要停止当前查重任务吗？')) {
                fetch('/duplicate/stop/' + currentTaskId, {
                    method: 'POST'
                })
                .then(response => response.json())
                .then(data => {
                    if (data.success) {
                        showAlert('查重任务已停止', 'success');
                        if (progressInterval) {
                            clearInterval(progressInterval);
                            progressInterval = null;
                        }
                        document.getElementById('stop-check').style.display = 'none';
                        document.getElementById('progress-text').textContent = '任务已停止';
                    } else {
                        showAlert('停止任务失败: ' + data.message, 'error');
                    }
                })
                .catch(error => {
                    console.error('停止任务失败:', error);
                    showAlert('停止任务失败: ' + error.message, 'error');
                });
            }
        });
        
        // 显示提示信息
        function showAlert(message, type) {
            const alertContainer = document.getElementById('alert-container');
            const alertDiv = document.createElement('div');
            alertDiv.className = 'alert alert-' + type;
            alertDiv.textContent = message;
            alertContainer.appendChild(alertDiv);
            
            setTimeout(() => {
                alertDiv.remove();
            }, 5000);
        }
    </script>
</body>
</html>
"""

# 试卷状态管理API路由

@app.route('/api/paper/<paper_id>/status', methods=['GET'])
def get_paper_status(paper_id):
    """获取试卷状态信息"""
    db = get_db()
    try:
        service = PaperStatusService(db)
        status_info = service.get_paper_status_info(paper_id)
        
        if not status_info:
            return jsonify({'error': '试卷不存在'}), 404
        
        return jsonify(status_info)
    except Exception as e:
        print(f"获取试卷状态失败: {e}")
        return jsonify({'error': '获取试卷状态失败'}), 500
    finally:
        close_db(db)

@app.route('/api/paper/<paper_id>/status', methods=['POST'])
def change_paper_status(paper_id):
    """修改试卷状态"""
    db = get_db()
    try:
        data = request.get_json()
        new_status = data.get('status')
        changed_by = data.get('changed_by', 'system')
        
        if not new_status:
            return jsonify({'error': '状态不能为空'}), 400
        
        # 验证状态值
        try:
            PaperUsageStatus(new_status)
        except ValueError:
            return jsonify({'error': f'无效的状态值: {new_status}'}), 400
        
        service = PaperStatusService(db)
        success, message = service.change_paper_status(paper_id, PaperUsageStatus(new_status), changed_by)
        
        if success:
            return jsonify({'message': message})
        else:
            return jsonify({'error': message}), 400
            
    except Exception as e:
        print(f"修改试卷状态失败: {e}")
        return jsonify({'error': '修改试卷状态失败'}), 500
    finally:
        close_db(db)

@app.route('/api/paper/<paper_id>/reset-questions', methods=['POST'])
def reset_paper_questions(paper_id):
    """重置试卷关联的题目使用状态"""
    db = get_db()
    try:
        service = PaperStatusService(db)
        success, message = service.reset_question_usage_status([paper_id])
        
        if success:
            return jsonify({
                'message': message,
                'reset_count': int(message.split(' ')[1]) if '成功重置' in message else 0
            })
        else:
            return jsonify({'error': message}), 400
    except Exception as e:
        print(f"重置题目使用状态失败: {e}")
        return jsonify({'error': '重置题目使用状态失败'}), 500
    finally:
        close_db(db)

@app.route('/api/questions/used', methods=['GET'])
def get_used_questions():
    """获取所有已使用的题目列表"""
    db = get_db()
    try:
        service = PaperStatusService(db)
        used_questions = service.get_all_used_questions()
        
        return jsonify({
            'questions': used_questions,
            'total_count': len(used_questions)
        })
    except Exception as e:
        print(f"获取已使用题目列表失败: {e}")
        return jsonify({'error': '获取已使用题目列表失败'}), 500
    finally:
        close_db(db)

@app.route('/api/questions/usage-statistics', methods=['GET'])
def get_usage_statistics():
    """获取题目使用统计信息"""
    db = get_db()
    try:
        service = PaperStatusService(db)
        statistics = service.get_usage_statistics()
        
        return jsonify(statistics)
    except Exception as e:
        print(f"获取使用统计失败: {e}")
        return jsonify({'error': '获取使用统计失败'}), 500
    finally:
        close_db(db)

@app.route('/api/questions/bulk-reset', methods=['POST'])
def bulk_reset_questions():
    """批量重置题目使用状态"""
    db = get_db()
    try:
        data = request.get_json(silent=True) or {}
        question_ids = data.get('question_ids', None)
        
        # 使用服务层批量重置题目状态；当未提供ID或为空列表时，重置所有题目
        service = PaperStatusService(db)
        if question_ids is None or (isinstance(question_ids, list) and len(question_ids) == 0):
            success, message = service.reset_question_usage_status(None)
        else:
            success, message = service.reset_question_usage_status(question_ids)
        
        if success:
            # 解析重置数量
            import re
            m = re.search(r"成功重置\s*(\d+)\s*", message)
            reset_count = int(m.group(1)) if m else 0
            return jsonify({
                'success': True,
                'message': message,
                'reset_count': reset_count
            })
        else:
            return jsonify({'success': False, 'error': message}), 400
    except Exception as e:
        db.rollback()
        print(f"批量重置题目使用状态失败: {e}")
        return jsonify({'success': False, 'error': '批量重置题目使用状态失败'}), 500
    finally:
        close_db(db)

@app.route('/question-status-management')
def question_status_management():
    """题目使用状态管理页面"""
    return render_template_string(question_status_management_template)

@app.route('/bulk-reset-tools')
def bulk_reset_tools():
    """批量重置工具页面"""
    try:
        return render_template_string(bulk_reset_tools_template)
    except NameError:
        # 后备模板：当 bulk_reset_tools_template 未定义时，提供一个可用的简易页面
        return render_template_string("""
<!DOCTYPE html>
<html lang=\"zh-CN\">
<head>
    <meta charset=\"UTF-8\">
    <meta name=\"viewport\" content=\"width=device-width, initial-scale=1.0\">
    <title>高级批量重置工具</title>
    <style>
        body { font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, 'Noto Sans', sans-serif; margin: 0; padding: 20px; background: #f6f7fb; }
        .container { max-width: 900px; margin: 0 auto; background: #fff; border-radius: 12px; box-shadow: 0 10px 30px rgba(0,0,0,0.08); overflow: hidden; }
        .header { background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); color: white; padding: 28px; }
        .header h1 { margin: 0; font-size: 22px; font-weight: 600; }
        .content { padding: 24px; }
        .field { margin-bottom: 18px; }
        .label { font-size: 14px; color: #6b7280; margin-bottom: 8px; }
        textarea { width: 100%; min-height: 140px; border: 1px solid #e5e7eb; border-radius: 10px; padding: 12px; font-size: 13px; }
        .hint { font-size: 12px; color: #9ca3af; margin-top: 6px; }
        .actions { display: flex; gap: 10px; margin-top: 16px; }
        .btn { padding: 10px 16px; border: none; border-radius: 8px; cursor: pointer; font-size: 14px; }
        .btn-primary { background: #4f46e5; color: white; }
        .btn-danger { background: #ef4444; color: white; }
        .btn-secondary { background: #e5e7eb; color: #374151; }
        .msg { margin-top: 16px; padding: 10px 12px; border-radius: 8px; font-size: 13px; }
        .msg-success { background: #ecfdf5; color: #065f46; border: 1px solid #a7f3d0; }
        .msg-error { background: #fef2f2; color: #991b1b; border: 1px solid #fecaca; }
        .nav { padding: 14px 24px; border-bottom: 1px solid #eef2f7; background: #fafbff; display: flex; gap: 12px; }
        .nav a { text-decoration: none; color: #374151; font-size: 14px; }
        .nav a.active { color: #4f46e5; font-weight: 600; }
    </style>
</head>
<body>
    <div class=\"container\">
        <div class=\"header\">
            <h1>高级批量重置工具（后备模板）</h1>
            <div style=\"opacity:.9; font-size:13px; margin-top:4px;\">当主模板不可用时启用该页面，功能完整可用。</div>
        </div>
        <div class=\"nav\">
            <a href=\"/\">首页</a>
            <a href=\"/question-status-management\">状态管理</a>
            <a href=\"/bulk-reset-tools\" class=\"active\">批量重置</a>
        </div>
        <div class=\"content\">
            <div class=\"field\">
                <div class=\"label\">输入要重置的题目ID（逗号或换行分隔）</div>
                <textarea id=\"ids-input\" placeholder=\"示例: 123,456,789 或每行一个ID\"></textarea>
                <div class=\"hint\">留空点击“重置全部”可重置所有已使用题目。</div>
            </div>
            <div class=\"actions\">
                <button class=\"btn btn-primary\" onclick=\"resetSelected()\">重置选中ID</button>
                <button class=\"btn btn-danger\" onclick=\"resetAll()\">重置全部</button>
                <a class=\"btn btn-secondary\" href=\"/question-status-management\">返回状态管理</a>
            </div>
            <div id=\"msg\"></div>
        </div>
    </div>
    <script>
      function showMsg(text, type) {
        var el = document.getElementById('msg');
        el.className = 'msg ' + (type === 'error' ? 'msg-error' : 'msg-success');
        el.textContent = text;
      }
      function parseIds(raw) {
        if (!raw) return [];
        return raw.split(/\n|,|\s+/).map(function(s){return s.trim();}).filter(function(s){return s;});
      }
      function resetSelected() {
        var raw = document.getElementById('ids-input').value;
        var ids = parseIds(raw);
        if (!ids.length) { showMsg('请先输入要重置的题目ID', 'error'); return; }
        fetch('/api/questions/bulk-reset', {
          method: 'POST', headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ question_ids: ids })
        }).then(function(r){ return r.json(); })
          .then(function(d){ if (d.success) { showMsg('成功重置 '+ (d.reset_count||ids.length) +' 道题目', 'success'); } else { showMsg('批量重置失败: ' + (d.error||'未知错误'), 'error'); } })
          .catch(function(e){ console.error(e); showMsg('请求出错: '+ e, 'error'); });
      }
      function resetAll() {
        if (!confirm('确认重置所有已使用题目状态？该操作不可撤销！')) return;
        fetch('/api/questions/bulk-reset', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({}) })
          .then(function(r){ return r.json(); })
          .then(function(d){ if (d.success) { showMsg('成功重置 '+ (d.reset_count||'所有') +' 题目', 'success'); } else { showMsg('重置失败: ' + (d.error||'未知错误'), 'error'); } })
          .catch(function(e){ console.error(e); showMsg('请求出错: '+ e, 'error'); });
      }
    </script>
</body>
</html>
        """)

# 题目使用状态管理页面模板
question_status_management_template = """
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>题目使用状态管理 - 题库管理系统</title>
    <style>
        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            margin: 0;
            padding: 20px;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            min-height: 100vh;
        }
        .container {
            max-width: 1200px;
            margin: 0 auto;
            background: white;
            border-radius: 15px;
            box-shadow: 0 10px 30px rgba(0,0,0,0.2);
            overflow: hidden;
        }
        .header {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 30px;
            text-align: center;
        }
        .header h1 {
            margin: 0;
            font-size: 2.5em;
            font-weight: 300;
        }
        .nav-tabs {
            background: #f8f9fa;
            padding: 15px 30px;
            border-bottom: 1px solid #e9ecef;
            display: flex;
            flex-wrap: wrap;
            gap: 10px;
        }
        .nav-tabs a {
            color: #495057;
            text-decoration: none;
            padding: 10px 20px;
            border-radius: 5px 5px 0 0;
            transition: all 0.3s ease;
            border: 1px solid transparent;
            border-bottom: none;
        }
        .nav-tabs a:hover {
            background: #e9ecef;
            color: #007bff;
            border-color: #dee2e6;
        }
        .nav-tabs a.active {
            background: #fff;
            color: #007bff;
            border-color: #dee2e6;
            border-bottom: 2px solid #fff;
            margin-bottom: -1px;
            font-weight: 500;
        }
        .content {
            padding: 30px;
        }
        .stats-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(250px, 1fr));
            gap: 20px;
            margin-bottom: 30px;
        }
        .stat-card {
            background: white;
            border: 1px solid #e9ecef;
            border-radius: 10px;
            padding: 20px;
            text-align: center;
            transition: transform 0.3s ease;
        }
        .stat-card:hover {
            transform: translateY(-5px);
            box-shadow: 0 5px 15px rgba(0,0,0,0.1);
        }
        .stat-number {
            font-size: 2em;
            font-weight: 600;
            color: #667eea;
            margin-bottom: 5px;
        }
        .stat-label {
            color: #666;
            font-size: 0.9em;
        }
        .controls {
            display: flex;
            gap: 15px;
            margin-bottom: 30px;
            flex-wrap: wrap;
        }
        .btn {
            padding: 12px 24px;
            border: none;
            border-radius: 25px;
            cursor: pointer;
            font-size: 16px;
            font-weight: 500;
            text-decoration: none;
            display: inline-block;
            transition: all 0.3s ease;
            text-align: center;
        }
        .btn-primary {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
        }
        .btn-success {
            background: linear-gradient(135deg, #56ab2f 0%, #a8e6cf 100%);
            color: white;
        }
        .btn-danger {
            background: linear-gradient(135deg, #ff416c 0%, #ff4b2b 100%);
            color: white;
        }
        .btn:hover {
            transform: translateY(-2px);
            box-shadow: 0 5px 15px rgba(0,0,0,0.2);
        }
        .questions-table {
            width: 100%;
            border-collapse: collapse;
            background: white;
            border-radius: 10px;
            overflow: hidden;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        }
        .questions-table th,
        .questions-table td {
            padding: 12px 15px;
            text-align: left;
            border-bottom: 1px solid #e9ecef;
        }
        .questions-table th {
            background: #f8f9fa;
            font-weight: 600;
            color: #495057;
        }
        .questions-table tr:hover {
            background: #f8f9fa;
        }
        .status-badge {
            padding: 4px 8px;
            border-radius: 12px;
            font-size: 0.8em;
            font-weight: 500;
        }
        .status-used {
            background: #d4edda;
            color: #155724;
        }
        .status-unused {
            background: #e2e3e5;
            color: #495057;
        }
        .loading {
            text-align: center;
            padding: 40px;
            color: #6c757d;
        }
        .error {
            background: #f8d7da;
            color: #721c24;
            padding: 15px;
            border-radius: 8px;
            margin-bottom: 20px;
        }
        .success {
            background: #d4edda;
            color: #155724;
            padding: 15px;
            border-radius: 8px;
            margin-bottom: 20px;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>题目使用状态管理</h1>
            <p>管理和监控题库中题目的使用情况</p>
        </div>
        
        <div class="nav-tabs">
            <a href="/">首页</a>
            <a href="/papers">试卷管理</a>
            <a href="/question-status-management" class="active">状态管理</a>
            <a href="/bulk-reset-tools">批量重置</a>
        </div>
        
        <div class="content">
            <div id="message-container"></div>
            
            <!-- 统计信息 -->
            <div class="stats-grid" id="stats-container">
                <div class="stat-card">
                    <div class="stat-number" id="total-questions">-</div>
                    <div class="stat-label">总题目数</div>
                </div>
                <div class="stat-card">
                    <div class="stat-number" id="used-questions">-</div>
                    <div class="stat-label">已使用题目数</div>
                </div>
                <div class="stat-card">
                    <div class="stat-number" id="unused-questions">-</div>
                    <div class="stat-label">未使用题目数</div>
                </div>
                <div class="stat-card">
                    <div class="stat-number" id="usage-rate">-</div>
                    <div class="stat-label">使用率</div>
                </div>
            </div>
            
            <!-- 控制按钮 -->
            <div class="controls">
                <button class="btn btn-primary" onclick="loadStatistics()">刷新统计</button>
                <button class="btn btn-success" onclick="loadUsedQuestions()">查看已使用题目</button>
                <button class="btn btn-danger" onclick="confirmResetAll()">重置所有题目状态</button>
                <a href="/bulk-reset-tools" class="btn btn-primary">高级批量重置</a>
            </div>
            
            <!-- 题目列表 -->
            <div id="questions-container" style="display: none;">
                <h3>已使用题目列表</h3>
                <div style="margin-bottom: 20px;">
                    <input type="text" id="search-input" placeholder="搜索题目..." 
                           style="padding: 10px; border: 1px solid #ddd; border-radius: 5px; width: 300px;">
                    <button onclick="searchQuestions()" class="btn btn-primary" style="padding: 10px 20px; margin-left: 10px;">搜索</button>
                    <button onclick="clearSearch()" class="btn btn-secondary" style="padding: 10px 20px; margin-left: 10px;">清除</button>
                </div>
                <div style="max-height: 500px; overflow-y: auto;">
                    <table class="questions-table">
                        <thead>
                            <tr>
                                <th><input type="checkbox" id="select-all" onchange="toggleAllSelection()"></th>
                                <th>题目ID</th>
                                <th>题型</th>
                                <th>题干</th>
                                <th>难度</th>
                                <th>使用状态</th>
                                <th>首次使用时间</th>
                                <th>使用试卷</th>
                                <th>操作</th>
                            </tr>
                        </thead>
                        <tbody id="questions-tbody">
                        </tbody>
                    </table>
                </div>
                <div style="margin-top: 20px;">
                    <button onclick="resetSelectedQuestions()" class="btn btn-danger">重置选中题目</button>
                    <span id="selection-info" style="margin-left: 20px; color: #666;"></span>
                </div>
            </div>
        </div>
    </div>
    
    <script>
        var allQuestions = [];
        var filteredQuestions = [];
        
        // 页面加载时初始化
        (function() {
            try {
                document.addEventListener('DOMContentLoaded', function() {
                    loadStatistics();
                });
            } catch (e) {
                console && console.error && console.error('Init error', e);
            }
        })();
        
        // 加载统计信息（ES5兼容）
        function loadStatistics() {
            fetch('/api/questions/usage-statistics')
                .then(function(response) { return response.json(); })
                .then(function(data) {
                    if (data.error) {
                        showMessage(data.error, 'error');
                        return;
                    }
                    
                    document.getElementById('total-questions').textContent = data.total_questions || 0;
                    document.getElementById('used-questions').textContent = data.used_questions || 0;
                    document.getElementById('unused-questions').textContent = data.unused_questions || 0;
                    document.getElementById('usage-rate').textContent = 
                        (data.total_questions > 0 ? 
                        ((data.used_questions / data.total_questions) * 100).toFixed(1) + '%' : 
                        '0%');
                })
                .catch(function(error) {
                    console.error('加载统计信息失败:', error);
                    showMessage('加载统计信息失败', 'error');
                });
        }
        
        // 加载已使用题目（ES5兼容）
        function loadUsedQuestions() {
            document.getElementById('questions-container').style.display = 'block';
            document.getElementById('questions-tbody').innerHTML = '<tr><td colspan="9" class="loading">加载中...</td></tr>';
            
            fetch('/api/questions/used')
                .then(function(response) { return response.json(); })
                .then(function(data) {
                    if (data.error) {
                        showMessage(data.error, 'error');
                        return;
                    }
                    
                    allQuestions = data.questions || [];
                    filteredQuestions = allQuestions.slice(0);
                    renderQuestions();
                })
                .catch(function(error) {
                    console.error('加载题目列表失败:', error);
                    showMessage('加载题目列表失败', 'error');
                    document.getElementById('questions-tbody').innerHTML = '<tr><td colspan="9" class="error">加载失败</td></tr>';
                });
        }
        
        // 渲染题目列表（ES5兼容）
        function renderQuestions() {
            var tbody = document.getElementById('questions-tbody');
            
            if (filteredQuestions.length === 0) {
                tbody.innerHTML = '<tr><td colspan="9" class="loading">暂无数据</td></tr>';
                return;
            }
            
            tbody.innerHTML = filteredQuestions.map(function(question) {
                return '<tr>' +
                    '<td><input type="checkbox" class="question-checkbox" value="' + (question.question_id || question.id) + '"></td>' +
                    '<td>' + (question.question_id || question.id || '') + '</td>' +
                    '<td>' + (question.question_type || question.question_type_code || '未知') + '</td>' +
                    '<td style="max-width: 300px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">' + (question.question_content || question.question_stem || '无题干') + '</td>' +
                    '<td>' + (question.difficulty || question.difficulty_code || '未知') + '</td>' +
                    '<td><span class="status-badge status-used">已使用</span></td>' +
                    '<td>' + (question.used_first_time ? new Date(question.used_first_time).toLocaleString() : '未知') + '</td>' +
                    '<td>' + (question.used_in_paper_name || question.used_paper_name || question.used_in_paper_id || question.used_paper_id || '未知') + '</td>' +
                    '<td>' +
                        '<button class="btn btn-sm reset-btn" data-id="' + String(question.question_id || question.id || '') + '" style="padding: 5px 10px; font-size: 12px;">重置</button>' +
                    '</td>' +
                '</tr>';
            }).join('');
            
            updateSelectionInfo();
        }
        
        // 搜索题目（ES5兼容）
        function searchQuestions() {
            var searchTerm = document.getElementById('search-input').value.toLowerCase();
            
            if (!searchTerm) {
                filteredQuestions = allQuestions.slice(0);
            } else {
                filteredQuestions = allQuestions.filter(function(q) { 
                    return (q.question_content && q.question_content.toLowerCase().indexOf(searchTerm) !== -1) ||
                           (q.question_stem && q.question_stem.toLowerCase().indexOf(searchTerm) !== -1) ||
                           (q.question_type && q.question_type.toLowerCase().indexOf(searchTerm) !== -1) ||
                           (q.question_type_code && q.question_type_code.toLowerCase().indexOf(searchTerm) !== -1) ||
                           (q.difficulty && q.difficulty.toLowerCase().indexOf(searchTerm) !== -1) ||
                           (q.difficulty_code && q.difficulty_code.toLowerCase().indexOf(searchTerm) !== -1);
                });
            }
            
            renderQuestions();
        }
        
        // 清除搜索（ES5兼容）
        function clearSearch() {
            document.getElementById('search-input').value = '';
            filteredQuestions = allQuestions.slice(0);
            renderQuestions();
        }
        
        // 全选/取消全选（ES5兼容）
        function toggleAllSelection() {
            var selectAll = document.getElementById('select-all');
            var checkboxes = document.querySelectorAll('.question-checkbox');
            
            Array.prototype.forEach.call(checkboxes, function(checkbox) {
                checkbox.checked = selectAll.checked;
            });
            
            updateSelectionInfo();
        }
        
        // 更新选择信息
        function updateSelectionInfo() {
            var selectedCount = document.querySelectorAll('.question-checkbox:checked').length;
            var totalCount = filteredQuestions.length;
            
            document.getElementById('selection-info').textContent = '已选择 ' + selectedCount + ' / ' + totalCount + ' 道题目';
        }
        
        // 重置单个题目（ES5兼容）
        function resetQuestion(questionId) {
            if (!confirm('确定要重置这道题目的使用状态吗？')) {
                return;
            }
            
            fetch('/api/questions/bulk-reset', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({
                    question_ids: [questionId]
                })
            })
            .then(function(response) { return response.json(); })
            .then(function(data) {
                if (data.success) {
                    showMessage('题目重置成功', 'success');
                    loadUsedQuestions(); // 刷新列表
                    loadStatistics(); // 刷新统计
                } else {
                    showMessage('题目重置失败: ' + (data.error || '未知错误'), 'error');
                }
            })
            .catch(function(error) {
                console.error('重置题目失败:', error);
                showMessage('重置题目失败', 'error');
            });
        }
        
        // 重置选中的题目（ES5兼容）
        function resetSelectedQuestions() {
            var selectedCheckboxes = document.querySelectorAll('.question-checkbox:checked');
            
            if (selectedCheckboxes.length === 0) {
                alert('请先选择要重置的题目');
                return;
            }
            
            if (!confirm('确定要重置选中的 ' + selectedCheckboxes.length + ' 道题目的使用状态吗？')) {
                return;
            }
            
            // 使用字符串ID，避免包含非数字字符的ID解析错误
            var questionIds = Array.prototype.map.call(selectedCheckboxes, function(cb) { return cb.value; });
            
            fetch('/api/questions/bulk-reset', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({
                    question_ids: questionIds
                })
            })
            .then(function(response) { return response.json(); })
            .then(function(data) {
                if (data.success) {
                    showMessage('成功重置了 ' + data.reset_count + ' 道题目', 'success');
                    loadUsedQuestions(); // 刷新列表
                    loadStatistics(); // 刷新统计
                } else {
                    showMessage('批量重置失败: ' + (data.error || '未知错误'), 'error');
                }
            })
            .catch(function(error) {
                console.error('批量重置题目失败:', error);
                showMessage('批量重置题目失败', 'error');
            });
        }
        
        // 重置所有题目（ES5兼容）
        function confirmResetAll() {
            if (!confirm('警告：此操作将重置所有题目的使用状态！\\n\\n确定要继续吗？')) {
                return;
            }
            
            if (!confirm('再次确认：您确定要重置所有题目的使用状态吗？此操作不可撤销！')) {
                return;
            }
            
            fetch('/api/questions/bulk-reset', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({})
            })
            .then(function(response) { return response.json(); })
            .then(function(data) {
                if (data.success) {
                    showMessage('成功重置了所有 ' + data.reset_count + ' 道题目', 'success');
                    loadStatistics(); // 刷新统计
                    if (document.getElementById('questions-container').style.display !== 'none') {
                        loadUsedQuestions(); // 如果在查看列表，刷新列表
                    }
                } else {
                    showMessage('重置失败: ' + (data.error || '未知错误'), 'error');
                }
            })
            .catch(function(error) {
                console.error('重置所有题目失败:', error);
                showMessage('重置所有题目失败', 'error');
            });
        }
        
        // 显示消息
        function showMessage(message, type) {
            var container = document.getElementById('message-container');
            var messageDiv = document.createElement('div');
            messageDiv.className = 'message message-' + type;
            messageDiv.textContent = message;
            container.appendChild(messageDiv);
            
            setTimeout(function() {
                messageDiv.remove();
            }, 5000);
        }
        
        // 监听复选框变化
        document.addEventListener('change', function(e) {
            var target = e.target || e.srcElement;
            if (target && target.classList && target.classList.contains('question-checkbox')) {
                updateSelectionInfo();
            }
        });
        
        // 委托监听重置按钮点击
        document.addEventListener('click', function(e) {
            var target = e.target || e.srcElement;
            if (target && target.classList && target.classList.contains('reset-btn')) {
                var id = target.getAttribute('data-id');
                if (id) { resetQuestion(id); }
            }
        });
        
        // 监听搜索输入
        var searchInputEl = document.getElementById('search-input');
        if (searchInputEl) {
            searchInputEl.addEventListener('keypress', function(e) {
                var key = e.key || e.keyCode;
                if (key === 'Enter' || key === 13) {
                    searchQuestions();
                }
            });
        }
        // ===== 自動化煙霧測試（非破壞性） =====
        function getQueryParam(name) {
            var url = window.location.search.substring(1);
            var params = url.split('&');
            for (var i = 0; i < params.length; i++) {
                var pair = params[i].split('=');
                if (decodeURIComponent(pair[0]) === name) {
                    return decodeURIComponent(pair[1] || '');
                }
            }
            return '';
        }
        
        function autoBulkReset(ids) {
            console.log('[AutoTest] 执行批量重置', ids);
            fetch('/api/questions/bulk-reset', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ question_ids: ids || [] })
            }).then(function(resp){ return resp.json(); })
              .then(function(data){ console.log('[AutoTest] 批量重置返回', data); loadStatistics(); })
              .catch(function(err){ console.error('[AutoTest] 批量重置错误', err); });
        }
        function autoResetAll() {
            console.log('[AutoTest] 执行重置所有题目');
            fetch('/api/questions/bulk-reset', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({})
            }).then(function(resp){ return resp.json(); })
              .then(function(data){ console.log('[AutoTest] 重置所有返回', data); loadStatistics(); })
              .catch(function(err){ console.error('[AutoTest] 重置所有错误', err); });
        }
        
        window.addEventListener('load', function() {
            try {
                console.log('[AutoTest] 页面加载，开始刷新统计');
                loadStatistics();
            } catch (e) { console.error('[AutoTest] 刷新统计失败', e); }
            
            var mode = getQueryParam('autotest');
            var action = getQueryParam('action');
            if (mode === 'smoke') {
                console.log('[AutoTest] 启动烟雾测试：加载已使用题目列表');
                try {
                    loadUsedQuestions();
                    setTimeout(function(){
                        try {
                            if (action === 'reset-one' && allQuestions && allQuestions.length) {
                                var id = allQuestions[0].question_id || allQuestions[0].id;
                                console.log('[AutoTest] 重置单题', id);
                                resetQuestion(id);
                            } else if (action === 'reset-selected' && allQuestions && allQuestions.length) {
                                var ids = [];
                                for (var i = 0; i < Math.min(2, allQuestions.length); i++) {
                                    ids.push(allQuestions[i].question_id || allQuestions[i].id);
                                }
                                autoBulkReset(ids);
                            } else if (action === 'reset-all') {
                                autoResetAll();
                            }
                        } catch (e) {
                            console.error('[AutoTest] 自动动作失败', e);
                        }
                    }, 1200);
                } catch (e) { console.error('[AutoTest] 加载已使用题目失败', e); }
            }
        });
    </script>
</body>
</html>
"""

# 独立组卷生成器API
@app.route('/api/generate_paper_set', methods=['POST'])
def api_generate_paper_set():
    """
    独立组卷生成器接口（仅接收 multipart/form-data）

    参数（FormData）：
    - pool_file：题库 Excel 文件（二进制文件）
    - rule_file：规则 Excel 文件（二进制文件，需包含『题型分布』『知识点分布』两个工作表）
    - output_dir：输出目录路径（例如 `D:\\Downloads`）
    - group_count：生成套数（整数，字符串传入，默认 1）
    - auto_max：可选，传入 '1' 或 'true' 开启自动计算最大可生成套数 N（由题库最稀缺代码与题型总量共同限制）。开启后忽略 group_count 参数，按 N 生成。

    返回（JSON）：
    - success：是否成功
    - message：成功说明
    - output_dir：成功时的输出目录
    - files：成功时生成的文件路径列表
    - error：失败信息
    """
    try:
        def _norm_code(code: str) -> str:
            """规范化知识点代码（函数级注释）。

            处理内容：
            - 移除所有类空白字符（空格、制表、NBSP等）与软连字符；
            - 统一各种连字符为半角 `-`（含 U+2010/2011/2012/2013/2014/2212/00AD 等）；
            - 去除括号及其后缀内容（如 'A-B-C（说明）' → 'A-B-C'）；
            - 仅保留字母/数字/连字符，统一为大写；
            返回统一格式的代码字符串（如 'A-B-C'）。
            """
            import re
            s = str(code or '')
            # 先统一括号到半角，后续截断
            s = s.replace('（', '(').replace('）', ')')
            # 统一多种连字符到半角短横
            s = re.sub(r"[\u2010\u2011\u2012\u2013\u2014\u2212\u00AD]", '-', s)
            s = s.replace('－', '-')
            # 去除所有空白（含 NBSP/制表）
            s = re.sub(r"\s+", '', s)
            s = s.replace('\u00A0', '')
            # 去除括号及其后内容
            s = re.split(r"[\(]", s)[0]
            # 只保留字母、数字和连字符
            s = re.sub(r"[^A-Za-z0-9-]", '', s)
            return s.strip().upper()

        # 读取 FormData 字段与文件（不解析 JSON）
        pool_file = request.files.get('pool_file')
        rule_file = request.files.get('rule_file')
        out_dir = request.form.get('output_dir', '').strip()
        group_count_raw = request.form.get('group_count', '1')
        auto_max_flag = str(request.form.get('auto_max', '0')).strip().lower() in ('1', 'true', 'yes')

        # 基本校验
        if not pool_file or not rule_file or not out_dir:
            return jsonify({'success': False, 'error': '缺少必要参数：pool_file、rule_file、output_dir'}), 400

        try:
            group_count = int(group_count_raw)
        except Exception:
            group_count = 1

        # 保存上传文件到 uploads 目录
        os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
        pool_filename = secure_filename(pool_file.filename or 'pool.xlsx')
        rule_filename = secure_filename(rule_file.filename or 'rule.xlsx')
        saved_pool_path = os.path.join(app.config['UPLOAD_FOLDER'], pool_filename)
        saved_rule_path = os.path.join(app.config['UPLOAD_FOLDER'], rule_filename)
        pool_file.save(saved_pool_path)
        rule_file.save(saved_rule_path)

        # 记录关键路径与参数，便于定位问题
        logging.info(f"[GenerateSet] 上传文件已保存 | pool={saved_pool_path} | rule={saved_rule_path} | out_dir={out_dir} | group_count={group_count}")

        # 确保输出目录存在
        os.makedirs(out_dir, exist_ok=True)

        # ---- 读取规则（Excel）：与 CLI 保持一致的容错逻辑 ----
        # 函数级注释：
        # - 兼容工作表名称候选（题型分布/Sheet1/sheet1/SHEET1；知识点分布/Sheet2/sheet2/SHEET2）。
        # - 使用 dtype=str + fillna('')，避免类型导致的空值。
        # - Sheet1 支持『题型』或『题型代码』任一；统一抽取 B/C 并聚合题量。
        # - Sheet2 规范列头到『3级代码』『3级比重(%)』，支持多别名；比重统一转 float。
        rule_wb = pd.ExcelFile(saved_rule_path, engine='openpyxl')
        logging.info(f"[GenerateSet] 规则文件工作表: {rule_wb.sheet_names}")

        # 题型分布页（候选命名）
        type_df = None
        for cand in ['题型分布', 'Sheet1', 'sheet1', 'SHEET1']:
            try:
                type_df = pd.read_excel(rule_wb, sheet_name=cand, dtype=str)
                break
            except Exception:
                continue
        if type_df is None:
            return jsonify({'success': False, 'error': '规则文件中缺少“题型分布/Sheet1”工作表'}), 400
        type_df = type_df.fillna('')
        # 规范列名（移除换行与两侧空白）
        type_df.columns = [str(c).replace('\n', '').strip() for c in type_df.columns]
        # 题量转整数
        if '题量' in type_df.columns:
            type_df['题量'] = pd.to_numeric(type_df['题量'], errors='coerce').fillna(0).astype(int)
        # 承认『题型』或『题型代码』
        type_col = '题型' if '题型' in type_df.columns else ('题型代码' if '题型代码' in type_df.columns else None)
        if not type_col:
            return jsonify({'success': False, 'error': '规则文件“题型分布”页缺少列：题型 或 题型代码'}), 400
        # 统一成代码首字母，用于 B/C 聚合
        tmp_codes = type_df[type_col].astype(str).str.strip().str.upper()
        # 若是『B（单选题）』等文字，取首字母；若是『B1/B2/C1/C2』类，归并到 B/C
        code_series = tmp_codes.str.replace(r'[^A-Z]', '', regex=True).str[:1]
        type_df['_代码'] = code_series
        b_need = int(type_df[type_df['_代码'].str.startswith('B')]['题量'].sum())
        c_need = int(type_df[type_df['_代码'].str.startswith('C')]['题量'].sum())
        type_req = {'B': b_need, 'C': c_need}
        logging.info(f"[GenerateSet] 题型分布行数: {len(type_df)} | B需{b_need} | C需{c_need} | 列: {list(type_df.columns)}")
        if len(type_df) == 0 or (b_need + c_need) == 0:
            return jsonify({'success': False, 'error': '规则文件“题型分布”页无有效数据：题量合计为 0'}), 400

        # 知识点分布页（候选命名）
        know_df = None
        for cand in ['知识点分布', 'Sheet2', 'sheet2', 'SHEET2']:
            try:
                know_df = pd.read_excel(rule_wb, sheet_name=cand, dtype=str)
                break
            except Exception:
                continue
        if know_df is None:
            # 兜底使用第二个或第一个工作表
            sheet_name = rule_wb.sheet_names[1] if len(rule_wb.sheet_names) > 1 else rule_wb.sheet_names[0]
            know_df = pd.read_excel(rule_wb, sheet_name=sheet_name, dtype=str)
        know_df = know_df.fillna('')
        # 规范列名，并映射别名到标准列
        def _norm(c):
            return str(c).replace('\n', '').replace('（', '(').replace('）', ')').strip()
        know_df.columns = [_norm(c) for c in know_df.columns]
        header_map = {
            '3级代码': ['3级代码', '三级代码', 'Level3Code', 'Level3'],
            '3级比重(%)': ['3级比重(%)', '三级比重(%)', '3级比重%', '三级比重%', 'Level3Proportion(%)', '3级比重 (%)']
        }
        renames = {}
        for std_col, aliases in header_map.items():
            for col in know_df.columns:
                if _norm(col) in aliases:
                    renames[col] = std_col
        if renames:
            know_df = know_df.rename(columns=renames)
        if '3级代码' not in know_df.columns or '3级比重(%)' not in know_df.columns:
            return jsonify({'success': False, 'error': '规则文件“知识点分布”页缺少列：3级代码 或 3级比重(%)'}), 400
        # 比重转数值
        know_df['3级比重(%)'] = know_df['3级比重(%)'].astype(str).str.replace('％', '%').str.replace('%', '').str.replace(' ', '')
        know_df['3级比重(%)'] = pd.to_numeric(know_df['3级比重(%)'], errors='coerce').fillna(0.0)
        # 规范化『3级代码』，避免因空格/全角破折号导致匹配失败
        know_df['3级代码'] = know_df['3级代码'].apply(_norm_code)
        logging.info(f"[GenerateSet] 知识点分布行数: {len(know_df)} | 列: {list(know_df.columns)} | 比重总和: {float(know_df['3级比重(%)'].sum())}")
        if len(know_df) == 0 or float(know_df['3级比重(%)'].sum()) == 0.0:
            return jsonify({'success': False, 'error': '规则文件“知识点分布”页无有效数据：比重合计为 0'}), 400
        know_ratio = know_df.set_index('3级代码')['3级比重(%)'].to_dict()

        # ---- 读取题库 ----
        pool_df = pd.read_excel(saved_pool_path, dtype=str).fillna('')
        pool_df.columns = [str(c).replace('\n', '').strip() for c in pool_df.columns]
        # 统一题型为 B/C，兼容『题型』或『题型代码』
        pool_type_col = '题型代码' if '题型代码' in pool_df.columns else ('题型' if '题型' in pool_df.columns else None)
        if not pool_type_col:
            return jsonify({'success': False, 'error': '题库文件缺少列：题型 或 题型代码'}), 400
        pool_df['题型代码'] = pool_df[pool_type_col].astype(str).str.upper()
        pool_df['题型代码'] = pool_df['题型代码'].str.replace(r'[^A-Z]', '', regex=True).str[:1]
        # 规范化『3级代码』，与规则文件保持一致
        if '3级代码' in pool_df.columns:
            pool_df['3级代码'] = pool_df['3级代码'].apply(_norm_code)
        # 关键列存在性校验
        for need_col in ['试题ID', '3级代码']:
            if need_col not in pool_df.columns:
                return jsonify({'success': False, 'error': f'题库文件缺少列：{need_col}'}), 400
        # 按题型预切
        b_pool = pool_df[pool_df['题型代码'] == 'B'].copy()
        c_pool = pool_df[pool_df['题型代码'] == 'C'].copy()
        logging.info(f"[GenerateSet] 题库统计 | 总量={len(pool_df)} | B={len(b_pool)} | C={len(c_pool)}")
        if type_req.get('B', 0) > 0 and len(b_pool) == 0:
            return jsonify({'success': False, 'error': '题库中无 B 型题，但规则要求抽取 B 型题'}), 400
        if type_req.get('C', 0) > 0 and len(c_pool) == 0:
            return jsonify({'success': False, 'error': '题库中无 C 型题，但规则要求抽取 C 型题'}), 400

        # ---- 全局已用ID集合（可选：是否读取历史输出作为占用） ----
        # 函数级注释：
        # - 默认忽略历史占用，避免因为下载目录已有旧的 group_*.xlsx 导致当前会话可用题量被严重低估。
        # - 如需严格跨会话去重，可在表单传入 include_history=1 开启；仅在 out_dir 下查找已有 group_*.xlsx 并汇总其『试题ID』。
        include_history = str(request.form.get('include_history', '0')).strip() == '1'
        used_ids = set()
        if include_history:
            for f in Path(out_dir).glob('group_*.xlsx'):
                try:
                    tmp = pd.read_excel(f)
                    if '试题ID' in tmp.columns:
                        used_ids.update(tmp['试题ID'].astype(str))
                except Exception:
                    pass

        # ---- 依据规则比重为 B/C 两类按『全部代码』进行需求分配，并做库存校验 ----
        def allocate_counts(ratio_map: dict, total: int) -> dict:
            """按比例把 total 分配到 ratio_map 的全部键上（函数级注释）。

            用途与规则：
            - ratio_map 的值既可表示『百分比』也可表示『绝对题量』；
            - 若 sum(ratio_map) 恰好等于 total（例如 Sheet2 为整数题量且与 Sheet1 总量相同），则直接返回整数值，避免四舍五入误差；
            - 否则视为占比，按 (value / sum(values) * total) 进行分配并做总量校正。
            返回：{code: count}
            """
            codes = list(ratio_map.keys())
            total_ratio = sum(float(ratio_map[c]) for c in codes)
            if total_ratio <= 0:
                return {c: 0 for c in codes}
            # 若 Sheet2 为整数计数且与 Sheet1 总量一致，直接使用整数值
            if int(round(total_ratio)) == int(total):
                return {c: int(round(float(ratio_map[c]))) for c in codes}
            # 否则按占比分配并做总量校正
            alloc = {c: int(round(float(ratio_map[c]) / total_ratio * total)) for c in codes}
            diff = int(total - sum(alloc.values()))
            if diff != 0 and codes:
                # 按占比从大到小补差
                ordered = sorted(codes, key=lambda c: float(ratio_map[c]), reverse=True)
                i = 0
                step = 1 if diff > 0 else -1
                while diff != 0:
                    alloc[ordered[i % len(ordered)]] += step
                    diff -= step
                    i += 1
            return alloc

        # 计算全局与分类型需求分配
        b_need_total = type_req.get('B', 0)
        c_need_total = type_req.get('C', 0)
        total_need = b_need_total + c_need_total
        # 先按3级代码进行【全局】整数分配，确保每个代码的总目标稳定
        global_alloc_plan = allocate_counts(know_ratio, total_need)
        logging.info(f"[GenerateSet] 总量校验：Sheet1总量={total_need} | Sheet2合计={sum(know_ratio.values())} | 采用{'整数直取' if int(round(sum(know_ratio.values())))==int(total_need) else '占比缩放'}")

        # 当前可用库存（过滤已用ID）
        b_avail_all = b_pool[~b_pool['试题ID'].astype(str).isin(used_ids)].copy()
        c_avail_all = c_pool[~c_pool['试题ID'].astype(str).isin(used_ids)].copy()
        b_stock = b_avail_all.groupby('3级代码')['试题ID'].count().to_dict()
        c_stock = c_avail_all.groupby('3级代码')['试题ID'].count().to_dict()
        logging.info(f"[GenerateSet] 库存统计(B/C)：B={b_stock} | C={c_stock}")

        # 总容量充足性校验：若 B/C 整体容量不足以满足 Sheet1 目标总量，提前报错
        total_b_cap = int(len(b_avail_all))
        total_c_cap = int(len(c_avail_all))
        if total_b_cap < b_need_total:
            return jsonify({'success': False, 'error': f'B型题整体容量不足：需{b_need_total}，可用{total_b_cap}（请增加B型题或降低题型分布）'}), 400
        if total_c_cap < c_need_total:
            return jsonify({'success': False, 'error': f'C型题整体容量不足：需{c_need_total}，可用{total_c_cap}（请增加C型题或降低题型分布）'}), 400

        # 函数：按每个代码的全局目标，依据 B/C 可用库存比例拆分到两类（函数级注释）。
        # - 输入：global_alloc（每个3级代码的总目标）、b_stock/c_stock（每类库存）、b_total/c_total（各类总目标）。
        # - 步骤：
        #   1) 先检查全局容量：global_alloc[code] <= b_stock+ c_stock，否则报错；
        #   2) 初步按 b_ratio = b_stock/(b_stock+c_stock) 分配到 B，四舍五入取整；
        #   3) 校正 B 的总和到 b_total（按剩余可用量与小数部分调整）；
        #   4) C = global - B；若某代码 C 超过 c_stock，则将超出部分向 B 迁移（反之亦然），仍保证总目标；
        #   5) 返回两个字典，满足 sum(B)=b_total、sum(C)=c_total 且逐码不超库存。
        def split_alloc_by_stock(global_alloc: dict, b_stock_map: dict, c_stock_map: dict, b_total: int, c_total: int):
            import math
            codes = list(global_alloc.keys())
            # 1) 全局容量校验
            for code in codes:
                cap = b_stock_map.get(code, 0) + c_stock_map.get(code, 0)
                need = global_alloc.get(code, 0)
                if need > cap:
                    return None, None, f"3级代码={code} 总可用{cap}题，目标{need}题，无法满足"
            # 2) 初步按比例分配到 B
            b_alloc = {}
            frac_info = []  # 记录小数部分，用于后续校正
            for code in codes:
                need = int(global_alloc.get(code, 0))
                b_cap = int(b_stock_map.get(code, 0))
                c_cap = int(c_stock_map.get(code, 0))
                total_cap = b_cap + c_cap
                if need == 0 or total_cap == 0:
                    b_alloc[code] = 0
                    frac_info.append((code, 0.0))
                    continue
                ratio = b_cap / total_cap
                raw = need * ratio
                cand = int(round(raw))
                # 不超过 B 库存
                cand = min(cand, b_cap)
                b_alloc[code] = cand
                frac_info.append((code, raw - cand))
            # 3) 校正到 b_total
            diff_b = b_total - sum(b_alloc.values())
            if diff_b != 0:
                # 正差：优先给还有 B 余量的代码；负差：从 B 分配多的代码回收
                if diff_b > 0:
                    ordered = sorted(frac_info, key=lambda x: x[1], reverse=True)
                    i = 0
                    while diff_b > 0 and i < len(ordered):
                        code = ordered[i][0]
                        if b_alloc.get(code, 0) < b_stock_map.get(code, 0):
                            b_alloc[code] += 1
                            diff_b -= 1
                        i += 1
                else:
                    ordered = sorted(frac_info, key=lambda x: b_alloc.get(x[0], 0), reverse=True)
                    i = 0
                    while diff_b < 0 and i < len(ordered):
                        code = ordered[i][0]
                        if b_alloc.get(code, 0) > 0:
                            b_alloc[code] -= 1
                            diff_b += 1
                        i += 1
            # 4) 得到 C 分配并做越界迁移
            c_alloc = {code: int(global_alloc.get(code, 0)) - int(b_alloc.get(code, 0)) for code in codes}
            changed = True
            # 迭代迁移，直到每码不超库存或无法再迁移
            limit = 0
            while changed and limit < 1000:
                changed = False
                limit += 1
                for code in codes:
                    b_cap = int(b_stock_map.get(code, 0))
                    c_cap = int(c_stock_map.get(code, 0))
                    # C 超库存，向 B 迁移
                    if c_alloc.get(code, 0) > c_cap:
                        move = min(c_alloc[code] - c_cap, max(0, b_cap - b_alloc.get(code, 0)))
                        if move > 0:
                            c_alloc[code] -= move
                            b_alloc[code] += move
                            changed = True
                    # B 超库存，向 C 迁移
                    if b_alloc.get(code, 0) > b_cap:
                        move = min(b_alloc[code] - b_cap, max(0, c_cap - c_alloc.get(code, 0)))
                        if move > 0:
                            b_alloc[code] -= move
                            c_alloc[code] += move
                            changed = True
            # 最终一致性检查
            if sum(b_alloc.values()) != b_total or sum(c_alloc.values()) != c_total:
                return None, None, "B/C 总量校正失败"
            for code in codes:
                if b_alloc.get(code, 0) > b_stock_map.get(code, 0) or c_alloc.get(code, 0) > c_stock_map.get(code, 0):
                    return None, None, f"代码={code} 分配超过库存"
            return b_alloc, c_alloc, None

        # 计算最大可生成套数 N（函数级注释）：
        # - 逐代码总量约束：N * global_alloc_plan[code] <= B_stock(code)+C_stock(code)
        # - 题型总量约束：N * b_need_total <= sum(B_stock)，N * c_need_total <= sum(C_stock)
        # - 逐代码类型约束：依据当前库存比例拆分一套的 B/C，保证 N * b_one(code) <= B_stock(code)，N * c_one(code) <= C_stock(code)
        def _compute_max_sets(global_alloc: dict, b_stock_map: dict, c_stock_map: dict, b_total: int, c_total: int) -> tuple:
            """求可生成的最大套数上界 N 及限制因子（函数级注释）。

            返回：(N_max, limit_reason)；其中 limit_reason 描述触发上界的约束来源。
            该值作为安全上界，批量生成时仍会在每组根据当前库存动态重算分配以避免并发/占用带来的误差。
            """
            total_b_cap = int(sum(int(v) for v in b_stock_map.values()))
            total_c_cap = int(sum(int(v) for v in c_stock_map.values()))
            n_b_total = total_b_cap // max(b_total, 1)
            n_c_total = total_c_cap // max(c_total, 1)
            # 逐代码总量约束
            n_code_total = float('inf')
            min_code_total = None
            for code, need in global_alloc.items():
                if int(need) <= 0:
                    continue
                cap = int(b_stock_map.get(code, 0)) + int(c_stock_map.get(code, 0))
                val = cap // int(need)
                if val < n_code_total:
                    n_code_total = val
                    min_code_total = code
            # 依据全局目标占比分配一套的 B/C（最大余数法）
            exam_total = int(sum(int(v) for v in global_alloc.values()))
            if exam_total <= 0:
                return 0, '规则总量为0'
            ratio = {c: int(global_alloc[c]) / float(exam_total) for c in global_alloc.keys()}
            b_one = allocate_counts(ratio, b_total)  # 使用与 allocate_counts 一致的策略
            # 注意：allocate_counts 对“总和==b_total”有校正，b_one 即每码的 B 需求
            c_one = {c: int(global_alloc[c]) - int(b_one.get(c, 0)) for c in global_alloc.keys()}
            # 逐代码在类型上的约束
            n_b_code = float('inf'); min_b_code = None
            for code, need_b in b_one.items():
                if int(need_b) > 0:
                    cap_b = int(b_stock_map.get(code, 0))
                    val = cap_b // int(need_b)
                    if val < n_b_code:
                        n_b_code = val; min_b_code = code
            n_c_code = float('inf'); min_c_code = None
            for code, need_c in c_one.items():
                if int(need_c) > 0:
                    cap_c = int(c_stock_map.get(code, 0))
                    val = cap_c // int(need_c)
                    if val < n_c_code:
                        n_c_code = val; min_c_code = code
            # 综合候选
            candidates = [n_b_total, n_c_total]
            if n_code_total != float('inf'):
                candidates.append(int(n_code_total))
            if n_b_code != float('inf'):
                candidates.append(int(n_b_code))
            if n_c_code != float('inf'):
                candidates.append(int(n_c_code))
            n_max = int(max(0, min(candidates)))
            # 生成限制因子描述
            reason = '未知'
            if n_max == n_b_total:
                reason = 'B总量'
            elif n_max == n_c_total:
                reason = 'C总量'
            elif (min_code_total is not None) and (n_max == int(n_code_total)):
                reason = f'{min_code_total}(总量)'
            elif (min_b_code is not None) and (n_max == int(n_b_code)):
                reason = f'{min_b_code}(B类型)'
            elif (min_c_code is not None) and (n_max == int(n_c_code)):
                reason = f'{min_c_code}(C类型)'
            return n_max, reason

        # 若启用自动最大套数，覆盖 group_count
        auto_max_count = None
        if auto_max_flag:
            auto_max_count, limit_reason = _compute_max_sets(global_alloc_plan, b_stock, c_stock, b_need_total, c_need_total)
            group_count = int(auto_max_count)
            logging.info(f"[GenerateSet] 自动最大套数：N={group_count} | 限制因子={limit_reason}")
        else:
            group_count = int(group_count)

        # ---- 生成每组 ----
        generated_files = []
        for g in range(1, group_count + 1):
            group_questions = []
            log_idx = 0
            # 每组开始前，按当前可用库存动态拆分一次 B/C，避免上一组占用导致的不足（函数级注释）。
            b_avail_all = b_pool[~b_pool['试题ID'].astype(str).isin(used_ids)].copy()
            c_avail_all = c_pool[~c_pool['试题ID'].astype(str).isin(used_ids)].copy()
            b_stock_cur = b_avail_all.groupby('3级代码')['试题ID'].count().to_dict()
            c_stock_cur = c_avail_all.groupby('3级代码')['试题ID'].count().to_dict()
            b_alloc_plan, c_alloc_plan, err = split_alloc_by_stock(global_alloc_plan, b_stock_cur, c_stock_cur, b_need_total, c_need_total)
            if err:
                return jsonify({'success': False, 'error': f'第{g}组分配失败：{err}'}), 400

            # 先抽B型：按『全部代码』的分配逐码抽取
            b_need = type_req.get('B', 0)
            if b_need > 0:
                b_avail = b_avail_all
                if len(b_avail) < b_need:
                    return jsonify({'success': False, 'error': f'B型题剩余不足，需要{b_need}，剩余{len(b_avail)}'}), 400
                b_parts = []
                for code, cnt in b_alloc_plan.items():
                    if cnt <= 0:
                        continue
                    sub = b_avail[b_avail['3级代码'] == code]
                    # 这里库存在上一步已校验，不足不会发生；若因并发减少则回退报错
                    if len(sub) < cnt:
                        return jsonify({'success': False, 'error': f'并发导致库存变化：B型 {code} 需要{cnt}，剩余{len(sub)}'}), 400
                    pick = sub.sample(n=cnt, random_state=None)
                    # 逐题日志
                    for qid in pick['试题ID'].astype(str).tolist():
                        log_idx += 1
                        logging.info(f"[GenerateSet] 已抽第{log_idx}题：题型=B 3级代码={code} 试题ID={qid}")
                    b_parts.append(pick)
                    used_ids.update(pick['试题ID'].astype(str))
                got_b = sum(len(p) for p in b_parts)
                logging.info(f"[GenerateSet] 规则行(B)完成：计划抽{b_need} / 实际抽{got_b}")
                group_questions.extend(b_parts)

            # 再抽C型：同样逐码抽取
            c_need = type_req.get('C', 0)
            if c_need > 0:
                c_avail = c_avail_all
                if len(c_avail) < c_need:
                    return jsonify({'success': False, 'error': f'C型题剩余不足，需要{c_need}，剩余{len(c_avail)}'}), 400
                c_parts = []
                for code, cnt in c_alloc_plan.items():
                    if cnt <= 0:
                        continue
                    sub = c_avail[c_avail['3级代码'] == code]
                    if len(sub) < cnt:
                        return jsonify({'success': False, 'error': f'并发导致库存变化：C型 {code} 需要{cnt}，剩余{len(sub)}'}), 400
                    pick = sub.sample(n=cnt, random_state=None)
                    for qid in pick['试题ID'].astype(str).tolist():
                        log_idx += 1
                        logging.info(f"[GenerateSet] 已抽第{log_idx}题：题型=C 3级代码={code} 试题ID={qid}")
                    c_parts.append(pick)
                    used_ids.update(pick['试题ID'].astype(str))
                got_c = sum(len(p) for p in c_parts)
                logging.info(f"[GenerateSet] 规则行(C)完成：计划抽{c_need} / 实际抽{got_c}")
                group_questions.extend(c_parts)

            # 合并本组
            if not group_questions:
                return jsonify({'success': False, 'error': '无可用题目，请检查题型/知识点分布或题库内容'}), 400
            final = pd.concat(group_questions, ignore_index=True)
            # 文件命名加入时间戳，避免重名与权限冲突（函数级注释：采用 YYYYMMDD_HHMMSS 格式）。
            ts = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
            out_file = os.path.join(out_dir, f'group_{g}_{ts}.xlsx')
            final.to_excel(out_file, index=False)
            generated_files.append(out_file)

        payload = {
            'success': True,
            'message': f'成功生成{group_count}组试卷',
            'output_dir': out_dir,
            'files': generated_files
        }
        if auto_max_flag:
            payload['max_groups'] = int(auto_max_count or 0)
            payload['limit_reason'] = limit_reason if auto_max_count is not None else ''
        return jsonify(payload)

    except Exception as e:
        logging.exception("api_generate_paper_set error")
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/api/merge_groups', methods=['POST'])
def api_merge_groups():
    """合并输出目录下的 group_*.xlsx 到单个工作表（函数级注释）。

    功能与规则：
    - 扫描指定输出目录中的所有 `group_*.xlsx` 文件；
    - 为每条记录添加两列：`组号`（来自文件名）与 `在试卷顺序`（1..N）；
    - 合并为一个 DataFrame 并导出为单个 Excel 文件的单个工作表；
    - 若可用，则尝试使用项目的样式导出函数 `apply_excel_template_style`，否则使用 pandas 默认导出。

    请求参数（FormData）：
    - output_dir：必填，输出目录路径；
    - combined_name：选填，合并后的 Excel 文件名，默认 `all_groups_single.xlsx`。

    返回：JSON，包含 `success`、`output_path` 或 `error`。
    """
    try:
        from pathlib import Path
        import re
        import pandas as pd
        from flask import request, jsonify

        out_dir = str(request.form.get('output_dir', '')).strip()
        combined_name = str(request.form.get('combined_name', 'all_groups_single.xlsx')).strip()
        if not out_dir:
            return jsonify({'success': False, 'error': '缺少参数：output_dir'}), 400
        base = Path(out_dir)
        if not base.exists() or not base.is_dir():
            return jsonify({'success': False, 'error': '输出目录不存在或不可访问'}), 400

        files = sorted(list(base.glob('group_*.xlsx')))
        if not files:
            return jsonify({'success': False, 'error': '未找到任何 group_*.xlsx 文件'}), 400

        merged = []
        for f in files:
            try:
                df = pd.read_excel(f, dtype=str).fillna('')
            except Exception:
                # 跳过不可读文件
                continue
            # 从文件名解析组号（函数级注释：形如 group_7_20250101_120102.xlsx → 7）
            m = re.search(r"group_(\d+)_", f.name)
            group_no = int(m.group(1)) if m else 0
            # 插入两列：组号、在试卷顺序（函数级注释：在试卷顺序为1..N）
            order_col = list(range(1, len(df) + 1))
            df.insert(0, '组号', group_no)
            df.insert(1, '在试卷顺序', order_col)
            merged.append(df)

        if not merged:
            return jsonify({'success': False, 'error': '所有文件均不可读取或为空'}), 400

        final_df = pd.concat(merged, ignore_index=True)
        output_path = str(base / (combined_name or 'all_groups_single.xlsx'))

        # 优先使用样式导出（函数级注释：若项目导出工具可用则使用其中文表头样式）
        used_styled_export = False
        try:
            from excel_exporter import apply_excel_template_style  # noqa: F401
            apply_excel_template_style(final_df, output_path, '所有组单页', None, False)
            used_styled_export = True
        except Exception:
            # Fallback：直接导出
            final_df.to_excel(output_path, index=False)

        return jsonify({'success': True, 'output_path': output_path, 'styled': used_styled_export})

    except Exception as e:
        import logging
        logging.exception('api_merge_groups error')
        return jsonify({'success': False, 'error': str(e)}), 500

if __name__ == '__main__':
    app.run(debug=False, host='0.0.0.0', port=5000)
def validate_template_content(xlsx_path: str) -> bool:
    """校验上传的规则模板内容是否合规（函数级注释）。

    校验要点：
    - 能读取到 Sheet1/Sheet2（或候选名称）并包含关键列；
    - Sheet1 的首行『题库名称』不得包含 RLZY（直接拒绝）；
    - Sheet2 存在『3级代码』『3级比重(%)』两列，且代码形如 L1-L2-L3（三段）。

    返回：True 表示内容合规；False 表示不合规。
    """
    try:
        import pandas as _pd
        xls = _pd.ExcelFile(xlsx_path, engine='openpyxl')
        # 读取 Sheet1（题型分布）
        df1 = None
        for cand in ['题型分布', 'Sheet1', 'sheet1', 'SHEET1']:
            try:
                df1 = xls.parse(cand, dtype=str)
                break
            except Exception:
                continue
        if df1 is None:
            # 兜底第一个工作表
            df1 = xls.parse(xls.sheet_names[0], dtype=str)
        df1 = df1.fillna('')
        cols1 = [str(c).strip().replace(' ', '').replace('　', '') for c in df1.columns]
        if not any(c in cols1 for c in ['题库名称','题库名称question_bank_name','题库代码']):
            return False
        # 题库名称不得包含 RLZY
        try:
            bank_name = str(df1.iloc[0][df1.columns[0]]).strip()
            if any(p.lower() in bank_name.lower() for p in FORBIDDEN_PATTERNS):
                return False
        except Exception:
            pass

        # 读取 Sheet2（知识点分布）
        df2 = None
        for cand in ['知识点分布', 'Sheet2', 'sheet2', 'SHEET2']:
            try:
                df2 = xls.parse(cand, dtype=str)
                break
            except Exception:
                continue
        if df2 is None:
            # 兜底第二或第一个工作表
            sheet_name = xls.sheet_names[1] if len(xls.sheet_names) > 1 else xls.sheet_names[0]
            df2 = xls.parse(sheet_name, dtype=str)
        df2 = df2.fillna('')
        cols2 = [str(c).strip().replace(' ', '').replace('　', '') for c in df2.columns]
        # 允许别名映射
        mapping = {}
        for col in df2.columns:
            c = str(col)
            if ('3级代码' in c) or ('三级代码' in c) or ('Level3Code' in c):
                mapping[col] = '3级代码'
            if ('3级比重' in c) or ('三级比重' in c) or ('Level3Proportion' in c) or ('3级比重%' in c):
                mapping[col] = '3级比重(%)'
        if mapping:
            df2 = df2.rename(columns=mapping)
            cols2 = [str(c).strip().replace(' ', '').replace('　', '') for c in df2.columns]
        if ('3级代码' not in cols2) or ('3级比重(%)' not in cols2):
            return False
        # 简单代码格式检查：形如 L1-L2-L3（三段）
        sample_ok = 0
        sample_total = 0
        for _, row in df2.iterrows():
            code = str(row.get('3级代码','')).strip()
            if code:
                sample_total += 1
                if code.count('-') == 2:
                    sample_ok += 1
            if sample_total >= 30:
                break
        # 至少 80% 的采样符合格式
        if sample_total > 0 and (sample_ok / sample_total) < 0.8:
            return False
        return True
    except Exception as _e:
        logger.warning(f"模板内容校验异常: {_e}")
        return False
