# 调试脚本索引

目的：集中存放一次性/排查用的 `debug_*.py` 脚本，保持主目录整洁。

包含脚本：
- `debug_excel_header.py`：用于定位 Excel 表头解析问题的快速检查。
- `debug_header_issue.py`：针对表头异常场景的最小复现与验证。
- `debug_index.py`：索引/定位某类记录的简易调试入口。
- `debug_paper_generation.py`：组卷流程的局部调试与数据打印。
- `debug_validation.py`：分配校验/一致性检查的快速验证脚本。
- `debug_counts.py`：统计/计数类调试工具（原 tools 目录）。

说明：这些脚本不在核心执行路径中（如 `run.py`/`app.py`），可按需运行或归档删除。