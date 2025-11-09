import os
import json
import pandas as pd
from pathlib import Path

# 项目根目录
ROOT = Path(__file__).resolve().parent.parent

# 优先使用应用内的路径解析函数，失败则回退到本地解析
def get_latest_template_path():
    """获取最新模板绝对路径（函数级注释）。

    优先级：
    - 调用应用的统一解析函数；
    - 读取 `uploads/.template_info.json`（兼容 UTF-8 BOM）；
    - 回退到 `uploads/latest_template.xlsx`。
    """
    try:
        from app import get_latest_template_path as _get_tpl
        return _get_tpl()
    except Exception:
        info_file = ROOT / 'uploads' / '.template_info.json'
        latest_file = ROOT / 'uploads' / 'latest_template.xlsx'
        try:
            if info_file.exists():
                info = json.load(open(info_file, 'r', encoding='utf-8-sig'))
                p = info.get('path')
                if p and os.path.exists(p):
                    return p
        except Exception:
            pass
        return str(latest_file)

EXCEL_PATH = get_latest_template_path()
OUTPUT_PATH = r"d:\68-PHRL_question_bank\uploads\level3sheet_dump.txt"


def parse_ratio(val):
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
        import math
        return float(val) if not (isinstance(val, float) and math.isnan(val)) else None
    except Exception:
        return None


def dump_sheet2():
    """读取模板的知识点分布Sheet，解析并统计三级代码比重，输出日志到文本文件"""
    logs = []
    if not os.path.exists(EXCEL_PATH):
        logs.append(f"[Dump] 文件不存在: {EXCEL_PATH}")
        open(OUTPUT_PATH, 'w', encoding='utf-8').write('\n'.join(logs))
        return
    try:
        # 优先知识点分布
        try:
            xls = pd.ExcelFile(EXCEL_PATH, engine='openpyxl')
        except Exception as e:
            logs.append(f"[Dump] 打开Excel失败: {e}")
            open(OUTPUT_PATH, 'w', encoding='utf-8').write('\n'.join(logs))
            return
        chosen_sheet = None
        for cand in ['知识点分布', 'Sheet2', 'sheet2', 'SHEET2']:
            if cand in xls.sheet_names:
                chosen_sheet = cand
                break
        if not chosen_sheet:
            chosen_sheet = xls.sheet_names[1] if len(xls.sheet_names) >= 2 else xls.sheet_names[0]
        df2 = pd.read_excel(xls, sheet_name=chosen_sheet, dtype=str)
        logs.append(f"[Dump] 选用规则Sheet: {chosen_sheet} | 文件: {EXCEL_PATH}")

        # 规范列头（按\n截断保留中文）
        def normalize(col):
            if isinstance(col, str):
                c = col.split('\n')[0].strip().replace(' ', '').replace('\u3000', '')
                return c
            return str(col)
        df2.columns = [normalize(c) for c in df2.columns]
        header_map = {
            '1级代码': ['1级代码', '一级代码', '1级代码Level1Code', 'Level1Code', '1级 代码'],
            '1级比重(%)': ['1级比重(%)', '一级比重(%)', 'Level1Proportion(%)', '1级比重%', '一级比重%'],
            '2级代码': ['2级代码', '二级代码', '2级代码Level2Code', 'Level2Code', '2级 代码'],
            '2级比重(%)': ['2级比重(%)', '二级比重(%)', 'Level2Proportion(%)', '2级比重%', '二级比重%'],
            '3级代码': ['3级代码', '三级代码', '3级代码Level3Code', 'Level3Code', '3级 代码'],
            '3级比重(%)': ['3级比重(%)', '三级比重(%)', 'Level3Proportion(%)', '3级比重%', '三级比重%'],
        }
        # 重命名为标准列
        new_columns = {}
        for std_col, aliases in header_map.items():
            for col in df2.columns:
                if col in aliases:
                    new_columns[col] = std_col
        df2 = df2.rename(columns=new_columns)
        logs.append(f"[Dump] 规范列头: {list(df2.columns)}")

        # 打印前20行关键列
        preview_cols = [c for c in ['1级代码','1级比重(%)','2级代码','2级比重(%)','3级代码','3级比重(%)'] if c in df2.columns]
        logs.append(f"[Dump] 预览列: {preview_cols}")
        preview = df2[preview_cols].head(20)
        logs.append("[Dump] 前20行:")
        logs.append(preview.to_string(index=False))

        # 统计3级代码比重缺失或为0的行
        zero_rows = []
        for i, row in df2.iterrows():
            l3 = str(row.get('3级代码', '')).strip()
            l3w = parse_ratio(row.get('3级比重(%)', None))
            if l3 and (l3w is None or (isinstance(l3w, (int, float)) and float(l3w) == 0.0)):
                zero_rows.append((i+1, l3, l3w))
        logs.append(f"[Dump] 3级代码比重为空或0的行数: {len(zero_rows)}")
        if zero_rows:
            logs.append("[Dump] 示例(前10):")
            for r in zero_rows[:10]:
                logs.append(f"  - 行{r[0]}: 3级代码={r[1]}, 3级比重={r[2]}")

        # 汇总有效的3级代码 -> 比重
        dist = {}
        order = []
        for i, row in df2.iterrows():
            l3 = str(row.get('3级代码', '')).strip()
            l3w = parse_ratio(row.get('3级比重(%)', None))
            if l3 and l3w is not None and float(l3w) > 0:
                dist[l3] = dist.get(l3, 0.0) + float(l3w)
                if l3 not in order:
                    order.append(l3)
        total = sum(dist.values())
        logs.append(f"[Dump] 有效3级代码条目: {len(dist)} | 总比重: {total}")
        if order:
            logs.append("[Dump] 前20条分布:")
            for k in order[:20]:
                logs.append(f"  - {k}: {dist[k]}")

        open(OUTPUT_PATH, 'w', encoding='utf-8').write('\n'.join(logs))
    except Exception as e:
        open(OUTPUT_PATH, 'w', encoding='utf-8').write(f'[Dump] 异常: {e}')