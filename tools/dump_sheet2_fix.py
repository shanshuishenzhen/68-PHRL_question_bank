import os
import json
import pandas as pd
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
try:
    from app import get_latest_template_path as _get_tpl
    def get_latest_template_path():
        """获取最新模板绝对路径（优先使用应用函数）。"""
        return _get_tpl()
except Exception:
    def get_latest_template_path():
        """获取最新模板绝对路径（回退读取 .template_info.json 或 latest_template.xlsx）。"""
        info_file = ROOT / 'uploads' / '.template_info.json'
        latest_file = ROOT / 'uploads' / 'latest_template.xlsx'
        try:
            if info_file.exists():
                info = json.load(open(info_file, 'r', encoding='utf-8'))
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


def normalize(col):
    """标准化列名：保留中文部分，移除空格/全角空格。"""
    if isinstance(col, str):
        c = col.split('\n')[0].strip().replace(' ', '').replace('\u3000', '')
        return c
    return str(col)


def choose_sheet(xls):
    """选择知识点分布Sheet，优先'知识点分布'，否则尝试Sheet2及次序回退。"""
    for cand in ['知识点分布', 'Sheet2', 'sheet2', 'SHEET2']:
        if cand in xls.sheet_names:
            return cand
    return xls.sheet_names[1] if len(xls.sheet_names) >= 2 else xls.sheet_names[0]


def dump_sheet2():
    """读取并解析Sheet2，输出列名、前20行、0值行、有效分布摘要。"""
    logs = []
    if not os.path.exists(EXCEL_PATH):
        logs.append(f"[Dump] 文件不存在: {EXCEL_PATH}")
        with open(OUTPUT_PATH, 'w', encoding='utf-8') as f:
            f.write('\n'.join(logs))
        return
    try:
        xls = pd.ExcelFile(EXCEL_PATH, engine='openpyxl')
        sheet_name = choose_sheet(xls)
        df2 = pd.read_excel(xls, sheet_name=sheet_name, dtype=str)
        logs.append(f"[Dump] 选用规则Sheet: {sheet_name} | 文件: {EXCEL_PATH}")

        # 规范列头
        df2.columns = [normalize(c) for c in df2.columns]
        header_map = {
            '1级代码': ['1级代码', '一级代码', '1级代码Level1Code', 'Level1Code', '1级代码Level1Code'],
            '1级比重(%)': ['1级比重(%)', '一级比重(%)', 'Level1Proportion(%)', '1级比重%', '一级比重%'],
            '2级代码': ['2级代码', '二级代码', '2级代码Level2Code', 'Level2Code'],
            '2级比重(%)': ['2级比重(%)', '二级比重(%)', 'Level2Proportion(%)', '2级比重%', '二级比重%'],
            '3级代码': ['3级代码', '三级代码', '3级代码Level3Code', 'Level3Code'],
            '3级比重(%)': ['3级比重(%)', '三级比重(%)', 'Level3Proportion(%)', '3级比重%', '三级比重%'],
        }
        renames = {}
        for std_col, aliases in header_map.items():
            for col in df2.columns:
                if col in aliases:
                    renames[col] = std_col
        df2 = df2.rename(columns=renames)
        logs.append(f"[Dump] 规范列头: {list(df2.columns)}")

        # 预览
        preview_cols = [c for c in ['1级代码','1级比重(%)','2级代码','2级比重(%)','3级代码','3级比重(%)'] if c in df2.columns]
        logs.append(f"[Dump] 预览列: {preview_cols}")
        try:
            preview = df2[preview_cols].head(20)
            logs.append("[Dump] 前20行:")
            logs.append(preview.to_string(index=False))
        except Exception as e:
            logs.append(f"[Dump] 前20行输出失败: {e}")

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

        with open(OUTPUT_PATH, 'w', encoding='utf-8') as f:
            f.write('\n'.join(logs))
    except Exception as e:
        with open(OUTPUT_PATH, 'w', encoding='utf-8') as f:
            f.write(f"[Dump] 解析失败: {e}")


if __name__ == '__main__':
    dump_sheet2()