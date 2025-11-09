import pandas as pd
from pathlib import Path
import sys


def _normalize(col: str) -> str:
    """函数：规范化列名，移除换行与两侧空白。"""
    return str(col).replace('\n', '').strip()


def parse_sheet1_summary(xlsx_path: Path):
    """函数：读取 Sheet1（题型分布），输出总题数与每题分值集合。

    - 支持表头别名：'题库名称'/'question_bank_name'、'题型'/'题型代码'、'题量'/'question_count'、'分值'/'score_value'
    - 返回：(total_questions, score_values_set)
    """
    xl = pd.ExcelFile(xlsx_path, engine='openpyxl')
    df1 = xl.parse('题型分布', dtype=str).fillna('')
    # 规范列名
    df1.columns = [_normalize(c) for c in df1.columns]
    # 列映射
    mapping = {}
    for c in df1.columns:
        lc = _normalize(c)
        if lc in ['题库名称', 'question_bank_name']:
            mapping[c] = '题库名称'
        elif lc in ['题型', '题型代码', 'question_type_code']:
            mapping[c] = '题型'
        elif lc in ['题量', 'question_count']:
            mapping[c] = '题量'
        elif lc in ['分值', 'score_value']:
            mapping[c] = '分值'
    df1 = df1.rename(columns=mapping)
    if not {'题库名称', '题型', '题量', '分值'}.issubset(set(df1.columns)):
        raise ValueError('题型分布Sheet缺少必要列：题库名称/题型/题量/分值')
    # 统计
    total_questions = 0
    score_values = set()
    for _, row in df1.iterrows():
        q = str(row['题量']).strip()
        s = str(row['分值']).strip()
        try:
            total_questions += int(float(q))
        except Exception:
            continue
        try:
            score_values.add(float(s))
        except Exception:
            pass
    return total_questions, sorted(score_values)


def parse_sheet2_distribution(xlsx_path: Path):
    """函数：读取 Sheet2（知识点分布），返回所有『3级代码 → 比重(%)』。

    - 兼容工作表名：'知识点分布' / 'Sheet2' 等
    - 兼容列名别名：'三级代码'、'3级代码Level3Code' 等；'3级比重(%)' 的各种变体
    - 百分比支持『12』『12%』『12％』形式，统一解析为 float
    """
    xl = pd.ExcelFile(xlsx_path, engine='openpyxl')
    df2 = None
    for cand in ['知识点分布', 'Sheet2', 'sheet2', 'SHEET2']:
        try:
            df2 = xl.parse(cand, dtype=str)
            break
        except Exception:
            continue
    if df2 is None:
        return {}
    df2 = df2.fillna('')
    df2.columns = [_normalize(c) for c in df2.columns]
    # 列别名映射
    renames = {}
    for c in df2.columns:
        cc = _normalize(c)
        if ('3级代码' in cc) or ('三级代码' in cc) or ('level_3_code' in cc.lower()):
            renames[c] = '3级代码'
        if ('3级比重' in cc) or ('三级比重' in cc) or ('proportion' in cc.lower()) or ('level_3_weight' in cc.lower()) or ('3级比重%' in cc):
            renames[c] = '3级比重(%)'
    df2 = df2.rename(columns=renames)
    if not {'3级代码', '3级比重(%)'}.issubset(set(df2.columns)):
        return {}
    dist = {}
    for _, row in df2.iterrows():
        code = str(row.get('3级代码', '')).strip()
        raw = str(row.get('3级比重(%)', '')).strip().replace('％', '%')
        if not code or code.count('-') != 2:
            continue
        s = raw
        if s.endswith('%'):
            s = s[:-1]
        try:
            dist[code] = float(s)
        except Exception:
            # 尝试在该行其他单元格寻找数字
            vals = [v for v in row.tolist() if str(v).replace('％','%').replace('%','').replace('.', '', 1).isdigit()]
            if vals:
                try:
                    dist[code] = float(str(vals[-1]).replace('％','%').replace('%',''))
                except Exception:
                    dist[code] = 0.0
            else:
                dist[code] = 0.0
    return dist


def main():
    """函数：主入口，支持命令行传入xlsx路径并打印Sheet1/Sheet2摘要。"""
    # 路径优先使用命令行参数
    if len(sys.argv) >= 2 and sys.argv[1].lower().endswith('.xlsx'):
        xlsx_path = Path(sys.argv[1])
    else:
        # 使用系统记录的最新上传模板路径
        from app import get_latest_template_path
        xlsx_path = Path(get_latest_template_path())

    try:
        total, scores = parse_sheet1_summary(xlsx_path)
        dist = parse_sheet2_distribution(xlsx_path)
    except Exception as e:
        print(f'读取Excel失败: {e}')
        sys.exit(1)

    print(f"模板文件: {xlsx_path}")
    print("Sheet1 摘要:")
    print(f"  - 总题数: {total}")
    print(f"  - 每题分值集合: {scores}")
    print("\nSheet2 3级代码/需求比重(%):")
    if not dist:
        print("  (未解析到任何3级分布)")
    else:
        for k in sorted(dist.keys()):
            print(f"  {k}: {dist[k]}")

    print('\n注意：验证时不使用难度代码和一致性代码作为筛选条件。')


if __name__ == '__main__':
    main()