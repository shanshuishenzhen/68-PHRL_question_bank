import pandas as pd
from pathlib import Path
import os, json

# 兼容工具：优先读取 .template_info.json 记录的绝对路径
ROOT = Path(__file__).resolve().parent.parent
info_file = ROOT / 'uploads' / '.template_info.json'
latest_file = ROOT / 'uploads' / 'latest_template.xlsx'
try:
    if info_file.exists():
        info = json.load(open(info_file, 'r', encoding='utf-8'))
        p = info.get('path')
        if p and os.path.exists(p):
            TEMPLATE_PATH = Path(p)
        else:
            TEMPLATE_PATH = latest_file
    else:
        TEMPLATE_PATH = latest_file
except Exception:
    TEMPLATE_PATH = latest_file

def read_sheet_with_candidates(xlsx_path: Path, candidates, header=None):
    """
    函数：按候选名称读取Excel工作表，返回DataFrame。
    - 参数：xlsx_path为Excel路径；candidates为可能的Sheet名列表；header为表头设置（可为None或[0,1]）。
    - 行为：依次尝试各候选名读取，命中则返回DataFrame；均失败则抛出明确异常，提示需要包含任一候选工作表。
    """
    xl = pd.ExcelFile(xlsx_path, engine='openpyxl')
    last_err = None
    for cand in candidates:
        try:
            return xl.parse(cand, header=header)
        except Exception as e:
            last_err = e
            continue
    raise ValueError(f"未找到工作表，需包含以下任一名称：{', '.join(candidates)}")


def main():
    """
    函数：验证SPCT模板的Sheet名称与读取容错，打印解析结果摘要。
    - 输出：模板的Sheet列表；Sheet1/Sheet2候选读取成功与行列数。
    """
    print('模板路径:', TEMPLATE_PATH)
    xl = pd.ExcelFile(TEMPLATE_PATH, engine='openpyxl')
    print('所有工作表:', xl.sheet_names)

    s1 = read_sheet_with_candidates(TEMPLATE_PATH, ['题型分布', 'Sheet1', 'sheet1', 'SHEET1'], header=[0,1])
    print('Sheet1解析: 行数=', len(s1), '列数=', len(s1.columns))

    s2 = read_sheet_with_candidates(TEMPLATE_PATH, ['知识点分布', 'Sheet2', 'sheet2', 'SHEET2'], header=[0,1])
    print('Sheet2解析: 行数=', len(s2), '列数=', len(s2.columns))


if __name__ == '__main__':
    main()