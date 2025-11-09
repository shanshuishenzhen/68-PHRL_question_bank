"""检查 uploads 中当前模板的 Sheet1 列名并打印前 3 行。

函数级注释：
- 自动定位 uploads 下的最新模板或 `latest_template.xlsx`。
- 优先读取 `题型分布`，否则回退 `Sheet1/sheet1/SHEET1`，并规范化双行表头。
- 检查是否缺少必需列：题库名称、题型、题量、分值；若缺“题型”但存在“题型代码”，自动补齐并保存修复副本。
- 打印规范化后的列名与前3行数据，便于核查。
"""

import os
import glob
import datetime
import pandas as pd
from pathlib import Path

REQUIRED = {"题库名称", "题型", "题量", "分值"}


def resolve_latest_upload() -> str:
    """函数：解析 uploads 目录里最新的 xlsx 文件。

    - 若存在 `uploads/latest_template.xlsx` 优先使用。
    - 否则选择按修改时间排序的最新 `*.xlsx`。
    """
    root = Path(__file__).resolve().parent.parent
    uploads = root / "uploads"
    latest_tag = uploads / "latest_template.xlsx"
    if latest_tag.exists():
        return str(latest_tag)
    files = [str(p) for p in uploads.glob("*.xlsx") if not p.name.startswith("~$")]
    if not files:
        raise FileNotFoundError("uploads 下未找到 xlsx 模板文件")
    return max(files, key=os.path.getmtime)


def log_file_info(prefix: str, path: str) -> None:
    """函数：打印文件绝对路径与修改时间。"""
    abs_path = os.path.abspath(path)
    mtime = os.path.getmtime(abs_path)
    ts = datetime.datetime.fromtimestamp(mtime).strftime("%Y-%m-%d %H:%M:%S")
    print(f"[CHECK] {prefix}: path={abs_path} mtime={ts}")


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """函数：规范化双行表头至中文列名。

    - 对 MultiIndex 只取第一个层级；移除换行、空格与全角空格。
    """
    new_cols = []
    for col in df.columns:
        base = col[0] if isinstance(col, tuple) and len(col) > 0 else col
        base = str(base)
        if "\n" in base:
            base = base.split("\n")[0]
        base = base.strip().replace(" ", "").replace("　", "")
        new_cols.append(base)
    df.columns = new_cols
    return df


def read_sheet(filepath: str) -> pd.DataFrame:
    """函数：读取题型分布工作表，兼容多候选名。

    - 候选：`题型分布`, `Sheet1`, `sheet1`, `SHEET1`
    - 使用 `header=[0,1]` 处理双行表头。
    """
    xls = pd.ExcelFile(filepath, engine="openpyxl")
    last_err = None
    for cand in ["题型分布", "Sheet1", "sheet1", "SHEET1"]:
        try:
            df = xls.parse(cand, header=[0, 1])
            print(f"[CHECK] 命中工作表: {cand}")
            return df
        except Exception as e:
            last_err = e
            continue
    raise ValueError("未找到题型分布相关工作表：题型分布/Sheet1/sheet1/SHEET1")


def main() -> None:
    """主函数：检查并在必要时自动补齐“题型”列，打印列名和前三行数据。"""
    path = resolve_latest_upload()
    log_file_info("template", path)
    df1 = read_sheet(path)
    df1 = normalize_columns(df1)
    print("[CHECK] 规范化后列:", list(df1.columns))

    missing = REQUIRED - set(df1.columns)
    # 若仅缺“题型”且存在“题型代码”，自动补齐
    if ("题型" in missing) and ("题型代码" in df1.columns):
        df1["题型"] = df1["题型代码"]
        missing = REQUIRED - set(df1.columns)
        fixed_path = os.path.join(os.path.dirname(path), "forced_fix_" + os.path.basename(path))
        with pd.ExcelWriter(fixed_path, engine="openpyxl") as writer:
            df1.to_excel(writer, sheet_name="题型分布", index=False)
        log_file_info("forced-fix saved", fixed_path)
        print("[CHECK] 已自动补齐‘题型’列并输出修复副本。")

    if missing:
        print("[CHECK] 仍缺少必需列:", ", ".join(sorted(missing)))
    else:
        print("[CHECK] 必需列已齐全。")

    # 打印前3行（去除全空行）
    preview = df1.dropna(how="all").head(3)
    print("[CHECK] 前3行数据预览:")
    print(preview.to_string(index=False))


if __name__ == "__main__":
    main()