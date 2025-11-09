# -*- coding: utf-8 -*-
"""
Release helper script
- Copies the built distribution folder to `release/PHRL_题库管理系统_<timestamp>`
- Ensures the `release` directory exists
- Prints the final release path for convenience
"""
import os
import shutil
import datetime


def ensure_dir(path: str) -> None:
    """确保目录存在，如果不存在则创建。"""
    os.makedirs(path, exist_ok=True)


def make_release(dist_name: str = "PHRL题库管理系统", release_root: str = "release") -> str:
    """生成带时间戳的release包并返回其绝对路径。"""
    dist_src = os.path.join("dist", dist_name)
    if not os.path.isdir(dist_src):
        raise FileNotFoundError(f"构建输出不存在: {dist_src}")

    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M")
    ensure_dir(release_root)
    dest = os.path.join(release_root, f"PHRL_题库管理系统_{ts}")

    shutil.copytree(dist_src, dest, dirs_exist_ok=True)
    return os.path.abspath(dest)


def main() -> None:
    """主执行入口，生成release包并打印路径。"""
    try:
        final_path = make_release()
        print(f"Release package ready: {final_path}")
    except Exception as e:
        print(f"生成release失败: {e}")
        raise