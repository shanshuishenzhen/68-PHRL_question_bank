import argparse
import hashlib
import os
from pathlib import Path
import shutil


def compute_sha256(file_path: Path) -> str:
    """
    计算指定文件的 SHA-256 校验和，用于内容一致性比较。

    参数:
        file_path: 需要计算的文件路径。

    返回:
        文件内容的 SHA-256 十六进制表示字符串。
    """
    h = hashlib.sha256()
    with file_path.open('rb') as f:
        for chunk in iter(lambda: f.read(8192), b""):
            h.update(chunk)
    return h.hexdigest()


def iter_files(base: Path):
    """
    遍历目录下的所有文件，返回相对于 base 的相对路径生成器。

    参数:
        base: 要遍历的根目录。

    产出:
        相对路径 (Path，相对于 base)。
    """
    for root, dirs, files in os.walk(base):
        # 跳过常见不需要合并的目录
        rel_root = Path(root).relative_to(base)
        if any(part in {'.git', '.trae', '.vercel', '__pycache__', '.pytest_cache'} for part in rel_root.parts):
            continue
        for name in files:
            yield (Path(root) / name).relative_to(base)


def copy_missing_files(src: Path, dest: Path) -> list[Path]:
    """
    将 src 中不存在于 dest 的文件复制到 dest，保持原有相对路径结构。

    参数:
        src: 源目录（例如 61-PHRL_question_bank）。
        dest: 目标目录（主目录）。

    返回:
        被复制的相对路径列表。
    """
    copied = []
    for rel in iter_files(src):
        src_file = src / rel
        dest_file = dest / rel
        if not dest_file.exists():
            dest_file.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src_file, dest_file)
            copied.append(rel)
    return copied


def find_content_differences(src: Path, dest: Path) -> list[tuple[Path, str, str]]:
    """
    查找两目录中同名路径的内容差异，返回差异文件及校验和对。

    参数:
        src: 源目录。
        dest: 目标目录。

    返回:
        列表，元素为 (相对路径, src_hash, dest_hash)。
    """
    diffs = []
    for rel in iter_files(src):
        src_file = src / rel
        dest_file = dest / rel
        if dest_file.exists():
            try:
                src_hash = compute_sha256(src_file)
                dest_hash = compute_sha256(dest_file)
            except Exception:
                # 遇到不可读文件，跳过比较但不影响流程
                continue
            if src_hash != dest_hash:
                diffs.append((rel, src_hash, dest_hash))
    return diffs


def main():
    """
    主入口：比较并合并 61 子目录到主目录，仅复制缺失文件，并报告内容差异。

    运行示例:
        python tools/unify_subproject.py --source 61-PHRL_question_bank --dest .

    标志说明:
        --source: 源子项目路径（默认 61-PHRL_question_bank）。
        --dest: 目标主目录路径（默认当前目录）。
        --delete: 合并后删除源目录（默认不删除）。
    """
    parser = argparse.ArgumentParser(description="Unify subproject into main directory")
    parser.add_argument("--source", default="61-PHRL_question_bank", help="source subproject path")
    parser.add_argument("--dest", default=".", help="destination root path")
    parser.add_argument("--delete", action="store_true", help="delete source directory after unify")
    args = parser.parse_args()

    src = Path(args.source).resolve()
    dest = Path(args.dest).resolve()

    if not src.exists() or not src.is_dir():
        print(f"[ERROR] Source directory not found: {src}")
        return
    if not dest.exists() or not dest.is_dir():
        print(f"[ERROR] Destination directory not found: {dest}")
        return

    copied = copy_missing_files(src, dest)
    diffs = find_content_differences(src, dest)

    print("=== Unify Summary ===")
    print(f"Source: {src}")
    print(f"Destination: {dest}")
    print(f"Copied missing files: {len(copied)}")
    for rel in copied:
        print(f"  + {rel}")
    print(f"Content differences (same path, different hash): {len(diffs)}")
    for rel, s_h, d_h in diffs[:20]:
        print(f"  ! {rel}\n    src={s_h}\n    dst={d_h}")
    if len(diffs) > 20:
        print(f"  ... and {len(diffs) - 20} more")

    if args.delete:
        try:
            shutil.rmtree(src)
            print(f"[OK] Deleted source directory: {src}")
        except Exception as e:
            print(f"[ERROR] Failed to delete {src}: {e}")


if __name__ == "__main__":
    main()