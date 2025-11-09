#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
External Paper Comparator

Compare external Excel-based papers (without system Paper IDs) against papers
stored in the system database, and compute question repeat rates.

Usage (Windows PowerShell):
  python external_paper_comparator.py --excel-dir "C:\path\to\external_papers" \
      --db "d:\68-PHRL_question_bank\data\phrl.db" \
      --output "d:\68-PHRL_question_bank\repeat_report.csv"

You can also pass specific files:
  python external_paper_comparator.py --files ext1.xlsx ext2.xlsx ...

如果外部试卷没有试题ID，将基于题干与选项的指纹进行匹配，并可选用模糊匹配阈值。
"""

import os
import re
import csv
import argparse
from typing import List, Dict, Optional, Tuple
import hashlib
import difflib

import pandas as pd
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker

from models import Question, Paper, PaperQuestion


# -------------------------------
# Field aliases for external Excel
# -------------------------------
# 支持常见中文单行表头及变体
FIELD_ALIASES: Dict[str, List[str]] = {
    "id": ["试题ID", "ID", "question_id", "试题ID\nquestion_id", "试题ID\nQuestion ID"],
    "stem": ["试题（题干）", "题干", "question_stem", "试题（题干）\nquestion_stem"],
    "opt_a": ["试题（选项A）", "选项A", "option_a", "试题（选项 A ）", "试题（选项 A ）\nquestion_option_a", "试题（选项 A ）\nquestion_option_A"],
    "opt_b": ["试题（选项B）", "选项B", "option_b", "试题（选项 B ）", "试题（选项 B ）\nquestion_option_b"],
    "opt_c": ["试题（选项C）", "选项C", "option_c", "试题（选项 C ）", "试题（选项 C ）\nquestion_option_c"],
    "opt_d": ["试题（选项D）", "选项D", "option_d", "试题（选项 D ）", "试题（选项 D ）\nquestion_option_d"],
    "opt_e": ["试题（选项E）", "选项E", "option_e", "试题（选项 E ）", "试题（选项 E ）\nquestion_option_e"],
    "answer": ["正确答案", "answer", "correct_answer", "正确答案\ncorrect_answer"],
}


def _normalize_text(text: Optional[str]) -> str:
    """Normalize text for robust matching.
    中文/英文：标准化文本以提升匹配鲁棒性。
    - Lowercase
    - Strip whitespace
    - Collapse multiple spaces
    - Unify common punctuation (Chinese/English)
    - Remove non-essential whitespace/control chars
    """
    if text is None:
        return ""
    s = str(text).lower()
    # unify punctuation
    table = str.maketrans({
        "，": ",",
        "。": ".",
        "；": ";",
        "：": ":",
        "！": "!",
        "？": "?",
        "（": "(",
        "）": ")",
        "【": "[",
        "】": "]",
        "“": '"',
        "”": '"',
        "‘": "'",
        "’": "'",
        "　": " ",  # full-width space
    })
    s = s.translate(table)
    # collapse whitespace
    s = re.sub(r"\s+", " ", s).strip()
    return s


def compute_fingerprint(stem: str, options: List[str], answer: str) -> str:
    """Compute a deterministic fingerprint for a question.
    中文/英文：为试题计算指纹（题干+选项+答案），用于无ID场景的匹配。
    """
    parts = [_normalize_text(stem)] + [_normalize_text(o) for o in options] + [_normalize_text(answer)]
    blob = "|||".join(parts)
    return hashlib.sha256(blob.encode("utf-8")).hexdigest()


def fuzzy_similarity(a: str, b: str) -> float:
    """Compute fuzzy similarity ratio between two normalized strings.
    中文/英文：基于标准化文本，计算模糊相似度（0-1）。
    """
    return difflib.SequenceMatcher(None, _normalize_text(a), _normalize_text(b)).ratio()


def read_external_excel(path: str) -> List[Dict]:
    """Read external Excel and extract questions (id or fingerprint).
    中文/英文：读取外部Excel，提取试题（优先试题ID，否则生成指纹）。
    Returns list of dict: {id?: str, stem: str, options: [a..e], answer: str, fingerprint: str}
    """
    df = pd.read_excel(path, engine="openpyxl")
    # map columns
    def find_col(aliases: List[str]) -> Optional[str]:
        for name in df.columns:
            if str(name).strip() in aliases:
                return name
        return None

    col_id = find_col(FIELD_ALIASES["id"])  # may be None
    col_stem = find_col(FIELD_ALIASES["stem"]) or ""
    col_a = find_col(FIELD_ALIASES["opt_a"]) or ""
    col_b = find_col(FIELD_ALIASES["opt_b"]) or ""
    col_c = find_col(FIELD_ALIASES["opt_c"]) or ""
    col_d = find_col(FIELD_ALIASES["opt_d"]) or ""
    col_e = find_col(FIELD_ALIASES["opt_e"]) or ""
    col_ans = find_col(FIELD_ALIASES["answer"]) or ""

    questions: List[Dict] = []
    for _, row in df.iterrows():
        stem = str(row.get(col_stem, "")).strip()
        if not stem:
            # skip rows without stem
            continue
        options = [str(row.get(col_a, "")), str(row.get(col_b, "")), str(row.get(col_c, "")),
                   str(row.get(col_d, "")), str(row.get(col_e, ""))]
        answer = str(row.get(col_ans, "")).strip()
        qid = None
        if col_id:
            val = str(row.get(col_id, "")).strip()
            qid = val if val else None
        fingerprint = compute_fingerprint(stem, options, answer)
        questions.append({
            "id": qid,
            "stem": stem,
            "options": options,
            "answer": answer,
            "fingerprint": fingerprint,
        })
    return questions


def build_system_index(db_path: str) -> Tuple[Dict[str, Dict], Dict[str, Dict]]:
    """Build system indices for questions and papers.
    中文/英文：构建系统题目与试卷索引。
    Returns:
      - q_index: {id: {id, stem, options, answer, fingerprint}}
      - p_index: {paper_id: {name, question_ids: set([...])}}
    """
    engine = create_engine(f"sqlite:///{db_path}")
    Session = sessionmaker(bind=engine)
    session = Session()
    try:
        q_index: Dict[str, Dict] = {}
        # load all questions
        for q in session.query(Question).all():
            options = [q.option_a or "", q.option_b or "", q.option_c or "", q.option_d or "", q.option_e or ""]
            fp = compute_fingerprint(q.question_stem or "", options, q.correct_answer or "")
            q_index[q.id] = {
                "id": q.id,
                "stem": q.question_stem or "",
                "options": options,
                "answer": q.correct_answer or "",
                "fingerprint": fp,
            }
        # load papers
        p_index: Dict[str, Dict] = {}
        papers = session.query(Paper).all()
        for p in papers:
            pq_ids = set([pq.question_id for pq in session.query(PaperQuestion).filter(PaperQuestion.paper_id == p.id).all()])
            p_index[p.id] = {"name": p.name or "", "question_ids": pq_ids}
        return q_index, p_index
    finally:
        session.close()


def compare_external_to_system(external: List[Dict], q_index: Dict[str, Dict], p_index: Dict[str, Dict], fuzzy_threshold: float = 0.90) -> List[Dict]:
    """Compare external paper to each system paper and compute repeat rates.
    中文/英文：将外部试卷与系统内每套试卷进行对比，计算重复率。
    Returns per system paper: {paper_id, paper_name, duplicate_count, total_external, repeat_rate, match_breakdown}
    """
    # quick lookup sets
    system_ids = set(q_index.keys())
    fp_to_ids: Dict[str, List[str]] = {}
    for qid, q in q_index.items():
        fp_to_ids.setdefault(q["fingerprint"], []).append(qid)

    results: List[Dict] = []
    total_external = len(external)

    # Precompute potential matches for external items
    external_matches: List[Dict] = []
    for item in external:
        matched_ids: List[str] = []
        method = "none"
        if item.get("id") and item["id"] in system_ids:
            matched_ids = [item["id"]]
            method = "id"
        elif item["fingerprint"] in fp_to_ids:
            matched_ids = fp_to_ids[item["fingerprint"]]
            method = "fingerprint"
        else:
            # fuzzy: compare stems against system stems (coarse pass)
            # To keep performant, limit candidates by same first 10 chars normalized
            stem_norm = _normalize_text(item["stem"])[:20]
            candidates = [qid for qid, q in q_index.items() if _normalize_text(q["stem"])[:20] == stem_norm]
            # if too few, broaden search
            if not candidates:
                candidates = list(q_index.keys())
            best_qid = None
            best_ratio = 0.0
            for qid in candidates:
                q = q_index[qid]
                r = fuzzy_similarity(item["stem"], q["stem"])  # stem-only for speed
                if r > best_ratio:
                    best_ratio = r
                    best_qid = qid
            if best_ratio >= fuzzy_threshold and best_qid:
                matched_ids = [best_qid]
                method = f"fuzzy:{best_ratio:.2f}"
        external_matches.append({"matched_ids": matched_ids, "method": method})

    # Aggregate per system paper
    for pid, meta in p_index.items():
        paper_qids = meta["question_ids"]
        dup = 0
        m_breakdown = {"id": 0, "fingerprint": 0, "fuzzy": 0}
        for m in external_matches:
            ids = m["matched_ids"]
            if any(qid in paper_qids for qid in ids):
                dup += 1
                if m["method"] == "id":
                    m_breakdown["id"] += 1
                elif m["method"] == "fingerprint":
                    m_breakdown["fingerprint"] += 1
                elif m["method"].startswith("fuzzy"):
                    m_breakdown["fuzzy"] += 1
        rate = (dup / total_external) if total_external else 0.0
        results.append({
            "paper_id": pid,
            "paper_name": meta["name"],
            "duplicate_count": dup,
            "total_external": total_external,
            "repeat_rate": rate,
            "match_breakdown": m_breakdown,
        })
    # sort by repeat_rate desc
    results.sort(key=lambda x: x["repeat_rate"], reverse=True)
    return results


def write_csv_report(results_per_file: Dict[str, List[Dict]], output_path: str) -> None:
    """Write comparison results to CSV.
    中文/英文：将对比结果输出为CSV报告。
    Columns: external_file, paper_id, paper_name, duplicate_count, total_external, repeat_rate, id_matches, fingerprint_matches, fuzzy_matches
    """
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    with open(output_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["external_file", "paper_id", "paper_name", "duplicate_count", "total_external", "repeat_rate", "id_matches", "fingerprint_matches", "fuzzy_matches"])
        for ext_file, rows in results_per_file.items():
            for r in rows:
                md = r["match_breakdown"]
                writer.writerow([
                    ext_file,
                    r["paper_id"],
                    r["paper_name"],
                    r["duplicate_count"],
                    r["total_external"],
                    f"{r['repeat_rate']:.4f}",
                    md["id"],
                    md["fingerprint"],
                    md["fuzzy"],
                ])


def main():
    """CLI entry point.
    中文/英文：命令行入口，支持目录/文件输入与参数配置。
    """
    parser = argparse.ArgumentParser(description="Compare external Excel papers against system papers to compute repeat rates.")
    parser.add_argument("--excel-dir", type=str, default=None, help="Directory containing external Excel files.")
    parser.add_argument("--files", nargs="*", default=None, help="Explicit external Excel files.")
    parser.add_argument("--db", type=str, default=os.path.join("data", "phrl.db"), help="System DB path, default data/phrl.db.")
    parser.add_argument("--threshold", type=float, default=0.90, help="Fuzzy match threshold (0-1), default 0.90.")
    parser.add_argument("--output", type=str, default=os.path.join(os.getcwd(), "repeat_report.csv"), help="Output CSV report path.")

    args = parser.parse_args()

    # collect external files
    files: List[str] = []
    if args.excel_dir and os.path.isdir(args.excel_dir):
        for name in os.listdir(args.excel_dir):
            if name.lower().endswith((".xlsx", ".xls")):
                files.append(os.path.join(args.excel_dir, name))
    if args.files:
        files.extend(args.files)
    files = [f for f in files if os.path.isfile(f)]
    if not files:
        print("No external Excel files found. Provide --excel-dir or --files.")
        return

    # build system indices
    q_index, p_index = build_system_index(args.db)
    print(f"Loaded {len(q_index)} system questions, {len(p_index)} system papers.")

    results_per_file: Dict[str, List[Dict]] = {}
    for fpath in files:
        try:
            external_questions = read_external_excel(fpath)
            print(f"Parsed {len(external_questions)} questions from {os.path.basename(fpath)}")
            results = compare_external_to_system(external_questions, q_index, p_index, fuzzy_threshold=args.threshold)
            results_per_file[os.path.basename(fpath)] = results
        except Exception as e:
            print(f"Failed to process {fpath}: {e}")

    write_csv_report(results_per_file, args.output)
    print(f"Report written: {args.output}")


if __name__ == "__main__":
    main()