from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
import unicodedata
from typing import Dict, List, Optional, Tuple

import pandas as pd

try:
    from rapidfuzz import process, fuzz
    RAPIDFUZZ_AVAILABLE = True
except Exception:
    RAPIDFUZZ_AVAILABLE = False

# Defaults can be overridden by CLI
SIDDHA_PATH = r"C:\Users\ayush\Downloads\NATIONAL SIDDHA MORBIDITY CODES.xls"
UNANI_PATH = r"C:\Users\ayush\Downloads\NATIONAL UNANI MORBIDITY CODES.xls"
MERGED_PATH = r"C:\Users\ayush\Downloads\merged_dataset.xlsx"

def read_excel_smart(path: str | Path) -> pd.DataFrame:
    path = str(path)
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xls":
        return pd.read_excel(path, engine="xlrd")
    return pd.read_excel(path, engine="openpyxl")

def normalize_headers(df: pd.DataFrame) -> pd.DataFrame:
    d = df.copy()
    d.columns = (
        d.columns
        .str.strip()
        .str.lower()
        .str.replace(r"\s+", "_", regex=True)
    )
    # Map known variants to canonical names
    colmap = {}
    # Siddha/Unani code columns
    if "namc_code" in d.columns:
        colmap["namc_code"] = "namc_code"
    if "numc_code" in d.columns:
        colmap["numc_code"] = "numc_code"
    # English term columns
    if "namc_term" in d.columns:
        colmap["namc_term"] = "namc_term"
    if "numc_term" in d.columns:
        colmap["numc_term"] = "numc_term"
    # Definitions
    if "short_definition" in d.columns:
        colmap["short_definition"] = "short_definition"
    # Merged columns (fix “Sidha_code” -> “siddha_code”)
    if "sidha_code" in d.columns:
        colmap["sidha_code"] = "siddha_code"
    if "siddha_code" in d.columns:
        colmap["siddha_code"] = "siddha_code"
    if "unani_code" in d.columns:
        colmap["unani_code"] = "unani_code"
    return d.rename(columns=colmap)

def normalize_text(s: str) -> str:
    if s is None:
        return ""
    s = str(s).strip().lower()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return " ".join(s.split())

def prepare_siddha(df_raw: pd.DataFrame) -> pd.DataFrame:
    df = normalize_headers(df_raw)
    # Require minimal columns
    need_any = ("short_definition" in df.columns) or ("namc_term" in df.columns)
    if not need_any or ("namc_code" not in df.columns):
        raise ValueError("Siddha sheet must contain NAMC_CODE and at least one of Short_definition/NAMC_TERM")
    # Build a search text that prefers definition then term
    df = df.copy()
    df["__text"] = df.get("short_definition", "").astype(str)
    df.loc[df["__text"].str.strip().eq(""), "__text"] = df.get("namc_term", "").astype(str)
    df["__norm"] = df["__text"].map(normalize_text)
    df["__discipline"] = "Siddha"
    df["__code_str"] = df["namc_code"].astype(str).str.strip()
    df = df[df["__norm"] != ""]
    return df

def prepare_unani(df_raw: pd.DataFrame) -> pd.DataFrame:
    df = normalize_headers(df_raw)
    need_any = ("short_definition" in df.columns) or ("numc_term" in df.columns)
    if not need_any or ("numc_code" not in df.columns):
        raise ValueError("Unani sheet must contain NUMC_CODE and at least one of Short_definition/NUMC_TERM")
    df = df.copy()
    df["__text"] = df.get("short_definition", "").astype(str)
    df.loc[df["__text"].str.strip().eq(""), "__text"] = df.get("numc_term", "").astype(str)
    df["__norm"] = df["__text"].map(normalize_text)
    df["__discipline"] = "Unani"
    df["__code_str"] = df["numc_code"].astype(str).str.strip()
    df = df[df["__norm"] != ""]
    return df

def build_search_space(sid: pd.DataFrame, una: pd.DataFrame) -> pd.DataFrame:
    return pd.concat([sid, una], ignore_index=True)

def find_exact(base: pd.DataFrame, q_norm: str) -> Optional[pd.Series]:
    hits = base[base["__norm"] == q_norm]
    return hits.iloc[0] if not hits.empty else None

def find_partial(base: pd.DataFrame, q_norm: str) -> Optional[pd.Series]:
    hits = base[base["__norm"].str.contains(q_norm, na=False)]
    return hits.iloc[0] if not hits.empty else None

def find_fuzzy(base: pd.DataFrame, q_norm: str, top_k: int = 5, threshold: int = 85) -> List[Tuple[str, float, int]]:
    if not RAPIDFUZZ_AVAILABLE or base.empty:
        return []
    choices = base["__norm"].tolist()
    results = process.extract(q_norm, choices, scorer=fuzz.token_sort_ratio, limit=top_k)
    return [(c, float(score), int(idx)) for (c, score, idx) in results if score >= threshold]

def pick_row_by_index(base: pd.DataFrame, idx: int) -> Optional[pd.Series]:
    if idx < 0 or idx >= len(base):
        return None
    return base.iloc[idx]

def prepare_merged(df_raw: pd.DataFrame) -> pd.DataFrame:
    df = normalize_headers(df_raw)
    # Ensure keys exist after normalization
    # merged sheet has "sidha_code" and "unani_code"
    need_cols = any(c in df.columns for c in ("siddha_code", "sidha_code")) and ("unani_code" in df.columns or True)
    if not need_cols:
        raise ValueError("Merged sheet must contain Sidha_code and/or Unani_code columns")
    # Coerce to strings for matching
    for c in ("siddha_code", "unani_code"):
        if c in df.columns:
            df[c] = df[c].astype(str).str.strip()
    return df

def lookup_merged(merged: pd.DataFrame, discipline: str, code_str: str) -> Optional[pd.Series]:
    if merged is None or merged.empty:
        return None
    if discipline == "Siddha":
        col = "siddha_code" if "siddha_code" in merged.columns else None
    else:
        col = "unani_code" if "unani_code" in merged.columns else None
    if not col:
        return None
    m = merged[merged[col].astype(str).str.strip() == str(code_str).strip()]
    return m.iloc[0] if not m.empty else None

def make_result(row: pd.Series, merged_row: Optional[pd.Series], suggestions: List[Dict] | None = None) -> Dict:
    out = {
        "discipline": row["__discipline"],
        "code": row["__code_str"],
        "label": row["__text"],
        "merged": merged_row.to_dict() if merged_row is not None else None,
        "suggestions": suggestions or []
    }
    return out

def search_disease(
    disease_name: str,
    siddha_df: pd.DataFrame,
    unani_df: pd.DataFrame,
    merged_df: pd.DataFrame,
    fuzzy_top_k: int = 5,
    fuzzy_threshold: int = 85
) -> Dict:
    q_norm = normalize_text(disease_name)
    sid = prepare_siddha(siddha_df)
    una = prepare_unani(unani_df)
    base = build_search_space(sid, una)
    # exact
    row = find_exact(base, q_norm)
    if row is not None:
        m = lookup_merged(merged_df, row["__discipline"], row["__code_str"])
        return make_result(row, m)
    # partial
    row = find_partial(base, q_norm)
    if row is not None:
        m = lookup_merged(merged_df, row["__discipline"], row["__code_str"])
        return make_result(row, m)
    # fuzzy
    suggestions_out: List[Dict] = []
    for choice, score, idx in find_fuzzy(base, q_norm, top_k=fuzzy_top_k, threshold=fuzzy_threshold):
        srow = pick_row_by_index(base, idx)
        if srow is None:
            continue
        suggestions_out.append({
            "discipline": srow["__discipline"],
            "code": srow["__code_str"],
            "label": srow["__text"],
            "score": score
        })
    if suggestions_out:
        return {"error": "No exact/partial match; showing fuzzy suggestions", "suggestions": suggestions_out}
    return {"error": "No match found in Siddha or Unani."}

def cli():
    ap = argparse.ArgumentParser(description="NAMASTE lookup (Siddha/Unani) with exact/partial/fuzzy search and merged mapping.")
    ap.add_argument("--siddha", default=SIDDHA_PATH, help="Path to Siddha .xls/.xlsx")
    ap.add_argument("--unani", default=UNANI_PATH, help="Path to Unani .xls/.xlsx")
    ap.add_argument("--merged", default=MERGED_PATH, help="Path to merged_dataset .xls/.xlsx")
    ap.add_argument("--threshold", type=int, default=85, help="Fuzzy threshold (0-100)")
    ap.add_argument("--topk", type=int, default=5, help="Fuzzy suggestions count")
    ap.add_argument("--interactive", action="store_true", help="Interactive mode")
    ap.add_argument("--query", help="Single query")
    args = ap.parse_args()

    siddha_df = read_excel_smart(args.siddha)
    unani_df = read_excel_smart(args.unani)
    merged_df = prepare_merged(read_excel_smart(args.merged))

    def run_once(q: str):
        res = search_disease(
            q, siddha_df, unani_df, merged_df,
            fuzzy_top_k=args.topk, fuzzy_threshold=args.threshold
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))

    if args.query:
        run_once(args.query)
        return

    if args.interactive:
        while True:
            q = input("\nEnter disease name (or 'exit'): ").strip()
            if q.lower() in ("exit", "quit"):
                break
            if not q:
                continue
            run_once(q)
    else:
        ap.print_help()

if __name__ == "__main__":
    cli()
