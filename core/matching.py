from __future__ import annotations
import re, os
from pathlib import Path
from typing import Any
from rapidfuzz import fuzz, process

def normalize_id(v: Any) -> str:
    if v is None: return ""
    s = str(v).strip().lower()
    s = re.sub(r"\.(0+)$", "", s)  # 123.0 -> 123
    s = re.sub(r"[^a-z0-9]+", "", s)
    return s

def normalize_name(v: Any) -> str:
    if v is None: return ""
    s = str(v).strip().lower()
    s = os.path.splitext(s)[0]
    s = re.sub(r"[_\-]+", " ", s)
    s = re.sub(r"[^a-z0-9 ]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

def token_set(a: str, b: str) -> float:
    return float(fuzz.token_set_ratio(a, b))

def best_matches(records: list[dict], images: list[dict], *, id_col: str | None, name_col: str | None,
                 image_name_mode: str = "stem", threshold: int = 75, top_k: int = 3) -> list[dict]:
    """
    Returns match candidates: {record_row, image_id, score, method}
    image_name_mode: stem|full
    """
    # Build image keys
    img_entries = []
    for img in images:
        fname = img["filename"]
        key_full = normalize_name(fname)
        key_stem = normalize_name(Path(fname).stem)
        key = key_stem if image_name_mode == "stem" else key_full
        img_entries.append({**img, "_key": key, "_norm": normalize_id(Path(fname).stem)})

    results = []
    for rec in records:
        row = rec.get("_excel_row") or rec.get("row_index")
        candidates = []
        # 1) exact/strong ID match
        if id_col:
            rid = normalize_id(rec.get(id_col))
            if rid:
                for im in img_entries:
                    if not im["_norm"]:
                        continue
                    if im["_norm"] == rid:
                        candidates.append((im, 100.0, "id_exact"))
                    elif rid in im["_norm"] or im["_norm"] in rid:
                        score = 92.0 if len(rid) >= 3 else 80.0
                        candidates.append((im, score, "id_contains"))
        # 2) filename/name fuzzy
        name_source = None
        if name_col:
            name_source = normalize_name(rec.get(name_col))
        elif id_col:
            name_source = normalize_name(rec.get(id_col))
        if name_source:
            # use rapidfuzz process for speed
            choices = {im["id"]: im["_key"] for im in img_entries if im["_key"]}
            if choices:
                # score against both token_set and ratio via token_set_ratio primarily
                # process.extract returns (value, score, key)
                top = process.extract(name_source, choices, scorer=fuzz.token_set_ratio, limit=top_k)
                for val, score, key in top:
                    im = next((x for x in img_entries if x["id"] == key), None)
                    if im and score >= threshold:
                        candidates.append((im, float(score), "name_fuzzy"))
                # also try partial ratio for ids embedded
                if id_col and normalize_id(rec.get(id_col)):
                    rid_raw = str(rec.get(id_col)).strip().lower()
                    for im in img_entries:
                        if rid_raw and rid_raw in im["filename"].lower():
                            candidates.append((im, 95.0, "filename_contains_id"))

        # dedupe by image id keep best
        best_by_img = {}
        for im, score, method in candidates:
            prev = best_by_img.get(im["id"])
            if not prev or score > prev[1] or (score == prev[1] and method.startswith("id")):
                best_by_img[im["id"]] = (im, score, method)
        ranked = sorted(best_by_img.values(), key=lambda x: x[1], reverse=True)[:max(top_k,1)]
        for im, score, method in ranked:
            if score >= threshold or method.startswith("id"):
                results.append({"record_row": int(row) if row is not None else -1,
                                "image_id": im["id"], "score": round(score,2), "method": method,
                                "filename": im["filename"], "stored_path": im["stored_path"]})
    return results

def detect_conflicts(matches: list[dict]) -> dict:
    # record_row with multiple matches
    by_row = {}
    by_img = {}
    for m in matches:
        by_row.setdefault(m["record_row"], []).append(m)
        by_img.setdefault(m["image_id"], []).append(m)
    multi = {r: ms for r, ms in by_row.items() if len(ms) > 1}
    reused = {i: ms for i, ms in by_img.items() if len(ms) > 1}
    return {"multiple_per_record": multi, "image_reused": reused}
