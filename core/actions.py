from __future__ import annotations
import os, shutil, json
from pathlib import Path
from typing import Any, Callable
from core import excel as xl
from core import images as img
from core import matching as mt

ActionResult = dict

def get_action_registry():
    # returns metadata for UI/validation
    return {
        "match_images": {"destructive": False, "needs": ["id_column"]},
        "embed_images": {"destructive": False, "needs": ["image_column"]},
        "resize_images": {"destructive": False, "needs": []},
        "rename_images": {"destructive": False, "needs": ["pattern"]},
        "find_missing_photos": {"destructive": False, "needs": []},
        "find_duplicates": {"destructive": False, "needs": []},
        "replace_text": {"destructive": True, "needs": ["column","find","replace"]},
        "set_cell": {"destructive": True, "needs": ["column","row_excel","value"]},
        "export_workbook": {"destructive": False, "needs": []},
        "export_package": {"destructive": False, "needs": []},
        "undo_last": {"destructive": True, "needs": []},
        "filter_rows": {"destructive": False, "needs": ["column","contains"]},
    }

def validate_action(action: dict, ctx: dict) -> tuple[bool, str]:
    reg = get_action_registry()
    name = action.get("action")
    params = action.get("params", {}) or {}
    if name not in reg:
        return False, f"Unknown action: {name}"
    for k in reg[name]["needs"]:
        if k not in params or params[k] in (None, ""):
            return False, f"Missing required param '{k}' for {name}"
    # context checks
    if name in ("match_images","embed_images","find_missing_photos","replace_text","filter_rows","set_cell","export_workbook"):
        if not ctx.get("workbook_path") or not ctx.get("sheet_name"):
            return False, "Workbook/sheet not selected"
    if name in ("embed_images","resize_images","rename_images","export_package") and not ctx.get("project_dir"):
        return False, "Project not initialized"
    return True, "ok"

def preview_action(action: dict, ctx: dict) -> str:
    name = action.get("action"); p = action.get("params", {}) or {}
    if name == "match_images":
        return f"Match images to rows using id='{p.get('id_column')}', name='{p.get('name_column')}', threshold={p.get('threshold',75)}."
    if name == "embed_images":
        return f"Embed matched images into column '{p.get('image_column')}' (mode={p.get('anchor_mode','one_cell')}, width={p.get('image_width_px',120)}px) into a NEW workbook copy."
    if name == "resize_images":
        return f"Resize images (max={p.get('max_size')}, w={p.get('width')}, h={p.get('height')}, fit={p.get('fit','contain')}) to processed folder."
    if name == "rename_images":
        return f"Rename/copy images using pattern '{p.get('pattern')}' into processed folder."
    if name == "replace_text":
        return f"Replace '{p.get('find')}' with '{p.get('replace')}' in column '{p.get('column')}' (new workbook copy)."
    if name == "set_cell":
        return f"Set row {p.get('row_excel')} column '{p.get('column')}' to '{p.get('value')}' (new workbook copy)."
    if name == "find_missing_photos":
        return "List records with no matched photo."
    if name == "find_duplicates":
        return "Report duplicate IDs and reused images."
    if name == "export_workbook":
        return "Export current mapped workbook copy."
    if name == "export_package":
        return "Export ZIP package (workbook + processed images + report)."
    if name == "undo_last":
        return "Undo last recorded operation (where supported)."
    if name == "filter_rows":
        return f"Filter rows where '{p.get('column')}' contains '{p.get('contains')}'."
    return str(action)

def execute_action(action: dict, ctx: dict, db=None) -> ActionResult:
    name = action.get("action"); p = action.get("params", {}) or {}
    if name == "match_images":
        return _match_images(p, ctx, db)
    if name == "embed_images":
        return _embed_images(p, ctx, db)
    if name == "resize_images":
        return _resize_images(p, ctx, db)
    if name == "rename_images":
        return _rename_images(p, ctx, db)
    if name == "find_missing_photos":
        return _missing(p, ctx, db)
    if name == "find_duplicates":
        return _dupes(p, ctx, db)
    if name == "replace_text":
        return _replace_text(p, ctx, db)
    if name == "set_cell":
        return _set_cell(p, ctx, db)
    if name == "export_workbook":
        return _export_workbook(p, ctx, db)
    if name == "export_package":
        return _export_package(p, ctx, db)
    if name == "undo_last":
        return _undo(p, ctx, db)
    if name == "filter_rows":
        return _filter_rows(p, ctx, db)
    return {"ok": False, "message": f"Unhandled action {name}"}

def _project_paths(ctx):
    root = Path(ctx["project_dir"])
    return {
        "root": root,
        "images": root / "images",
        "processed": root / "processed",
        "exports": root / "exports",
        "backups": root / "backups",
    }

def _safe_output_path(directory: Path, filename: str) -> Path:
    """Build an output path inside directory; reject traversal."""
    return img.resolve_within(directory, img.safe_name(filename))

def _ensure_working_copy(ctx: dict) -> str:
    # create a working copy in exports/working.xlsx if not already set
    paths = _project_paths(ctx)
    paths["exports"].mkdir(parents=True, exist_ok=True)
    src = Path(ctx["workbook_path"])
    work = Path(ctx.get("working_workbook") or (paths["exports"] / f"{src.stem}_working{src.suffix}"))
    if not work.exists():
        shutil.copy2(src, work)
    ctx["working_workbook"] = str(work)
    return str(work)

def _match_images(p, ctx, db):
    project_id = ctx["project_id"]
    records = db.get_records(project_id)
    images = db.get_images(project_id)
    id_col = p.get("id_column")
    name_col = p.get("name_column")
    threshold = int(p.get("threshold", 75))
    mode = p.get("image_name_mode", "stem")
    matches = mt.best_matches(records, images, id_col=id_col, name_col=name_col, image_name_mode=mode, threshold=threshold, top_k=3)
    db.clear_matches(project_id)
    for m in matches:
        db.set_match(project_id, m["record_row"], m["image_id"], m["score"], m["method"], "matched")
    db.add_history(project_id, "match_images", {"count": len(matches), **p})
    # summary
    by_row = {}
    for m in matches: by_row.setdefault(m["record_row"], 0)
    for m in matches: by_row[m["record_row"]] += 1
    return {"ok": True, "message": f"Matched {len(matches)} image links across {len(by_row)} rows.", "matches": len(matches)}

def _embed_images(p, ctx, db):
    project_id = ctx["project_id"]
    work = _ensure_working_copy(ctx)
    # backup before write
    paths = _project_paths(ctx)
    backup = xl.backup_file(work, paths["backups"])
    matches = db.get_matches(project_id)
    # build row->image paths (prefer highest score, allow multiple if stack)
    by_row = {}
    for m in sorted(matches, key=lambda x: (x["record_row"], -float(x.get("score",0)))):
        row = int(m["record_row"])
        img_row = db.get_image(m["image_id"])
        if not img_row: continue
        by_row.setdefault(row, []).append(img_row["stored_path"])
    # dedupe while preserving order
    for r in list(by_row.keys()):
        seen=set(); out=[]
        for pth in by_row[r]:
            if pth not in seen: seen.add(pth); out.append(pth)
        by_row[r] = out if p.get("anchor_mode") == "stack" else out[:1]
    out = xl.embed_images_in_workbook(
        work, ctx["sheet_name"], by_row, p.get("image_column"),
        header_row=int(ctx.get("header_row",1)),
        anchor_mode=p.get("anchor_mode","one_cell"),
        image_width_px=int(p.get("image_width_px",120)),
        clear_existing=bool(p.get("clear_existing", False)),
        output_path=work,
    )
    db.add_history(project_id, "embed_images", {"output": out, "rows": len(by_row), **p}, undo={"type":"restore_file","path":out,"backup":str(backup)})
    return {"ok": True, "message": f"Embedded images into {len(by_row)} rows in working workbook.", "output": out, "backup": str(backup)}

def _resize_images(p, ctx, db):
    project_id = ctx["project_id"]
    images = db.get_images(project_id)
    paths = _project_paths(ctx)
    out_dir = paths["processed"]
    out_dir.mkdir(parents=True, exist_ok=True)
    count = 0
    for im in images:
        src = im["stored_path"]
        if not Path(src).exists(): continue
        ext = (p.get("format","JPEG") or "JPEG").lower()
        ext = "jpg" if ext == "jpeg" else ext
        dest = out_dir / f"{Path(im['filename']).stem}.{ext}"
        try:
            img.process_image(src, dest,
                              max_size=p.get("max_size"),
                              width=p.get("width"), height=p.get("height"),
                              fit=p.get("fit","contain"),
                              fmt=p.get("format","JPEG"),
                              quality=int(p.get("quality",85)))
            count += 1
        except Exception:
            continue
    db.add_history(project_id, "resize_images", {"count": count, **p})
    return {"ok": True, "message": f"Processed {count} images into {out_dir}.", "output_dir": str(out_dir)}

def _rename_images(p, ctx, db):
    project_id = ctx["project_id"]
    pattern = p.get("pattern","{id}_{filename}")
    images = db.get_images(project_id)
    records = db.get_records(project_id)
    # map record_row -> record
    rec_by_row = {}
    for r in records:
        row = r.get("_excel_row") or r.get("row_index")
        rec_by_row[int(row)] = r
    matches = db.get_matches(project_id)
    best = {}
    for m in sorted(matches, key=lambda x: -float(x.get("score",0))):
        best.setdefault(m["image_id"], m["record_row"])
    paths = _project_paths(ctx); out_dir = paths["processed"]; out_dir.mkdir(parents=True, exist_ok=True)
    count=0
    for im in images:
        row = best.get(im["id"])
        rec = rec_by_row.get(int(row), {}) if row is not None else {}
        idv = rec.get(ctx.get("id_column"), "") if ctx.get("id_column") else rec.get("ID","")
        try:
            name = pattern.format(id=idv or "noid", row=row or "norow", filename=Path(im["filename"]).stem, ext=Path(im["filename"]).suffix.lstrip("."))
        except (KeyError, IndexError, ValueError):
            return {"ok": False, "message": f"Invalid pattern: {pattern}. Use only {{id}}, {{row}}, {{filename}}, {{ext}}."}
        name = img.safe_name(name)
        ext = Path(im["filename"]).suffix
        dest = _safe_output_path(out_dir, name + ext)
        try:
            shutil.copy2(im["stored_path"], dest)
            count += 1
        except Exception:
            pass
    db.add_history(project_id, "rename_images", {"count": count, "pattern": pattern})
    return {"ok": True, "message": f"Renamed/copied {count} images to {out_dir}.", "output_dir": str(out_dir)}

def _missing(p, ctx, db):
    project_id = ctx["project_id"]
    records = db.get_records(project_id)
    matches = db.get_matches(project_id)
    matched_rows = {int(m["record_row"]) for m in matches}
    missing = []
    for r in records:
        row = int(r.get("_excel_row") or r.get("row_index"))
        if row not in matched_rows:
            missing.append({"row": row, "id": r.get(ctx.get("id_column")) if ctx.get("id_column") else None})
    return {"ok": True, "message": f"{len(missing)} records missing photos.", "missing": missing}

def _dupes(p, ctx, db):
    project_id = ctx["project_id"]
    records = db.get_records(project_id)
    id_col = ctx.get("id_column")
    dup_ids = {}
    if id_col:
        seen = {}
        for r in records:
            v = str(r.get(id_col,"")).strip()
            if not v: continue
            seen.setdefault(v, []).append(r.get("_excel_row"))
        dup_ids = {k:v for k,v in seen.items() if len(v) > 1}
    matches = db.get_matches(project_id)
    conflicts = mt.detect_conflicts(matches)
    reused = {str(k): [m["record_row"] for m in v] for k,v in conflicts["image_reused"].items()}
    multi = {str(k): [m["image_id"] for m in v] for k,v in conflicts["multiple_per_record"].items()}
    return {"ok": True, "message": f"Found {len(dup_ids)} duplicate IDs, {len(reused)} reused images, {len(multi)} rows with multiple images.",
            "duplicate_ids": dup_ids, "reused_images": reused, "multiple_per_record": multi}

def _replace_text(p, ctx, db):
    work = _ensure_working_copy(ctx)
    paths = _project_paths(ctx)
    backup = xl.backup_file(work, paths["backups"])
    from openpyxl import load_workbook
    wb = load_workbook(work)
    ws = wb[ctx["sheet_name"]]
    col_idx = xl._col_index(ws, p["column"], int(ctx.get("header_row",1)))
    find = str(p["find"]); repl = str(p["replace"])
    changed = 0
    for row in ws.iter_rows(min_row=int(ctx.get("header_row",1))+1):
        cell = row[col_idx-1]
        if isinstance(cell.value, str) and find in cell.value:
            cell.value = xl.sanitize_cell_value(cell.value.replace(find, repl))
            changed += 1
    wb.save(work)
    db.add_history(ctx["project_id"], "replace_text", {"changed": changed, **p}, undo={"type":"restore_file","path":work,"backup":str(backup)})
    return {"ok": True, "message": f"Replaced text in {changed} cells.", "changed": changed, "backup": str(backup)}

def _set_cell(p, ctx, db):
    work = _ensure_working_copy(ctx)
    paths = _project_paths(ctx)
    backup = xl.backup_file(work, paths["backups"])
    xl.update_cells(work, ctx["sheet_name"], [{"row": int(p["row_excel"]), "col": p["column"], "value": p["value"]}], output_path=work)
    db.add_history(ctx["project_id"], "set_cell", p, undo={"type":"restore_file","path":work,"backup":str(backup)})
    return {"ok": True, "message": "Cell updated.", "backup": str(backup)}

def _export_workbook(p, ctx, db):
    work = _ensure_working_copy(ctx)
    paths = _project_paths(ctx)
    name = img.safe_name(p.get("filename") or Path(work).name)
    if not name.lower().endswith(".xlsx"): name += ".xlsx"
    dest = _safe_output_path(paths["exports"], name)
    shutil.copy2(work, dest)
    return {"ok": True, "message": f"Exported workbook to {dest}", "output": str(dest)}

def _export_package(p, ctx, db):
    work = _ensure_working_copy(ctx)
    paths = _project_paths(ctx)
    name = img.safe_name(p.get("filename") or (Path(ctx["workbook_path"]).stem + "_package.zip"))
    if not name.lower().endswith(".zip"): name += ".zip"
    dest = _safe_output_path(paths["exports"], name)
    import zipfile, json
    # build report
    report = {
        "project": ctx.get("project_name"),
        "workbook": ctx.get("workbook_path"),
        "sheet": ctx.get("sheet_name"),
        "images": len(db.get_images(ctx["project_id"])),
        "matches": len(db.get_matches(ctx["project_id"])),
    }
    report_path = paths["exports"] / "report.json"
    report_path.write_text(json.dumps(report, indent=2), encoding="utf-8")
    with zipfile.ZipFile(dest, "w", zipfile.ZIP_DEFLATED) as z:
        z.write(work, arcname=Path(work).name)
        if report_path.exists(): z.write(report_path, arcname="report.json")
        proc = paths["processed"]
        if proc.exists():
            for f in proc.rglob("*"):
                if f.is_file():
                    z.write(f, arcname=f"processed/{f.name}")
    db.add_history(ctx["project_id"], "export_package", {"output": str(dest)})
    return {"ok": True, "message": f"Exported package to {dest}", "output": str(dest)}

def _undo(p, ctx, db):
    rec = db.pop_last_undo(ctx["project_id"])
    if not rec:
        return {"ok": False, "message": "Nothing to undo."}
    undo = rec.get("undo_json")
    if undo and undo.get("type") == "restore_file":
        backup = undo.get("backup"); path = undo.get("path")
        if not backup or not path:
            return {"ok": False, "message": "Undo record is incomplete."}
        paths = _project_paths(ctx)
        try:
            path_r = img.resolve_within(paths["root"], Path(path))
            backup_r = img.resolve_within(paths["backups"], Path(backup).name)
        except ValueError:
            return {"ok": False, "message": "Undo paths are outside the project folder."}
        if backup_r.exists():
            shutil.copy2(backup_r, path_r)
            return {"ok": True, "message": f"Restored {path_r.name} from backup."}
    return {"ok": False, "message": "Undo record found but not supported for this action."}

def _filter_rows(p, ctx, db):
    headers, rows = xl.read_sheet_as_dicts(ctx.get("working_workbook") or ctx["workbook_path"], ctx["sheet_name"], int(ctx.get("header_row",1)))
    col = p["column"]; needle = str(p["contains"]).lower()
    out = [r for r in rows if needle in str(r.get(col,"")).lower()]
    return {"ok": True, "message": f"{len(out)} rows matched filter.", "rows": out[:500]}
