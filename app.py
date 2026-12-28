import streamlit as st
import os, sys, json, shutil, uuid, io, zipfile
from pathlib import Path
from datetime import datetime

# ensure local imports
ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from core.db import DB
from core import excel as xl
from core import images as imglib
from core import matching as mt
from core import actions as act
from core import ollama_client as oc

APP_TITLE = "Material Library AI - Bulk Excel & Image Editor"

def load_env_file(path: Path) -> None:
    """Load KEY=VALUE pairs from a local .env file into os.environ (no override)."""
    if not path.is_file():
        return
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, val = line.split("=", 1)
        os.environ.setdefault(key.strip(), val.strip().strip('"').strip("'"))

load_env_file(ROOT / ".env")

def ollama_host() -> str:
    try:
        return oc.get_default_host()
    except ValueError:
        return oc.DEFAULT_HOST

WORKBOOK_EXTS = {".xlsx", ".xlsm"}

def data_root() -> Path:
    # store app data next to app; project data inside ./projects
    p = ROOT / "projects"
    p.mkdir(parents=True, exist_ok=True)
    return p

def get_db() -> DB:
    if "db" not in st.session_state:
        st.session_state.db = DB(ROOT / "app_data.sqlite3")
    return st.session_state.db

def ss(key, default=None):
    if key not in st.session_state:
        st.session_state[key] = default
    return st.session_state[key]

def set_ss(key, val):
    st.session_state[key] = val

def current_project():
    pid = ss("project_id")
    if not pid: return None
    return get_db().get_project(pid)

def ensure_project_dirs(project_name: str) -> Path:
    safe = imglib.safe_name(project_name)
    p = imglib.resolve_within(data_root(), safe)
    for sub in ["images", "processed", "exports", "backups", "incoming"]:
        (p / sub).mkdir(parents=True, exist_ok=True)
    return p

def ctx():
    proj = current_project()
    c = {
        "project_id": ss("project_id"),
        "project_name": proj["name"] if proj else None,
        "project_dir": ss("project_dir"),
        "workbook_path": ss("workbook_path"),
        "working_workbook": ss("working_workbook"),
        "sheet_name": ss("sheet_name"),
        "header_row": ss("header_row", 1),
        "id_column": ss("id_column"),
        "name_column": ss("name_column"),
        "image_column": ss("image_column"),
    }
    return c

def require_project():
    if not ss("project_id"):
        st.warning("Create or open a project first (Project Management).")
        st.stop()

def save_project_config():
    proj = current_project()
    if not proj: return
    cfg = json.loads(proj["config_json"] or "{}")
    cfg.update({
        "workbook_path": ss("workbook_path"),
        "working_workbook": ss("working_workbook"),
        "sheet_name": ss("sheet_name"),
        "header_row": ss("header_row", 1),
        "id_column": ss("id_column"),
        "name_column": ss("name_column"),
        "image_column": ss("image_column"),
        "ollama_model": ss("ollama_model"),
    })
    get_db().update_project_config(proj["id"], cfg)

def load_project_into_session(project_id: int):
    db = get_db()
    proj = db.get_project(project_id)
    if not proj: return
    cfg = json.loads(proj["config_json"] or "{}")
    set_ss("project_id", project_id)
    set_ss("project_dir", proj["root_path"])
    set_ss("project_name", proj["name"])
    for k in ["workbook_path","working_workbook","sheet_name","id_column","name_column","image_column","ollama_model"]:
        if k in cfg: set_ss(k, cfg[k])
    set_ss("header_row", cfg.get("header_row", 1))

def human_size(n):
    for u in ["B","KB","MB","GB"]:
        if n < 1024: return f"{n:.1f} {u}"
        n/=1024
    return f"{n:.1f} TB"

# ---------- Pages ----------
def page_dashboard():
    st.header("Dashboard")
    c = ctx()
    proj = current_project()
    if not proj:
        st.info("No project open. Go to **Project Management** to create or open one.")
        return
    db = get_db()
    records = db.get_records(proj["id"])
    images = db.get_images(proj["id"])
    matches = db.get_matches(proj["id"])
    matched_rows = len({m["record_row"] for m in matches})
    missing = max(len(records) - matched_rows, 0)
    cols = st.columns(4)
    cols[0].metric("Records", len(records))
    cols[1].metric("Images", len(images))
    cols[2].metric("Matched rows", matched_rows)
    cols[3].metric("Missing photos", missing)
    st.subheader("Current configuration")
    st.json({k:v for k,v in c.items() if k not in ("project_dir",)})
    if c.get("project_dir"):
        st.caption(f"Project folder: {c['project_dir']}")
    st.subheader("Recent activity")
    hist = db.get_history(proj["id"], limit=15)
    if not hist:
        st.write("No activity yet.")
    else:
        for h in hist:
            st.write(f"- `{h['ts']}` **{h['action']}** — {h['detail_json'][:180]}")

def page_project():
    st.header("Project Management")
    db = get_db()
    st.subheader("Create new project")
    name = st.text_input("Project name", key="new_proj_name")
    if st.button("Create project", type="primary"):
        if not name.strip():
            st.error("Name required.")
        elif db.get_project_by_name(name.strip()):
            st.error("Project name already exists.")
        else:
            pdir = ensure_project_dirs(name.strip())
            pid = db.create_project(name.strip(), str(pdir), {})
            load_project_into_session(pid)
            save_project_config()
            st.success(f"Created project '{name}'.")
            st.rerun()

    st.subheader("Open existing project")
    projs = db.list_projects()
    if not projs:
        st.write("No projects yet.")
    else:
        labels = {f"{p['name']}  (updated {p['updated_at']})": p["id"] for p in projs}
        sel = st.selectbox("Projects", list(labels.keys()))
        col1,col2 = st.columns(2)
        if col1.button("Open selected"):
            load_project_into_session(labels[sel])
            st.success("Project loaded.")
            st.rerun()
        if col2.button("Delete selected (project DB only)"):
            # safe: only DB rows; files remain
            pid = labels[sel]
            db.ex("DELETE FROM projects WHERE id=?", (pid,))
            if ss("project_id") == pid:
                for k in ["project_id","project_name","project_dir","workbook_path","working_workbook","sheet_name"]:
                    set_ss(k, None)
            st.warning("Deleted project record (files kept on disk).")
            st.rerun()

    if current_project():
        st.divider()
        st.subheader("Current project")
        st.write(f"**{current_project()['name']}** — {ss('project_dir')}")
        if st.button("Save configuration now"):
            save_project_config()
            st.success("Saved.")

def page_excel_import():
    st.header("Excel Import")
    require_project()
    db = get_db(); proj = current_project()
    st.caption("Import a workbook (original is never modified; a working copy is used).")
    uploaded = st.file_uploader("Upload XLSX workbook", type=["xlsx","xlsm"])
    if uploaded and st.button("Import uploaded workbook"):
        dest_dir = Path(ss("project_dir")) / "incoming"
        dest_dir.mkdir(parents=True, exist_ok=True)
        dest = imglib.resolve_within(dest_dir, imglib.safe_name(uploaded.name))
        if dest.suffix.lower() not in WORKBOOK_EXTS:
            st.error("Only .xlsx or .xlsm files are accepted.")
        else:
            dest.write_bytes(uploaded.getbuffer())
            set_ss("workbook_path", str(dest))
            set_ss("working_workbook", None)
            save_project_config()
            st.success(f"Imported: {dest}")

    # Or path
    path_in = st.text_input("Or local workbook path", value=ss("workbook_path") or "")
    if st.button("Use this path"):
        p_in = Path(path_in).expanduser()
        if not path_in.strip() or not p_in.is_file():
            st.error("Path not found.")
        elif p_in.suffix.lower() not in WORKBOOK_EXTS:
            st.error("Only .xlsx or .xlsm files are accepted.")
        else:
            set_ss("workbook_path", str(p_in.resolve()))
            set_ss("working_workbook", None)
            save_project_config()
            st.success("Workbook path set.")

    wp = ss("workbook_path")
    if not wp or not Path(wp).exists():
        st.info("No workbook selected.")
        return

    try:
        info = xl.read_workbook_info(wp)
    except Exception as e:
        st.error(f"Could not read workbook: {e}")
        return
    st.write(f"**Workbook:** {wp}")
    sheet = st.selectbox("Sheet", info["sheet_names"], index=info["sheet_names"].index(ss("sheet_name")) if ss("sheet_name") in info["sheet_names"] else 0)
    set_ss("sheet_name", sheet)
    header_row = st.number_input("Header row (1-based)", min_value=1, value=int(ss("header_row") or 1), step=1)
    set_ss("header_row", int(header_row))

    if st.button("Load sheet rows into project"):
        try:
            headers, rows = xl.read_sheet_as_dicts(wp, sheet, int(header_row))
            # store rows (exclude internal _excel_row in json? keep it)
            db.clear_records(proj["id"])
            clean = []
            for r in rows:
                clean.append({k:v for k,v in r.items()})
            db.upsert_records(proj["id"], clean)
            db.add_history(proj["id"], "import_excel", {"workbook": wp, "sheet": sheet, "rows": len(clean)})
            save_project_config()
            st.success(f"Loaded {len(clean)} rows. Headers: {len(headers)}")
            set_ss("headers", headers)
        except Exception as e:
            st.error(f"Failed to load sheet: {e}")

    # mapping
    records = db.get_records(proj["id"])
    if records:
        headers = [k for k in records[0].keys() if not k.startswith("_") or k == "_excel_row"]
        # prefer non-internal for mapping
        map_headers = [h for h in headers if h != "_excel_row"]
        st.subheader("Column mapping")
        c1,c2,c3 = st.columns(3)
        idc = c1.selectbox("ID column", ["(none)"]+map_headers, index=(["(none)"]+map_headers).index(ss("id_column")) if ss("id_column") in map_headers else 0)
        namec = c2.selectbox("Name/Match column (optional)", ["(none)"]+map_headers, index=(["(none)"]+map_headers).index(ss("name_column")) if ss("name_column") in map_headers else 0)
        imgc = c3.selectbox("Image output column", ["(none)"]+map_headers, index=(["(none)"]+map_headers).index(ss("image_column")) if ss("image_column") in map_headers else 0)
        set_ss("id_column", None if idc=="(none)" else idc)
        set_ss("name_column", None if namec=="(none)" else namec)
        set_ss("image_column", None if imgc=="(none)" else imgc)
        if st.button("Save mapping"):
            save_project_config()
            st.success("Mapping saved.")
        st.subheader("Preview (first 50 rows)")
        st.dataframe([{k:v for k,v in r.items() if k!="_excel_row"} for r in records[:50]], use_container_width=True)
def page_image_import():
    st.header("Image Import")
    require_project()
    db = get_db(); proj = current_project()
    proj_dir = Path(ss("project_dir"))
    img_dir = proj_dir / "images"
    st.caption(f"Images are copied into project folder: {img_dir}")

    up = st.file_uploader("Upload images or ZIP", type=["jpg","jpeg","png","webp","bmp","tif","tiff","zip"], accept_multiple_files=True)
    if up and st.button("Import uploaded files"):
        added = 0
        for f in up:
            name = imglib.safe_name(f.name)
            dest = imglib.resolve_within(img_dir, name)
            # avoid overwrite
            base, ext = os.path.splitext(name); i=1
            while dest.exists():
                dest = imglib.resolve_within(img_dir, f"{base}_{i}{ext}"); i+=1
            data = f.getbuffer()
            dest.write_bytes(data)
            if dest.suffix.lower() == ".zip":
                extracted = imglib.extract_zip(dest, img_dir / "zip_extract")
                for pth in extracted:
                    final = imglib.resolve_within(img_dir, imglib.safe_name(pth.name))
                    b,e=os.path.splitext(final.name); j=1
                    while final.exists():
                        final = imglib.resolve_within(img_dir, f"{b}_{j}{e}"); j+=1
                    shutil.copy2(pth, final)
                    if imglib.is_image(final):
                        _register_image(db, proj["id"], str(final), str(final))
                        added += 1
                try: dest.unlink()
                except: pass
            elif imglib.is_image(dest):
                _register_image(db, proj["id"], str(dest), str(dest))
                added += 1
        db.add_history(proj["id"], "import_images", {"added": added, "source": "upload"})
        st.success(f"Imported {added} images.")
        st.rerun()

    folder = st.text_input("Or import from local folder path")
    if st.button("Import folder"):
        p = Path(folder).expanduser()
        if not folder.strip() or not p.is_dir():
            st.error("Folder not found.")
        else:
            imgs = imglib.collect_images([p.resolve()])
            added = 0
            for src in imgs:
                final = imglib.resolve_within(img_dir, imglib.safe_name(src.name))
                b,e=os.path.splitext(final.name); i=1
                while final.exists() and final.resolve() != src.resolve():
                    final = imglib.resolve_within(img_dir, f"{b}_{i}{e}"); i+=1
                if not final.exists():
                    shutil.copy2(src, final)
                _register_image(db, proj["id"], str(src), str(final))
                added += 1
            db.add_history(proj["id"], "import_images", {"added": added, "source": str(p)})
            st.success(f"Imported {added} images from folder.")
            st.rerun()

    st.subheader("Project images")
    images = db.get_images(proj["id"])
    st.write(f"Total: {len(images)}")
    # show thumbnails
    cols = st.columns(6)
    for i, im in enumerate(images[:60]):
        with cols[i % 6]:
            try:
                st.image(im["stored_path"], caption=Path(im["filename"]).name[:20], use_container_width=True)
            except Exception:
                st.write(im["filename"])

def _register_image(db, project_id, original, stored):
    try:
        from PIL import Image
        with Image.open(stored) as im:
            w,h = im.size
        size = os.path.getsize(stored)
    except Exception:
        w=h=size=0
    # avoid duplicate by stored path
    existing = db.q("SELECT id FROM images WHERE project_id=? AND stored_path=?", (project_id, stored))
    if existing:
        return existing[0]["id"]
    return db.add_image(project_id, original, stored, Path(stored).name, None, w, h, size)

def page_matching():
    st.header("Matching")
    require_project()
    db = get_db(); proj = current_project()
    records = db.get_records(proj["id"])
    images = db.get_images(proj["id"])
    if not records:
        st.warning("Load Excel rows first."); return
    if not images:
        st.warning("Import images first."); return
    id_col = ss("id_column")
    name_col = ss("name_column")
    st.write(f"ID column: `{id_col}` | Name column: `{name_col}` | Records: {len(records)} | Images: {len(images)}")
    c1,c2,c3 = st.columns(3)
    threshold = c1.slider("Fuzzy threshold", 50, 100, 75)
    mode = c2.selectbox("Image name mode", ["stem","full"])
    topk = c3.number_input("Max candidates per record", 1, 10, 3)
    if st.button("Run matching", type="primary"):
        matches = mt.best_matches(records, images, id_col=id_col, name_col=name_col, image_name_mode=mode, threshold=threshold, top_k=int(topk))
        db.clear_matches(proj["id"])
        for m in matches:
            db.set_match(proj["id"], m["record_row"], m["image_id"], m["score"], m["method"], "matched")
        db.add_history(proj["id"], "match_images", {"count": len(matches), "threshold": threshold, "mode": mode})
        st.success(f"Created {len(matches)} match links.")
    matches = db.get_matches(proj["id"])
    if matches:
        # enrich
        rows = []
        img_map = {im["id"]: im for im in images}
        rec_map = {int(r.get("_excel_row") or r.get("row_index")): r for r in records}
        for m in matches[:500]:
            im = img_map.get(m["image_id"], {})
            rec = rec_map.get(int(m["record_row"]), {})
            rows.append({"excel_row": m["record_row"], "id": rec.get(id_col) if id_col else "", "image": im.get("filename"), "score": m["score"], "method": m["method"]})
        st.dataframe(rows, use_container_width=True)
        missing = act.execute_action({"action":"find_missing_photos","params":{}}, ctx(), db)
        if missing.get("ok"):
            st.info(missing["message"])
def page_review():
    st.header("Visual Review & Manual Correction")
    require_project()
    db = get_db(); proj = current_project()
    records = db.get_records(proj["id"])
    images = db.get_images(proj["id"])
    if not records: st.warning("No records loaded."); return
    id_col = ss("id_column")
    # build record selector
    options = []
    for r in records:
        row = int(r.get("_excel_row") or r.get("row_index"))
        label = f"Row {row}"
        if id_col and r.get(id_col) is not None:
            label += f" | {id_col}={r.get(id_col)}"
        options.append((label, row))
    label_to_row = {l:r for l,r in options}
    sel = st.selectbox("Record", [l for l,_ in options])
    rownum = label_to_row[sel]
    rec = next((r for r in records if int(r.get("_excel_row") or r.get("row_index")) == rownum), None)
    if rec:
        st.write({k:v for k,v in rec.items() if k != "_excel_row"})
    st.subheader("Matched images")
    ms = db.get_matches_for_row(proj["id"], rownum)
    if not ms:
        st.write("No matches.")
    else:
        cols = st.columns(4)
        for i,m in enumerate(ms):
            with cols[i%4]:
                if Path(m["stored_path"]).exists():
                    st.image(m["stored_path"], caption=f"{m['filename']} ({m['score']})", use_container_width=True)
                else:
                    st.write(m["filename"])
                if st.button("Remove", key=f"rm_{m['id']}_{m['image_id']}"):
                    db.delete_match(proj["id"], rownum, m["image_id"])
                    db.add_history(proj["id"], "unmatch", {"row": rownum, "image_id": m["image_id"]})
                    st.rerun()
    st.subheader("Manual add match")
    img_options = {f"{im['id']}: {im['filename']}": im["id"] for im in images}
    if img_options:
        pick = st.selectbox("Image to attach", list(img_options.keys()))
        if st.button("Attach selected image"):
            db.set_match(proj["id"], rownum, img_options[pick], 100.0, "manual", "matched")
            db.add_history(proj["id"], "manual_match", {"row": rownum, "image_id": img_options[pick]})
            st.success("Attached.")
            st.rerun()

def page_image_editor():
    st.header("Image Editor (Bulk)")
    require_project()
    db = get_db(); proj = current_project()
    images = db.get_images(proj["id"])
    if not images: st.warning("No images imported."); return
    st.write(f"{len(images)} images in project.")
    c1,c2,c3,c4 = st.columns(4)
    max_size = c1.number_input("Max side (px, 0=ignore)", 0, 8000, 1200)
    width = c2.number_input("Width (px, 0=ignore)", 0, 8000, 0)
    height = c3.number_input("Height (px, 0=ignore)", 0, 8000, 0)
    fit = c4.selectbox("Fit", ["contain","cover","stretch"])
    c5,c6 = st.columns(2)
    fmt = c5.selectbox("Format", ["JPEG","PNG","WEBP"])
    quality = c6.slider("Quality", 40, 100, 85)
    if st.button("Process images to /processed", type="primary"):
        res = act.execute_action({"action":"resize_images","params":{
            "max_size": int(max_size) or None,
            "width": int(width) or None,
            "height": int(height) or None,
            "fit": fit, "format": fmt, "quality": int(quality)
        }}, ctx(), db)
        (st.success if res.get("ok") else st.error)(res.get("message"))
    st.subheader("Rename/copy by pattern")
    pattern = st.text_input("Pattern", value="{id}_{filename}", help="Tokens: {id},{row},{filename},{ext}")
    if st.button("Rename/copy images"):
        res = act.execute_action({"action":"rename_images","params":{"pattern":pattern}}, ctx(), db)
        (st.success if res.get("ok") else st.error)(res.get("message"))
    proc = Path(ss("project_dir")) / "processed"
    if proc.exists():
        files = list(proc.glob("*"))[:30]
        if files:
            st.caption("Processed samples")
            cols = st.columns(6)
            for i,f in enumerate(files):
                if f.suffix.lower() in [".jpg",".jpeg",".png",".webp"]:
                    with cols[i%6]:
                        st.image(str(f), caption=f.name[:18], use_container_width=True)

def page_excel_editor():
    st.header("Excel Editor / Embed")
    require_project()
    db = get_db(); proj = current_project()
    if not ss("workbook_path"): st.warning("Import workbook first."); return
    if not ss("sheet_name"): st.warning("Select sheet first."); return
    st.write(f"Source: `{ss('workbook_path')}`")
    st.write(f"Working copy: `{ss('working_workbook') or '(will be created on first edit/embed)'}`")
    st.subheader("Embed matched photos into Excel")
    if not ss("image_column"):
        st.warning("Set Image output column in Excel Import.")
    c1,c2,c3 = st.columns(3)
    anchor = c1.selectbox("Placement", ["one_cell","stack"])
    width = c2.number_input("Image width (px)", 40, 600, 120)
    clear = c3.checkbox("Clear existing images in column (best-effort)", value=False)
    if st.button("Embed images into working workbook", type="primary"):
        res = act.execute_action({"action":"embed_images","params":{
            "image_column": ss("image_column"), "anchor_mode": anchor, "image_width_px": int(width), "clear_existing": bool(clear)
        }}, ctx(), db)
        (st.success if res.get("ok") else st.error)(res.get("message"))
        if res.get("backup"): st.caption(f"Backup: {res['backup']}")

    st.subheader("Bulk find/replace (text)")
    records = db.get_records(proj["id"])
    if records:
        map_headers = [h for h in records[0].keys() if h != "_excel_row"]
        col = st.selectbox("Column", map_headers)
        find = st.text_input("Find")
        repl = st.text_input("Replace with")
        if st.button("Apply replace (creates backup)"):
            res = act.execute_action({"action":"replace_text","params":{"column":col,"find":find,"replace":repl}}, ctx(), db)
            (st.success if res.get("ok") else st.error)(res.get("message"))

    st.subheader("Undo last destructive operation")
    if st.button("Undo last"):
        res = act.execute_action({"action":"undo_last","params":{}}, ctx(), db)
        (st.success if res.get("ok") else st.error)(res.get("message"))
def page_ai():
    st.header("AI Assistant (your local AI)")
    require_project()
    db = get_db(); proj = current_project()
    host = ollama_host()
    st.caption(f"Provider: {oc.get_provider()} · Host (AI_BASE_URL): {host}")
    if not oc.is_local_host(host):
        st.error("Warning: AI host is not localhost. Commands, spreadsheet context and images you send will leave this computer.")
    available = oc._ping(host)
    if available:
        st.success("Local AI reachable.")
    else:
        st.warning("Local AI not reachable. Start it to use AI commands (rest of app works).")
    models = oc.list_models(host) if available else []
    model_names = [m["name"] for m in models]
    if model_names:
        sel = st.selectbox("Model", model_names, index=model_names.index(ss("ollama_model")) if ss("ollama_model") in model_names else 0)
        set_ss("ollama_model", sel)
    else:
        st.text_input("Model (manual)", value=ss("ollama_model") or oc.get_default_model(), key="ollama_model_manual")
        if ss("ollama_model_manual"): set_ss("ollama_model", ss("ollama_model_manual"))
        if not ss("ollama_model"):
            st.caption("Set AI_MODEL in .env or type a model name above.")
        if available:
            st.caption("No models listed. Ensure models are installed in Ollama.")

    st.subheader("Natural language command")
    cmd = st.text_area("Instruction", height=100, placeholder='e.g. "Match images using column B."')
    if st.button("Parse command"):
        if not ss("ollama_model"):
            st.error("Select a model first.")
        else:
            context = {k:v for k,v in ctx().items() if k!="project_dir"}
            context["available_columns"] = []
            records = db.get_records(proj["id"])
            if records:
                context["available_columns"] = [k for k in records[0].keys() if k != "_excel_row"]
            with st.spinner("Parsing with Ollama..."):
                try:
                    plan = oc.parse_command(host, ss("ollama_model"), cmd, context)
                except Exception as e:
                    plan = {"actions": [], "explanation": f"Error: {e}"}
            set_ss("ai_plan", plan)
    plan = ss("ai_plan")
    if plan:
        st.subheader("Proposed actions (preview)")
        st.write(plan.get("explanation",""))
        actions = plan.get("actions", [])
        if not actions:
            st.info("No executable actions proposed.")
        for i,a in enumerate(actions):
            ok, msg = act.validate_action(a, ctx())
            destructive = act.get_action_registry().get(a.get("action"),{}).get("destructive", False)
            label = f"{i+1}. {a.get('action')} {'[DESTRUCTIVE]' if destructive else ''} - {act.preview_action(a, ctx())}"
            st.write(label)
            if not ok:
                st.error(f"Invalid: {msg}")
        # approval
        needs_approval = any(act.get_action_registry().get(a.get("action"),{}).get("destructive", False) for a in actions)
        approve = True
        if needs_approval:
            approve = st.checkbox("I approve destructive actions (backups will be made where possible).")
        if st.button("Execute approved actions", disabled=(not actions)):
            if needs_approval and not approve:
                st.error("Approval required.")
            else:
                results = []
                for a in actions:
                    ok, msg = act.validate_action(a, ctx())
                    if not ok:
                        results.append({"action": a.get("action"), "ok": False, "message": msg})
                        continue
                    # refresh context because working_workbook may change
                    r = act.execute_action(a, ctx(), db)
                    save_project_config()
                    results.append({"action": a.get("action"), **r})
                set_ss("ai_results", results)
        if ss("ai_results"):
            st.subheader("Results")
            for r in ss("ai_results"):
                (st.success if r.get("ok") else st.error)(f"{r.get('action')}: {r.get('message')}")

    st.subheader("Optional: vision description (vision-capable model only)")
    images = db.get_images(proj["id"])
    if images:
        imopt = {f"{im['id']}:{im['filename']}": im for im in images[:200]}
        pick = st.selectbox("Image", list(imopt.keys()))
        prompt = st.text_input("Prompt", value="Describe this material/product image briefly.")
        if st.button("Describe image"):
            if not ss("ollama_model"):
                st.error("Select a model.")
            else:
                try:
                    desc = oc.describe_image(host, ss("ollama_model"), imopt[pick]["stored_path"], prompt)
                    st.write(desc)
                except Exception as e:
                    st.error(f"Vision request failed (model may not support images): {e}")

def page_export():
    st.header("Export")
    require_project()
    db = get_db(); proj = current_project()
    c = ctx()
    st.write(f"Working workbook: `{ss('working_workbook') or '(none yet)'}`")
    name = st.text_input("Export workbook filename", value=(Path(ss('workbook_path')).stem + "_updated.xlsx") if ss("workbook_path") else "export.xlsx")
    if st.button("Export workbook copy"):
        res = act.execute_action({"action":"export_workbook","params":{"filename":name}}, c, db)
        (st.success if res.get("ok") else st.error)(res.get("message"))
        if res.get("output") and Path(res["output"]).exists():
            with open(res["output"], "rb") as f:
                st.download_button("Download workbook", f, file_name=Path(res["output"]).name)
    zname = st.text_input("Package zip filename", value=(Path(ss('workbook_path')).stem + "_package.zip") if ss("workbook_path") else "package.zip")
    if st.button("Export ZIP package"):
        res = act.execute_action({"action":"export_package","params":{"filename":zname}}, c, db)
        (st.success if res.get("ok") else st.error)(res.get("message"))
        if res.get("output") and Path(res["output"]).exists():
            with open(res["output"], "rb") as f:
                st.download_button("Download ZIP", f, file_name=Path(res["output"]).name)

    st.subheader("Diagnostics")
    if st.button("Find missing photos"):
        res = act.execute_action({"action":"find_missing_photos","params":{}}, c, db)
        st.write(res.get("message"))
        st.dataframe(res.get("missing", [])[:500], use_container_width=True)
    if st.button("Find duplicates/conflicts"):
        res = act.execute_action({"action":"find_duplicates","params":{}}, c, db)
        st.write(res.get("message"))
        st.json({k:v for k,v in res.items() if k not in ("ok","message")})

def main():
    st.set_page_config(page_title=APP_TITLE, layout="wide")
    st.title(APP_TITLE)
    # session defaults
    ss("ollama_model", ss("ollama_model") or oc.get_default_model())
    ss("header_row", ss("header_row") or 1)
    get_db() # init

    with st.sidebar:
        st.markdown("## Navigation")
        page = st.radio("Go to", [
            "Dashboard",
            "Project Management",
            "Excel Import",
            "Image Import",
            "Matching",
            "Visual Review",
            "Image Editor",
            "Excel Editor",
            "AI Assistant",
            "Export",
        ])
        st.divider()
        proj = current_project()
        st.caption(f"Project: {proj['name'] if proj else '(none)'}")
        st.caption("Data stays local. Originals not overwritten.")

    if page == "Dashboard": page_dashboard()
    elif page == "Project Management": page_project()
    elif page == "Excel Import": page_excel_import()
    elif page == "Image Import": page_image_import()
    elif page == "Matching": page_matching()
    elif page == "Visual Review": page_review()
    elif page == "Image Editor": page_image_editor()
    elif page == "Excel Editor": page_excel_editor()
    elif page == "AI Assistant": page_ai()
    elif page == "Export": page_export()

if __name__ == "__main__":
    main()
