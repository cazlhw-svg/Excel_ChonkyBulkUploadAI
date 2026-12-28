import os, json, io, shutil
from pathlib import Path
from PIL import Image
from openpyxl import Workbook, load_workbook

import sys
ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from core.db import DB
from core import images as imglib
from core import matching as mt
from core import excel as xl
from core import actions as act
from core import ollama_client as oc


def make_sample_images(tmp: Path):
    img_dir = tmp / "imgs"
    img_dir.mkdir(parents=True, exist_ok=True)
    colors = [("A001",(255,0,0)), ("A002",(0,255,0)), ("A003",(0,0,255)), ("widget_x",(255,255,0))]
    paths = []
    for name, col in colors:
        p = img_dir / f"{name}.png"
        Image.new("RGB", (200, 100), col).save(p)
        paths.append(p)
    return img_dir, paths


def make_workbook(tmp: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Materials"
    ws.append(["ID", "Name", "Color", "Photo"])
    ws.append(["A001", "Red Panel", "Red", None])
    ws.append(["A002", "Green Panel", "Green", None])
    ws.append(["A003", "Blue Panel", "Blue", None])
    ws.append(["A004", "Missing Panel", "Grey", None])
    p = tmp / "sample.xlsx"
    wb.save(p)
    return p


def test_db_and_matching(tmp_path: Path):
    db = DB(tmp_path / "test.db")
    pid = db.create_project("p1", str(tmp_path), {})
    rows = [
        {"_excel_row":2, "ID":"A001","Name":"Red Panel","Color":"Red","Photo":None},
        {"_excel_row":3, "ID":"A002","Name":"Green Panel","Color":"Green","Photo":None},
        {"_excel_row":4, "ID":"A003","Name":"Blue Panel","Color":"Blue","Photo":None},
        {"_excel_row":5, "ID":"A004","Name":"Missing Panel","Color":"Grey","Photo":None},
    ]
    db.upsert_records(pid, rows)
    img_dir, paths = make_sample_images(tmp_path)
    for p in paths:
        db.add_image(pid, str(p), str(p), p.name, None, 200,100, p.stat().st_size)
    images = db.get_images(pid)
    recs = db.get_records(pid)
    matches = mt.best_matches(recs, images, id_col="ID", name_col="Name", threshold=70)
    # should match A001-A003
    matched_rows = {m["record_row"] for m in matches}
    assert 2 in matched_rows and 3 in matched_rows and 4 in matched_rows
    assert 5 not in matched_rows
    # store and check missing
    for m in matches:
        db.set_match(pid, m["record_row"], m["image_id"], m["score"], m["method"])
    ctx = {"project_id": pid, "project_dir": str(tmp_path), "workbook_path": str(tmp_path/"sample.xlsx"), "sheet_name":"Materials", "header_row":1, "id_column":"ID"}
    # fake workbook path exists not needed for missing
    # but _missing reads records/matches
    res = act.execute_action({"action":"find_missing_photos","params":{}}, ctx, db)
    assert res["ok"]
    assert any(m["row"] == 5 for m in res["missing"])
    db.close()


def test_embed_images(tmp_path: Path):
    wb_path = make_workbook(tmp_path)
    img_dir, paths = make_sample_images(tmp_path)
    # map rows to images
    row_map = {2: [str(paths[0])], 3: [str(paths[1])], 4: [str(paths[2])]}
    out = tmp_path / "out.xlsx"
    shutil.copy2(wb_path, out)
    res = xl.embed_images_in_workbook(out, "Materials", row_map, image_col="Photo", header_row=1, image_width_px=120, output_path=out)
    assert Path(res).exists()
    wb = load_workbook(res)
    ws = wb["Materials"]
    # openpyxl stores images in ws._images
    assert len(ws._images) == 3
    # verify anchors exist
    anchored_rows = set()
    for im in ws._images:
        a = im.anchor
        if isinstance(a, str):
            import re as _re
            m = _re.search(r"(\d+)$", a)
            if m: anchored_rows.add(int(m.group(1)))
        else:
            anchored_rows.add(int(getattr(getattr(a, "_from", None), "row", -1)) + 1)
    assert 2 in anchored_rows and 3 in anchored_rows and 4 in anchored_rows


def test_replace_and_undo(tmp_path: Path):
    wb_path = make_workbook(tmp_path)
    db = DB(tmp_path / "t2.db")
    pid = db.create_project("p2", str(tmp_path), {"workbook_path": str(wb_path)})
    (tmp_path/"exports").mkdir(exist_ok=True)
    (tmp_path/"backups").mkdir(exist_ok=True)
    ctx = {"project_id": pid, "project_dir": str(tmp_path), "project_name":"p2", "workbook_path": str(wb_path), "sheet_name":"Materials", "header_row":1, "id_column":"ID"}
    # replace Grey -> Gray
    res = act.execute_action({"action":"replace_text","params":{"column":"Color","find":"Grey","replace":"Gray"}}, ctx, db)
    assert res["ok"] and res["changed"] == 1
    work = ctx["working_workbook"]
    wb = load_workbook(work); ws = wb["Materials"]
    # row 5 is excel row 5 (header row1 + 4 data rows)
    assert ws["C5"].value == "Gray"
    # undo
    res2 = act.execute_action({"action":"undo_last","params":{}}, ctx, db)
    assert res2["ok"]
    wb = load_workbook(work); ws = wb["Materials"]
    assert ws["C5"].value == "Grey"
    db.close()


def test_action_parsing_and_validation():
    # parse JSON extraction
    txt = '```json\n{"actions":[{"action":"find_missing_photos","params":{}}],"explanation":"ok"}\n```'
    parsed = oc._extract_json(txt)
    assert parsed["actions"][0]["action"] == "find_missing_photos"
    # validation
    ok, msg = act.validate_action({"action":"match_images","params":{"id_column":"ID"}}, {"workbook_path":"x","sheet_name":"S"})
    assert ok
    ok2, msg2 = act.validate_action({"action":"bogus","params":{}}, {})
    assert not ok2
    ok3, msg3 = act.validate_action({"action":"replace_text","params":{"column":"A"}}, {"workbook_path":"x","sheet_name":"S"})
    assert not ok3
    # preview
    p = act.preview_action({"action":"embed_images","params":{"image_column":"F"}}, {})
    assert "F" in p

def test_ollama_detection_graceful():
    # should not throw even if not running; just return list/bool
    models = oc.list_models("http://127.0.0.1:1") # unreachable
    assert isinstance(models, list)
    avail = oc._ping("http://127.0.0.1:1")
    assert avail in (True, False)
