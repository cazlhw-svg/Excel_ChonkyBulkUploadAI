from __future__ import annotations
import io, os, shutil, re
from pathlib import Path
from typing import Any
from openpyxl import load_workbook, Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter, column_index_from_string
from PIL import Image as PILImage

def _norm_header(v):
    if v is None: return ""
    return str(v).strip()

FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r", "\n")

def sanitize_cell_value(value):
    """Neutralize Excel formula injection in text values."""
    if isinstance(value, str):
        stripped = value.lstrip(" \t\r\n")
        if stripped.startswith(FORMULA_PREFIXES) or value.startswith(FORMULA_PREFIXES):
            return "'" + value
    return value

def read_workbook_info(path: str | Path) -> dict:
    wb = load_workbook(path, read_only=False, data_only=False)
    sheets = []
    for name in wb.sheetnames:
        ws = wb[name]
        # find header row (first non-empty row)
        headers = []
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 50)):
            vals = [_norm_header(c.value) for c in row]
            if any(vals):
                headers = vals
                break
        sheets.append({"name": name, "headers": headers, "max_row": ws.max_row, "max_column": ws.max_column})
    return {"path": str(path), "sheets": sheets, "sheet_names": wb.sheetnames}

def read_sheet_as_dicts(path: str | Path, sheet_name: str, header_row: int = 1) -> tuple[list[str], list[dict]]:
    wb = load_workbook(path, data_only=False)
    ws = wb[sheet_name]
    headers = []
    for i, row in enumerate(ws.iter_rows(min_row=header_row, max_row=header_row), start=header_row):
        headers = []
        for c in row:
            h = _norm_header(c.value)
            headers.append(h if h else f"Column_{get_column_letter(c.column)}")
        break
    # make unique
    seen = {}
    uniq = []
    for h in headers:
        if h in seen:
            seen[h] += 1; uniq.append(f"{h}_{seen[h]}")
        else:
            seen[h] = 0; uniq.append(h)
    headers = uniq
    rows = []
    for row in ws.iter_rows(min_row=header_row+1, max_row=ws.max_row):
        vals = {}
        empty = True
        for h, c in zip(headers, row):
            v = c.value
            if isinstance(v, float) and v.is_integer():
                v = int(v)
            vals[h] = v
            if v not in (None, ""):
                empty = False
        if not empty:
            vals["_excel_row"] = row[0].row
            rows.append(vals)
    return headers, rows

def write_rows_to_new_workbook(rows: list[dict], headers: list[str], out_path: str | Path, sheet_name: str = "Sheet1"):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name[:31]
    ws.append(headers)
    for r in rows:
        ws.append([r.get(h) for h in headers])
    wb.save(out_path)
    return out_path

def backup_file(path: str | Path, backup_dir: str | Path) -> Path:
    path = Path(path); backup_dir = Path(backup_dir)
    backup_dir.mkdir(parents=True, exist_ok=True)
    base = path.stem
    ext = path.suffix
    i = 1
    dest = backup_dir / f"{base}_backup{ext}"
    while dest.exists():
        i += 1
        dest = backup_dir / f"{base}_backup_{i}{ext}"
    shutil.copy2(path, dest)
    return dest

def _find_header_map(ws, header_row: int = 1) -> dict[str, int]:
    mapping = {}
    for cell in ws[header_row]:
        name = _norm_header(cell.value)
        if name:
            mapping[name] = cell.column
    return mapping

def _col_index(ws, col: str | int, header_row: int = 1) -> int:
    if isinstance(col, int):
        return col
    s = str(col).strip()
    # try header name
    m = _find_header_map(ws, header_row)
    if s in m:
        return m[s]
    # try letter
    try:
        return column_index_from_string(s.upper())
    except Exception:
        pass
    # try "Column_X"
    m2 = re.match(r"Column_([A-Z]+)$", s, re.I)
    if m2:
        return column_index_from_string(m2.group(1).upper())
    raise ValueError(f"Cannot resolve column: {col}")

def _prepare_image_for_excel(src: str | Path, max_pixels: int = 800) -> str:
    """Save a resized temp-friendly PNG/JPEG for embedding."""
    from core.images import load_image
    img = load_image(src)
    img.thumbnail((max_pixels, max_pixels), PILImage.LANCZOS)
    if img.mode == "RGBA":
        # keep png
        tmp = Path(src).with_suffix("")
        # use a temp path alongside
    tmp_dir = Path(os.environ.get("TEMP", Path.home() / "AppData/Local/Temp")) / "matlibai_xlimg"
    tmp_dir.mkdir(parents=True, exist_ok=True)
    out = tmp_dir / (Path(src).stem + "_embed.jpg")
    rgb = img.convert("RGB")
    rgb.save(out, format="JPEG", quality=85)
    return str(out)

def embed_images_in_workbook(
    workbook_path: str | Path,
    sheet_name: str,
    row_image_map: dict[int, list[str]],  # excel row number (1-based) -> list of image paths
    image_col: str | int,
    header_row: int = 1,
    anchor_mode: str = "one_cell",  # one_cell | stack
    image_width_px: int = 120,
    row_height_pt: float | None = None,
    clear_existing: bool = False,
    output_path: str | Path | None = None,
) -> str:
    """
    Embeds actual images into cells. row_image_map keys are actual Excel row numbers.
    """
    wb = load_workbook(workbook_path)
    ws = wb[sheet_name]
    col_idx = _col_index(ws, image_col, header_row)
    col_letter = get_column_letter(col_idx)

    # Optionally clear existing images in that column area (best-effort)
    if clear_existing and hasattr(ws, "_images"):
        kept = []
        for img in ws._images:
            # openpyxl anchors can vary; keep if not in our column
            try:
                anc = img.anchor
                col = getattr(anc._from, "col", None)
                if col == col_idx - 1:
                    continue
            except Exception:
                pass
            kept.append(img)
        ws._images[:] = kept

    # set column width roughly for pixels
    ws.column_dimensions[col_letter].width = max(ws.column_dimensions[col_letter].width or 8, image_width_px / 7)

    for excel_row, img_paths in row_image_map.items():
        if not img_paths:
            continue
        if row_height_pt:
            ws.row_dimensions[excel_row].height = row_height_pt
        else:
            # default: scale row height to fit images (points ~ pixels*0.75)
            per = (image_width_px * 0.75) + 4
            stack = len(img_paths) if anchor_mode == "stack" else 1
            ws.row_dimensions[excel_row].height = max(ws.row_dimensions[excel_row].height or 15, per * stack)

        for i, p in enumerate(img_paths):
            if not p or not Path(p).exists():
                continue
            try:
                tmp = _prepare_image_for_excel(p, max_pixels=max(200, image_width_px*2))
                xlimg = XLImage(tmp)
                # scale to width
                scale = image_width_px / xlimg.width if xlimg.width else 1
                xlimg.width = int(xlimg.width * scale)
                xlimg.height = int(xlimg.height * scale)
                cell = f"{col_letter}{excel_row}"
                if anchor_mode == "stack" and i > 0:
                    # offset within cell by using anchor with row offset
                    from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
                    from openpyxl.drawing.xdr import XDRPositiveSize2D
                    from openpyxl.utils.units import pixels_to_EMU
                    # approximate vertical offset
                    row_off_px = i * (image_width_px + 4)
                    marker = AnchorMarker(col=col_idx-1, colOff=0, row=excel_row-1, rowOff=pixels_to_EMU(row_off_px))
                    size = XDRPositiveSize2D(pixels_to_EMU(xlimg.width), pixels_to_EMU(xlimg.height))
                    xlimg.anchor = OneCellAnchor(_from=marker, ext=size)
                else:
                    xlimg.anchor = cell
                ws.add_image(xlimg)
            except Exception as e:
                # write error note in cell if empty
                c = ws.cell(row=excel_row, column=col_idx)
                if not c.value:
                    c.value = sanitize_cell_value(f"[image error: {Path(p).name}]")
                continue

    out = str(output_path or workbook_path)
    # never overwrite original by default? caller should pass output_path
    wb.save(out)
    return out

def update_cells(workbook_path: str | Path, sheet_name: str, updates: list[dict], output_path: str | Path | None = None) -> str:
    """
    updates: [{row: excel_row_number, col: header/letter/index, value: any}, ...]
    """
    wb = load_workbook(workbook_path)
    ws = wb[sheet_name]
    for u in updates:
        col_idx = _col_index(ws, u["col"])
        ws.cell(row=int(u["row"]), column=col_idx, value=sanitize_cell_value(u.get("value")))
    out = str(output_path or workbook_path)
    wb.save(out)
    return out

def read_sheet_headers(path: str | Path, sheet_name: str, header_row: int = 1) -> list[str]:
    headers, _ = read_sheet_as_dicts(path, sheet_name, header_row)
    return headers

def get_column_values(path: str | Path, sheet_name: str, col: str, header_row: int = 1) -> list[dict]:
    headers, rows = read_sheet_as_dicts(path, sheet_name, header_row)
    return [{"_excel_row": r.get("_excel_row"), "value": r.get(col)} for r in rows]
