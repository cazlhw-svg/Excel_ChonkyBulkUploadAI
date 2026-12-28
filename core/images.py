from __future__ import annotations
import os, re, shutil, hashlib, zipfile
from pathlib import Path
from typing import Iterable
from PIL import Image, ImageOps

Image.MAX_IMAGE_PIXELS = 50_000_000  # decompression-bomb guard
IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp"}

# Limits for ZIP uploads (protect against zip bombs)
ZIP_MAX_FILES = 2000
ZIP_MAX_TOTAL_BYTES = 500 * 1024 * 1024

def is_image(path: str | Path) -> bool:
    return Path(path).suffix.lower() in IMAGE_EXTS

def safe_name(name: str) -> str:
    """Return a single safe filename (no directories, no traversal)."""
    name = Path(str(name)).name
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip().strip(".")
    if name in ("", ".", ".."):
        return "unnamed"
    return name

def resolve_within(base: str | Path, *parts: str | Path) -> Path:
    """Resolve base/parts and verify the result stays inside base."""
    base_r = Path(base).resolve()
    target = base_r.joinpath(*parts).resolve()
    if target != base_r and base_r not in target.parents:
        raise ValueError(f"Path escapes allowed folder: {target}")
    return target

def file_hash(path: str | Path) -> str:
    h = hashlib.sha1()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()[:16]

def ensure_dir(p: str | Path) -> Path:
    p = Path(p)
    p.mkdir(parents=True, exist_ok=True)
    return p

def collect_images(paths: Iterable[str | Path]) -> list[Path]:
    out = []
    for p in paths:
        p = Path(p)
        if p.is_dir():
            for root, _, files in os.walk(p):
                for fn in files:
                    fp = Path(root) / fn
                    if is_image(fp):
                        out.append(fp)
        elif p.is_file() and is_image(p):
            out.append(p)
    # dedupe by resolved path
    seen = set()
    uniq = []
    for p in out:
        rp = str(p.resolve()).lower()
        if rp not in seen:
            seen.add(rp)
            uniq.append(p)
    return uniq

def extract_zip(zip_path: str | Path, dest: str | Path) -> list[Path]:
    dest = ensure_dir(dest)
    extracted = []
    total_bytes = 0
    with zipfile.ZipFile(zip_path) as z:
        for info in z.infolist():
            if info.is_dir():
                continue
            # prevent zip slip
            name = info.filename.replace("\\", "/")
            if name.startswith("/") or ".." in name.split("/") or re.match(r"^[A-Za-z]:", name):
                continue
            if len(extracted) >= ZIP_MAX_FILES:
                break
            if info.file_size > ZIP_MAX_TOTAL_BYTES or total_bytes + info.file_size > ZIP_MAX_TOTAL_BYTES:
                continue
            target = resolve_within(dest, safe_name(Path(name).name))
            # avoid collisions
            base, ext = os.path.splitext(target.name)
            i = 1
            while target.exists():
                target = resolve_within(dest, f"{base}_{i}{ext}")
                i += 1
            with z.open(info) as src, open(target, "wb") as dst:
                shutil.copyfileobj(src, dst)
            total_bytes += info.file_size
            extracted.append(target)
    return [p for p in extracted if is_image(p)]

def load_image(path: str | Path) -> Image.Image:
    img = Image.open(path)
    img = ImageOps.exif_transpose(img)
    return img

def process_image(src: str | Path, dest: str | Path, *, max_size: int | None = None,
                  width: int | None = None, height: int | None = None,
                  fit: str = "contain", fmt: str = "JPEG", quality: int = 85,
                  background: str = "#FFFFFF") -> Path:
    """fit: contain|cover|stretch. max_size limits longest side."""
    dest = Path(dest)
    ensure_dir(dest.parent)
    img = load_image(src)
    img = img.convert("RGBA") if fmt.upper() in ("PNG", "WEBP") else img.convert("RGB")
    # determine target size
    tw, th = img.size
    if max_size:
        scale = min(max_size / max(img.size), 1.0)
        tw, th = int(img.size[0]*scale), int(img.size[1]*scale)
    if width and height:
        tw, th = int(width), int(height)
    elif width:
        scale = width / img.size[0]; tw, th = int(width), int(img.size[1]*scale)
    elif height:
        scale = height / img.size[1]; tw, th = int(img.size[0]*scale), int(height)

    if (tw, th) != img.size:
        if fit == "stretch" or not (width and height):
            img = img.resize((tw, th), Image.LANCZOS)
        elif fit == "cover":
            img = ImageOps.fit(img, (tw, th), Image.LANCZOS, centering=(0.5,0.5))
        else:  # contain / pad
            img.thumbnail((tw, th), Image.LANCZOS)
            bg = Image.new("RGBA" if img.mode=="RGBA" else "RGB", (tw, th), background)
            ox = (tw - img.size[0])//2
            oy = (th - img.size[1])//2
            bg.paste(img, (ox, oy), img if img.mode=="RGBA" else None)
            img = bg

    save_kwargs = {}
    fmt_up = fmt.upper()
    if fmt_up in ("JPEG","JPG"):
        fmt_up = "JPEG"
        if img.mode == "RGBA":
            bg = Image.new("RGB", img.size, background)
            bg.paste(img, mask=img.split()[-1])
            img = bg
        save_kwargs.update(dict(quality=quality, optimize=True))
    elif fmt_up == "PNG":
        save_kwargs.update(dict(optimize=True))
    elif fmt_up == "WEBP":
        save_kwargs.update(dict(quality=quality, method=4))
    img.save(dest, format=fmt_up, **save_kwargs)
    return dest

def thumbnail(src: str | Path, max_px: int = 320) -> Image.Image:
    img = load_image(src)
    img.thumbnail((max_px, max_px), Image.LANCZOS)
    return img.convert("RGB")
