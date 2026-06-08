
from __future__ import annotations
from pathlib import Path
from typing import Set

try:
    import fitz
except Exception:
    fitz = None


def _as_int(v):
    try:
        return int(float(str(v).strip()))
    except Exception:
        return None


def _as_float(v):
    try:
        return float(str(v).strip())
    except Exception:
        return None


def _is_green(r, g, b):
    return g >= 90 and g >= r + 10 and g >= b + 10 and r <= 210 and b <= 210


def _is_red_pink_cyan(r, g, b):
    red = r >= 140 and r >= g + 15 and r >= b + 15
    pink = r >= 125 and b >= 115 and g <= 135
    cyan = g >= 120 and b >= 120 and r <= 125
    return red or pink or cyan


def _ignore(r, g, b):
    # ignore black/dark cross, blue labels/text, yellow/orange outline, white
    if r < 70 and g < 70 and b < 70:
        return True
    if b > 80 and r < 110 and g < 170:
        return True
    if r >= 150 and g >= 110 and b <= 100:
        return True
    if r > 240 and g > 240 and b > 240:
        return True
    return False


def _content_bbox(pix):
    n = pix.n
    s = pix.samples
    minx, miny = pix.width - 1, pix.height - 1
    maxx = maxy = 0
    found = False
    step = max(12, min(pix.width, pix.height) // 250)
    for y in range(0, pix.height, step):
        base = y * pix.stride
        for x in range(0, pix.width, step):
            i = base + x * n
            if i + 2 >= len(s):
                continue
            r, g, b = s[i], s[i+1], s[i+2]
            if not (r > 245 and g > 245 and b > 245):
                found = True
                minx = min(minx, x); maxx = max(maxx, x)
                miny = min(miny, y); maxy = max(maxy, y)
    if not found:
        return (0, 0, pix.width - 1, pix.height - 1)
    pad = 2 * step
    return max(0, minx-pad), max(0, miny-pad), min(pix.width-1, maxx+pad), min(pix.height-1, maxy+pad)


def _sample_fast_majority(pix, x, y):
    # Very fast tiny interior probe. No dense disk, no wide search.
    n = pix.n
    s = pix.samples
    green = 0
    non = 0
    for dx, dy in [(0,0), (3,0), (-3,0), (0,3), (0,-3), (2,2), (-2,2), (2,-2), (-2,-2)]:
        xx = int(round(x + dx))
        yy = int(round(y + dy))
        if xx < 0 or yy < 0 or xx >= pix.width or yy >= pix.height:
            continue
        i = yy * pix.stride + xx * n
        if i + 2 >= len(s):
            continue
        r, g, b = s[i], s[i+1], s[i+2]
        if _ignore(r, g, b):
            continue
        if _is_green(r, g, b):
            green += 1
        elif _is_red_pink_cyan(r, g, b):
            non += 1
        else:
            non += 1
    return green > non and green >= 2


def detect_green_flat_piers(pdf_path: Path|None, ngl_rows: list[dict], min_run:int=1, progress_callback=None)->Set[int]:
    """Safe fast detector for v73.

    It is intentionally conservative and fast so the website does not hang.
    If it cannot classify the PDF reliably, it returns an empty set rather than failing.
    """
    def progress(p, msg):
        if progress_callback:
            try:
                progress_callback(p, msg)
            except Exception:
                pass

    if not pdf_path or not Path(pdf_path).exists() or fitz is None:
        return set()

    pts = []
    for row in ngl_rows:
        p = _as_int(row.get("Pier No"))
        e = _as_float(row.get("Easting"))
        n = _as_float(row.get("Northing"))
        if p is not None and e is not None and n is not None:
            pts.append((p, e, n))
    if len(pts) < 2:
        return set()

    min_e = min(e for _, e, _ in pts); max_e = max(e for _, e, _ in pts)
    min_n = min(n for _, _, n in pts); max_n = max(n for _, _, n in pts)
    if max_e == min_e or max_n == min_n:
        return set()

    detected = set()
    try:
        progress(10, "Opening PDF for safe fast Flat Land check...")
        doc = fitz.open(str(pdf_path))
        page = doc[0]
        pix = page.get_pixmap(matrix=fitz.Matrix(1, 1), alpha=False)
        bx0, by0, bx1, by1 = _content_bbox(pix)
        width = max(1, bx1 - bx0)
        height = max(1, by1 - by0)
        total = len(pts)

        progress(25, f"Checking Flat Land colours for {total} piers...")
        for i, (p, e, n) in enumerate(pts, start=1):
            x = bx0 + ((e - min_e) / (max_e - min_e)) * width
            y = by1 - ((n - min_n) / (max_n - min_n)) * height
            if _sample_fast_majority(pix, x, y):
                detected.add(p)
            if i % 5000 == 0 or i == total:
                progress(25 + int(50 * i / total), f"Flat Land check: {i}/{total} piers...")
    except Exception:
        return set()

    progress(76, f"Detected {len(detected)} green Flat Land piers.")
    return detected
