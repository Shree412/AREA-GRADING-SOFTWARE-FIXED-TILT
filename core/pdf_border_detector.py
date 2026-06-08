from __future__ import annotations
from pathlib import Path
from statistics import median


def _f(v, default=0.0):
    try:
        return float(v if v is not None else default)
    except Exception:
        return default


def _i(v):
    try:
        return int(float(v))
    except Exception:
        return None


def _median_positive(values, default):
    vals = sorted(abs(float(v)) for v in values if abs(float(v)) > 1e-9)
    return median(vals) if vals else default


def _row_pitch_and_tol(tables):
    ys = sorted(_f(t.get('Northing First Pile')) for t in tables)
    uniq = []
    for y in ys:
        if not uniq or abs(y - uniq[-1]) > 0.01:
            uniq.append(y)
    diffs = [uniq[i+1] - uniq[i] for i in range(len(uniq)-1) if uniq[i+1] > uniq[i] + 0.01]
    pitch = _median_positive(diffs, 7.5)
    # Different table rows in the contour PDF are normally separated by about 7 m.
    # Keep this tolerance below half pitch so adjacent physical rows never merge.
    return pitch, max(0.20, min(3.25, pitch * 0.42))


def _adaptive_gap_threshold(tables, same_row_tol):
    """Return gap limit for splitting same-row table runs.

    Continuous C -> A joints normally have a very small gap (drafting clearance),
    while row-group breaks/equipment gaps are much larger.  We estimate both from
    the actual table geometry and split at the valley between them.
    """
    widths = []
    positive_gaps = []
    for i in range(len(tables) - 1):
        cur, nxt = tables[i], tables[i+1]
        x0 = _f(cur.get('Easting First Pile')); x1 = _f(cur.get('Easting Last Pile'))
        nx0 = _f(nxt.get('Easting First Pile')); nx1 = _f(nxt.get('Easting Last Pile'))
        widths.append(abs(x1 - x0))
        if abs(_f(nxt.get('Northing First Pile')) - _f(cur.get('Northing First Pile'))) > same_row_tol:
            continue
        cmin, cmax = min(x0, x1), max(x0, x1)
        nmin, nmax = min(nx0, nx1), max(nx0, nx1)
        # Direction-independent separation between adjacent rectangles.
        if nmin >= cmax:
            gap = nmin - cmax
        elif cmin >= nmax:
            gap = cmin - nmax
        else:
            gap = 0.0
        if gap > 0.001:
            positive_gaps.append(gap)
    med_width = _median_positive(widths, 60.0)
    if not positive_gaps:
        return max(12.0, med_width * 0.35)

    gaps = sorted(positive_gaps)
    # Find the biggest jump in sorted gap sizes. If present, threshold in between
    # small drafting gaps and large row/equipment gaps.
    best_ratio = 1.0
    best_idx = None
    for i in range(len(gaps)-1):
        if gaps[i] <= 0:
            continue
        ratio = gaps[i+1] / gaps[i]
        if ratio > best_ratio:
            best_ratio = ratio
            best_idx = i
    if best_idx is not None and best_ratio >= 2.5:
        return (gaps[best_idx] + gaps[best_idx+1]) / 2.0

    # Safe fallback: a gap larger than roughly one third of a full table width is
    # a true discontinuity. A tiny C->A drafting gap remains continuous.
    return max(12.0, med_width * 0.35)


def detect_pdf_row_breaks(pdf_path: Path | None, tables, no_border_after=None, force_border_after=None):
    """Detect Step-2 thick-bottom-border rows.

    Philosophy used:
    * Follow the table order from the input pier sequence (ascending pier numbers).
    * Tables with the same northing band are in the same physical PDF row.
    * Inside that row, C->A continuation is NOT a border when the next table is
      beside it with only a small drafting gap.
    * A border is marked only when the row ends, the next table moves to another
      northing band, the path wraps to another run, or a genuine large gap/equipment
      interruption occurs.

    The PDF image is still accepted, but geometry from NGL Easting/Northing is used
    because OCR on tiny blue pier numbers is unreliable. This matches the yellow
    rectangle grouping supplied in the annotated contour PDF.
    """
    if not tables:
        return []

    _, same_row_tol = _row_pitch_and_tol(tables)
    gap_threshold = _adaptive_gap_threshold(tables, same_row_tol)

    ends: list[int] = []
    for idx in range(len(tables) - 1):
        cur, nxt = tables[idx], tables[idx+1]
        cy = _f(cur.get('Northing First Pile'))
        ny = _f(nxt.get('Northing First Pile'))
        same_row = abs(ny - cy) <= same_row_tol

        if not same_row:
            ends.append(idx)
            continue

        c0 = _f(cur.get('Easting First Pile')); c1 = _f(cur.get('Easting Last Pile'))
        n0 = _f(nxt.get('Easting First Pile')); n1 = _f(nxt.get('Easting Last Pile'))
        cmin, cmax = min(c0, c1), max(c0, c1)
        nmin, nmax = min(n0, n1), max(n0, n1)

        # If serial order wraps back horizontally while still on the same northing,
        # that is a new row-run and should get a border.
        serial_step = n0 - c0
        moving_right = serial_step >= 0
        if moving_right:
            wraps = nmax < cmin - max(8.0, gap_threshold * 0.25)
            gap = nmin - cmax
        else:
            wraps = nmin > cmax + max(8.0, gap_threshold * 0.25)
            gap = cmin - nmax

        if wraps:
            ends.append(idx)
            continue

        last_pier = _i(cur.get('Last Pile'))
        next_first = _i(nxt.get('First Pile'))
        consecutive = last_pier is not None and next_first is not None and next_first == last_pier + 1

        # Do not mark false border for continuous C->A sequence such as 205 -> 206.
        if consecutive and gap <= gap_threshold:
            continue

        # Big gap/equipment break on same row: border at current row.
        if gap > gap_threshold:
            ends.append(idx)
            continue

    ends.append(len(tables) - 1)
    return sorted(set(ends))
