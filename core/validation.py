
from __future__ import annotations

from pathlib import Path
from .input_reader import read_ngl_file

try:
    import fitz  # PyMuPDF
except Exception:
    fitz = None


def _as_int(v):
    try:
        return int(float(str(v).strip()))
    except Exception:
        return None


def _check_pdf_readable(pdf_path: Path | None) -> tuple[bool, str]:
    """Only checks whether the uploaded PDF can be opened/read.

    It does NOT validate pier sequence or PDF content.
    """
    if not pdf_path:
        return True, ""

    pdf_path = Path(pdf_path)
    if not pdf_path.exists():
        return False, "Can't read PDF"

    if fitz is None:
        return False, "Can't read PDF"

    try:
        doc = fitz.open(str(pdf_path))
        if len(doc) < 1:
            return False, "Can't read PDF"
        # Try loading/rendering first page lightly to ensure file is readable.
        page = doc[0]
        _ = page.rect
        doc.close()
        return True, ""
    except Exception:
        return False, "Can't read PDF"


def validate_input_files(ngl_path: Path, pdf_path: Path | None = None, max_issues: int = 50) -> dict:
    """Validation before generation.

    Checks:
    1. Excel/CSV pier numbers are serial without missing values.
    2. Duplicate pier numbers are not present.
    3. NGL value is not zero.
    4. PDF can be opened/read. No PDF pier-number validation is performed.
    """
    result = {
        "ok": True,
        "warnings": [],
        "errors": [],
        "excel": {},
        "pdf": {},
    }

    ngl_rows = read_ngl_file(ngl_path)
    result["excel"]["row_count"] = len(ngl_rows)

    if not ngl_rows:
        result["ok"] = False
        result["errors"].append("Input file contains no valid pier rows.")
        return result

    piers = [_as_int(r.get("Pier No")) for r in ngl_rows]
    piers = [p for p in piers if p is not None]

    if not piers:
        result["ok"] = False
        result["errors"].append("No valid numeric pier numbers found in input file.")
        return result

    result["excel"]["first_pier"] = min(piers)
    result["excel"]["last_pier"] = max(piers)

    expected = list(range(min(piers), max(piers) + 1))
    pier_set = set(piers)
    missing = [p for p in expected if p not in pier_set]

    duplicates = []
    seen = set()
    for p in piers:
        if p in seen and p not in duplicates:
            duplicates.append(p)
        seen.add(p)

    zero_ngl = []
    for r in ngl_rows:
        try:
            if abs(float(r.get("NGL") or 0)) < 1e-12:
                zero_ngl.append(r.get("Pier No"))
        except Exception:
            pass

    if missing:
        result["ok"] = False
        result["errors"].append(
            "Missing pier numbers in input file: "
            + ", ".join(map(str, missing[:max_issues]))
            + (" ..." if len(missing) > max_issues else "")
        )

    if duplicates:
        result["ok"] = False
        result["errors"].append(
            "Duplicate pier numbers in input file: "
            + ", ".join(map(str, duplicates[:max_issues]))
            + (" ..." if len(duplicates) > max_issues else "")
        )

    if zero_ngl:
        result["ok"] = False
        result["errors"].append(
            "NGL value is zero for pier number(s): "
            + ", ".join(map(str, zero_ngl[:max_issues]))
            + (" ..." if len(zero_ngl) > max_issues else "")
        )

    pdf_ok, pdf_msg = _check_pdf_readable(pdf_path)
    result["pdf"]["readable"] = pdf_ok

    if not pdf_ok:
        result["ok"] = False
        result["errors"].append(pdf_msg)

    return result
