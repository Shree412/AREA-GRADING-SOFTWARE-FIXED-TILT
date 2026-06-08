from __future__ import annotations
from pathlib import Path
import shutil
import subprocess
import json
from copy import copy
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Border, Side, Font, Alignment
from openpyxl.cell.cell import MergedCell
from openpyxl.chart import LineChart, Reference

from .input_reader import read_ngl_file, build_tables
from .pdf_border_detector import detect_pdf_row_breaks
from .flat_land_detector import detect_green_flat_piers

GREEN='92D050'; YELLOW='FFFF00'; BLUE='0070C0'
THIN=Side(style='thin', color='000000')
MED=Side(style='medium', color='000000')
NONE=Side(style=None)

# Maximum pier support requested for whole app.
MAX_PIERS = 100000
MAX_DATA_ROW = MAX_PIERS + 2  # data starts at row 3, so 100000 piers ends at row 100002



def is_merged(cell): return isinstance(cell, MergedCell)
def setv(ws,r,c,v):
    cell=ws.cell(r,c)
    if not is_merged(cell): cell.value=v

def clear_values(ws, r1, r2, c1, c2):
    if r2 < r1:
        return
    for row in ws.iter_rows(min_row=r1,max_row=r2,min_col=c1,max_col=c2):
        for cell in row:
            if not is_merged(cell): cell.value=None

def clear_trailing_data(ws, first_clear_row, max_col):
    """Remove leftover template/generated rows after the real data ends.

    This prevents old reference/template pier numbers from appearing at the
    bottom of generated output sheets. Only the visible calculation columns are
    cleared; formats may remain but no extra pier values/formulas remain.
    """
    try:
        if first_clear_row <= ws.max_row:
            clear_values(ws, first_clear_row, ws.max_row, 1, max_col)
    except Exception:
        pass

def copy_style(ws, src_row, dst_row, max_col):
    if src_row==dst_row: return
    for c in range(1,max_col+1):
        src=ws.cell(src_row,c); dst=ws.cell(dst_row,c)
        if is_merged(dst): continue
        dst._style=copy(src._style)
        dst.number_format=src.number_format
        dst.alignment=copy(src.alignment)
        dst.fill=copy(src.fill)
        dst.font=copy(src.font)
        dst.border=copy(src.border)

def set_row_horizontal_border(ws, r, max_col=23, thick_bottom=False):
    """Remove horizontal borders in Step-2 body, except requested thick bottom.

    Vertical borders are retained as thin/previous to keep the table readable.
    This implements the requested rule:
    - no normal horizontal borders,
    - thick border only above the next Row No. group,
    - final row gets one thick bottom border.
    """
    for c in range(1, max_col + 1):
        cell = ws.cell(r, c)
        if is_merged(cell):
            continue
        b = cell.border
        left = b.left if b.left and b.left.style else THIN
        right = b.right if b.right and b.right.style else THIN
        cell.border = Border(
            left=left,
            right=right,
            top=NONE,
            bottom=MED if thick_bottom else NONE,
        )

# Backward-compatible name used below.
def bottom_border(ws, r, max_col=23, thick=True):
    set_row_horizontal_border(ws, r, max_col, thick_bottom=thick)

def write_sheet1(ws, ngl):
    # Preserve original appearance but rewrite inputs and generated formula columns.
    headers=['Pier No','Easting','Northing','NGL','Type of Piers','Distance','No. of Piers']
    for c,h in enumerate(headers,1): setv(ws,1,c,h)
    last=len(ngl)+2
    # Performance: do not clear template rows up to 100000 unless actual input needs them.
    clear_values(ws,2,last,1,7)
    clear_trailing_data(ws, len(ngl)+2, 7)
    orig_max_row = ws.max_row
    for i,row in enumerate(ngl, start=2):
        if i>orig_max_row: copy_style(ws,2,i,7)
        setv(ws,i,1,row['Pier No']); setv(ws,i,2,row['Easting']); setv(ws,i,3,row['Northing']); setv(ws,i,4,row['NGL']); setv(ws,i,5,row['Type of Piers'])
    # A-to-C/D distance and count formulas with color on A rows only.
    # Clear copied fills first so B/C pier rows remain uncoloured.
    end_data=len(ngl)+1
    no_fill = PatternFill(fill_type=None)
    for rr in range(2, end_data + 1):
        ws.cell(rr, 6).fill = copy(no_fill)
        ws.cell(rr, 7).fill = copy(no_fill)

    a_info=[]; dvals=[]; r=2
    while r<=end_data:
        typ=str(ws.cell(r,5).value or '').upper().strip()
        if typ.startswith('A'):
            e=r+1
            while e<=end_data and not str(ws.cell(e,5).value or '').upper().strip().startswith(('C','D')):
                e+=1
            if e<=end_data:
                setv(ws,r,6,f'=B{e}-B{r}')
                setv(ws,r,7,e-r+1)
                dist=round((ws.cell(e,2).value or 0)-(ws.cell(r,2).value or 0),3)
                a_info.append((r,e)); dvals.append(dist)
                for k in range(r+1,e+1):
                    setv(ws,k,6,f'=F{r}')
                    setv(ws,k,7,f'=G{r}')
                r=e
        r+=1
    # Keep B/C/D rows completely uncoloured in Distance and Count columns.
    no_fill = PatternFill(fill_type=None)
    for rr in range(2, end_data + 1):
        ws.cell(rr, 6).fill = copy(no_fill)
        ws.cell(rr, 7).fill = copy(no_fill)

    uniq=sorted(set(dvals))
    a_rows = {sr for sr, _ in a_info}
    for (sr,_),dv in zip(a_info,dvals):
        if len(uniq)==1: color=YELLOW
        elif len(uniq)==2: color=GREEN if dv==uniq[-1] else YELLOW
        else: color=GREEN if dv==uniq[-1] else (BLUE if dv==uniq[0] else YELLOW)
        ws.cell(sr,6).fill=PatternFill('solid', fgColor=color)

    # Final safety pass: if row type is not A, remove any fill copied from template.
    for rr in range(2, end_data + 1):
        typ = str(ws.cell(rr,5).value or '').upper().strip()
        if not typ.startswith('A'):
            ws.cell(rr,6).fill = copy(no_fill)
            ws.cell(rr,7).fill = copy(no_fill)

def _compute_adjusted_fgl(tables, border_indices, inputs, ngl_rows=None):
    """
    v54 balanced FGL engine.

    Goal:
    - keep the original Excel cut/fill formula chain intact,
    - enforce entered fill-limit on the actual Sheet-3 FGL line,
    - enforce the entered slope limit,
    - avoid the global over-correction that was increasing cut/fill.

    Method:
    The algorithm works only on Step-2 Start/End FGL values J/K.
    For any pier point where the calculated FGL line exceeds the permitted
    value (NGL - fill_limit), it lowers the controlling endpoint locally.
    For slope violation it lowers the higher endpoint only; it does NOT raise
    the lower endpoint, because raising FGL can recreate fill-limit violations.
    """
    import math

    n = len(tables)
    if n == 0:
        return [], [], []

    eps = 1e-8
    borders = set(border_indices or [])
    fill_limit = float(inputs.get('fill_limit', -0.5))
    # Stay slightly inside the user limit. Example: -0.5 => target -0.49.
    target = fill_limit + 0.01 if fill_limit < 0 else fill_limit
    slope_eff = max(0.0001, float(inputs.get('slope_limit', 3.0)) - 0.01)
    tan_eff = math.tan(math.radians(slope_eff))

    start = [i == 0 or (i - 1) in borders for i in range(n)]

    # Initial Step-2 diagonal logic: first table row uses NGL; non-start rows
    # inherit previous K through diagonal continuity.
    J = [float(t.get('Start NGL', 0) or 0) for t in tables]
    K = [float(t.get('End NGL', 0) or 0) for t in tables]
    for i in range(1, n):
        if not start[i]:
            J[i] = K[i - 1]

    def dist(i):
        return abs(float(tables[i].get('Distance', 0) or 0))

    def allowed(i):
        d = dist(i)
        return tan_eff * d if d > 0 else 0.0

    # Segment rows and interpolation weights from A to C/D for actual Sheet-3
    # chain validation.
    segs = [[] for _ in range(n)]
    if ngl_rows:
        for ti, t in enumerate(tables):
            si = int(t.get('start_index', 0) or 0)
            ei = int(t.get('end_index', si) or si)
            if si < 0:
                si = 0
            if ei >= len(ngl_rows):
                ei = len(ngl_rows) - 1
            e0 = float(t.get('Easting First Pile', 0) or 0)
            e1 = float(t.get('Easting Last Pile', e0) or e0)
            denom = e1 - e0
            span = max(1, ei - si)
            for ri in range(si, ei + 1):
                row = ngl_rows[ri]
                e = float(row.get('Easting', 0) or 0)
                if abs(denom) > eps:
                    w = (e - e0) / denom
                else:
                    w = (ri - si) / span
                w = max(0.0, min(1.0, w))
                segs[ti].append((row, w))

    def apply_diagonal():
        changed = False
        for i in range(1, n):
            if not start[i] and abs(J[i] - K[i - 1]) > eps:
                J[i] = K[i - 1]
                changed = True
        return changed

    def apply_fill_limit_to_all_piers():
        """Lower only the necessary endpoint to satisfy H-D >= fill_limit."""
        changed = False
        for i in range(n):
            if not segs[i]:
                # Endpoint fallback if no detailed rows available.
                caps = [
                    (0.0, float(tables[i].get('Start NGL', 0) or 0) - target),
                    (1.0, float(tables[i].get('End NGL', 0) or 0) - target),
                ]
            else:
                caps = [(w, float(row.get('NGL', 0) or 0) - target) for row, w in segs[i]]

            for w, cap_d in caps:
                d_now = (1.0 - w) * J[i] + w * K[i]
                if d_now > cap_d + eps:
                    need = d_now - cap_d
                    # Lower the endpoint with stronger influence. This is the
                    # minimum local change and preserves cut/fill better than
                    # shifting an entire chain globally.
                    if w >= 0.5 and w > eps:
                        K[i] -= need / w
                    elif (1.0 - w) > eps:
                        J[i] -= need / (1.0 - w)
                        if i > 0 and not start[i]:
                            K[i - 1] = J[i]
                    else:
                        K[i] -= need
                    changed = True
        return changed

    def apply_slope_limit_fill_safe():
        """Enforce slope without raising FGL and re-breaking fill limit.

        If K is too high relative to J, lower K.
        If J is too high relative to K, lower J and propagate to previous K
        when diagonal continuity requires it.
        """
        changed = False
        for i in range(n):
            a = allowed(i)
            if a <= 0:
                continue
            if K[i] - J[i] > a + eps:
                K[i] = J[i] + a
                changed = True
            elif J[i] - K[i] > a + eps:
                J[i] = K[i] + a
                if i > 0 and not start[i]:
                    K[i - 1] = J[i]
                changed = True
        return changed

    # Iterative stabilisation. Order is important:
    # 1 diagonal, 2 fill limit, 3 slope limit, and repeat.
    # This prevents slope correction from undoing fill-limit correction.
    for _ in range(500):
        changed = False
        if apply_diagonal():
            changed = True
        if apply_fill_limit_to_all_piers():
            changed = True
        if apply_slope_limit_fill_safe():
            changed = True
        if not changed:
            break

    # Final safety passes.
    for _ in range(50):
        changed = False
        if apply_diagonal():
            changed = True
        if apply_fill_limit_to_all_piers():
            changed = True
        if apply_slope_limit_fill_safe():
            changed = True
        if not changed:
            break

    return J, K, start

def write_step2(ws, tables, border_indices, inputs, ngl=None, flat_piers=None):
    sr=3; max_col=23
    for mr in list(ws.merged_cells.ranges):
        if mr.min_col==1 and mr.min_row>=sr:
            ws.unmerge_cells(str(mr))

    # Performance: only clear rows near the actual generated table count.
    clear_values(ws,sr,sr+len(tables)+5,1,max_col)
    clear_trailing_data(ws, sr+len(tables), max_col)
    border=set(border_indices)
    flat_piers = set(flat_piers or [])
    Jvals,Kvals,block_start_flags=_compute_adjusted_fgl(tables,border_indices,inputs,ngl)

    # v59 Flat Land: if start/end pier has green PDF background,
    # force Step-2 FGL to the corresponding NGL so Step-3 naturally
    # gives Calculated FGL = Existing NGL/FGL and cut/fill = 0.
    if flat_piers:
        for _i, _t in enumerate(tables):
            try:
                if int(float(_t.get('First Pile'))) in flat_piers:
                    Jvals[_i] = float(_t.get('Start NGL') or Jvals[_i])
                if int(float(_t.get('Last Pile'))) in flat_piers:
                    Kvals[_i] = float(_t.get('End NGL') or Kvals[_i])
            except Exception:
                pass

    block=1
    orig_max_row = ws.max_row
    for idx,t in enumerate(tables):
        r=sr+idx
        if r>orig_max_row: copy_style(ws,3,r,max_col)
        bottom_border(ws,r,max_col,False)
        start_block=block_start_flags[idx]
        setv(ws,r,1,block if start_block else None)
        if start_block: block+=1

        setv(ws,r,2,t['First Pile']); setv(ws,r,3,t['Last Pile'])
        setv(ws,r,4,f'=VLOOKUP(C{r},\'NGL-step-1\'!$A:$G,2,FALSE)')
        setv(ws,r,5,f'=VLOOKUP(B{r},\'NGL-step-1\'!$A:$G,2,FALSE)')
        setv(ws,r,6,f'=VLOOKUP(C{r},\'NGL-step-1\'!$A:$G,3,FALSE)')
        setv(ws,r,7,f'=VLOOKUP(B{r},\'NGL-step-1\'!$A:$G,3,FALSE)')
        setv(ws,r,8,f'=VLOOKUP(B{r},\'NGL-step-1\'!$A:$G,4,FALSE)')
        setv(ws,r,9,f'=VLOOKUP(C{r},\'NGL-step-1\'!$A:$G,4,FALSE)')

        # Adjusted FGLs. Stored as constant formulas so Excel cells contain formulas,
        # while the Python app performs the iterative fill+slope+diagonal enforcement.
        setv(ws,r,10,f'={Jvals[idx]:.6f}')
        setv(ws,r,11,f'={Kvals[idx]:.6f}')

        setv(ws,r,12, inputs['min_leg_height'])
        setv(ws,r,13, f'=VLOOKUP(B{r},\'NGL-step-1\'!$A:$G,6,FALSE)')
        setv(ws,r,14, f'=VLOOKUP(B{r},\'NGL-step-1\'!$A:$G,7,FALSE)')
        setv(ws,r,15, inputs['cantilever_length'])
        setv(ws,r,16, f'=J{r}+L{r}')
        setv(ws,r,17, f'=K{r}+L{r}')
        setv(ws,r,18, f'=Q{r}-P{r}')
        setv(ws,r,19, f'=IFERROR(R{r}/M{r},0)')
        setv(ws,r,20, f'=ABS(DEGREES(ATAN(S{r})))')
        setv(ws,r,21, f'=IF(P{r}<Q{r},P{r}-(O{r}*SIN(T{r}*PI()/180)),P{r}+(O{r}*SIN(T{r}*PI()/180)))')
        setv(ws,r,22, f'=IF(P{r}<Q{r},Q{r}+(O{r}*SIN(T{r}*PI()/180)),Q{r}-(O{r}*SIN(T{r}*PI()/180)))')

        if idx in border or idx==len(tables)-1:
            setv(ws,r,23,None)
            bottom_border(ws,r,max_col,True)
        else:
            setv(ws,r,23,f'=V{r}-U{r+1}')

    for r in range(sr+len(tables), min(ws.max_row, sr+len(tables)+100)+1):
        clear_values(ws,r,r,1,max_col)
        bottom_border(ws,r,max_col,False)

    # FINAL BORDER NORMALIZATION requested by user:
    # remove all horizontal borders, then apply thick line only above
    # rows where Row No is filled, except Row No. 1, and one final bottom line.
    body_last = sr + len(tables) - 1
    if len(tables) > 0:
        for rr in range(sr, body_last + 1):
            set_row_horizontal_border(ws, rr, max_col, thick_bottom=False)

        for idx in range(1, len(tables)):
            row_no = ws.cell(sr + idx, 1).value
            if row_no not in (None, '', 1, '1'):
                set_row_horizontal_border(ws, sr + idx - 1, max_col, thick_bottom=True)

        set_row_horizontal_border(ws, body_last, max_col, thick_bottom=True)


def write_step3(ws, ngl, inputs, flat_piers=None):
    sr=3; max_col=14; last=sr+len(ngl)-1
    for mr in list(ws.merged_cells.ranges):
        if mr.min_row<=1<=mr.max_row and mr.max_col>=10:
            ws.unmerge_cells(str(mr))

    setv(ws,1,10,abs(inputs['leg_tolerance']))
    setv(ws,1,11,-abs(inputs['leg_tolerance']))
    setv(ws,1,12,inputs['pitch_distance'])
    # Sum only actual generated rows. App still supports up to MAX_PIERS when input has that many rows.
    sum_last = max(sr, last)
    setv(ws,1,13,f'=SUM(M{sr}:M{sum_last})')
    setv(ws,1,14,f'=SUM(N{sr}:N{sum_last})')

    # Clear actual data range and remove leftover template rows so no extra piers appear.
    clear_values(ws,sr,last+5,1,max_col)
    clear_trailing_data(ws, last+1, max_col)
    fill_limit=float(inputs.get('fill_limit', -0.5))
    flat_piers = set(flat_piers or [])

    orig_max_row = ws.max_row
    for off,row in enumerate(ngl):
        r=sr+off
        if r>orig_max_row: copy_style(ws,3,r,max_col)
        setv(ws,r,1,row['Pier No'])
        setv(ws,r,2,f'=VLOOKUP(A{r},\'NGL-step-1\'!$A:$G,3,FALSE)')
        setv(ws,r,3,f'=VLOOKUP(A{r},\'NGL-step-1\'!$A:$G,2,FALSE)')
        setv(ws,r,5,f'=VLOOKUP(A{r},\'NGL-step-1\'!$A:$G,5,FALSE)')
        setv(ws,r,8,f'=VLOOKUP(A{r},\'NGL-step-1\'!$A:$G,4,FALSE)')

        # Base calculated FGL from Step-2; intermediate piles use previous FGL + avg elevation*easting difference.
        if r==sr:
            base_d=f'IFERROR(VLOOKUP(A{r},\'AREA GRADING_Step-2\'!$B:$K,9,FALSE),H{r})'
            setv(ws,r,6,f'=IFERROR(-VLOOKUP(A{r},\'AREA GRADING_Step-2\'!$B:$W,18,FALSE),0)')
        else:
            base_d=f'IFERROR(VLOOKUP(A{r},\'AREA GRADING_Step-2\'!$B:$K,9,FALSE),D{r-1}+F{r}*G{r})'
            setv(ws,r,6,f'=IFERROR(-VLOOKUP(A{r},\'AREA GRADING_Step-2\'!$B:$W,18,FALSE),F{r-1})')

        # Original unclamped calculated FGL formula.
        # Post-process flat-land only: eligible green-region piers are forced to
        # Existing NGL/FGL so difference, cut and fill become zero.
        try:
            _pier_int = int(float(row.get('Pier No')))
        except Exception:
            _pier_int = None
        if _pier_int in flat_piers:
            setv(ws,r,4,f'=H{r}')
        else:
            setv(ws,r,4,f'={base_d}')

        typ=str(row.get('Type of Piers','')).upper()
        setv(ws,r,7,None if typ.startswith('A') else f'=C{r-1}-C{r}')
        setv(ws,r,9,f'=H{r}-D{r}')
        setv(ws,r,10,f'=IF(I{r}>($H$1+$J$1),(I{r}-$H$1-$J$1),0)')
        setv(ws,r,11,f'=IF(I{r}<($H$1+$K$1),(I{r}-$H$1-$K$1),0)')
        setv(ws,r,12,f'=$L$1')
        setv(ws,r,13,f'=IF(J{r}>0,$L$1*-$G{r}*J{r},0)')
        setv(ws,r,14,f'=IF(K{r}<0,$L$1*-$G{r}*K{r},0)')

def write_final(ws, ngl):
    headers=['Pier Number','Type','Easting','Northing','Calculated FGL']
    for c,h in enumerate(headers,1): setv(ws,1,c,h)
    # Performance: avoid clearing the whole 100000-row template; overwrite actual rows only.
    clear_values(ws,2,len(ngl)+5,1,5)
    clear_trailing_data(ws, len(ngl)+2, 5)
    orig_max_row = ws.max_row
    for i,_ in enumerate(ngl,start=2):
        if i>orig_max_row: copy_style(ws,2,i,5)
        rr=i+1
        setv(ws,i,1,f'=\'TOP OF PIER_Step-3\'!A{rr}')
        setv(ws,i,2,f'=SUBSTITUTE(\'TOP OF PIER_Step-3\'!E{rr}," PIER","")')
        setv(ws,i,3,f'=\'TOP OF PIER_Step-3\'!C{rr}')
        setv(ws,i,4,f'=\'TOP OF PIER_Step-3\'!B{rr}')
        setv(ws,i,5,f'=\'TOP OF PIER_Step-3\'!D{rr}')

def update_step3_controls_only(ws, ngl, inputs):
    sr=3; last=sr+len(ngl)-1
    for mr in list(ws.merged_cells.ranges):
        if mr.min_row<=1<=mr.max_row and mr.max_col>=10:
            ws.unmerge_cells(str(mr))
    setv(ws,1,10,abs(inputs['leg_tolerance']))
    setv(ws,1,11,-abs(inputs['leg_tolerance']))
    setv(ws,1,12,inputs['pitch_distance'])
    # Sum only actual generated rows. App still supports up to MAX_PIERS when input has that many rows.
    sum_last = max(sr, last)
    setv(ws,1,13,f'=SUM(M{sr}:M{sum_last})')
    setv(ws,1,14,f'=SUM(N{sr}:N{sum_last})')
    # Preserve existing formulas and formatting from the reference workbook.

def update_final_headers_only(ws):
    headers=['Pier Number','Type','Easting','Northing','Calculated FGL']
    for c,h in enumerate(headers,1): setv(ws,1,c,h)



def _freeze_step3_d_where_limits_fail(ws, ngl, tables, borders, inputs):
    """Freeze only Step-3 D values that would violate fill limit.

    The workbook keeps Formula-4 style D formulas for normal rows.  For rows
    where the calculated Difference in Elevation would be lower than the user
    entered fill limit (example: -0.5), this writes a numeric Calculated FGL
    so the resulting I = H-D is kept just inside the limit.
    """
    try:
        J, K, starts = _compute_adjusted_fgl(tables, borders, inputs, ngl)
        start_map = {str(t['First Pile']): float(J[i]) for i, t in enumerate(tables)}
        avg_map = {
            str(t['First Pile']): -((float(K[i]) - float(J[i])) / (float(t.get('Distance') or 1.0)))
            for i, t in enumerate(tables)
        }
        fill_limit = float(inputs.get('fill_limit', -0.5))
        target_low = fill_limit + 0.01 if fill_limit < 0 else fill_limit
        prev_d = None
        prev_e = None
        prev_avg = 0.0
        for off, row in enumerate(ngl):
            r = 3 + off
            pier = str(row.get('Pier No'))
            e = float(row.get('Easting') or 0.0)
            h = float(row.get('NGL') or 0.0)
            if pier in start_map:
                d = start_map[pier]
                prev_avg = avg_map.get(pier, prev_avg)
            elif prev_d is not None and prev_e is not None:
                d = prev_d + prev_avg * (prev_e - e)
            else:
                d = h
            diff = h - d
            if diff < target_low:
                d = h - target_low
                cell = ws.cell(r, 4)
                if not is_merged(cell):
                    cell.value = round(d, 6)
                    cell.number_format = '0.000'
            prev_d = d
            prev_e = e
    except Exception:
        # Never break workbook generation because of the safety clamp.
        return

def _estimate_totals(ngl, tables, borders, inputs, clamp_diff=False, flat_piers=None):
    """Closer preview of Step-3 M1/N1 totals.

    Excel is still the source of truth because formulas recalculate when opened,
    but this mirrors the Step-3 formulas row-by-row: D, F, G, I, J/K adjustment,
    then M/N quantity.
    """
    try:
        J, K, starts = _compute_adjusted_fgl(tables, borders, inputs, ngl)
        # Step-3 VLOOKUP only searches Step-2 column B (First Pile), so only A rows
        # receive direct Step-2 J/K values. Intermediate/end piers are interpolated.
        start_map = {str(t['First Pile']): float(J[i]) for i, t in enumerate(tables)}
        avg_map = {str(t['First Pile']): -((float(K[i]) - float(J[i])) / (float(t.get('Distance') or 1.0))) for i, t in enumerate(tables)}

        pitch = float(inputs.get('pitch_distance', 7.0))
        leg_tol = abs(float(inputs.get('leg_tolerance', 0.15)))
        fill_tol = -leg_tol
        fill_limit = float(inputs.get('fill_limit', -0.5))

        prev_d = None
        prev_e = None
        prev_avg = 0.0
        total_cut = 0.0
        total_fill = 0.0
        flat_piers = set(flat_piers or [])

        for row in ngl:
            pier = str(row.get('Pier No'))
            e = float(row.get('Easting') or 0.0)
            h = float(row.get('NGL') or 0.0)

            if pier in start_map:
                d = start_map[pier]
                prev_avg = avg_map.get(pier, prev_avg)
            elif prev_d is not None and prev_e is not None:
                g = prev_e - e
                d = prev_d + prev_avg * g
            else:
                d = h

            try:
                _pint = int(float(pier))
            except Exception:
                _pint = None
            if _pint in flat_piers:
                d = h

            # Initial output uses original Step-3 D logic only; no MIN clamp here.
            diff = h - d

            # Optional clamp/reduce cut-fill: mirrors the VBA macro logic by
            # limiting Difference in Elevation to approximately [-0.99, +0.99].
            # If diff is too negative, D is too high; if too positive, D is too low.
            if clamp_diff:
                if diff < -1.0:
                    d = h + 0.99
                elif diff > 1.0:
                    d = h - 0.99
                diff = h - d

            # Formula in Step-3: G is blank on A rows; quantity becomes zero there.
            typ = str(row.get('Type of Piers', '')).upper().strip()
            gval = 0.0 if typ.startswith('A') or prev_e is None else (prev_e - e)

            cut_adj = diff - leg_tol if diff > leg_tol else 0.0
            fill_adj = diff - fill_tol if diff < fill_tol else 0.0
            # Match the reference workbook formulas exactly:
            # M = IF(J>0, $L$1*-$G*J, 0)
            # N = IF(K<0, $L$1*-$G*K, 0)
            if cut_adj > 0:
                total_cut += pitch * (-gval) * cut_adj
            if fill_adj < 0:
                total_fill += pitch * (-gval) * fill_adj

            prev_d = d
            prev_e = e

        return round(total_cut, 3), round(total_fill, 3)
    except Exception:
        return 0.0, 0.0


def _try_recalculate_with_libreoffice(path: Path) -> bool:
    """Recalculate formulas if LibreOffice is available. Safe fallback if not installed."""
    exe = shutil.which('libreoffice') or shutil.which('soffice')
    if not exe:
        return False
    try:
        subprocess.run(
            [exe, '--headless', '--convert-to', 'xlsx', '--outdir', str(path.parent), str(path)],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=90,
            check=False,
        )
        return True
    except Exception:
        return False


def _safe_float_cell(v, default=0.0):
    try:
        return float(v)
    except Exception:
        return default



def _meta_path_for_workbook(path: Path) -> Path:
    path = Path(path)
    return path.with_suffix('.meta.json')


def _write_sidecar_meta(output_path: Path, meta: dict):
    mp = _meta_path_for_workbook(output_path)
    with open(mp, 'w', encoding='utf-8') as f:
        json.dump(meta, f, separators=(',', ':'))


def _read_sidecar_or_hidden_meta(path: Path, wb=None) -> dict:
    mp = _meta_path_for_workbook(path)
    if mp.exists():
        with open(mp, 'r', encoding='utf-8') as f:
            return json.load(f)
    close_wb = False
    if wb is None:
        wb = load_workbook(path, data_only=False)
        close_wb = True
    try:
        if '_AG_META' not in wb.sheetnames:
            return {}
        meta_ws = wb['_AG_META']
        meta_text = ''.join(str(meta_ws.cell(r, 1).value or '') for r in range(1, meta_ws.max_row + 1))
        return json.loads(meta_text or '{}')
    finally:
        if close_wb:
            wb.close()


def get_graph_preview_data(path: Path, max_groups: int = 3):
    """Return chart data for preview page.

    Uses hidden metadata from the generated workbook. The chart compares
    pier-wise Existing FGL/NGL against Calculated FGL for the first few
    PDF/Step-2 row groups. Row groups are determined from the same border
    list used to mark Step-2 thick borders.
    """
    path = Path(path)
    if not path.exists():
        return []

    wb_formula = load_workbook(path, data_only=False, read_only=False)
    meta = _read_sidecar_or_hidden_meta(path, wb_formula)
    if not meta:
        return []
    ngl = meta.get('ngl', [])
    tables = meta.get('tables', [])
    borders = sorted(set(int(x) for x in meta.get('borders', []) if str(x).strip() != ''))
    inputs = meta.get('inputs', {})
    if not ngl or not tables:
        return []

    # Determine the last table index included in first max_groups marked rows.
    selected_borders = borders[:max_groups]
    if not selected_borders:
        selected_end_idx = min(len(tables) - 1, max_groups - 1)
    else:
        selected_end_idx = min(max(selected_borders), len(tables) - 1)

    first_pier = int(float(tables[0].get('First Pile')))
    last_pier = int(float(tables[selected_end_idx].get('Last Pile')))
    lo, hi = min(first_pier, last_pier), max(first_pier, last_pier)

    # Calculate the same D-column FGL chain used by the workbook formulas.
    J, K, starts = _compute_adjusted_fgl(tables, borders, inputs, ngl)
    start_map = {str(t['First Pile']): float(J[i]) for i, t in enumerate(tables)}
    avg_map = {
        str(t['First Pile']): -((float(K[i]) - float(J[i])) / (float(t.get('Distance') or 1.0)))
        for i, t in enumerate(tables)
    }

    # If clamp wrote numeric constants in D, use those numeric values for those rows.
    d_overrides = {}
    if 'TOP OF PIER_Step-3' in wb_formula.sheetnames:
        ws3 = wb_formula['TOP OF PIER_Step-3']
        for off, row in enumerate(ngl):
            r = 3 + off
            v = ws3.cell(r, 4).value
            if isinstance(v, (int, float)):
                d_overrides[str(row.get('Pier No'))] = float(v)

    data = []
    prev_d = None
    prev_e = None
    prev_avg = 0.0
    for row in ngl:
        pier = str(row.get('Pier No'))
        try:
            pier_num = int(float(pier))
        except Exception:
            continue
        e = float(row.get('Easting') or 0.0)
        existing = float(row.get('NGL') or 0.0)

        if pier in d_overrides:
            calc = d_overrides[pier]
            # Keep avg unchanged for continuation unless this row is a start pile.
            if pier in avg_map:
                prev_avg = avg_map.get(pier, prev_avg)
        elif pier in start_map:
            calc = start_map[pier]
            prev_avg = avg_map.get(pier, prev_avg)
        elif prev_d is not None and prev_e is not None:
            calc = prev_d + prev_avg * (prev_e - e)
        else:
            calc = existing

        if lo <= pier_num <= hi:
            data.append({
                'pier': pier,
                'existing': round(existing, 3),
                'calculated': round(float(calc), 3),
            })

        prev_d = float(calc)
        prev_e = e

    return data



def write_table_fgl_graphs(wb, ngl, tables, max_tables: int = 7):
    """Create an Excel sheet with FGL comparison graphs for first tables.

    One table means one A-to-C/D pier segment. For the first `max_tables`
    tables, this creates a data block and an in-sheet line chart comparing:
    - Existing FGL / NGL from TOP OF PIER_Step-3 column H
    - Calculated FGL from TOP OF PIER_Step-3 column D

    The cells use formulas linking back to Sheet 3, so when Excel recalculates
    the workbook the graph reflects the final formula-driven FGL values.
    """
    sheet_name = 'FGL Graphs'
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name)
    ws.sheet_view.showGridLines = False

    ws['A1'] = 'Existing FGL vs Calculated FGL - First 7 Tables'
    ws['A1'].font = Font(size=16, bold=True, color='7F3F00')
    ws['A2'] = 'Each chart represents one table, from Pier A to Pier C/D. Values are linked to TOP OF PIER_Step-3.'
    ws['A2'].font = Font(italic=True, color='666666')

    headers = ['Pier No.', 'Existing FGL / NGL', 'Calculated FGL']
    row_cursor = 4
    usable_tables = tables[:max_tables]

    for t_index, t in enumerate(usable_tables, start=1):
        si = int(t.get('start_index', 0) or 0)
        ei = int(t.get('end_index', si) or si)
        if si < 0:
            si = 0
        if ei >= len(ngl):
            ei = len(ngl) - 1
        if ei < si:
            si, ei = ei, si

        title_row = row_cursor
        data_header_row = row_cursor + 1
        data_start = row_cursor + 2
        count = ei - si + 1
        data_end = data_start + count - 1

        first_pier = t.get('First Pile', ngl[si].get('Pier No', ''))
        last_pier = t.get('Last Pile', ngl[ei].get('Pier No', ''))
        ws.cell(title_row, 1).value = f'Table {t_index}: Pier {first_pier} to {last_pier}'
        ws.cell(title_row, 1).font = Font(bold=True, size=12, color='5A2D0C')

        for c, h in enumerate(headers, start=1):
            cell = ws.cell(data_header_row, c)
            cell.value = h
            cell.font = Font(bold=True, color='FFFFFF')
            cell.fill = PatternFill('solid', fgColor='9C6500')
            cell.alignment = Alignment(horizontal='center')

        for rr, ngl_idx in enumerate(range(si, ei + 1), start=data_start):
            s3_row = ngl_idx + 3
            ws.cell(rr, 1).value = f"='TOP OF PIER_Step-3'!A{s3_row}"
            ws.cell(rr, 2).value = f"='TOP OF PIER_Step-3'!H{s3_row}"
            ws.cell(rr, 3).value = f"='TOP OF PIER_Step-3'!D{s3_row}"
            ws.cell(rr, 2).number_format = '0.000'
            ws.cell(rr, 3).number_format = '0.000'

        chart = LineChart()
        chart.title = f'Table {t_index}: Existing vs Calculated FGL'
        chart.y_axis.title = 'FGL Level (m)'
        chart.x_axis.title = 'Pier Number'
        chart.height = 8
        chart.width = 18
        chart.style = 13

        data_ref = Reference(ws, min_col=2, max_col=3, min_row=data_header_row, max_row=data_end)
        cats_ref = Reference(ws, min_col=1, min_row=data_start, max_row=data_end)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)

        # Bright chart styling for better visibility in Excel.
        # Series order: 0 = Existing FGL/NGL, 1 = Calculated FGL.
        if len(chart.series) >= 1:
            chart.series[0].graphicalProperties.line.solidFill = 'FF8800'  # Bright orange
            chart.series[0].graphicalProperties.line.width = 28575
            chart.series[0].marker.symbol = 'circle'
            chart.series[0].marker.size = 7
        if len(chart.series) >= 2:
            chart.series[1].graphicalProperties.line.solidFill = '00CC44'  # Bright green
            chart.series[1].graphicalProperties.line.width = 28575
            chart.series[1].marker.symbol = 'triangle'
            chart.series[1].marker.size = 7

        ws.add_chart(chart, f'E{title_row}')

        row_cursor = data_end + 4

    ws.column_dimensions['A'].width = 14
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 20
    ws.column_dimensions['E'].width = 18


def clamp_cut_fill_workbook(path: Path, output_path: Path | None = None):
    """Create clamped workbook following v24 output style.

    VBA-equivalent clamp rule requested:
    - Step-3 D column (Calculated FGL) is changed ONLY for rows where
      Difference in Elevation is outside approximately [-1, +1].
    - Changed D cells are written as numeric constants.
    - Unchanged D cells keep their existing formulas.
    - M1 and N1 SUM formulas are preserved.
    - Cut/fill preview direction follows v24.
    """
    path = Path(path)
    output_path = Path(output_path) if output_path else path
    shutil.copyfile(path, output_path)

    wb = load_workbook(output_path, data_only=False)
    if 'TOP OF PIER_Step-3' not in wb.sheetnames:
        raise ValueError('TOP OF PIER_Step-3 sheet not found.')

    ws = wb['TOP OF PIER_Step-3']

    # Always preserve/restore total formulas. Do not replace M1/N1 by values.
    # Preserve total formulas but restrict them to actual metadata row count for speed.
    last_formula_row = max(3, ws.max_row)

    total_cut = 0.0
    total_fill = 0.0

    # Pull metadata from fast sidecar JSON first; fallback to hidden sheet for old files.
    meta = _read_sidecar_or_hidden_meta(path, wb)
    if not meta:
        raise ValueError('Metadata missing. Regenerate the first output, then clamp it.')
    ngl = meta.get('ngl', [])
    tables = meta.get('tables', [])
    borders = meta.get('borders', [])
    inputs = meta.get('inputs', {})

    actual_last = 3 + max(0, len(ngl) - 1)
    ws.cell(1, 13).value = f'=SUM(M3:M{actual_last})'
    ws.cell(1, 14).value = f'=SUM(N3:N{actual_last})'

    # Rebuild the same Step-3 calculated FGL sequence used by v24.
    J, K, starts = _compute_adjusted_fgl(tables, borders, inputs, ngl)
    start_map = {str(t['First Pile']): float(J[i]) for i, t in enumerate(tables)}
    avg_map = {
        str(t['First Pile']): -((float(K[i]) - float(J[i])) / (float(t.get('Distance') or 1.0)))
        for i, t in enumerate(tables)
    }

    pitch = float(inputs.get('pitch_distance', 7.0))
    leg_tol = abs(float(inputs.get('leg_tolerance', 0.15)))
    fill_tol = -leg_tol
    fill_limit = float(inputs.get('fill_limit', -0.5))

    prev_d = None
    prev_e = None
    prev_avg = 0.0

    # Clamp negative difference to the user's entered fill limit, not hard-coded -1.
    # Example: fill_limit=-0.5 => target_low=-0.49. Positive side keeps VBA-style +0.99.
    target_low = fill_limit + 0.01 if fill_limit < 0 else fill_limit
    target_high = 0.99

    for off, row in enumerate(ngl):
        r = 3 + off
        pier = str(row.get('Pier No'))
        e = float(row.get('Easting') or 0.0)
        h = float(row.get('NGL') or 0.0)

        if pier in start_map:
            base_d = start_map[pier]
            prev_avg = avg_map.get(pier, prev_avg)
        elif prev_d is not None and prev_e is not None:
            g = prev_e - e
            base_d = prev_d + prev_avg * g
        else:
            base_d = h

        # For clamped output, mimic the VBA macro: use the current calculated FGL
        # chain as the base and then freeze only rows whose Difference in
        # Elevation is outside [-1, +1]. Do NOT re-apply the Step-3 MIN()
        # fill-limit formula here; otherwise D remains formula-driven and
        # several macro-clamped numeric rows are missed.
        d = base_d
        diff = h - d

        changed = False
        if diff < target_low:
            # Need Difference in Elevation to become -0.99 => D = H + 0.99
            d = h - target_low
            changed = True
        elif diff > target_high:
            # Need Difference in Elevation to become +0.99 => D = H - 0.99
            d = h - target_high
            changed = True

        if changed:
            cell = ws.cell(r, 4)
            cell.value = round(d, 6)  # numeric altered FGL value, not formula
            cell.number_format = '0.000'
        # If not changed, leave the original D formula exactly as generated.

        diff = h - d
        typ = str(row.get('Type of Piers', '')).upper().strip()
        gval = 0.0 if typ.startswith('A') or prev_e is None else (prev_e - e)

        cut_adj = diff - leg_tol if diff > leg_tol else 0.0
        fill_adj = diff - fill_tol if diff < fill_tol else 0.0
        if cut_adj > 0:
            total_cut += pitch * (-gval) * cut_adj
        if fill_adj < 0:
            total_fill += pitch * (-gval) * fill_adj

        # Very important: the next row's formula should depend on the newly
        # clamped numeric D where changed, exactly like the VBA macro behavior.
        prev_d = d
        prev_e = e

    total_cut = round(total_cut, 3)
    total_fill = round(total_fill, 3)

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = 'auto'
    wb.save(output_path)
    return output_path, total_cut, total_fill





def _write_flat_land_report_sheet(wb, flat_piers, pdf_path=None):
    """Create/update a small report sheet so user can verify flat-land detection."""
    shname = 'Flat Land Report'
    if shname in wb.sheetnames:
        del wb[shname]
    ws = wb.create_sheet(shname)
    ws['A1'] = 'Flat Land Detection Report'
    ws['A3'] = 'Detected eligible green-region piers'
    ws['B3'] = len(flat_piers or [])
    ws['A4'] = 'Rule'
    ws['B4'] = 'Any pier detected with a green PDF background is flattened by replacing Step-3 D with VLOOKUP to NGL-step-1 existing elevation.'
    ws['A5'] = 'PDF Used'
    ws['B5'] = str(pdf_path or '')
    ws['A7'] = 'Pier No'
    ws['B7'] = 'Action'
    for idx, p in enumerate(sorted(flat_piers or []), start=8):
        ws.cell(idx, 1).value = p
        ws.cell(idx, 2).value = 'Calculated FGL set equal to Existing NGL/FGL'
    try:
        ws.column_dimensions['A'].width = 24
        ws.column_dimensions['B'].width = 70
    except Exception:
        pass



def parse_pier_ranges(text: str) -> set[int]:
    """Parse manual pier ranges like '45863-45880,45910,45925-45940'."""
    result: set[int] = set()
    if not text:
        return result
    cleaned = str(text).replace('\n', ',').replace(';', ',')
    for part in cleaned.split(','):
        token = part.strip()
        if not token:
            continue
        if '-' in token:
            a, b = token.split('-', 1)
            try:
                start = int(float(a.strip()))
                end = int(float(b.strip()))
            except Exception:
                continue
            if end < start:
                start, end = end, start
            # Safety guard against accidental huge ranges beyond app limit.
            if end - start <= MAX_PIERS:
                result.update(range(start, end + 1))
        else:
            try:
                result.add(int(float(token)))
            except Exception:
                continue
    return result


def apply_manual_flat_land_workbook(path: Path, output_path: Path | None = None, ranges_text: str = '', progress_callback=None):
    """Apply Flat Land by entering RED / NON-GREEN pier ranges to exclude.

    User enters the smaller red/non-green pier ranges.
    Software applies Flat Land formula to every other pier:
        =VLOOKUP(A[row],'NGL-step-1'!$A:$G,4,FALSE)

    Works on any current workbook, including clamped workbook.
    """
    def progress(p, msg):
        if progress_callback:
            try:
                progress_callback(p, msg)
            except Exception:
                pass

    path = Path(path)
    output_path = Path(output_path) if output_path else path
    exclude_piers = parse_pier_ranges(ranges_text)

    progress(5, 'Copying workbook for manual Flat Land processing...')
    shutil.copyfile(path, output_path)

    progress(12, 'Opening workbook...')
    wb = load_workbook(output_path, data_only=False)
    meta = _read_sidecar_or_hidden_meta(path, wb=None)
    ngl = meta.get('ngl') or []
    tables = meta.get('tables') or []
    borders = meta.get('borders') or []
    inputs = meta.get('inputs') or {}

    if 'TOP OF PIER_Step-3' not in wb.sheetnames:
        raise ValueError('TOP OF PIER_Step-3 sheet not found.')

    ws = wb['TOP OF PIER_Step-3']
    sr = 3
    changed = 0
    flattened_piers = set()

    progress(35, 'Applying Flat Land to all piers except entered red/non-green ranges...')

    if ngl:
        for off, row in enumerate(ngl):
            r = sr + off
            try:
                p = int(float(row.get('Pier No')))
            except Exception:
                continue
            if p not in exclude_piers:
                setv(ws, r, 4, f"=VLOOKUP(A{r},'NGL-step-1'!$A:$G,4,FALSE)")
                changed += 1
                flattened_piers.add(p)
    else:
        for r in range(sr, ws.max_row + 1):
            try:
                p = int(float(ws.cell(r, 1).value))
            except Exception:
                continue
            if p not in exclude_piers:
                setv(ws, r, 4, f"=VLOOKUP(A{r},'NGL-step-1'!$A:$G,4,FALSE)")
                changed += 1
                flattened_piers.add(p)

    if changed == 0:
        raise ValueError('No pier rows were updated. Please check the workbook / ranges entered.')

    if 'Final FGL Sheet for draftmen' in wb.sheetnames:
        update_final_headers_only(wb['Final FGL Sheet for draftmen'])

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = 'auto'

    progress(85, f'Updated {changed} green/flat-land pier rows. Saving workbook...')
    wb.save(output_path)

    meta['manual_flat_land_excluded_red_piers'] = sorted(exclude_piers)
    meta['manual_flat_land_changed'] = changed
    meta['flat_land_applied'] = True
    meta['flat_land_rule'] = 'Entered red/non-green ranges are excluded; all other piers -> Step-3 D = VLOOKUP(Arow,NGL-step-1 column 4)'
    _write_sidecar_meta(output_path, meta)

    progress(95, 'Estimating updated cut/fill totals...')
    total_cut, total_fill = _estimate_totals(ngl, tables, borders, inputs, flat_piers=flattened_piers)
    progress(100, 'Manual Flat Land completed.')
    return output_path, total_cut, total_fill, changed


def apply_flat_land_workbook(path: Path, output_path: Path | None = None, min_run: int = 1, progress_callback=None):
    """Apply flat-land consideration after normal workbook generation with progress."""
    def progress(p, msg):
        if progress_callback:
            try: progress_callback(p, msg)
            except Exception: pass

    path = Path(path)
    output_path = Path(output_path) if output_path else path

    progress(5, "Copying generated workbook for flat-land processing...")
    shutil.copyfile(path, output_path)

    progress(8, "Opening generated workbook...")
    wb = load_workbook(output_path, data_only=False)
    meta = _read_sidecar_or_hidden_meta(path, wb=None)
    ngl = meta.get('ngl') or []
    tables = meta.get('tables') or []
    borders = meta.get('borders') or []
    inputs = meta.get('inputs') or {}

    if not ngl:
        raise ValueError('Metadata missing. Generate the workbook again before applying flat-land consideration.')

    pdf_path = Path(str(meta.get('pdf_path') or ''))
    if not pdf_path.exists():
        raise ValueError('Original contour PDF was not found. Generate the workbook again and apply flat-land before deleting uploads.')

    flat_piers = detect_green_flat_piers(pdf_path, ngl, min_run=1, progress_callback=progress)

    if 'TOP OF PIER_Step-3' not in wb.sheetnames:
        raise ValueError('TOP OF PIER_Step-3 sheet not found.')

    if 'Flat Land Report' in wb.sheetnames:
        del wb['Flat Land Report']

    progress(75, "Applying existing-FGL formula to green-background piers...")
    ws = wb['TOP OF PIER_Step-3']
    sr = 3
    flat_set = set(flat_piers)
    changed = 0

    for off, row in enumerate(ngl):
        r = sr + off
        try:
            p = int(float(row.get('Pier No')))
        except Exception:
            continue
        if p in flat_set:
            setv(ws, r, 4, f"=VLOOKUP(A{r},'NGL-step-1'!$A:$G,4,FALSE)")
            changed += 1

    if 'Final FGL Sheet for draftmen' in wb.sheetnames:
        update_final_headers_only(wb['Final FGL Sheet for draftmen'])

    progress(84, f"Updated {changed} Step-3 Calculated FGL cells.")
    # v66 speed: skip graph refresh during flat-land processing.

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = 'auto'

    progress(90, "Saving flat-land workbook without graph refresh...")
    wb.save(output_path)

    meta['flat_piers'] = list(flat_piers)
    meta['flat_land_applied'] = True
    meta['flat_land_rule'] = "Coordinate green background -> Step-3 D = VLOOKUP(Arow,'NGL-step-1'!$A:$G,4,FALSE)"
    _write_sidecar_meta(output_path, meta)

    progress(98, "Estimating updated cut/fill totals...")
    total_cut, total_fill = _estimate_totals(ngl, tables, borders, inputs, flat_piers=flat_piers)
    progress(100, "Flat-land workbook completed.")
    return output_path, total_cut, total_fill



def generate_workbook(input_path:Path, pdf_path:Path|None, output_path:Path, template_path:Path, inputs:dict, progress_callback=None):
    def progress(p, msg):
        if progress_callback:
            try:
                progress_callback(p, msg)
            except Exception:
                pass

    progress(3, 'Reading NGL input file...')
    ngl=read_ngl_file(input_path)
    if not ngl: raise ValueError('Input file contains no valid NGL rows.')

    if len(ngl) > MAX_PIERS:
        raise ValueError(f'Input has {len(ngl)} piers. Maximum supported limit is {MAX_PIERS}.')

    progress(10, f'Input loaded: {len(ngl)} piers. Building A-to-C/D tables...')
    tables=build_tables(ngl)
    if not tables: raise ValueError('No A-to-C/D table segments found. Check pier TYPE column.')

    progress(18, f'{len(tables)} tables detected. Reading PDF row breaks...')
    borders=detect_pdf_row_breaks(pdf_path,tables)

    progress(28, 'Copying reference workbook template...')
    shutil.copyfile(template_path, output_path)

    progress(34, 'Opening workbook template...')
    wb=load_workbook(output_path)
    wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode='auto'

    progress(42, 'Writing NGL Step-1 sheet...')
    write_sheet1(wb['NGL-step-1'],ngl)

    progress(55, 'Writing AREA GRADING Step-2 sheet and enforcing borders/FGL...')
    write_step2(wb['AREA GRADING_Step-2'],tables,borders,inputs,ngl)

    progress(68, 'Writing TOP OF PIER Step-3 formulas...')
    write_step3(wb['TOP OF PIER_Step-3'],ngl,inputs)

    progress(76, 'Writing Final FGL sheet...')
    write_final(wb['Final FGL Sheet for draftmen'],ngl)

    progress(83, 'Generating FGL comparison graphs for first 7 tables...')
    write_table_fgl_graphs(wb, ngl, tables, max_tables=7)

    # v49 speed rule: do not store huge metadata inside workbook.
    if '_AG_META' in wb.sheetnames:
        del wb['_AG_META']

    progress(91, 'Saving Excel file. This is usually the slowest step for large files...')
    wb.save(output_path)

    progress(96, 'Saving sidecar metadata and estimating cut/fill totals...')
    _write_sidecar_meta(output_path, {'ngl': ngl, 'tables': tables, 'borders': borders, 'inputs': inputs, 'pdf_path': str(pdf_path) if pdf_path else ''})
    total_cut, total_fill = _estimate_totals(ngl, tables, borders, inputs)

    progress(99, 'Finalizing output...')
    return output_path, total_cut, total_fill
