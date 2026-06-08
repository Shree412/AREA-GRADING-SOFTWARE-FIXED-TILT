from __future__ import annotations
from pathlib import Path
import csv
from openpyxl import load_workbook


def _num(v, default=0.0):
    try:
        s=str(v).strip().replace(',','')
        return float(s) if s!='' else default
    except Exception:
        return default


def _int_or_str(v):
    try:
        x=_num(v)
        return int(x) if abs(x-int(x))<1e-9 else x
    except Exception:
        return str(v).strip()


def _norm(s):
    return str(s).strip().lower().replace(' ','').replace('_','').replace('.','')


def _is_valid_pier_type(v):
    t = str(v or '').strip().upper()
    return t.startswith(('A', 'B', 'C', 'D'))


def _row_to_record(row):
    """Convert an input row to a clean pier record.

    Important for 100000-pier templates:
    many Excel files contain formula/template rows far below the real data.
    Those rows can have blanks, zeroes, #N/A cache values, or partial values and
    were being read as extra piers.  We only accept real pier rows having:
    - a numeric pier number,
    - numeric non-zero Easting/Northing/NGL,
    - a valid pier type starting with A/B/C/D.
    """
    if len(row) < 5:
        return None
    pier_raw = str(row[0] or '').strip()
    if pier_raw == '':
        return None
    typ = str(row[4] or '').strip().upper()
    if not _is_valid_pier_type(typ):
        return None
    try:
        pier_num = float(str(row[0]).strip())
    except Exception:
        return None
    easting = _num(row[1], None)
    northing = _num(row[2], None)
    ngl = _num(row[3], None)
    if easting is None or northing is None or ngl is None:
        return None
    # Reject blank/template rows. Coordinates for this project will never be 0,0.
    if abs(easting) < 1e-12 or abs(northing) < 1e-12:
        return None
    return {
        'Pier No': int(pier_num) if abs(pier_num - int(pier_num)) < 1e-9 else pier_num,
        'Easting': easting,
        'Northing': northing,
        'NGL': ngl,
        'Type of Piers': typ
    }


def read_ngl_file(path: Path):
    path=Path(path)
    rows=[]
    if path.suffix.lower() in ('.xlsx','.xlsm'):
        wb=load_workbook(path, data_only=True, read_only=True)
        ws=wb.active
        raw=list(ws.iter_rows(values_only=True))
        if not raw: return []
        first=[_norm(x) for x in raw[0]]
        has_header=any(x in ('pierno','pier','easting','northing','ngl','type','typeofpiers','typeofpier') for x in first)
        if has_header:
            h={_norm(v):i for i,v in enumerate(raw[0])}
            def get(r,*keys):
                for k in keys:
                    if k in h and h[k] < len(r): return r[h[k]]
                return ''
            for r in raw[1:]:
                rec=_row_to_record([get(r,'pierno','pier'),get(r,'easting','east'),get(r,'northing','north'),get(r,'ngl'),get(r,'typeofpiers','typeofpier','type')])
                if rec: rows.append(rec)
        else:
            for r in raw:
                rec=_row_to_record(list(r))
                if rec: rows.append(rec)
    else:
        with open(path,newline='',encoding='utf-8-sig') as f:
            sample=f.readline(); f.seek(0)
            first=next(csv.reader([sample])) if sample else []
            has_header=any(_norm(x) in ('pierno','pier','easting','northing','ngl','type','typeofpiers','typeofpier') for x in first)
            if has_header:
                reader=csv.DictReader(f)
                for r in reader:
                    m={_norm(k):v for k,v in r.items() if k is not None}
                    rec=_row_to_record([m.get('pierno') or m.get('pier'), m.get('easting') or m.get('east'), m.get('northing') or m.get('north'), m.get('ngl'), m.get('typeofpiers') or m.get('typeofpier') or m.get('type')])
                    if rec: rows.append(rec)
            else:
                for r in csv.reader(f):
                    rec=_row_to_record(r)
                    if rec: rows.append(rec)
    # Remove accidental duplicate/trailing template rows by Pier No while preserving the latest valid record.
    clean = []
    seen = set()
    for rec in rows:
        key = str(rec.get('Pier No'))
        if key in seen:
            continue
        seen.add(key)
        clean.append(rec)
    clean.sort(key=lambda r: int(float(r['Pier No'])) if str(r['Pier No']).replace('.','',1).isdigit() else str(r['Pier No']))
    return clean


def is_a(t): return str(t).strip().upper().startswith('A')
def is_end(t): return str(t).strip().upper().startswith(('C','D'))


def build_tables(ngl_rows):
    tables=[]; i=0; n=len(ngl_rows)
    while i<n:
        if is_a(ngl_rows[i].get('Type of Piers','')):
            j=i+1
            while j<n and not is_end(ngl_rows[j].get('Type of Piers','')):
                j+=1
            if j<n:
                s=ngl_rows[i]; e=ngl_rows[j]
                tables.append({
                    'start_index':i,'end_index':j,
                    'First Pile':s['Pier No'],'Last Pile':e['Pier No'],
                    'Easting First Pile':s['Easting'],'Easting Last Pile':e['Easting'],
                    'Northing First Pile':s['Northing'],'Northing Last Pile':e['Northing'],
                    'Start NGL':s['NGL'],'End NGL':e['NGL'],
                    'Distance':e['Easting']-s['Easting'],'No of Piers':j-i+1,
                })
                i=j+1; continue
        i+=1
    # Keep the table order in ascending pier-number sequence.
    # The PDF reading direction can be left-to-right or right-to-left depending on the block,
    # but the pier numbering already captures that traversal order. Border detection uses
    # this serial order plus geometry to decide true row endings/gaps.
    return tables
