"""Xuất file lỗi và ghi phần đã sửa THẲNG về file gốc (.xlsx), có bản lùi."""
import datetime, hashlib, pathlib, shutil, openpyxl

def _hash(p): return hashlib.sha256(pathlib.Path(p).read_bytes()).hexdigest()

def export(rows, path, origin):
    """rows: DataFrame có cột 'Dòng gốc'. Sheet ẩn nhớ file gốc và các dòng đã xuất."""
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Sửa lỗi"
    ws.append(list(rows.columns))
    for r in rows.astype(str).values.tolist(): ws.append(r)
    for row in ws.iter_rows():
        for c in row:
            if c.data_type == "f": c.data_type = "s"
    m = wb.create_sheet("_he_thong"); m.sheet_state = "hidden"; m.append([_hash(origin)])
    for i in rows["Dòng gốc"]: m.append([int(i)])
    wb.save(path)

def apply(origin, loi):
    """Sửa ô đã đổi; dòng bị xoá trong file lỗi thì xoá ở file gốc. Trả (ô sửa, dòng xoá, bản lùi)."""
    lw = openpyxl.load_workbook(loi)
    meta = [r[0] for r in lw["_he_thong"].iter_rows(values_only=True)]
    if meta[0] != _hash(origin): raise ValueError("File gốc đã thay đổi sau khi tạo file lỗi. Hãy tạo lại file lỗi.")
    listed = set(meta[1:])
    data = list(lw.worksheets[0].iter_rows(values_only=True)); head = list(data[0]); kept = {}
    for r in data[1:]:
        d = dict(zip(head, r))
        if d.get("Dòng gốc") in (None, ""): continue
        n = int(float(d["Dòng gốc"]))
        if n not in listed: raise ValueError(f"Dòng gốc {n} không nằm trong danh sách lỗi.")
        kept[n] = d
    wb = openpyxl.load_workbook(origin); ws = wb.worksheets[0]
    cols = {" ".join(str(c.value).split()): c.column for c in ws[1] if c.value is not None}
    changed = 0
    for n, d in kept.items():
        for name, col in cols.items():
            if name not in d: continue
            cell = ws.cell(n, col)
            new = "" if d[name] is None else str(d[name]).strip()
            old = "" if cell.value is None else str(cell.value).strip()
            if new == old: continue
            if isinstance(cell.value, (int, float)):
                try: new = float(new); new = int(new) if new.is_integer() else new
                except ValueError: pass
            cell.value = None if new == "" else new; changed += 1
    removed = sorted(listed - set(kept), reverse=True)
    for n in removed: ws.delete_rows(n)
    p = pathlib.Path(origin)
    backup = p.with_name(f"{p.stem}_ban_lui_{datetime.datetime.now():%H%M%S}{p.suffix}")
    shutil.copy2(p, backup); wb.save(p)
    return changed, len(removed), backup
