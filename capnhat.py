"""Xuất file lỗi và ghi phần đã sửa THẲNG về file gốc (.xlsx), có bản lùi."""
import datetime, hashlib, pathlib, shutil, openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter

def _hash(p): return hashlib.sha256(pathlib.Path(p).read_bytes()).hexdigest()

DO, VANG, XANH = "FFFF9999", "FFFFE699", "FFDDEBF7"

def _text(v): return "" if v is None or str(v) == "nan" else str(v).strip()

def _problems(r):
    """[(cột cần sửa, loại lỗi, việc cần làm, màu, kiểu)] cho một dòng."""
    out = []
    for c, v in r.items():
        v = _text(v)
        if c in ("Mã SKU*", "Mã hàng"):
            if not v: out.append((c, "THIẾU MÃ HÀNG", "Gõ một mã mới vào ô ĐỎ.", DO, "trong"))
        if c == "Tồn kho" or c.endswith("_Tồn kho ban đầu*"):
            try:
                if float(v) < 0: out.append((c, "TỒN KHO BỊ ÂM", "Gõ số hàng đang có vào ô ĐỎ. Không sửa cũng được, app tự ghi 0.", DO, "am"))
            except ValueError: pass
        if c == "Giá bán" and not v: out.append((c, "CHƯA CÓ GIÁ BÁN", "Gõ giá bán vào ô ĐỎ.", DO, "trong"))
        if c == "Điện thoại" and v:
            d = "".join(x for x in v if x.isdigit())
            if not (len(d) == 10 and d.startswith("0")): out.append((c, "SỐ ĐIỆN THOẠI SAI", "Gõ lại đủ 10 số, bắt đầu bằng số 0, vào ô ĐỎ.", DO, "sdt"))
        if c == "Email" and v and ("@" not in v or v.lower().endswith(".con")):
            out.append((c, "EMAIL SAI", "Gõ lại email vào ô ĐỎ. Ví dụ: ten@gmail.com", DO, "email"))
    return out

def export(rows, path, origin=None):
    """File lỗi dễ đọc: nhóm dòng liên quan, ghi rõ loại lỗi, cách sửa, tô màu ô cần sửa."""
    rows = rows.drop(columns=[c for c in ("Lỗi",) if c in rows]).fillna("")
    recs = rows.to_dict("records")
    keys = [c for c in ("Mã SKU*", "Mã hàng", "Barcode", "Mã vạch") if c in rows]
    count = {c: rows[c].astype(str).str.strip().str.lower().value_counts().to_dict() for c in keys}
    items = []
    for r in recs:
        probs, group = _problems(r), ("z", int(r["Dòng gốc"]))
        for c in keys:
            v = _text(r[c]).lower()
            if v and count[c].get(v, 0) > 1:
                sku = c.startswith("Mã SKU") or c == "Mã hàng"
                probs.insert(0, (c, "MÃ HÀNG BỊ TRÙNG" if sku else "MÃ VẠCH BỊ TRÙNG",
                                 f"Các dòng cùng NHÓM đang dùng chung một {'mã' if sku else 'mã vạch'}. Giữ 1 dòng, các dòng còn lại gõ mã khác vào ô VÀNG.", VANG, "trung"))
                group = (c + v, 0)
        items.append((group, r, probs))
    order = {}
    for g, _, _ in items: order.setdefault(g, len(order) + 1)
    items.sort(key=lambda x: order[x[0]])
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Dòng cần sửa"
    data_cols = [c for c in rows.columns if c != "Dòng gốc"]
    head = ["Nhóm", "Dòng gốc", "Loại lỗi", "Cách sửa"] + data_cols
    ws.append(head); n = len(items) + 1
    for g, r, probs in items:
        ws.append([order[g], int(r["Dòng gốc"]), " + ".join(p[1] for p in probs) or "NÊN XEM LẠI",
                   "\n".join(p[2] for p in probs) or "Xem lại mã hàng, mã vạch, đơn vị khối lượng."] + [str(r[c]) for c in data_cols])
    fills = {k: PatternFill("solid", start_color=k, end_color=k) for k in (DO, VANG, XANH)}
    for row in ws.iter_rows():
        for c in row:
            if c.data_type == "f": c.data_type = "s"
            c.alignment = Alignment(vertical="top", wrap_text=c.column <= 4)
    for c in ws[1]: c.font = Font(bold=True); c.fill = fills[XANH]
    for i, (_, r, probs) in enumerate(items, start=2):
        for col, _, _, color, how in probs:
            L = get_column_letter(head.index(col) + 1); x = f"{L}{i}"
            rule = {"trong": f"LEN(TRIM({x}))=0", "am": f"IFERROR(VALUE({x})<0,FALSE)",
                    "sdt": f'OR(LEN({x})<>10,LEFT({x},1)<>"0")',
                    "email": f'OR(ISERROR(SEARCH("@",{x})),RIGHT({x},4)=".con")',
                    "trung": f"COUNTIF(${L}$2:${L}${n},{x})>1"}[how]
            ws.conditional_formatting.add(x, FormulaRule(formula=[rule], fill=fills[color]))
    for i, w in enumerate([8, 10, 28, 60], start=1): ws.column_dimensions[get_column_letter(i)].width = w
    for i in range(5, len(head) + 1): ws.column_dimensions[get_column_letter(i)].width = 18
    ws.freeze_panes = "E2"; ws.auto_filter.ref = ws.dimensions
    g = wb.create_sheet("Hướng dẫn"); g.column_dimensions["A"].width = 90
    for text, color in [("CÁCH SỬA, LÀM LẦN LƯỢT", XANH), ("1. Nhìn cột LOẠI LỖI để biết sai gì.", None),
                        ("2. Ô ĐỎ: gõ lại cho đúng.", DO), ("3. Ô VÀNG: đang bị trùng. Đổi cho khác nhau.", VANG),
                        ("4. Sửa đúng thì màu tự mất.", None), ("5. Bấm Ctrl + S để lưu, rồi đóng Excel.", None),
                        ("6. Quay lại app, bấm nút CẬP NHẬT.", None),
                        ("CHÚ Ý: xoá cả một dòng ở đây thì dòng đó cũng bị xoá khỏi file gốc.", DO)]:
        g.append([text]); c = g.cell(g.max_row, 1); c.font = Font(size=16, bold=True); c.alignment = Alignment(wrap_text=True)
        if color: c.fill = fills[color]
    m = wb.create_sheet("_he_thong"); m.sheet_state = "hidden"; m.append([_hash(origin) if origin else ""])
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
