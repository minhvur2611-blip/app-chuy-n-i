import re, io, functools, datetime as dt, openpyxl, pandas as pd
from core import s, norm, prov, plain

KH = "Id khách hàng|First Name(Tên)|Last Name(Họ)|Email|Phone(Liên hệ)|Company(Đơn vị)|Address1(Địa chỉ mặc định 1)|Address2(Địa chỉ mặc định 2)|City(Thành phố)|Province(Tỉnh)|Province Code(Mã vùng)|District(Quận Huyện)|District Code(Mã Quận Huyện)|Ward(Phường Xã)|Ward Code(Mã Phường Xã)|Country(Quốc gia)|Country Code(Mã quốc gia)|Zip|Phone(Địa chỉ điện thoại)|Accepts Marketing(Nhận quảng cáo)|Tags|Note(Ghi chú)|Giới tính|Ngày sinh".split("|")
NCC = "Tên nhà cung cấp *|Mã nhà cung cấp|Email|Điện thoại|Website|Fax|Mã số thuế| Địa chỉ|Quốc gia|Tỉnh thành phố|Quận huyện|Phường xã|SĐT/ Email nhân viên phụ trách|Tags".split("|")
MOBILE = set("032 033 034 035 036 037 038 039 086 096 097 098 081 082 083 084 085 088 091 094 070 076 077 078 079 089 090 093 052 056 058 092".split())

def light(rows, cols, sheet="File mẫu nhập"):
    """Ghi xlsx gọn: không định dạng, ô trống là trống thật."""
    wb = openpyxl.Workbook(write_only=True); ws = wb.create_sheet(sheet); ws.append(cols)
    for r in rows:
        line = []
        for c in cols:
            v = r.get(c)
            v = None if v is None or (isinstance(v, str) and not v.strip()) else v
            if isinstance(v, str) and v.startswith("="):
                v = openpyxl.cell.WriteOnlyCell(ws, value=v); v.data_type = "s"
            line.append(v)
        ws.append(line)
    b = io.BytesIO(); wb.save(b); return b.getvalue()

@functools.lru_cache
def table():
    out = []
    for lv in (2, 3):
        d = pd.read_excel(f"{__file__.rsplit('doitac.py',1)[0]}danhmuc/{lv}cap.xlsx")
        for r in d.to_dict("records"):
            if not s(r.get("Phường Xã")): continue
            code = lambda k: "" if pd.isna(r.get(k)) else str(int(r[k]))
            out.append((lv, (s(r["Tỉnh Thành"]), code("Mã Tỉnh Thành")),
                        (s(r.get("Quận Huyện", "")), code("Mã Quận Huyện")), (s(r["Phường Xã"]), code("Mã Phường Xã"))))
    return out

@functools.lru_cache
def index(lv, n):
    """n: 1 = tỉnh, 2 = tỉnh + quận, 3 = tỉnh + (quận) + phường"""
    ix = {}
    for l, t, q, p in table():
        if l != lv: continue
        names = [prov(t[0])] + ([norm(q[0])] if (n == 2 or (n == 3 and lv == 3)) else []) + ([norm(p[0])] if n == 3 else [])
        val = (t, q if n > 1 else ("", ""), p if n == 3 else ("", ""))
        for key in {tuple(names), tuple(map(plain, names))}: ix.setdefault(key, set()).add(val)
    return ix

@functools.lru_cache(maxsize=None)
def address(tinh, quan, phuong):
    """Trả ((tỉnh, mã), (quận, mã), (phường, mã), đã_khớp_đủ)."""
    empty = (("", ""), ("", ""), ("", ""))
    if not tinh: return (*empty, not (quan or phuong))
    two = bool(phuong) and (not quan or norm(quan) == norm(phuong))
    tries = []
    if phuong: tries.append((2, 3, [tinh, phuong]) if two else (3, 3, [tinh, quan, phuong]))
    if quan and not two: tries.append((3, 2, [tinh, quan]))
    tries += [(3, 1, [tinh]), (2, 1, [tinh])]
    for i, (lv, n, parts) in enumerate(tries):
        key = (prov(parts[0]), *map(norm, parts[1:]))
        for k in (key, tuple(map(plain, key))):
            hit = index(lv, n).get(k)
            if hit and len(hit) == 1: return (*next(iter(hit)), i == 0 and (bool(phuong) or n > 1 or not quan))
    return (*empty, False)

def phone(v):
    d = re.sub(r"[\s.\-()+]", "", s(v))
    return "0" + d[2:] if len(d) == 11 and d.startswith("84") else d
def phone_ok(v):
    d = phone(v); return d.isdigit() and len(d) == 10 and d[:3] in MOBILE

def wrong(src):
    """Chỉ những dòng có SĐT hoặc email sai."""
    rows = []
    for i, r in src.iterrows():
        e = []
        if s(r.get("Điện thoại", "")) and not phone_ok(r["Điện thoại"]): e.append("SĐT sai")
        m = s(r.get("Email", ""))
        if m and (not re.fullmatch(r"[^@\s]+@[^@\s]+\.[A-Za-z]{2,}", m) or m.lower().endswith(".con")): e.append("Email sai")
        if e: rows.append({"Dòng gốc": i + 2, "Lỗi": "; ".join(e), **r.to_dict()})
    return pd.DataFrame(rows)

def apply(src, fixed):
    out = src.copy()
    for _, r in fixed.iterrows():
        i = int(float(r["Dòng gốc"])) - 2
        if i not in out.index: raise ValueError(f"Dòng gốc {i + 2} không có trong file gốc")
        for c in out.columns:
            if c in fixed.columns: out.at[i, c] = r[c]
    return out

def birthday(v):
    v = s(v).split(" ")[0]
    for f in ("%d/%m/%Y", "%Y-%m-%d"):
        try: return dt.datetime.strptime(v, f).strftime("%Y-%m-%d")
        except ValueError: pass
    return ""

def split_name(n):
    p = s(n).split()
    return (p[-1], " ".join(p[:-1])) if p else ("", "")

def number(v):
    v = s(v).replace(",", "")
    if not v: return 0
    try: x = float(v)
    except ValueError: return 0
    return int(x) if x.is_integer() else x

def convert(src, job, v2):
    """Trả (cột, dòng, công_nợ, ghi_chú_hiển_thị)."""
    src = src.rename(columns=lambda c: " ".join(str(c).split()))
    customer = job == "Khách hàng"
    name = "Tên khách hàng" if customer else "Tên nhà cung cấp"
    if v2: name += " *"
    if name not in src.columns: raise ValueError(f"Thiếu cột {name}: file không đúng loại hoặc đúng nguồn")
    rows, unmatched, extra = [], 0, 0
    recs = [r for r in src.to_dict("records")]
    for r in recs:
        g = lambda c: s(r.get(c, ""))
        if not g(name): extra += 1; continue
        if v2:
            tinh, quan, ward = g("Tỉnh thành" if customer else "Tỉnh/ Thành phố"), g("Quận huyện"), g("Phường xã")
        else:
            area = g("Khu vực giao hàng" if customer else "Khu vực")
            tinh, _, quan = area.partition(" - ")
            tinh, quan, ward = tinh.strip(), quan.strip(), g("Phường/Xã")
        t, q, w, ok = address(tinh, quan, ward)
        unmatched += bool(tinh or quan or ward) and not ok
        # V2: giữ chữ gốc khi không khớp. KiotViet: để trống phần không xác định được.
        T, Q, W = (t[0] or tinh, q[0] or quan, w[0] or ward) if v2 else (t[0], q[0], w[0])
        if v2 and ok and not q[0]: Q = ""
        if customer:
            first, last = split_name(g(name))
            sex = g("Giới tính")
            o = {"First Name(Tên)": first, "Last Name(Họ)": last, "Email": g("Email"), "Phone(Liên hệ)": g("Điện thoại"),
                 "Address1(Địa chỉ mặc định 1)": g("Địa chỉ"), "Province(Tỉnh)": T, "District(Quận Huyện)": Q, "Ward(Phường Xã)": W,
                 "Note(Ghi chú)": g("Mô tả" if v2 else "Ghi chú"), "Ngày sinh": birthday(r.get("Ngày sinh", "")),
                 "Giới tính": {"Nam": "male", "Nữ": "female"}.get(sex, "other" if (sex or v2) else "")}
            if not v2:
                if phone_ok(o["Phone(Liên hệ)"]): o["Phone(Liên hệ)"] = phone(o["Phone(Liên hệ)"])
                o.update({"Company(Đơn vị)": g("Công ty"), "City(Thành phố)": T, "Province Code(Mã vùng)": t[1], "District Code(Mã Quận Huyện)": q[1],
                          "Ward Code(Mã Phường Xã)": w[1], "Country(Quốc gia)": "Vietnam", "Phone(Địa chỉ điện thoại)": o["Phone(Liên hệ)"]})
        else:
            o = {"Tên nhà cung cấp *": g(name), "Mã nhà cung cấp": g("Mã nhà cung cấp"), "Email": g("Email"), "Điện thoại": g("Điện thoại"),
                 " Địa chỉ": g("Địa chỉ 1 *" if v2 else "Địa chỉ"), "Tỉnh thành phố": T, "Quận huyện": Q, "Phường xã": W}
            if v2: o["SĐT/ Email nhân viên phụ trách"] = g("Nhân viên phụ trách")
            else: o.update({"Quốc gia": "Vietnam", "Mã số thuế": g("Mã số thuế")})
        o["_src"] = r
        rows.append(o)
    notes = []
    if unmatched: notes.append(f"{unmatched} dòng địa chỉ không khớp đủ danh mục")
    if extra: notes.append(f"{extra} dòng không có tên (địa chỉ phụ) không đưa vào file")
    debt = None if v2 else (debt_kh(rows, src, notes) if customer else debt_ncc(rows, notes))
    return (KH if customer else NCC), rows, debt, notes

def debt_kh(rows, src, notes):
    col = next((c for c in ("Nợ cần thu hiện tại", "Nợ hiện tại", "Nợ cần thu", "Công nợ") if c in src.columns), None)
    if not col: notes.append("File không có cột công nợ nên chưa tạo file công nợ"); return None
    owing = [o for o in rows if number(o["_src"].get(col))]
    used, nxt, fake = {phone(v) for v in src.get("Điện thoại", [])}, 900000001, 0
    for o in owing:
        if not s(o["_src"].get("Điện thoại", "")):
            while f"0{nxt}" in used: nxt += 1
            o["Phone(Liên hệ)"] = o["Phone(Địa chỉ điện thoại)"] = f"0{nxt}"; used.add(f"0{nxt}"); fake += 1
    count = {}
    for o in rows:
        k = phone(o["Phone(Liên hệ)"])
        if k: count[k] = count.get(k, 0) + 1
    out = [{"Số điện thoại*": phone(o["Phone(Liên hệ)"]), "Công nợ sau điều chỉnh": number(o["_src"].get(col))}
           for o in owing if phone_ok(o["Phone(Liên hệ)"]) and count[phone(o["Phone(Liên hệ)"])] == 1]
    if fake: notes.append(f"{fake} khách nợ chưa có SĐT được cấp số giả lập")
    if len(owing) > len(out): notes.append(f"{len(owing) - len(out)} khách có nợ nhưng SĐT sai hoặc trùng, chưa đưa vào file công nợ")
    return ["Số điện thoại*", "Ghi chú", "Công nợ sau điều chỉnh"], out, "Nhập file công nợ"

def debt_ncc(rows, notes):
    owing = [(o["Mã nhà cung cấp"], number(o["_src"].get("Nợ cần trả hiện tại"))) for o in rows]
    codes = [c for c, _ in owing]
    out = [{"Mã NCC*": c, "Công nợ sau điều chỉnh": v} for c, v in owing if v and c and codes.count(c) == 1]
    skipped = sum(1 for _, v in owing if v) - len(out)
    if skipped: notes.append(f"{skipped} NCC có nợ nhưng thiếu hoặc trùng mã, chưa đưa vào file công nợ")
    return ["Mã NCC*", "Ghi chú", "Công nợ sau điều chỉnh"], out, "Nhập file công nợ NCC"
