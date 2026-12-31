import re, io, csv, functools, datetime as dt, openpyxl, pandas as pd
from core import s, norm, prov, plain, as_number

KH = "Id khách hàng|First Name(Tên)|Last Name(Họ)|Email|Phone(Liên hệ)|Company(Đơn vị)|Address1(Địa chỉ mặc định 1)|Address2(Địa chỉ mặc định 2)|City(Thành phố)|Province(Tỉnh)|Province Code(Mã vùng)|District(Quận Huyện)|District Code(Mã Quận Huyện)|Ward(Phường Xã)|Ward Code(Mã Phường Xã)|Country(Quốc gia)|Country Code(Mã quốc gia)|Zip|Phone(Địa chỉ điện thoại)|Accepts Marketing(Nhận quảng cáo)|Tags|Note(Ghi chú)|Giới tính|Ngày sinh".split("|")
NCC = "Tên nhà cung cấp *|Mã nhà cung cấp|Email|Điện thoại|Website|Fax|Mã số thuế| Địa chỉ|Quốc gia|Tỉnh thành phố|Quận huyện|Phường xã|SĐT/ Email nhân viên phụ trách|Tags".split("|")
MOBILE = set("032 033 034 035 036 037 038 039 086 096 097 098 081 082 083 084 085 088 091 094 070 076 077 078 079 089 090 093 052 056 058 092".split())

def light(rows, cols, sheet="File mẫu nhập"):
    """Ghi xlsx gọn: không định dạng, ô trống là trống thật."""
    wb = openpyxl.Workbook(write_only=True); ws = wb.create_sheet(sheet); ws.append(cols)
    for r in rows:
        line = []
        for c in cols:
            v = as_number(c, r.get(c))
            v = None if v is None or (isinstance(v, str) and not v.strip()) else v
            if isinstance(v, str):
                # ký tự điều khiển và ô quá 32.767 ký tự làm Excel, WPS không mở được
                v = openpyxl.cell.cell.ILLEGAL_CHARACTERS_RE.sub("", v)[:32767]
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
    return v  # không đọc được thì giữ nguyên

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
        if not any(s(v) for v in r.values()): continue
        if not g(name): extra += 1; continue
        if v2:
            tinh, quan, ward = g("Tỉnh thành" if customer else "Tỉnh/ Thành phố"), g("Quận huyện"), g("Phường xã")
        else:
            area = g("Khu vực giao hàng" if customer else "Khu vực")
            tinh, _, quan = area.partition(" - ")
            tinh, quan, ward = tinh.strip(), quan.strip(), g("Phường/Xã")
        t, q, w, ok = address(tinh, quan, ward)
        unmatched += bool(tinh or quan or ward) and not ok
        # Không khớp danh mục thì giữ nguyên chữ gốc
        T, Q, W = t[0] or tinh, q[0] or quan, w[0] or ward
        if ok and not q[0]: Q = ""
        if customer:
            first, last = split_name(g(name))
            sex = g("Giới tính")
            o = {"First Name(Tên)": first, "Last Name(Họ)": last, "Email": g("Email"), "Phone(Liên hệ)": g("Điện thoại"),
                 "Address1(Địa chỉ mặc định 1)": g("Địa chỉ"), "Province(Tỉnh)": T, "District(Quận Huyện)": Q, "Ward(Phường Xã)": W,
                 "Note(Ghi chú)": g("Mô tả" if v2 else "Ghi chú"), "Ngày sinh": birthday(r.get("Ngày sinh", "")),
                 "Country(Quốc gia)": "Vietnam", "Giới tính": {"Nam": "male", "Nữ": "female"}.get(sex, "other" if (sex or v2) else "")}
            if not v2:
                o.update({"Company(Đơn vị)": g("Công ty"), "City(Thành phố)": T, "Province Code(Mã vùng)": t[1], "District Code(Mã Quận Huyện)": q[1],
                          "Ward Code(Mã Phường Xã)": w[1], "Country(Quốc gia)": "Vietnam", "Phone(Địa chỉ điện thoại)": o["Phone(Liên hệ)"]})
        else:
            o = {"Tên nhà cung cấp *": g(name), "Mã nhà cung cấp": g("Mã nhà cung cấp"), "Email": g("Email"), "Điện thoại": g("Điện thoại"),
                 " Địa chỉ": g("Địa chỉ 1 *" if v2 else "Địa chỉ"), "Tỉnh thành phố": T, "Quận huyện": Q, "Phường xã": W}
            if v2: o.update({"SĐT/ Email nhân viên phụ trách": g("Nhân viên phụ trách"), "Quốc gia": "Vietnam"})
            else: o.update({"Quốc gia": "Vietnam", "Mã số thuế": g("Mã số thuế")})
        o["_src"] = r
        rows.append(o)
    notes = []
    if unmatched: notes.append(("Địa chỉ không khớp danh mục", "Giữ nguyên chữ gốc trong file V3. Sapo có thể từ chối dòng này khi nhập.", unmatched))
    if extra: notes.append(("Đã bỏ dòng không có tên", "Các dòng này không có tên nên không đưa vào file V3.", extra))
    debt = debt_kh(rows, src, notes, v2) if customer else (None if v2 else debt_ncc(rows, notes))
    return (KH if customer else NCC), rows, debt, notes

def debt_kh(rows, src, notes, v2=False):
    col = next((c for c in ("Nợ cần thu hiện tại", "Nợ hiện tại", "Nợ cần thu", "Công nợ") if c in src.columns), None)
    if not col: notes.append("File không có cột công nợ nên chưa tạo file công nợ"); return None
    owing = [o for o in rows if number(o["_src"].get(col))]
    used, nxt, fake = {phone(v) for v in src.get("Điện thoại", [])}, 900000001, 0
    for o in owing:
        new = phone(o["Phone(Liên hệ)"])
        if not phone_ok(new):
            while f"0{nxt}" in used: nxt += 1
            new = f"0{nxt}"; used.add(new); fake += 1
        o["Phone(Liên hệ)"] = new
        if not v2: o["Phone(Địa chỉ điện thoại)"] = new
    count = {}
    for o in rows:
        k = phone(o["Phone(Liên hệ)"])
        if k: count[k] = count.get(k, 0) + 1
    out = [{"Số điện thoại*": phone(o["Phone(Liên hệ)"]), "Công nợ sau điều chỉnh": number(o["_src"].get(col))}
           for o in owing if phone_ok(o["Phone(Liên hệ)"]) and count[phone(o["Phone(Liên hệ)"])] == 1]
    if fake: notes.append(f"{fake} khách có nợ, SĐT trống hoặc sai, đã cấp số giả lập")
    if len(owing) > len(out): notes.append(f"{len(owing) - len(out)} khách có nợ nhưng SĐT trùng nhau, chưa đưa vào file công nợ")
    return ["Số điện thoại*", "Ghi chú", "Công nợ sau điều chỉnh"], out, "Nhập file công nợ"

def debt_ncc(rows, notes):
    owing = [(o["Mã nhà cung cấp"], number(o["_src"].get("Nợ cần trả hiện tại"))) for o in rows]
    codes = [c for c, _ in owing]
    out = [{"Mã NCC*": c, "Công nợ sau điều chỉnh": v} for c, v in owing if v and c and codes.count(c) == 1]
    skipped = sum(1 for _, v in owing if v) - len(out)
    if skipped: notes.append(f"{skipped} NCC có nợ nhưng thiếu hoặc trùng mã, chưa đưa vào file công nợ")
    return ["Mã NCC*", "Ghi chú", "Công nợ sau điều chỉnh"], out, "Nhập file công nợ NCC"

PACK = "Đường dẫn/Alias|Tên sản phẩm|Mã SKU|SKU tham chiếu|Id phiên bản|Id phiên bản tham chiếu|Đơn vị tính*|Số lượng*|Barcode|Giá bán|Thuộc tính 1|Giá trị thuộc tính 1|Thuộc tính 2|Giá trị thuộc tính 2|Thuộc tính 3|Giá trị thuộc tính 3|[Mã bảng giá]_Thêm vào bảng giá|[Mã bảng giá]_Giá cố định".split("|")
PACK = [c for c in PACK if "thuộc tính" not in c.lower() and "Mã bảng giá" not in c]

def packsize(products, qd):
    """Alias lấy theo SKU tham chiếu trong file sản phẩm thường V3 vừa chuyển."""
    alias, cur = {}, ""
    for r in products.to_dict("records"):
        if s(r["Tên sản phẩm*"]): cur = s(r["Đường dẫn/Alias"])
        if s(r["Mã SKU"]): alias.setdefault(s(r["Mã SKU"]), set()).add(cur)
    rows, missing = [], 0
    for r in qd.to_dict("records"):
        g = lambda c: s(r.get(c, ""))
        sku, ref = g("Mã SKU của sản phẩm quy đổi*"), g("Mã SKU của sản phẩm đơn vị *")
        if not (sku or ref): continue
        hit = alias.get(ref, set())
        a = next(iter(hit)) if len(hit) == 1 else ""
        missing += not a
        rows.append({"Đường dẫn/Alias": a, "Tên sản phẩm": g("Tên sản phẩm quy đổi*"), "Mã SKU": sku, "SKU tham chiếu": ref,
                     "Đơn vị tính*": g("Đơn vị quy đổi *"), "Số lượng*": number(g("Số lượng quy đổi *")) or g("Số lượng quy đổi *"),
                     "Barcode": g("Barcode"), "Giá bán": number(g("PL_Giá bán lẻ")) if g("PL_Giá bán lẻ") else ""})
    return rows, missing

COMBO = "Đường dẫn/Alias|Tên sản phẩm*|Mã SKU|SKU tham chiếu|Id phiên bản|Id phiên bản tham chiếu|Số lượng*|Barcode|Giá bán|Giá so sánh|Đơn vị tính|Nội dung|Nhà sản xuất|Loại sản phẩm|Tags|Áp dụng thuế|Yêu cầu vận chuyển|Ảnh đại diện|Chú thích ảnh|Thẻ tiêu đề(SEO Title)|Thẻ mô tả(SEO Description)|Mô tả ngắn".split("|")

def combo(products, src):
    """Phần C: dòng đầu mang thông tin combo, dòng sau chỉ Alias, SKU con, số lượng.
    Alias không trùng với file sản phẩm thường."""
    used = {s(v) for v in products["Đường dẫn/Alias"]} - {""}
    rows, alias, count = [], "", 0
    for r in src.to_dict("records"):
        g = lambda c: s(r.get(c, ""))
        name, child, qty = g("Tên combo*"), g("Mã SKU sản phẩm con trong combo *"), g("Số lượng sản phẩm con trong combo *")
        o = {"SKU tham chiếu": child, "Số lượng*": number(qty) or qty}
        if name:
            count += 1
            base = re.sub(r"[^a-z0-9]+", "-", re.sub(r"[^a-z0-9\s]", "", plain(name))).strip("-")[:150]
            alias, n = base, 0
            while alias in used: n += 1; alias = f"{base}-{n}"
            used.add(alias)
            price = g("PL_Giá bán lẻ")
            o.update({"Tên sản phẩm*": name, "Mã SKU": g("Mã SKU của combo*"), "Barcode": g("Barcode"),
                      "Giá bán": (number(price) or price) if price else "", "Đơn vị tính": g("Đơn vị"),
                      "Nội dung": g("Mô tả sản phẩm"), "Nhà sản xuất": g("Nhãn hiệu"), "Tags": g("Tags"),
                      "Áp dụng thuế": g("Áp dụng thuế"), "Ảnh đại diện": g("Ảnh đại diện"), "Yêu cầu vận chuyển": "Có"})
        elif not (child or qty): continue
        o["Đường dẫn/Alias"] = alias
        rows.append(o)
    return rows, count

def to_csv(data):
    """xlsx -> CSV UTF-8 có BOM (Excel, WPS hiện đúng tiếng Việt), giữ nguyên từng ô."""
    ws = openpyxl.load_workbook(io.BytesIO(data), read_only=True).worksheets[0]
    out = io.StringIO(); w = csv.writer(out)
    for row in ws.iter_rows(values_only=True):
        w.writerow(["" if v is None else int(v) if isinstance(v, float) and v.is_integer() else v for v in row])
    return out.getvalue().encode("utf-8-sig")

def tidy(data):
    """Mở file xlsx đã tạo, đổi các cột số đang là chữ thành số, giữ nguyên mọi thứ khác."""
    wb = openpyxl.load_workbook(io.BytesIO(data)); changed = False
    for ws in wb.worksheets:
        head = [str(c.value or "") for c in ws[1]]
        for row in ws.iter_rows(min_row=2):
            for c, name in zip(row, head):
                v = as_number(name, c.value)
                if v is not c.value: c.value = v; changed = True
    if not changed: return data
    b = io.BytesIO(); wb.save(b); return b.getvalue()
