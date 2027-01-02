import re, unicodedata, functools, pandas as pd

def s(v): return "" if pd.isna(v) else str(v).strip()
def plain(v):
    v = unicodedata.normalize("NFD", v.lower().replace("đ", "d"))
    return "".join(c for c in v if not unicodedata.combining(c))
def norm(v):
    v = " ".join(unicodedata.normalize("NFC", s(v)).lower().split())
    for a, b in (("tp", "thành phố"), ("tx", "thị xã"), ("tt", "thị trấn"), ("p", "phường"), ("q", "quận"), ("h", "huyện"), ("x", "xã")):
        v = re.sub(rf"^{a}(\.\s*|\s+)", b + " ", v)
    return v
def prov(v): return re.sub(r"^(tỉnh|thành phố) ", "", norm(v))

@functools.lru_cache
def catalog(level):
    d = pd.read_excel(f"{__file__.rsplit('core.py',1)[0]}danhmuc/{level}cap.xlsx", dtype=str)
    cols = ["Tỉnh Thành"] + (["Quận Huyện"] if level == 3 else []) + ["Phường Xã"]
    return [tuple(map(s, r)) for r in d[cols].dropna().values]

@functools.lru_cache
def index(level, loose):
    f = plain if loose else str
    out = {}
    for r in catalog(level):
        k = (f(prov(r[0])), *[f(norm(x)) for x in r[1:]])
        out.setdefault(k, set()).add(r)
    return out

def match(level, parts):
    key = (prov(parts[0]), *map(norm, parts[1:]))
    for loose in (False, True):
        hit = index(level, loose).get(tuple(map(plain, key)) if loose else key)
        if hit: return next(iter(hit)) if len(hit) == 1 else None

def fix_address(df, tinh, quan, phuong):
    df = df.copy()
    levels, states = [], []
    for i in df.index:
        t, q, p = s(df.at[i, tinh]), s(df.at[i, quan]), s(df.at[i, phuong])
        if not (t or q or p):
            levels.append(""); states.append("Không có địa chỉ"); continue
        two = not q or norm(q) == norm(p)
        hit = match(2, [t, p]) if two else match(3, [t, q, p])
        levels.append("2 cấp" if two else "3 cấp")
        states.append("Đạt" if hit else "Chưa đối chiếu")
        if hit:
            df.at[i, tinh], df.at[i, phuong] = hit[0], hit[-1]
            df.at[i, quan] = "" if two else hit[1]
    df["Quốc gia"] = "Vietnam"
    df["Cấp địa chỉ"], df["Trạng thái địa chỉ"] = levels, states
    return df

SAME = ["Tên sản phẩm*", "Mô tả sản phẩm", "Nhãn hiệu", "Loại sản phẩm", "Nhóm ngành nghề tính thuế GTGT, TNCN", "Tags",
        *[f"{a} {n}" for n in (1, 2, 3) for a in ("Thuộc tính", "Giá trị thuộc tính")],
        "Áp dụng thuế", "Barcode", "Ảnh đại diện", "Khối lượng", "Đơn vị khối lượng"]
COLS = """Đường dẫn/Alias|Tên sản phẩm*|Mô tả sản phẩm|Nhãn hiệu|Loại sản phẩm|Nhóm ngành nghề tính thuế GTGT, TNCN|Tags|Yêu cầu vận chuyển|Hiển thị*|Thuộc tính 1|Giá trị thuộc tính 1|Thuộc tính 2|Giá trị thuộc tính 2|Thuộc tính 3|Giá trị thuộc tính 3|Áp dụng thuế|Mã SKU|Barcode|Đơn vị tính|Ảnh đại diện|Chú thích ảnh|Thẻ tiêu đề(SEO Title)|Thẻ mô tả(SEO Description)|Mô tả ngắn|Quản lý kho|Quản lý lô - HSD|Số ngày cảnh báo trước hết hạn|Khối lượng|Đơn vị khối lượng|Ảnh phiên bản|Cho phép tiếp tục mua khi hết hàng|Giá|Giá so sánh|Giá vốn|STOCK|Id phiên bản""".split("|")

def v2_products(df, drop_skus=()):
    need = {"Tên sản phẩm*", "Mã SKU*"} - set(df.columns)
    if need: raise ValueError(f"Thiếu cột bắt buộc: {', '.join(need)}")
    stocks = [c for c in df.columns if c.startswith("LC_") and c.endswith("_Tồn kho ban đầu*")]
    costs = [c for c in df.columns if c.startswith("LC_") and c.endswith("_Giá vốn khởi tạo*")]
    names = ["Cửa hàng chính_Tồn kho"] if len(stocks) == 1 else [c[3:].replace(" ban đầu*", "") for c in stocks]
    cols = [x for c in COLS for x in (names if c == "STOCK" else [c])]
    rows, errors, used, seen, head, pending, dropped = [], [], set(), set(), "", False, 0
    for i, r in df.iterrows():
        g = lambda c: s(r.get(c, ""))
        name, sku, kind = g("Tên sản phẩm*"), g("Mã SKU*"), g("Hình thức quản lý sản phẩm")
        if name: head, pending = name, False
        if kind == "Combo sản phẩm" or sku in drop_skus:
            dropped += 1; pending = pending or bool(name); continue
        if pending: name, pending = head, False
        o = {c: g(c) for c in SAME}
        o.update({"Tên sản phẩm*": name, "Mã SKU": sku, "Đơn vị tính": g("Đơn vị"), "Số ngày cảnh báo trước hết hạn": g("Số ngày cảnh báo hết hạn"),
                  "Giá": g("PL_Giá bán lẻ"), "Hiển thị*": "Có", "Yêu cầu vận chuyển": "Có", "Quản lý kho": "Sapo", "Cho phép tiếp tục mua khi hết hàng": "Không"})
        problems = [] if sku else ["Thiếu SKU"]
        if sku and sku in seen: problems.append("SKU trùng")
        seen.add(sku)
        lot = kind == "Sản phẩm quản lý theo lô - hạn sử dụng"
        if lot: o["Quản lý lô - HSD"] = "Có"
        try:
            for src, dst in zip(stocks, names):
                v = g(src)
                o[dst] = "0" if lot or (v and float(v) < 0) else v
            prices = [float(g(c)) for c in costs if g(c)]
            if prices: o["Giá vốn"] = sum(prices) / len(prices)
        except ValueError:
            problems.append("Tồn kho hoặc giá vốn không phải số")
        if name:
            base = re.sub(r"[^a-z0-9]+", "-", re.sub(r"[^a-z0-9\s]", "", plain(name))).strip("-")
            alias, n = base, 0
            while alias and alias in used: n += 1; alias = f"{base}-{n}"
            used.add(alias); o["Đường dẫn/Alias"] = alias
        rows.append({c: o.get(c, "") for c in cols})
        if problems: errors.append({"Dòng file gốc": i + 2, "Mã SKU": sku, "Lỗi": "; ".join(problems)})
    return pd.DataFrame(rows, columns=cols), pd.DataFrame(errors), dropped


KEYS = {"Tỉnh/Thành": ("tinhthanh", "tinhthanhpho", "tinh"), "Quận/Huyện": ("quanhuyen", "quan", "huyen"), "Phường/Xã": ("phuongxa", "phuong", "xa")}

def key(c): return "".join(x for x in plain(str(c)) if x.isalnum())

def kind(d):
    c = set(d.columns)
    if "Mã SKU của sản phẩm quy đổi*" in c: return "quydoi"
    if "Mã SKU của combo*" in c: return "combo"
    if {"Mã hàng", "Tên hàng"} <= c: return "kiotviet"
    if {"Mã SKU*", "Tên sản phẩm*"} <= c: return "v2"

def check_v2(d):
    rows, seen, bars = [], set(), set()
    for i, r in d.iterrows():
        sku, bar, unit = (s(r.get(c, "")) for c in ("Mã SKU*", "Barcode", "Đơn vị khối lượng"))
        e = []
        if not sku: e.append("Thiếu SKU")
        else:
            if sku in seen: e.append("SKU trùng")
            if not all(x.isascii() and (x.isalnum() or x == "-") for x in sku): e.append("SKU chỉ gồm chữ không dấu, số, gạch nối")
        if bar and bar.lower() in bars: e.append("Barcode trùng")
        if len(bar) > 50: e.append("Barcode dài hơn 50 ký tự")
        if unit and unit.lower() not in ("g", "kg", "lb", "oz"): e.append("Đơn vị khối lượng phải là g, kg, lb, oz")
        seen.add(sku); bars.add(bar.lower())
        if e: rows.append({"Dòng file gốc": i + 2, "Mã SKU": sku, "Lỗi": "; ".join(e)})
    return pd.DataFrame(rows)

def check_contacts(d, job):
    name = "tenkhachhang" if job == "Khách hàng" else "tennhacungcap"
    col = lambda *k: next((c for c in d.columns if key(c) in k), None)
    n, p, m = col(name), col("dienthoai", "sodienthoai"), col("email")
    code = col("makhachhang" if job == "Khách hàng" else "manhacungcap")
    rows, seen = [], set()
    for i, r in d.iterrows():
        e = []
        if n and not s(r[n]): e.append("Thiếu tên")
        digits = "".join(x for x in s(r[p]) if x.isdigit()) if p else ""
        if digits and not 9 <= len(digits) <= 11: e.append("Số điện thoại sai độ dài")
        mail = s(r[m]) if m else ""
        if mail and (not re.fullmatch(r"[^@\s]+@[^@\s]+\.[A-Za-z]{2,}", mail) or mail.lower().endswith(".con")): e.append("Email sai")
        c = s(r[code]) if code else ""
        if c and c in seen: e.append("Mã trùng")
        seen.add(c)
        if e: rows.append({"Dòng file gốc": i + 2, "Lỗi": "; ".join(e)})
    return pd.DataFrame(rows)


NUMERIC = ("Khối lượng", "Giá", "Giá so sánh", "Giá vốn", "Giá bán", "Số lượng*", "Công nợ sau điều chỉnh")

def bare(v):
    """'1,690' -> '1690'. Chỉ bỏ dấu phẩy hàng nghìn, giữ nguyên phần lẻ sau dấu chấm."""
    if isinstance(v, str) and re.fullmatch(r"\s*-?\d{1,3}(,\d{3})+(\.\d+)?\s*", v): return v.strip().replace(",", "")
    return v

def bare_input(d):
    """Bỏ dấu phẩy ở các cột số của file nguồn V2, để tính toán đúng."""
    for c in d.columns:
        if c.startswith(("PL_", "LC_", "Giá", "Nợ", "Số lượng", "Tồn kho")) or c == "Khối lượng": d[c] = d[c].map(bare)
    return d

def as_number(col, v):
    """Cột số trong file xuất: ghi thành số thật. Không phải số thì giữ nguyên."""
    if not (col in NUMERIC or col.endswith("_Tồn kho")) or not isinstance(v, str): return v
    t = bare(v).strip()
    if not re.fullmatch(r"-?\d+(\.\d+)?", t): return v
    x = float(t); return int(x) if x.is_integer() else x
