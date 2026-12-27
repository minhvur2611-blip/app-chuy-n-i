import re, os, datetime
import io, zipfile, tempfile, pathlib, pandas as pd, streamlit as st
import core, kiotviet, doitac

def read(f):
    return clean(read_raw(f))

def clean(d):
    d.columns = [" ".join(str(c).split()) for c in d.columns]
    return d[d.astype(str).apply(lambda c: c.str.strip()).ne("").any(axis=1)]

def read_raw(f):
    f.seek(0)
    if f.name.lower().endswith(".csv"): return pd.read_csv(f, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    return pd.read_excel(f, dtype=str, keep_default_na=False)

def xlsx(df):
    return doitac.light(df.to_dict("records"), list(df.columns), "Sheet1")

from core import key, kind, check_v2

def card(title, detail, count=None, tone=None):
    with st.container(border=True):
        a, b = st.columns([5, 1])
        a.markdown(f"**:{tone}[{title}]**" if tone else f"**{title}**"); a.caption(detail)
        if count: b.markdown(f"**{count:,}**".replace(",", "."))

def bundle(parts):
    if len(parts) == 1: return next(iter(parts.items()))
    z = io.BytesIO()
    with zipfile.ZipFile(z, "w", zipfile.ZIP_DEFLATED) as f:
        for n, b in parts.items(): f.writestr(n, b)
    return "file_nhap_sapo_v3.zip", z.getvalue()

HISTORY = pathlib.Path(__file__).resolve().parent / "lich_su"

def save_history(fname, data, job, v2, count):
    d = HISTORY / f"{datetime.datetime.now():%Y-%m-%d_%H-%M-%S}_{'V2' if v2 else 'KiotViet'}_{job}_{count}-dong"
    d.mkdir(parents=True, exist_ok=True); (d / fname).write_bytes(data)

def history_page():
    st.subheader("Thư mục lịch sử chuyển đổi")
    st.caption(f"Lưu trên máy tại: {HISTORY}")
    items = sorted(HISTORY.glob("*/*"), reverse=True)
    if not items: st.info("Chưa có lần chuyển đổi nào.")
    for f in items[:50]:
        day, hour, src, job, rows = f.parent.name.split("_", 4)
        with st.container(border=True):
            x, y = st.columns([4, 1])
            x.markdown(f"**{job} · {src} → V3**")
            x.caption(f"{day} {hour.replace('-', ':')} · {rows.replace('-dong', ' dòng')} · {f.name}")
            y.download_button("Tải lại", f.read_bytes(), f.name, key=str(f))
    if items and hasattr(os, "startfile") and st.button("Mở thư mục trên máy"): os.startfile(HISTORY)

def quick_fix(src, rows, fid, label):
    """rows: các dòng cần sửa, có cột Dòng gốc. Không bắt buộc."""
    st.markdown("**Sửa nhanh (không bắt buộc)**")
    st.caption("Không muốn sửa thì bấm Chuyển đổi luôn. Muốn sửa: tải file, sửa, lưu lại rồi tải lên.")
    st.download_button("Tải các dòng cần sửa", xlsx(rows), "dong_can_sua.xlsx")
    up = st.file_uploader("Tải lên file đã sửa (giữ cột Dòng gốc)", ["xlsx"], key="fx" + fid)
    if up and st.button(label):
        st.session_state["src" + fid] = doitac.apply(src, read(up)); st.rerun()

def products_v2(src, files, names, cost):
    err = check_v2(src)
    drop = set()
    for k, col in (("combo", "Mã SKU của combo*"), ("quydoi", "Mã SKU của sản phẩm quy đổi*")):
        if k in files: drop |= {core.s(v) for v in files[k][col]} - {""}
    costs = [c for c in src.columns if c.startswith("LC_") and c.endswith("_Giá vốn khởi tạo*")]
    use = src if cost == "Bình quân các kho" else src.drop(columns=[c for c in costs if c != f"LC_{cost}_Giá vốn khởi tạo*"])
    out, issues, dropped = core.v2_products(use, drop)
    old = {c: c[3:].replace(" ban đầu*", "") for c in names} if len(names) > 1 else {c: "Cửa hàng chính_Tồn kho" for c in names}
    out = out.rename(columns={old[c]: f"{n}_Tồn kho" for c, n in names.items()})
    parts = {"san_pham_thuong.xlsx": xlsx(out)}
    warn = []
    if "quydoi" in files:
        packs, missing = doitac.packsize(out, files["quydoi"])
        parts["san_pham_quy_doi.xlsx"] = doitac.light(packs, doitac.PACK)
        if missing: warn.append(("Sản phẩm quy đổi chưa nối được", "Không thấy mã đơn vị gốc trong file sản phẩm thường.", missing))
    for c in src.columns:
        if c.startswith("PL_") and c != "PL_Giá bán lẻ":
            n = int(src[c].astype(str).str.strip().ne("").sum())
            if n: warn.append((f"Bảng giá {c[3:]} không được chuyển", "File sản phẩm thường V3 không có cột này, cần nhập bổ sung sau.", n))
    heads = out["Tên sản phẩm*"].astype(str).map(core.plain)
    same = int(heads[heads != ""].duplicated().sum())
    if same: warn.append(("Sản phẩm trùng tên", "Đường dẫn được thêm -1, -2 để thành sản phẩm riêng.", same))
    if dropped: warn.append(("Đã tách mã combo, quy đổi", "Không nằm trong file sản phẩm thường để tránh trùng mã.", dropped))
    bars = src["Barcode"].astype(str).str.strip().str.lower() if "Barcode" in src else pd.Series("", index=src.index)
    skus = src["Mã SKU*"].astype(str).str.strip()
    stock = src[list(names)].apply(pd.to_numeric, errors="coerce").lt(0).any(axis=1)
    groups = [("Mã vạch dùng nhiều lần", bars.ne("") & bars.duplicated(keep=False)),
              ("Tồn kho âm (sẽ chuyển thành 0)", stock),
              ("Mã hàng bị trùng", skus.ne("") & skus.duplicated(keep=False)),
              ("Thiếu mã hàng", skus.eq(""))]
    mask = stock.copy()
    for _, m in groups: mask |= m
    if len(err): mask.loc[[i - 2 for i in err["Dòng file gốc"]]] = True
    other = sum(1 for e in err.get("Lỗi", []) if any(w in e for w in ("chữ không dấu", "50", "khối lượng")))
    if other: warn.append(("Mã hàng, mã vạch hoặc đơn vị khối lượng chưa đúng chuẩn", "V3 có thể từ chối các dòng này.", other))
    bad = src[mask].copy(); bad.insert(0, "Dòng gốc", bad.index + 2)
    if "Barcode" in bad: bad = bad.sort_values("Barcode", kind="stable")
    return len(out), warn, [(t, int(m.sum())) for t, m in groups if m.sum()], bad, parts

def products_kv(src, raw=None):
    with tempfile.TemporaryDirectory() as t:
        p = pathlib.Path(t, "nguon.xlsx"); p.write_bytes(raw or xlsx(src))
        r = kiotviet.convert(str(p), str(pathlib.Path(t, "out")))
        if "error" in r: raise ValueError(r["error"])
        parts = {n: pathlib.Path(t, "out", n).read_bytes() for n in r["files"] if n.endswith(".xlsx")}
    warn = [(a, b, len(v) if isinstance(v, list) else v) for a, b, v in (
        ("Sản phẩm có nhiều phân loại (màu, cỡ)", f"Đã gộp thành {r.get('multi_groups')} sản phẩm có phiên bản.", r.get("multi_rows")),
        ("Sản phẩm trùng tên nhưng không liên kết", "Giữ thành sản phẩm riêng, đường dẫn thêm -1, -2. Muốn gộp thì liên kết hàng cùng loại trên KiotViet rồi xuất lại.", r.get("alias_dup_rows")),
        ("Tồn kho âm đã chuyển thành 0", "Theo quy tắc chuyển đổi.", r.get("stock_negative_to_zero")),
        ("Dòng quy đổi ngược", "Đã đổi đơn vị gốc để số lượng quy đổi lớn hơn 1.", r.get("reverse_rows")),
        ("Số lượng quy đổi đã làm tròn", "Nên đối chiếu lại các mã này.", r.get("rounded")),
        ("Quy đổi chưa nối được", "Không tìm thấy sản phẩm gốc.", r.get("pack_no_alias")),
        ("Combo thiếu thành phần", "Mã thành phần không có trong danh sách.", r.get("combo_components_missing")),
        ("Dòng bị bỏ qua", "Không đủ dữ liệu để chuyển.", r.get("rows_skipped"))) if v]
    keys = {" ".join(c.lower().split()) for c in src.columns}
    for need in ("Giá bán", "Giá vốn"):
        if need.lower() not in keys and not (need == "Giá bán" and "giá bán trước thuế" in keys):
            warn.append((f"File không có cột {need}", f"Cột {need.lower()} ở file V3 sẽ để trống. Hãy xuất lại file KiotViet có cột này.", None))
    main = next((b for n, b in parts.items() if "thuong" in n), None)
    if main:
        d = pd.read_excel(io.BytesIO(main))
        for col, title in (("Giá", "Sản phẩm giá bán trống hoặc bằng 0"), ("Giá vốn", "Sản phẩm giá vốn trống hoặc bằng 0")):
            n = int((d[col].isna() | d[col].eq(0)).sum()) if col in d else 0
            if n: warn.append((title, "Đối chiếu lại với file gốc trong phần xem trước.", n))
    return int(r.get("rows_thuong", 0)), warn, parts

def partners(src, job, v2):
    cols, rows, debt, notes = doitac.convert(src, job, v2)
    bad = doitac.wrong(src)
    stem = "khach_hang" if job == "Khách hàng" else "nha_cung_cap"
    parts = {stem + ".xlsx": doitac.light(rows, cols)}
    if debt and debt[1]: parts["cong_no_" + stem + ".xlsx"] = doitac.light(debt[1], debt[0], debt[2])
    warn = [n if isinstance(n, tuple) else ("Công nợ", n, None) for n in notes]
    none = sum(1 for o in rows if not (o.get("Phone(Liên hệ)", o.get("Điện thoại")) or o.get("Email")))
    if none: warn.append(("Không có cả số điện thoại lẫn email", "Sau khi nhập khó tra cứu.", none))
    errors = [("Số điện thoại hoặc email sai", len(bad))] if len(bad) else []
    return len(rows), warn, errors, bad, parts

st.set_page_config("Chuyển dữ liệu sang Ver 3", layout="wide")
st.markdown("""<style>
.stApp{background:linear-gradient(135deg,#d6ebff 0,#f2f6fc 35%,#f7f9fd 100%)}
[data-testid=stSidebar]{background:transparent}
[data-testid=stVerticalBlockBorderWrapper]{background:#fff;border-radius:16px}
.stButton button,.stDownloadButton button{border-radius:999px;white-space:nowrap}
</style>""", unsafe_allow_html=True)
st.sidebar.markdown("## :blue[Sapo]")
job = st.sidebar.radio("CÔNG VIỆC", ["Sản phẩm", "Khách hàng", "Nhà cung cấp", "Thư mục"])
st.sidebar.caption("Phiên bản 1.8")
ss = st.session_state; ss.setdefault("n", 0)
if job == "Thư mục":
    history_page(); st.stop()
v2 = st.radio("Chức năng", ["Sapo V2 → V3", "KiotViet → V3"], horizontal=True).startswith("Sapo")
uid = f"{job}{v2}{ss.n}"
title, b1, b2, b3 = st.columns([5, 2, 2, 1])
title.subheader(f"Chuyển danh sách {job.lower()} sang Ver 3")
if b1.button("Kiểm tra dữ liệu"): ss["seen" + uid] = True
slot = b2.empty()
if b3.button("↻"): ss.n += 1; st.rerun()
left, right = st.columns([3, 2])
files, names, cost, src, fid = {}, {}, "Bình quân các kho", None, uid
with left.container(border=True):
    st.markdown("**① Chọn file**")
    main = st.file_uploader(f"Danh sách {job.lower()} (bắt buộc)", ["xlsx", "csv"], key="m" + uid)
    if job == "Sản phẩm" and v2:
        for label, k in (("Danh sách combo", "combo"), ("Danh sách quy đổi", "quydoi")):
            f = st.file_uploader(label, ["xlsx", "csv"], key=k + uid)
            if f:
                d = read(f)
                if kind(d) == k: files[k] = d
                else: st.error(f"File này không phải {label.lower()}.")
if main:
    fid = uid + main.name + str(main.size)
    src = ss.get("src" + fid)
    if src is None: src = read(main)
if job == "Sản phẩm" and v2 and main:
    with left.container(border=True):
        st.markdown("**② Tên chi nhánh trên cửa hàng V3**")
        stocks = [c for c in src.columns if c.startswith("LC_") and c.endswith("_Tồn kho ban đầu*")]
        for c in stocks:
            short = c[3:].split("_Tồn kho")[0]
            names[c] = st.text_input(f"Kho {short}", short, key=c + uid).strip() or short
        if len(stocks) > 1: cost = st.selectbox("Giá vốn lấy theo", [cost] + [c[3:].split("_Tồn kho")[0] for c in stocks], key="g" + uid)
with right:
    if src is None: st.info("Chưa có kết quả. Hãy chọn file ở bước 1.")
    else:
        try:
            if job == "Sản phẩm" and kind(src) != ("v2" if v2 else "kiotviet"):
                raise ValueError("File không đúng nguồn đang chọn. Hãy đổi chức năng hoặc chọn file khác.")
            if job != "Sản phẩm": count, warn, errors, bad, parts = partners(src, job, v2)
            elif v2: count, warn, errors, bad, parts = products_v2(src, files, names, cost)
            else: (count, warn, parts), errors, bad = products_kv(src, main.getvalue() if main.name.lower().endswith(".xlsx") else None), [], None
            fname, data = bundle(parts)
            slot.download_button("Chuyển đổi", data, fname, type="primary", on_click=save_history, args=(fname, data, job, v2, count))
            card("Sẵn sàng chuyển đổi", f"{count} dòng sẽ đưa sang V3. Bấm Chuyển đổi để tải file.", tone="green")
            if ss.get("seen" + uid):
                st.markdown("**Xem trước file chuyển đổi (50 dòng đầu)**")
                for n, b in parts.items():
                    with st.expander(n, expanded="thuong" in n or len(parts) == 1):
                        st.dataframe(pd.read_excel(io.BytesIO(b), dtype=str).head(50).fillna(""), hide_index=True)
                if warn:
                    st.markdown("**Cảnh báo, không chặn chuyển đổi**")
                    for w in warn: card(*w, tone="blue")
                if errors:
                    st.markdown("**Nên sửa trước khi nhập**")
                    for t_, n in errors: card(t_, "Vẫn chuyển được theo quy tắc đã cung cấp.", n, "red")
                    quick_fix(src, bad, fid, "Cập nhật file " + ("SP" if job == "Sản phẩm" else "danh sách"))
        except ValueError as e: st.error(str(e))
        except Exception: st.error("Không đọc được file. Hãy xuất lại file từ phần mềm nguồn rồi thử lại.")
