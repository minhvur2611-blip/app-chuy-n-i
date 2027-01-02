import re, os, datetime
import io, zipfile, tempfile, pathlib, pandas as pd, streamlit as st
import core, kiotviet, doitac, capnhat, sys, subprocess

class LocalFile(io.BytesIO):
    """File chọn thẳng trên máy: biết đường dẫn nên ghi ngược được."""
    def __init__(self, path):
        data = pathlib.Path(path).read_bytes(); super().__init__(data)
        self.path, self.name, self.size = str(path), pathlib.Path(path).name, len(data)

def pick_file():
    code = "import tkinter as tk,tkinter.filedialog as f;r=tk.Tk();r.withdraw();r.attributes('-topmost',1);print(f.askopenfilename(filetypes=[('Excel','*.xlsx')]))"
    out = subprocess.run([sys.executable, "-c", code], capture_output=True, encoding="utf-8", env={**os.environ, "PYTHONIOENCODING": "utf-8"})
    return out.stdout.strip()

def read(f, name=None):
    if name: f.name = name
    return clean(read_raw(f))

def clean(d):
    d.columns = [" ".join(str(c).split()) for c in d.columns]
    if any(c in d.columns for c in ("Mã SKU*", "Mã SKU của combo*", "Mã SKU của sản phẩm quy đổi*", "Tên khách hàng *", "Tên nhà cung cấp *")): d = core.bare_input(d.copy())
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

RESULT = pathlib.Path(__file__).resolve().parent / "ket_qua"
LOCAL = hasattr(os, "startfile")  # chạy trên máy Windows mới mở được file, thư mục

def quick_fix(src, rows, fid, label, folder, origin=None):
    """Không bắt buộc. rows: các dòng cần sửa, có cột Dòng gốc."""
    st.markdown(f"**Sửa nhanh — {label.replace('Cập nhật file ', 'file ')}** (không bắt buộc)")
    path = folder / "file_loi_de_sua.xlsx"
    if origin and LOCAL:
        with st.container(border=True):
            st.caption("Bấm Mở file, sửa các dòng lỗi, Lưu và đóng Excel, rồi bấm Cập nhật. Xoá hẳn một dòng ở đây thì dòng đó bị xoá khỏi file gốc. App tự chép một bản lùi trước khi ghi.")
            st.caption(f"File lỗi: {path}")
            st.caption(f"Ghi về: {origin}")
            a, b, c = st.columns([2, 1, 2])
            a.markdown(f"{len(rows)} dòng cần xem")
            if b.button("Mở file"):
                folder.mkdir(parents=True, exist_ok=True)
                if not path.exists(): capnhat.export(rows, path, origin)
                os.startfile(path)
            if c.button(label, type="primary"):
                if not path.exists(): st.warning("Hãy bấm Mở file và sửa trước.")
                else:
                    try:
                        n, d, backup = capnhat.apply(origin, path); path.unlink()
                        st.session_state["msg"] = f"Đã cập nhật file gốc: {n} ô, xoá {d} dòng. Bản lùi: {backup.name}"
                        st.rerun()
                    except PermissionError: st.error("File đang mở trong Excel. Hãy lưu, đóng Excel rồi bấm lại.")
                    except ValueError as e: path.unlink(); st.error(str(e))
        return
    def apply(fixed):
        new = doitac.apply(src, fixed)
        folder.mkdir(parents=True, exist_ok=True)
        (folder / "file_goc_da_cap_nhat.xlsx").write_bytes(xlsx(new))
        ss = st.session_state; ss["src" + fid] = new; ss.pop("done" + fid, None)
    try:
        if LOCAL:
            st.caption(f"Bấm Mở file lỗi, sửa trong Excel, bấm Lưu, rồi bấm {label}. Không sửa thì bấm Chuyển đổi luôn.")
            st.caption(f"Thư mục: {folder}")
            a, b, c = st.columns(3)
            if a.button("Mở file lỗi"):
                folder.mkdir(parents=True, exist_ok=True)
                if not path.exists(): capnhat.export(rows, path)
                os.startfile(path)
            if b.button("Mở thư mục"):
                folder.mkdir(parents=True, exist_ok=True); os.startfile(folder)
            if c.button(label, type="primary"):
                if not path.exists(): st.warning("Hãy bấm Mở file lỗi và sửa trước.")
                else:
                    apply(read(io.BytesIO(path.read_bytes()), path.name)); path.unlink(); st.rerun()
        else:
            st.caption("Tải các dòng cần sửa, sửa xong tải lên lại. Không sửa thì bấm Chuyển đổi luôn.")
            folder.mkdir(parents=True, exist_ok=True); capnhat.export(rows, path)
            st.download_button("Tải file lỗi", path.read_bytes(), path.name); path.unlink()
            up = st.file_uploader("Tải lên file đã sửa", ["xlsx"], key="fx" + fid)
            if up and st.button(label): apply(read(up)); st.rerun()
    except PermissionError:
        st.error("File đang mở trong Excel. Hãy lưu, đóng Excel rồi bấm lại.")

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
    if "combo" in files:
        combos, total = doitac.combo(out, files["combo"])
        parts["san_pham_combo.xlsx"] = doitac.light(combos, doitac.COMBO, "Mẫu file nhập combo")
        warn.append(("Đã tạo file combo", "Nhập lên Sapo sau file sản phẩm thường và quy đổi.", total))
        have = set(out["Mã SKU"].astype(str))
        if "quydoi" in files: have |= {core.s(v) for v in files["quydoi"]["Mã SKU của sản phẩm quy đổi*"]}
        lost = sum(1 for r in combos if r["SKU tham chiếu"] not in have)
        if lost: warn.append(("Thành phần combo không tìm thấy", "Mã sản phẩm con không có trong file thường hay quy đổi. Sapo có thể từ chối.", lost))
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

def check_kv(src):
    col = lambda c: src[c].astype(str).str.strip() if c in src else pd.Series("", index=src.index)
    code, bar, stock = col("Mã hàng"), col("Mã vạch").str.lower(), pd.to_numeric(col("Tồn kho"), errors="coerce")
    groups = [("Mã hàng trống hoặc trùng", code.eq("") | code.duplicated(keep=False)),
              ("Mã vạch dùng nhiều lần", bar.ne("") & bar.duplicated(keep=False)),
              ("Tồn kho âm (sẽ chuyển thành 0)", stock.lt(0)),
              ("Chưa có giá bán", col("Giá bán").eq("") if "Giá bán" in src else pd.Series(False, index=src.index))]
    mask = pd.Series(False, index=src.index)
    for _, m in groups: mask |= m
    bad = src[mask].copy(); bad.insert(0, "Dòng gốc", bad.index + 2)
    return [(n, int(m.sum())) for n, m in groups if m.sum()], bad

def products_kv(src, raw=None):
    with tempfile.TemporaryDirectory() as t:
        p = pathlib.Path(t, "nguon.xlsx"); p.write_bytes(raw or xlsx(src))
        r = kiotviet.convert(str(p), str(pathlib.Path(t, "out")))
        if "error" in r: raise ValueError(r["error"])
        parts = {n: doitac.tidy(pathlib.Path(t, "out", n).read_bytes()) for n in r["files"] if n.endswith(".xlsx")}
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

def show_preview(parts):
    st.markdown("#### Xem trước (50 dòng đầu)")
    every = st.toggle("Xem tất cả cột")
    data = {n: pd.read_excel(io.BytesIO(b), dtype=str).fillna("") for n, b in parts.items()}
    label = lambda n: next((v for k, v in (("quy_doi", "Quy đổi"), ("packsize", "Quy đổi"), ("combo", "Combo"), ("cong_no", "Công nợ"), ("thuong", "Thường")) if k in n), "Danh sách")
    for tab, (n, d) in zip(st.tabs([f"{label(n)} ({len(d)} dòng)" for n, d in data.items()]), data.items()):
        with tab:
            d = d.copy(); name = "Tên sản phẩm*"
            values = [c for c in d.columns if c.startswith("Giá trị thuộc tính")]
            if values: d.insert(0, "Phân loại", d[values].apply(lambda r: " / ".join(x for x in r if x), axis=1))
            if "thuong" in n and name in d and "Đường dẫn/Alias" in d:
                # chỉ để xem: file tải về vẫn để trống tên ở dòng phiên bản
                parent = d[name].where(d[name] != "").ffill().fillna("")
                variant = (d[name] == "") & (d["Đường dẫn/Alias"] == "")
                d.loc[variant, name] = "↳ phiên bản của " + parent[variant]
            first = [c for c in ("Mã SKU", name, "Tên sản phẩm", "Tên khách hàng", "SKU tham chiếu", "Số lượng*", "Đơn vị tính*", "Phân loại", "Giá", "Giá bán", "Giá vốn") if c in d]
            first += [c for c in d.columns if c.endswith("_Tồn kho")]
            if first: d = d[first + ([c for c in d.columns if c not in first] if every else [])]
            d = d.head(50)
            gray = lambda v: "color:#6b7280" if str(v).startswith("↳") else ""
            st.dataframe(d.style.map(gray), height=420, hide_index=True, use_container_width=True)

st.set_page_config("Chuyển dữ liệu sang Ver 3", layout="wide")
st.markdown("""<style>
.stApp{background:linear-gradient(135deg,#d6ebff 0,#f2f6fc 35%,#f7f9fd 100%)}
[data-testid=stSidebar]{background:transparent}
[data-testid=stVerticalBlockBorderWrapper]{background:#fff;border-radius:16px}
.stButton button,.stDownloadButton button{border-radius:999px;white-space:nowrap;min-height:48px;font-size:15px}
.stButton button:disabled{background:#e5e9f0;color:#4b5563;border-color:#c3ccd9;opacity:1}
p,label,[data-testid=stCaptionContainer]{font-size:14px}
/* hai ô chọn nguồn */
.st-key-nguon [role=radiogroup]{gap:16px}
.st-key-nguon [role=radiogroup] label{flex:1;justify-content:center;background:#fff;border:2px solid #cfdbea;border-radius:16px;padding:18px;margin:0}
.st-key-nguon label:has(input:checked){background:#005bbf;border-color:#005bbf}
.st-key-nguon label:has(input:checked) p{color:#fff}
.st-key-nguon label p{font-size:19px;font-weight:700}
.st-key-nguon label>div>div:first-child:not([data-testid=stMarkdownContainer]),[data-testid=stSidebar] [role=radiogroup] label>div>div:first-child:not([data-testid=stMarkdownContainer]){display:none}
/* menu trái */
[data-testid=stSidebar] [role=radiogroup] label{width:100%;padding:11px 14px;border-radius:12px}
[data-testid=stSidebar] label:has(input:checked){background:#005bbf}
[data-testid=stSidebar] label:has(input:checked) p{color:#fff;font-weight:700}
.st-key-filechinh [data-testid=stFileUploaderDropzone]{min-height:130px;border:2px dashed #005bbf;background:#eef5ff}
.st-key-filechinh label p{font-size:18px;font-weight:700;color:#005bbf}
/* cột kết quả đứng yên khi cuộn */
[data-testid=stColumn]:has(>div .st-key-ketqua){position:sticky;top:3.5rem;align-self:flex-start;max-height:calc(100vh - 4rem);overflow-y:auto}
</style>""", unsafe_allow_html=True)
st.sidebar.markdown("## :blue[Sapo]")
job = st.sidebar.radio("CÔNG VIỆC", ["Sản phẩm", "Khách hàng", "Nhà cung cấp", "Thư mục"],
    format_func=lambda x: {"Sản phẩm": ":material/inventory_2:", "Khách hàng": ":material/group:", "Nhà cung cấp": ":material/local_shipping:", "Thư mục": ":material/folder_open:"}[x] + "  " + x)
st.sidebar.caption("Phiên bản 3.0")
ss = st.session_state; ss.setdefault("n", 0)
if job == "Thư mục":
    history_page(); st.stop()
v2 = st.container(key="nguon").radio("Chức năng", ["Sapo V2 → V3", "KiotViet → V3"], horizontal=True, label_visibility="collapsed").startswith("Sapo")
uid = f"{job}{v2}{ss.n}"
st.subheader(f"Chuyển danh sách {job.lower()} sang Ver 3")
left, right = st.columns([3, 2])
files, names, cost, src, fid = {}, {}, "Bình quân các kho", None, uid
with left.container(border=True):
    st.markdown("**① Chọn file**")
    main = st.container(key="filechinh").file_uploader(f"Kéo file Excel vào đây · danh sách {job.lower()} (bắt buộc)", ["xlsx", "csv"], key="m" + uid)
    if LOCAL:
        if st.button("Chọn tệp trên máy (cập nhật được thẳng file gốc)"):
            p = pick_file()
            if p: ss["path" + uid] = p
        p = ss.get("path" + uid)
        if p and pathlib.Path(p).is_file():
            main = LocalFile(p); st.caption(f"Đang dùng: {p}")
    if ss.get("msg"): st.success(ss.pop("msg"))
    if job == "Sản phẩm" and v2:
        more = st.expander("Thêm file combo, quy đổi (không bắt buộc)")
        for label, k in (("Danh sách combo", "combo"), ("Danh sách quy đổi", "quydoi")):
            f = more.file_uploader(label, ["xlsx", "csv"], key=k + uid)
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
with left:
    b1, b2, b3 = st.columns([3, 3, 1])
    if b1.button("Kiểm tra dữ liệu", disabled=src is None, use_container_width=True): ss["seen" + uid] = True
    slot = b2.empty()
    slot.button("Chuyển đổi", disabled=True, use_container_width=True, key="off")
    if b3.button("↻", help="Làm lại"): ss.n += 1; st.rerun()
preview = None
with right.container(key="ketqua"):
    if src is None: st.info("Chưa có kết quả. Hãy chọn file ở bước 1.")
    else:
        try:
            if job == "Sản phẩm" and kind(src) != ("v2" if v2 else "kiotviet"):
                raise ValueError("File không đúng nguồn đang chọn. Hãy đổi chức năng hoặc chọn file khác.")
            if job != "Sản phẩm": count, warn, errors, bad, parts = partners(src, job, v2)
            elif v2: count, warn, errors, bad, parts = products_v2(src, files, names, cost)
            else: (count, warn, parts), (errors, bad) = products_kv(src, main.getvalue() if main.name.lower().endswith(".xlsx") and ss.get("src" + fid) is None else None), check_kv(src)
            folder = RESULT / f"{pathlib.Path(main.name).stem[:40]}_{main.size}"
            if slot.button("Chuyển đổi", type="primary", use_container_width=True):
                folder.mkdir(parents=True, exist_ok=True)
                for n, b in parts.items():
                    (folder / n).write_bytes(b); save_history(n, b, job, v2, count)
                    (folder / n).with_suffix(".csv").write_bytes(doitac.to_csv(b))
                ss["done" + fid] = True
            if ss.get("done" + fid):
                with st.container(border=True):
                    st.markdown("**:green[Đã chuyển đổi xong]**")
                    if LOCAL: st.caption(f"File đã lưu tại: {folder}")
                    for n, b in parts.items():
                        x, y = st.columns([3, 2])
                        x.download_button(f"Tải {n}", b, n, key="dl" + n, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                        y.download_button("Tải CSV", doitac.to_csv(b), n[:-5] + ".csv", key="csv" + n, mime="text/csv")
                    st.caption("Nhập lên Sapo thì dùng file .xlsx. Mở CSV bằng Excel có thể mất số 0 ở đầu số điện thoại, mã vạch.")
                    if LOCAL and st.button("Mở thư mục kết quả"): os.startfile(folder)
            card("Sẵn sàng chuyển đổi", f"{count} dòng sẽ đưa sang V3. Bấm Chuyển đổi để tải file.", tone="green")
            if ss.get("seen" + uid):
                preview = parts
                if warn:
                    st.markdown("**Cảnh báo, không chặn chuyển đổi**")
                    for w in warn: card(*w, tone="blue")
                if errors:
                    st.markdown("**Nên sửa trước khi nhập**")
                    for t_, n in errors: card(t_, "Vẫn chuyển được theo quy tắc đã cung cấp.", n, "red")
                    quick_fix(src, bad, fid, "Cập nhật file " + ("SP" if job == "Sản phẩm" else "danh sách"), RESULT / f"{pathlib.Path(main.name).stem[:40]}_{main.size}", getattr(main, "path", None))
        except ValueError as e: st.error(str(e))
        except Exception: st.error("Không đọc được file. Hãy xuất lại file từ phần mềm nguồn rồi thử lại.")
if preview:
    show_preview(preview)
