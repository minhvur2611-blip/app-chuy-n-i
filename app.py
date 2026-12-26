import re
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

from core import KEYS, key, kind, check_v2, check_contacts

def metrics(items):
    for col, (k, v) in zip(st.columns(len(items)), items): col.metric(k, v)

def products(files, box):
    found = {}
    for f in files:
        d = read(f); k = kind(d)
        if not k or k in found:
            box.error(f"{f.name}: " + ("trùng loại với file khác" if k else "không nhận ra loại file")); return
        found[k] = (f, d)
        box.success(f"{f.name}: " + {"v2": "Sản phẩm Sapo V2", "kiotviet": "Sản phẩm KiotViet", "combo": "Combo V2", "quydoi": "Quy đổi V2"}[k])
    if ("v2" in found) == ("kiotviet" in found):
        box.warning("Cần đúng một file sản phẩm chính (V2 hoặc KiotViet)."); return
    if "v2" in found:
        drop = set()
        for k, col in (("combo", "Mã SKU của combo*"), ("quydoi", "Mã SKU của sản phẩm quy đổi*")):
            if k in found: drop |= {core.s(v) for v in found[k][1][col]} - {""}
        src = found["v2"][1]
        out, err, dropped = core.v2_products(src, drop)
        with box:
            metrics([("Dòng nguồn", len(src)), ("Đầu ra", len(out)), ("Đã loại", dropped), ("Cần kiểm tra", len(err))])
            used = {"Tên sản phẩm*", "Mã SKU*", "Đơn vị", "Số ngày cảnh báo hết hạn", "PL_Giá bán lẻ", "Hình thức quản lý sản phẩm", *core.SAME}
            st.warning("Cột chưa ánh xạ: " + (", ".join(c for c in src.columns if c not in used and not c.startswith("LC_")) or "không có"))
            st.dataframe(out.head(100).astype(str))
            st.download_button("Tải file Sapo V3", xlsx(out), "san_pham_v3.xlsx", type="primary")
            if len(err): st.download_button("Tải danh sách lỗi", xlsx(err), "loi_v2.xlsx")
        return
    f, d = found["kiotviet"]
    with box, tempfile.TemporaryDirectory() as t:
        p = pathlib.Path(t, "nguon.xlsx"); p.write_bytes(xlsx(d) if f.name.lower().endswith(".csv") else f.getvalue())
        res = kiotviet.convert(str(p), str(pathlib.Path(t, "out")))
        if "error" in res: st.error(res["error"]); return
        z = io.BytesIO()
        with zipfile.ZipFile(z, "w") as zf:
            for x in sorted(pathlib.Path(t, "out").iterdir()):
                zf.write(x, x.name)
                if x.suffix == ".xlsx":
                    st.caption(x.name); st.dataframe(pd.read_excel(x, dtype=str).head(50))
        st.download_button("Tải bộ file Sapo V3 (.zip)", z.getvalue(), "kiotviet_v3.zip", type="primary")
        with st.expander("Báo cáo chi tiết"): st.json(res)

def contacts(f, box):
    src = read(f)
    cols = [next((c for n in names for c in src.columns if key(c) == n), None) for names in KEYS.values()]
    with box:
        if not all(cols):
            st.warning("Không tự nhận ra đủ cột địa chỉ, hãy chọn cột còn thiếu.")
            cols = [c or st.selectbox(label, list(src.columns), index=None) for c, label in zip(cols, KEYS)]
        if not all(cols) or len(set(cols)) < 3: return
        st.caption("Cột địa chỉ: " + " · ".join(cols))
        out = core.fix_address(src, *cols)
        bad = out[out["Trạng thái địa chỉ"] == "Chưa đối chiếu"]
        lv = out["Cấp địa chỉ"].value_counts()
        metrics([("Tổng dòng", len(out)), ("2 cấp", int(lv.get("2 cấp", 0))), ("3 cấp", int(lv.get("3 cấp", 0))), ("Chưa khớp", len(bad))])
        st.dataframe(out.head(100))
        st.download_button("Tải file đã chuẩn hóa", xlsx(out), "dia_chi_chuan_hoa.xlsx", type="primary")
        if len(bad): st.download_button("Tải dòng cần kiểm tra", xlsx(bad), "dia_chi_loi.xlsx")

def card(title, detail, count=None):
    with st.container(border=True):
        a, b = st.columns([5, 1])
        a.markdown(f"**{title}**"); a.caption(detail)
        if count is not None: b.markdown(f"**{count:,}**".replace(",", "."))

def error_block(err, label):
    if len(err):
        st.warning(f"{len(err)} dòng {label}")
        st.dataframe(err, hide_index=True)

def partners(src, job, v2, main):
    cols, rows, debt, notes = doitac.convert(src, job, v2)
    bad = doitac.wrong(src)
    who = "khách" if job == "Khách hàng" else "nhà cung cấp"
    name = next((c for c in src.columns if key(c) in ("tenkhachhang", "tennhacungcap")), None)
    named = int(src[name].astype(str).str.strip().ne("").sum()) if name else 0
    st.success(f"**Đọc được {len(src)} dòng, {named} {who}.** File V3 có {len(rows)} dòng.")
    stem = "khach_hang" if job == "Khách hàng" else "nha_cung_cap"
    st.download_button("Tải file nhập Sapo V3", doitac.light(rows, cols), stem + "_sapo.xlsx", type="primary")
    if debt and debt[1]: st.download_button(f"Tải file công nợ ({len(debt[1])} dòng)", doitac.light(debt[1], debt[0], debt[2]), "cong_no_" + stem + "_sapo.xlsx")
    st.markdown("#### Cần biết trước khi nhập")
    none = sum(1 for o in rows if not (o.get("Phone(Liên hệ)", o.get("Điện thoại")) or o.get("Email")))
    if none: card("Không có cả số điện thoại lẫn email", "Sau khi nhập khó tra cứu và đối chiếu.", none)
    for n in notes:
        if isinstance(n, tuple): card(*n)
        else: card("Công nợ", n)
    if len(bad):
        card("SĐT hoặc email sai định dạng", "Không cần sửa để tải file. Khách không nợ giữ số gốc.", len(bad))
        with st.expander("Xem các dòng"):
            st.dataframe(bad[[c for c in ("Dòng gốc", "Lỗi", "Điện thoại", "Email") if c in bad]], hide_index=True)

st.set_page_config("Chuyển dữ liệu sang Ver 3", layout="wide")
st.markdown("""<style>
.stApp{background:linear-gradient(135deg,#d6ebff 0,#f2f6fc 35%,#f7f9fd 100%)}
[data-testid=stSidebar]{background:transparent}
[data-testid=stVerticalBlockBorderWrapper]{background:#fff;border-radius:16px}
.stButton button,.stDownloadButton button{border-radius:999px}
</style>""", unsafe_allow_html=True)
st.sidebar.markdown("## :blue[Sapo]")
job = st.sidebar.radio("CÔNG VIỆC", ["Sản phẩm", "Khách hàng", "Nhà cung cấp"])
st.sidebar.caption("Phiên bản 1.5")
ss = st.session_state
ss.setdefault("n", 0)
source = st.radio("Chức năng", ["Sapo V2 → V3", "KiotViet → V3"], horizontal=True)
v2 = source.startswith("Sapo")
uid = f"{job}-{source}-{ss.n}"
title, b1, b2 = st.columns([5, 2, 1])
title.subheader(f"Chuyển danh sách {job.lower()} sang Ver 3")
if b2.button("↻ Làm lại"): ss.n += 1; ss.pop("done", None); st.rerun()
left, right = st.columns([3, 2])
files, extra = [], []
with left:
    with st.container(border=True):
        st.markdown("**① Chọn file " + ("xuất từ V2" if v2 else "xuất từ KiotViet") + "**")
        main = st.file_uploader(f"Danh sách {job.lower()} (bắt buộc)", ["xlsx", "csv"], key="m" + uid)
        if job == "Sản phẩm" and v2:
            for label, k in (("Danh sách combo", "combo"), ("Danh sách quy đổi", "quydoi")):
                f = st.file_uploader(label, ["xlsx", "csv"], key=k + uid)
                if f: extra.append((k, f))
src = read(main) if main else None
problem = None
if main and job == "Sản phẩm":
    want = "v2" if v2 else "kiotviet"
    if kind(src) != want: problem = "File không đúng nguồn của chức năng đang chọn. Kiểm tra lại file hoặc đổi chức năng."
    for k, f in extra:
        d = read(f)
        if kind(d) != k: problem = f"{f.name}: không đúng loại file."
        files.append((k, d))
names, cost = {}, "Bình quân các kho"
if job == "Sản phẩm" and v2:
    with left.container(border=True):
        st.markdown("**② Khai báo chi nhánh trên cửa hàng V3**")
        stocks = [c for c in src.columns if c.startswith("LC_") and c.endswith("_Tồn kho ban đầu*")] if main else []
        if not stocks: st.caption("Chọn file ở bước 1, app tự đọc kho trong file.")
        for c in stocks:
            default = c[3:].split("_Tồn kho")[0]
            names[c] = st.text_input(c, default, key=c + uid).strip()
        if len(stocks) > 1:
            cost = st.selectbox("Giá vốn lấy theo", [cost] + [c[3:].split("_Tồn kho")[0] for c in stocks], key="g" + uid)
    if names and (not all(names.values()) or len(set(names.values())) < len(names)):
        problem = "Tên chi nhánh đang trống hoặc bị trùng."
sig = (uid, main.name if main else None, main.size if main else 0, tuple(f.size for _, f in extra))
with right.container(border=True):
    if not main: st.info("Chưa có kết quả. Chọn file ở bước 1, app chuyển ngay.")
    elif problem: st.error(problem)
    else:
        try:
            if job != "Sản phẩm": partners(src, job, v2, main)
            elif v2:
                err = check_v2(src)
                if len(err): error_block(err, "nên xem lại (vẫn chuyển được)")
                if True:
                    drop = set()
                    for k, d in files:
                        drop |= {core.s(v) for v in d["Mã SKU của combo*" if k == "combo" else "Mã SKU của sản phẩm quy đổi*"]} - {""}
                    costs = [c for c in src.columns if c.startswith("LC_") and c.endswith("_Giá vốn khởi tạo*")]
                    differ = sum(len({core.s(v) for v in r} - {""}) > 1 for r in src[costs].values)
                    if differ: st.warning(f"{differ} dòng có giá vốn khác nhau giữa các kho.")
                    use = src if cost == "Bình quân các kho" else src.drop(columns=[c for c in costs if c != f"LC_{cost}_Giá vốn khởi tạo*"])
                    out, issues, dropped = core.v2_products(use, drop)
                    if len(issues): error_block(issues, "lỗi số liệu (vẫn chuyển được)")
                    if True:
                        if len(names) > 1: out = out.rename(columns={f"{c[3:].replace(' ban đầu*', '')}": f"{n}_Tồn kho" for c, n in names.items()})
                        elif names: out = out.rename(columns={"Cửa hàng chính_Tồn kho": f"{next(iter(names.values()))}_Tồn kho"})
                        metrics([("Dòng nguồn", len(src)), ("Đầu ra", len(out)), ("Đã loại", dropped)])
                        qd = dict(files).get("quydoi")
                        if qd is not None:
                            packs, missing = doitac.packsize(out, qd)
                            if missing: st.warning(f"{missing} dòng quy đổi không tìm được Alias theo SKU tham chiếu")
                            st.download_button(f"Tải file quy đổi ({len(packs)} dòng)", doitac.light(packs, doitac.PACK), "san_pham_quy_doi_v3.xlsx")
                        st.dataframe(out.head(100).astype(str))
                        st.download_button("Chuyển đổi và tải file V3", xlsx(out), "san_pham_v3.xlsx", type="primary")
            else:
                products([main], st.container())
        except Exception as e: st.error(f"Không xử lý được file: {e}")
