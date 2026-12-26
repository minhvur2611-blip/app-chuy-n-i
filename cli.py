#!/usr/bin/env python3
"""Điều khiển bộ chuyển đổi bằng dòng lệnh (cho người hoặc AI).
In ra JSON. Mã thoát: 0 đạt, 1 dữ liệu còn lỗi, 2 sai lệnh hoặc sai file."""
import argparse, json, pathlib, sys, pandas as pd
import core, kiotviet

def done(code, **data):
    print(json.dumps(data, ensure_ascii=False, indent=2, default=str)); sys.exit(code)

def read(p):
    if str(p).lower().endswith(".csv"): return pd.read_csv(p, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    return pd.read_excel(p, dtype=str, keep_default_na=False)

def save(df, path):
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        df.to_excel(w, index=False)
        for row in w.sheets["Sheet1"].iter_rows():
            for c in row:
                if c.data_type == "f": c.data_type = "s"
    return str(path)

def main():
    p = argparse.ArgumentParser()
    p.add_argument("cmd", choices=["info", "check", "convert"])
    p.add_argument("file")
    p.add_argument("--type", choices=["sp", "kh", "ncc"], default="sp")
    p.add_argument("--out", default="KQ")
    p.add_argument("--combo"); p.add_argument("--quydoi")
    p.add_argument("--branch", action="append", default=[], metavar="CỘT=TÊN")
    a = p.parse_args()
    d = read(a.file); k = core.kind(d); out = pathlib.Path(a.out)
    stocks = [c for c in d.columns if c.startswith("LC_") and c.endswith("_Tồn kho ban đầu*")]
    if a.cmd == "info":
        done(0, loai=k, so_dong=len(d), cot=list(d.columns), cot_kho=stocks)

    if a.type != "sp":
        err = core.check_contacts(d, "Khách hàng" if a.type == "kh" else "Nhà cung cấp")
        out.mkdir(parents=True, exist_ok=True)
        res = {"so_dong": len(d), "dong_can_kiem_tra": len(err)}
        if len(err): res["file_loi"] = save(err, out / "danh_sach_loi.xlsx")
        if a.cmd == "convert":
            cols = [next((c for n in names for c in d.columns if core.key(c) == n), None) for names in core.KEYS.values()]
            if not all(cols): done(2, loi="Không nhận ra đủ cột Tỉnh, Quận, Phường", **res)
            x = core.fix_address(d, *cols)
            res["dia_chi_chua_khop"] = int((x["Trạng thái địa chỉ"] == "Chưa đối chiếu").sum())
            res["file_ket_qua"] = save(x, out / "dia_chi_chuan_hoa.xlsx")
        done(1 if len(err) else 0, **res)

    if k == "kiotviet":
        if a.cmd == "check": done(0, ghi_chu="File KiotViet được soát trong lúc chuyển. Dùng convert.", so_dong=len(d))
        src = a.file
        out.mkdir(parents=True, exist_ok=True)
        if a.file.lower().endswith(".csv"): src = save(d, out / "nguon.xlsx")
        res = kiotviet.convert(str(src), str(out))
        done(2 if "error" in res else 0, bao_cao=res, thu_muc=str(out))
    if k != "v2": done(2, loi="Không nhận ra file sản phẩm V2 hoặc KiotViet")

    err = core.check_v2(d)
    drop = set()
    for path, col in ((a.combo, "Mã SKU của combo*"), (a.quydoi, "Mã SKU của sản phẩm quy đổi*")):
        if path: drop |= {core.s(v) for v in read(path)[col]} - {""}
    res = {"so_dong": len(d), "so_loi": len(err)}
    if not len(err):
        x, err, res["da_loai"] = core.v2_products(d, drop)
        res["so_loi"] = len(err)
    if len(err):
        out.mkdir(parents=True, exist_ok=True)
        done(1, file_loi=save(err, out / "danh_sach_loi.xlsx"), **res)
    if a.cmd == "check": done(0, **res)
    names = dict(b.rpartition("=")[::2] for b in a.branch)
    if set(names) != set(stocks) or len(set(names.values())) != len(stocks) or not all(names.values()):
        done(2, loi="Cần --branch cho từng cột kho, tên không trùng", cot_kho=stocks)
    old = {c: c[3:].replace(" ban đầu*", "") for c in stocks} if len(stocks) > 1 else {c: "Cửa hàng chính_Tồn kho" for c in stocks}
    x = x.rename(columns={old[c]: f"{names[c]}_Tồn kho" for c in stocks})
    out.mkdir(parents=True, exist_ok=True)
    done(0, file_ket_qua=save(x, out / "san_pham_v3.xlsx"), so_dong_ra=len(x), **res)

if __name__ == "__main__":
    try: main()
    except SystemExit: raise
    except Exception as e: done(2, loi=f"{type(e).__name__}: {e}")
