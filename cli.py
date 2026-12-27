#!/usr/bin/env python3
"""Điều khiển bộ chuyển đổi bằng dòng lệnh (cho người hoặc AI).
In ra JSON. Mã thoát: 0 đạt, 1 dữ liệu còn lỗi, 2 sai lệnh hoặc sai file."""
import argparse, json, pathlib, sys, pandas as pd
import core, kiotviet, doitac

def done(code, **data):
    print(json.dumps(data, ensure_ascii=False, indent=2, default=str)); sys.exit(code)

def read(p):
    d = read_raw(p)
    d.columns = [" ".join(str(c).split()) for c in d.columns]
    return d[d.astype(str).apply(lambda c: c.str.strip()).ne("").any(axis=1)]

def read_raw(p):
    if str(p).lower().endswith(".csv"): return pd.read_csv(p, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    return pd.read_excel(p, dtype=str, keep_default_na=False)

def save(df, path):
    pathlib.Path(path).write_bytes(doitac.light(df.to_dict("records"), list(df.columns), "Sheet1"))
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
        job = "Khách hàng" if a.type == "kh" else "Nhà cung cấp"
        out.mkdir(parents=True, exist_ok=True)
        bad = doitac.wrong(d)
        cols, rows, debt, notes = doitac.convert(d, job, any(str(x).strip().endswith("*") for x in d.columns))
        res = {"so_dong": len(d), "dong_sai": len(bad), "ghi_chu": notes}
        if a.cmd == "convert":
            (out / f"{a.type}_sapo.xlsx").write_bytes(doitac.light(rows, cols))
            if debt and debt[1]: (out / f"cong_no_{a.type}.xlsx").write_bytes(doitac.light(debt[1], debt[0], debt[2]))
            res["thu_muc"] = str(out)
        done(1 if len(bad) else 0, **res)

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
    x, issues, dropped = core.v2_products(d, drop)
    res = {"so_dong": len(d), "da_loai": dropped, "dong_nen_xem": len(err) + len(issues)}
    if a.cmd == "check": done(1 if len(err) + len(issues) else 0, **res)
    names = dict(b.rpartition("=")[::2] for b in a.branch)
    if set(names) != set(stocks) or len(set(names.values())) != len(stocks) or not all(names.values()):
        done(2, loi="Cần --branch cho từng cột kho, tên không trùng", cot_kho=stocks)
    old = {c: c[3:].replace(" ban đầu*", "") for c in stocks} if len(stocks) > 1 else {c: "Cửa hàng chính_Tồn kho" for c in stocks}
    x = x.rename(columns={old[c]: f"{names[c]}_Tồn kho" for c in stocks})
    out.mkdir(parents=True, exist_ok=True)
    if a.quydoi:
        packs, res["quy_doi_thieu_alias"] = doitac.packsize(x, read(a.quydoi))
        (out / "san_pham_quy_doi_v3.xlsx").write_bytes(doitac.light(packs, doitac.PACK))
    done(0, file_ket_qua=save(x, out / "san_pham_v3.xlsx"), so_dong_ra=len(x), **res)

if __name__ == "__main__":
    try: main()
    except SystemExit: raise
    except Exception as e: done(2, loi=f"{type(e).__name__}: {e}")
