import csv
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import datetime, timedelta

SCRATCH = r"C:\Users\K\.gemini\antigravity\brain\fedb68f0-1620-4c50-abbe-e029b927ca6e\scratch"
OUT_DIR = r"c:\Users\K\Documents\1\out_766"
BASE_TT = r"C:\Users\K\Documents\1\766_DVCQG\766\Thanh toán trực tuyến"
TDGQ_DIR = r"C:\Users\K\Documents\1\766_DVCQG\766\Tiến độ giải quyết"
TTHC_DIR = r"c:\Users\K\Documents\1\TTHC"
CHITIET_OUT_DIR = os.path.join(BASE_TT, "ChiTiet_DuLieuTinh")

sys.path.append(SCRATCH)
import extract_766_province as exp  # noqa: E402
import build_766_tdgq_reports as b766  # noqa: E402
import apply_agency_tree_to_reports as aat  # noqa: E402

EXCEL_EPOCH = datetime(1899, 12, 30)


def fmt_dt(v: str) -> str:
    if not v or v in ("—", "-"):
        return v
    try:
        n = float(v)
        if 40000 < n < 60000:
            return (EXCEL_EPOCH + timedelta(days=n)).strftime("%Y-%m-%d %H:%M:%S")
    except ValueError:
        pass
    return v


def col_i(ref: str) -> int:
    idx = 0
    for ch in ref:
        if ch.isalpha():
            idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx - 1


def read_xlsx_sheet(fp: str, sheet_target: str = "xl/worksheets/sheet1.xml", min_row: int = 5, ncols: int = 8) -> list[list[str]]:
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    v_t, is_t, t_t, row_t, si_t = f"{{{ns}}}v", f"{{{ns}}}is", f"{{{ns}}}t", f"{{{ns}}}row", f"{{{ns}}}si"
    rows = []
    with zipfile.ZipFile(fp, "r") as z:
        sst = []
        if "xl/sharedStrings.xml" in z.namelist():
            with z.open("xl/sharedStrings.xml") as sf:
                for _, el in ET.iterparse(sf, events=("end",)):
                    if el.tag == si_t:
                        sst.append("".join(x.text or "" for x in el.iter(t_t)))
                        el.clear()
        with z.open(sheet_target) as f:
            for _, el in ET.iterparse(f, events=("end",)):
                if el.tag == row_t:
                    rn = int(el.attrib.get("r", "0"))
                    if rn >= min_row:
                        vals = [""] * ncols
                        for c in el:
                            ci = col_i(c.attrib.get("r", ""))
                            if 0 <= ci < ncols:
                                ct = c.attrib.get("t")
                                if ct == "s":
                                    vel = c.find(v_t)
                                    if vel is not None and vel.text is not None:
                                        vals[ci] = sst[int(vel.text)]
                                elif ct == "inlineStr":
                                    isel = c.find(is_t)
                                    if isel is not None:
                                        vals[ci] = "".join(x.text or "" for x in isel.iter(t_t))
                                else:
                                    vel = c.find(v_t)
                                    if vel is not None and vel.text is not None:
                                        vals[ci] = vel.text
                        if any(v.strip() for v in vals):
                            rows.append(vals)
                    el.clear()
    return rows


def safe_write_multisheet(sheets: list[dict], out_path: str) -> str:
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    tmp = f"{out_path}.tmp"
    exp.write_multisheet_xlsx(sheets, tmp)
    try:
        os.replace(tmp, out_path)
        return out_path
    except PermissionError:
        stem, ext = os.path.splitext(out_path)
        fallback = f"{stem}_capnhat{ext}"
        os.replace(tmp, fallback)
        return fallback


def safe_write_large_single(sheet_name: str, headers: list[str], widths: list[int], rows: list[list], out_path: str) -> str:
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    try:
        b766.write_large_single_sheet_xlsx(sheet_name, headers, widths, rows, out_path)
        return out_path
    except PermissionError:
        stem, ext = os.path.splitext(out_path)
        fallback = f"{stem}_capnhat{ext}"
        b766.write_large_single_sheet_xlsx(sheet_name, headers, widths, rows, fallback)
        return fallback


def pct_str(num: int, den: int) -> str:
    if den <= 0:
        return "0.00%"
    return f"{num * 100 / den:.2f}%"


def main() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")

    tree = json.load(open(os.path.join(SCRATCH, "agency_tree_60b87fb5.json"), encoding="utf-8"))
    cat = tree["catalog_by_code"]
    name_to_code = {v["name"].strip(): c for c, v in cat.items() if v.get("name")}

    ct_rows = list(csv.DictReader(open(os.path.join(OUT_DIR, "chi_tiet_ho_so.csv"), encoding="utf-8-sig", newline="")))
    lv_map = {r["MaHoSo"].strip(): r for r in csv.DictReader(open(os.path.join(OUT_DIR, "DanhSach_LuuVet_XuLy_29-11-2026.csv"), encoding="utf-8-sig", newline=""))}
    tinfo = json.load(open(os.path.join(SCRATCH, "tthc_status_e1_nhom6.json"), encoding="utf-8"))
    meta_48 = json.load(open(os.path.join(SCRATCH, "meta_48_closed_tthc.json"), encoding="utf-8"))
    proc_common = json.load(open(os.path.join(SCRATCH, "cache_766_procedures.json"), encoding="utf-8")).get("byCode2", {})
    proc_all_3121 = json.load(open(os.path.join(SCRATCH, "cache_all_active_procedures_3121.json"), encoding="utf-8"))

    cong_457 = {
        r[1].strip()
        for r in read_xlsx_sheet(os.path.join(TDGQ_DIR, "ChiTiet", "Tổng số hồ sơ.xlsx"), min_row=8, ncols=8)
        if r[1].strip()
    }

    active_by_c2 = {}
    for p in proc_all_3121:
        raw = (p.get("code") or "").strip()
        if not raw:
            continue
        parts = raw.split(".")
        c2 = f"{parts[0]}.{parts[1]}" if len(parts) >= 2 else raw
        if c2 not in active_by_c2:
            active_by_c2[c2] = p

    # Load 175 Payment Sync Logs
    pay_recs = json.load(open(os.path.join(SCRATCH, "cache_175_payment.json"), encoding="utf-8"))
    tyc_ec0 = {}
    tyc_fail = {}
    dbtt_ec0 = {}
    for r in pay_recs:
        c = r["code"]
        if not c:
            continue
        if r["svc"] == "TaoYeuCauThucHienNghiaVuTaiChinhBN":
            if r["ec"] == "0" and not r["has_err"]:
                tyc_ec0[c] = r
            else:
                tyc_fail[c] = r
        elif r["svc"] == "DongBoThongTinThanhToanDVC":
            if r["ec"] == "0" and not r["has_err"]:
                dbtt_ec0[c] = r

    # Load Cổng DVCQG Tổng hợp.xlsx & Tỷ lệ hồ sơ thanh toán trực tuyến
    th_fp = os.path.join(BASE_TT, "Tổng hợp.xlsx")
    sh_th = read_xlsx_sheet(th_fp, "xl/worksheets/sheet1.xml", min_row=5, ncols=7)
    sh_61 = read_xlsx_sheet(th_fp, "xl/worksheets/sheet2.xml", min_row=5, ncols=8)
    sh_62 = read_xlsx_sheet(th_fp, "xl/worksheets/sheet3.xml", min_row=5, ncols=6)

    sub_dir = os.path.join(BASE_TT, "Tỷ lệ hồ sơ thanh toán trực tuyến")
    all_nvtc_rows = read_xlsx_sheet(os.path.join(sub_dir, "Tổng số hồ sơ phát sinh nghĩa vụ tài chính.xlsx"), min_row=5, ncols=7)
    tt_onl_rows = read_xlsx_sheet(os.path.join(sub_dir, "Hồ sơ thanh toán trực tuyến.xlsx"), min_row=5, ncols=7)
    tt_oth_rows = read_xlsx_sheet(os.path.join(sub_dir, "Hồ sơ thanh toán theo hình thức khác.xlsx"), min_row=5, ncols=7)

    cong_nvtc_map = {r[1].strip(): r for r in all_nvtc_rows if r[1].strip()}
    cong_onl_set = {r[1].strip() for r in tt_onl_rows if r[1].strip()}
    cong_oth_set = {r[1].strip() for r in tt_oth_rows if r[1].strip()}
    c61_map = {r[1].strip(): r for r in sh_61 if r[1].strip()}
    c62_map = {r[1].strip(): r for r in sh_62 if r[1].strip()}

    # Load full 233 TTHC benchmark files from c:\Users\K\Documents\1\TTHC
    f61_233_rows = [
        r for r in read_xlsx_sheet(
            os.path.join(TTHC_DIR, "UBND_tỉnh_Khánh_Hòa_Tỷ_lệ_TTHC_có_giao_dịch_thanh_toán_trực_tuyến.xlsx"),
            "xl/worksheets/sheet1.xml", min_row=3, ncols=8,
        )
        if r[0].strip().isdigit() and r[1].strip()
    ]
    f62_233_rows = [
        r for r in read_xlsx_sheet(
            os.path.join(TTHC_DIR, "UBND_tỉnh_Khánh_Hòa_Tỷ_lệ_TTHC_có_yêu_cầu_nghĩa_vụ_tài_chính_được.xlsx"),
            "xl/worksheets/sheet1.xml", min_row=3, ncols=6,
        )
        if r[0].strip().isdigit() and r[1].strip()
    ]
    c233_61 = {r[1].strip(): r for r in f61_233_rows}
    c233_62 = {r[1].strip(): r for r in f62_233_rows}
    cong237_by_name = Counter()
    cong237_onl_by_name = Counter()
    cong237_oth_by_name = Counter()
    for ma_hs, cr in cong_nvtc_map.items():
        nm = cr[2].strip()
        if not nm:
            continue
        cong237_by_name[nm] += 1
        if ma_hs in cong_onl_set:
            cong237_onl_by_name[nm] += 1
        elif ma_hs in cong_oth_set:
            cong237_oth_by_name[nm] += 1

    def get_tthc_name(c2: str, ma_hs: str = "") -> str:
        if c2 in active_by_c2 and active_by_c2[c2].get("name"):
            return exp.strip_html(active_by_c2[c2]["name"])
        if c2 in proc_common and proc_common[c2].get("name"):
            return proc_common[c2]["name"]
        if c2 in meta_48 and meta_48[c2].get("name"):
            return meta_48[c2]["name"]
        if ma_hs and ma_hs in cong_nvtc_map and cong_nvtc_map[ma_hs][2].strip():
            return cong_nvtc_map[ma_hs][2].strip()
        return ""

    dv_det_stats = {}
    dv_det_meta = {}
    dv_root_stats = {}
    tthc_stats = {}
    overall = Counter()

    rows_175_dbtt = []
    rows_fee_all = []
    rows_fee_no_175 = []
    rows_in_cong_nvtc = []

    for r in ct_rows:
        c = r["MaHoSo"].strip()
        c2 = r["MaTTHC_2Doan"].strip()
        ag = aat.resolve_agency(r, cat, name_to_code)
        ac = ag["code"]
        rk = (ag["root_code"], ag["root_name"], ag.get("level", ""))
        dv_det_meta[ac] = ag

        ds = dv_det_stats.setdefault(ac, Counter())
        rs = dv_root_stats.setdefault(rk, Counter())
        ts = tthc_stats.setdefault(c2, Counter())

        fee = float(r["TongPhi"] or 0.0)
        has_fee = fee > 0.0
        apm = (r["HinhThucThanhToanThucTe"] or "").strip()
        is_onl_igate = r["DaThanhToanTrucTuyen"].strip() == "1"

        has_tyc_ec0 = c in tyc_ec0
        has_dbtt_ec0 = c in dbtt_ec0
        db_rec = dbtt_ec0.get(c)
        is_175_ht2 = bool(db_rec and db_rec["httt"] == "2")
        is_175_other = bool(db_rec and db_rec["httt"] != "2")

        in_457 = c in cong_457
        in_c_nvtc = c in cong_nvtc_map
        in_c_onl = c in cong_onl_set
        in_c_oth = c in cong_oth_set

        overall["total"] += 1
        overall["has_fee"] += int(has_fee)
        overall["igate_fee_onl"] += int(has_fee and is_onl_igate)
        overall["tyc_ec0"] += int(has_tyc_ec0)
        overall["dbtt_ec0"] += int(has_dbtt_ec0)
        overall["dbtt_ht2"] += int(is_175_ht2)
        overall["dbtt_other"] += int(is_175_other)
        overall["fee_no_175_nvtc"] += int(has_fee and not (has_tyc_ec0 or has_dbtt_ec0))
        overall["c_nvtc"] += int(in_c_nvtc)
        overall["c_onl"] += int(in_c_onl)
        overall["c_oth"] += int(in_c_oth)

        for st in (ds, rs, ts):
            st["total"] += 1
            st["has_fee"] += int(has_fee)
            st["fee_sum"] += fee if has_fee else 0.0
            st["igate_fee_onl"] += int(has_fee and is_onl_igate)
            st["tyc_ec0"] += int(has_tyc_ec0)
            st["dbtt_ec0"] += int(has_dbtt_ec0)
            st["dbtt_ht2"] += int(is_175_ht2)
            st["dbtt_other"] += int(is_175_other)
            st["fee_no_175_nvtc"] += int(has_fee and not (has_tyc_ec0 or has_dbtt_ec0))
            st["c_nvtc"] += int(in_c_nvtc)
            st["c_onl"] += int(in_c_onl)
            st["c_oth"] += int(in_c_oth)

        t_name = get_tthc_name(c2, c)
        miss_reason = ""
        if not in_457:
            _, nct, _ = b766.classify_missing_reason(r, lv_map.get(c), tinfo)
            miss_reason = nct

        c_status = (
            "Cổng: Đạt 6.3 TTTT" if in_c_onl else (
                "Cổng: HT Khác (Trực tiếp)" if in_c_oth else (
                    "Đã lên Cổng 457.785 nhưng chưa vào Mẫu NVTC" if in_457 else f"Chưa lên Cổng ({miss_reason})"
                )
            )
        )
        s175_label = (
            "ĐB DongBoTT HT=2 (TTTT)" if is_175_ht2 else (
                "ĐB DongBoTT HT khác" if is_175_other else (
                    "ĐB TaoYeuCauNVTC (ec=0)" if has_tyc_ec0 else (
                        "TaoYeuCauNVTC lỗi/FAILED/ec=-1" if c in tyc_fail else "Chưa ĐB NVTC/TT lên 175"
                    )
                )
            )
        )

        if has_dbtt_ec0:
            rows_175_dbtt.append([
                len(rows_175_dbtt) + 1, c, c2, t_name,
                ac, ag["name"], ag["root_code"], ag["root_name"],
                r["NgayTiepNhan"], r["TrangThai"],
                db_rec["dt"][:19], db_rec["httt"] or "(Trống)", ",".join(db_rec["sotien"]),
                int(fee) if fee.is_integer() else round(fee, 2),
                apm or "(Trống)", c_status,
            ])

        if has_fee or has_tyc_ec0 or has_dbtt_ec0:
            rows_fee_all.append([
                len(rows_fee_all) + 1, c, c2, t_name,
                ac, ag["name"], ag["root_code"], ag["root_name"],
                r["NgayTiepNhan"], r["TrangThai"], r["HinhThucNop"],
                int(fee) if fee.is_integer() else round(fee, 2),
                apm or "(Trống)", "Có" if is_onl_igate else "Không",
                s175_label, c_status,
            ])

        if has_fee and not (has_tyc_ec0 or has_dbtt_ec0):
            rows_fee_no_175.append([
                len(rows_fee_no_175) + 1, c, c2, t_name,
                ac, ag["name"], ag["root_code"], ag["root_name"],
                r["NgayTiepNhan"], r["TrangThai"],
                int(fee) if fee.is_integer() else round(fee, 2),
                apm or "(Trống)", "Có" if is_onl_igate else "Không",
                "TaoYeuCauNVTC lỗi/FAILED" if c in tyc_fail else "Chưa từng gửi 175",
                c_status,
            ])

        if in_c_nvtc:
            cr = cong_nvtc_map[c]
            rows_in_cong_nvtc.append([
                len(rows_in_cong_nvtc) + 1, c, c2, t_name or cr[2].strip(),
                ac, ag["name"], ag["root_code"], ag["root_name"],
                r["NgayTiepNhan"], r["TrangThai"],
                int(fee) if fee.is_integer() else round(fee, 2),
                s175_label, cr[3].strip(), cr[5].strip(),
                "Đạt 6.3 TTTT" if in_c_onl else "HT Khác (Trực tiếp)",
            ])

    assert overall["total"] == 172690
    n_tthc_233 = len(c233_62)
    n_tthc_233_phi_file = sum(1 for r in f62_233_rows if int(float(r[5] or 0)) > 0)
    n_tthc_233_zero_with_237 = sum(
        1 for r in f62_233_rows
        if int(float(r[5] or 0)) == 0 and cong237_by_name.get(r[2].strip(), 0) > 0
    )
    sum_zero_237 = sum(
        cong237_by_name.get(r[2].strip(), 0) for r in f62_233_rows if int(float(r[5] or 0)) == 0
    )
    print(
        f"Verified 175 Payment: tyc_ec0={overall['tyc_ec0']:,}, dbtt_ec0={overall['dbtt_ec0']:,} "
        f"(ht2={overall['dbtt_ht2']:,}, oth={overall['dbtt_other']:,}), fee_no_175={overall['fee_no_175_nvtc']:,} | "
        f"233_TTHC={n_tthc_233} (phi>0={n_tthc_233_phi_file}, zero_but_in_237k={n_tthc_233_zero_with_237}/{sum_zero_237:,})"
    )

    ext_nvtc = len(cong_nvtc_map) - overall["c_nvtc"]
    ext_onl = len(cong_onl_set) - overall["c_onl"]
    n_tthc_175_nvtc = sum(1 for st in tthc_stats.values() if st["tyc_ec0"] > 0 or st["dbtt_ec0"] > 0)
    n_tthc_175_ht2 = sum(1 for st in tthc_stats.values() if st["dbtt_ht2"] > 0)
    n_tthc_tinh_fee = sum(1 for st in tthc_stats.values() if st["has_fee"] > 0 or st["tyc_ec0"] > 0 or st["dbtt_ec0"] > 0)
    sh1_headers = [
        "Mã chỉ tiêu (766 / Cổng)", "Tên chỉ tiêu",
        "Đạt trên Cổng", "Mẫu số Cổng", "Tỷ lệ Cổng",
        "Số liệu đã đồng bộ lên 175 (Tỉnh)", "Đối chiếu tập Tỉnh trên Cổng",
        "Số liệu nội bộ UI iGate (tham khảo)", "Ghi chú & nguyên nhân chênh lệch",
    ]
    sh1_widths = [20, 36, 14, 14, 12, 34, 30, 30, 58]
    sh1_rows = [
        [
            "2.1 (Cổng: 6.2)", "Tỷ lệ TTHC có yêu cầu NVTC",
            49, 234, "20.94% (File chi tiết: 49/233)",
            f"{n_tthc_175_nvtc} / 104 TTHC phát sinh HS đã đồng bộ yêu cầu/TT NVTC lên 175 (trên tổng {n_tthc_tinh_fee} TTHC Tỉnh có phí/NVTC)",
            "0 / 233 mã 6.2 Cổng trùng 132 mã TTHC iGate đang mở (chỉ 3 mã đóng status=0 từng có 171 HS)",
            "0 / 132 TTHC gắn isNVTC=1; 50 TTHC phát sinh HS có TongPhi>0 (172.690 HS)",
            f"Danh mục 233 TTHC trong file Cổng thuộc TTHC dùng chung Bộ/Ngành (công khai từ 27/03/2026); 49 mã có phí (169.863 HS) & đáng chú ý có {n_tthc_233_zero_with_237} mã ghi 0 ở 6.2 nhưng lại có {sum_zero_237:,} HS trong Mẫu 237.179 (100% HT khác). Nhóm 22 TTHC Đất đai Tỉnh đã ĐB 175 chưa nằm trong 233.",
        ],
        [
            "2.2 (Cổng: 6.1)", "Tỷ lệ TTHC có phát sinh TTTT",
            46, 234, "19.66% (File chi tiết: 46/233)",
            f"{n_tthc_175_ht2} / {n_tthc_175_nvtc} TTHC ĐB NVTC đã có DongBoThongTinThanhToanDVC (HT=2) lên 175",
            "0 / 233 mã 6.1 Cổng trùng 132 mã TTHC iGate đang mở",
            "0 / 132 TTHC gắn isTTTT=1; 37 / 104 TTHC có DaTTTT=1",
            "Trong 49 TTHC thuộc 6.2 có 45 mã đạt 6.1, 4 mã chưa đạt 6.1 (kèm 1 mã chỉ có ở 6.1: 1.008931). Toàn bộ 184 mã còn lại trong 233 đều có 0 giao dịch TTTT.",
        ],
        [
            "2.3 (Cổng: 6.3)", "Tỷ lệ hồ sơ thanh toán trực tuyến",
            len(cong_onl_set), len(cong_nvtc_map), pct_str(len(cong_onl_set), len(cong_nvtc_map)),
            f"12.066 HS ĐB DongBoTT (ec=0): {overall['dbtt_ht2']:,} HT=2 Trực tuyến ({pct_str(overall['dbtt_ht2'], overall['dbtt_ec0'])}) + {overall['dbtt_other']:,} HT khác | ĐB TaoYeuCauNVTC (ec=0): {overall['tyc_ec0']:,} HS",
            f"31.073 HS Tỉnh trong Mẫu 237.179 Cổng: {overall['c_onl']:,} TTTT ({pct_str(overall['c_onl'], overall['c_nvtc'])}) | {overall['c_oth']:,} HT Khác",
            f"59.724 HS có TongPhi>0 (16.626 DaTTTT=1); có tới {overall['fee_no_175_nvtc']:,} HS có phí chưa ĐB NVTC thành công lên 175",
            f"Ngoài tệp Tỉnh trên Cổng: {ext_onl:,} / {ext_nvtc:,} ({pct_str(ext_onl, ext_nvtc)}) chủ yếu Chứng thực, Hộ tịch (82 tên trùng 233 TTHC = 181.011 HS). Trong {overall['dbtt_ht2']:,} HS ĐB HT=2 lên 175 có 7.699 HS chưa thấy trên Mẫu Cổng (Đất đai).",
        ],
    ]

    sh2_rows = [
        ["1. Đồng bộ yêu cầu NVTC lên 175 (TaoYeuCauThucHienNghiaVuTaiChinhBN)", "ErrorCode=0, không lỗi", "HS Tỉnh đã đẩy yêu cầu NVTC thành công lên 175", overall["tyc_ec0"], "Trong tổng 162.287 log thanh toán/NVTC trên 175, có tới ~60.691 lượt TaoYeuCau... bị FAILED."],
        ["2. Đồng bộ thông tin thanh toán lên 175 (DongBoThongTinThanhToanDVC)", "ErrorCode=0, HinhThucThanhToan=2 (TTTT)", "HS Tỉnh đồng bộ giao dịch TTTT thành công lên 175", overall["dbtt_ht2"], f"Chiếm {pct_str(overall['dbtt_ht2'], overall['dbtt_ec0'])} trên tổng {overall['dbtt_ec0']:,} HS đã ĐB DongBoThongTinThanhToanDVC. Tuy nhiên phần lớn HS Đất đai mới ĐB chưa xuất hiện trên Mẫu 237.179 Cổng."],
        ["2b. Đồng bộ thông tin thanh toán lên 175 (DongBoThongTinThanhToanDVC)", "ErrorCode=0, HinhThucThanhToan != 2", "HS Tỉnh đồng bộ thanh toán hình thức khác/trống lên 175", overall["dbtt_other"], "Gồm các HS đồng bộ DongBoThongTinThanhToanDVC với HinhThucThanhToan trống hoặc không phải =2."],
        ["3. Có phí trên iGate nhưng CHƯA ĐB thành công NVTC/TT lên 175", "TongPhi>0 & chưa có ec=0 TaoYeuCau/DongBoTT", "HS tồn đọng chưa đẩy NVTC lên 175", overall["fee_no_175_nvtc"], "Đây là nguyên nhân khiến số liệu UI iGate (59.724 HS có phí) lớn hơn nhiều so với dữ liệu đã lên 175."],
        ["4. Đối chiếu Mẫu NVTC Cổng (237.179)", "Tập Tỉnh thuộc Mẫu Cổng (31.073) vs Ngoài tệp Tỉnh (206.106)", "Tỉnh: 3.096 TTTT + 27.977 HT Khác (gồm 19.630 HS TongPhi=0 GDBĐ)", overall["c_nvtc"], f"Ngoài tệp Tỉnh có {ext_onl:,} / {ext_nvtc:,} ({pct_str(ext_onl, ext_nvtc)}) chủ yếu Chứng thực, Hộ tịch kéo tỷ lệ Cổng đạt {pct_str(len(cong_onl_set), len(cong_nvtc_map))}."],
    ]

    sh3_rows = [
        [r[0], r[1], r[2], round(float(r[3]) * 100, 2) if r[3] else 0.0, int(float(r[4])) if r[4] else 0, int(float(r[5])) if r[5] else 0, int(float(r[6])) if r[6] else 0]
        for r in sh_th
    ]

    dv_headers = [
        "Tổng HS Tỉnh", "ĐB TaoYeuCau NVTC (175)", "ĐB DongBoTT (175)", "175: TTTT (HT=2)", "175: HT khác", "Tỷ lệ TTTT 175 (HT=2)",
        "Cổng: Mẫu NVTC", "Cổng: TTTT (6.3)", "Cổng: HT Khác", "Tỷ lệ 6.3 Cổng",
        "iGate: TongPhi>0", "iGate: DaTTTT=1 (có phí)", "Có phí chưa ĐB 175",
    ]
    dv_widths = [12, 18, 16, 15, 13, 16, 14, 14, 13, 13, 14, 18, 16]

    def build_dv_row(idx, code, name, extra, st):
        return [
            idx, code, name, *extra,
            st["total"], st["tyc_ec0"], st["dbtt_ec0"], st["dbtt_ht2"], st["dbtt_other"], pct_str(st["dbtt_ht2"], st["dbtt_ec0"]),
            st["c_nvtc"], st["c_onl"], st["c_oth"], pct_str(st["c_onl"], st["c_nvtc"]),
            st["has_fee"], st["igate_fee_onl"], st["fee_no_175_nvtc"],
        ]

    sh_dv_root = [
        build_dv_row(idx, k[0], k[1], [k[2]], st)
        for idx, (k, st) in enumerate(sorted(dv_root_stats.items(), key=lambda x: (-x[1]["dbtt_ec0"], -x[1]["has_fee"])), 1)
    ]
    sh_dv_det = [
        build_dv_row(
            idx, ac, dv_det_meta[ac]["name"],
            [dv_det_meta[ac]["parent_code"], dv_det_meta[ac]["parent_name"], dv_det_meta[ac]["root_code"], dv_det_meta[ac]["root_name"], dv_det_meta[ac].get("level", "")],
            st,
        )
        for idx, (ac, st) in enumerate(sorted(dv_det_stats.items(), key=lambda x: (-x[1]["dbtt_ec0"], -x[1]["has_fee"])), 1)
    ]
    sh_tthc = []
    for idx, (c2, st) in enumerate(sorted(tthc_stats.items(), key=lambda x: (-x[1]["dbtt_ec0"], -x[1]["has_fee"])), 1):
        tt_status = "Đã đóng (status=0)" if c2 in meta_48 else ("Đang mở (status=1)" if c2 in active_by_c2 else "Khác")
        sh_tthc.append(build_dv_row(idx, c2, get_tthc_name(c2), [tt_status, "Có (6.2)" if c2 in c62_map else "Không", "Có (6.1)" if c2 in c61_map else "Không"], st))

    all_c6 = sorted(set(c233_61.keys()) | set(c233_62.keys()) | set(c62_map.keys()) | set(c61_map.keys()))
    sh_c6_rows = []
    for idx, c2 in enumerate(all_c6, 1):
        r61_233 = c233_61.get(c2)
        r62_233 = c233_62.get(c2)
        r62 = c62_map.get(c2)
        r61 = c61_map.get(c2)
        ten = (r62_233[2] if r62_233 else (r61_233[2] if r61_233 else (r62[2] if r62 else r61[2]))).strip()
        ngay_hl = fmt_dt(r61_233[3].strip()) if r61_233 and len(r61_233) > 3 else ""
        ngay_ck = fmt_dt((r62_233[3] if r62_233 else (r62[3] if r62 else r61[6])).strip())
        dv_bh = (r62_233[4] if r62_233 else (r61_233[7] if r61_233 else (r62[4] if r62 else r61[7]))).strip()
        bo_ql = dv_bh.split("/")[-1].strip() if "/" in dv_bh else dv_bh
        phi_file = int(float(r62_233[5])) if (r62_233 and len(r62_233) > 5 and r62_233[5].strip()) else 0
        phi_th = int(float(r62[5])) if (r62 and r62[5]) else 0
        c237_tot = cong237_by_name.get(ten, 0)
        c237_onl = cong237_onl_by_name.get(ten, 0)
        c237_oth = cong237_oth_by_name.get(ten, 0)
        tinh_st = tthc_stats.get(c2)
        if c2 in c62_map and c2 in c61_map:
            tt = "Đạt cả 6.2 NVTC & 6.1 TTTT"
        elif c2 in c62_map:
            tt = "Thuộc 6.2 NVTC (phi>0) — CHƯA đạt 6.1"
        elif c2 in c61_map:
            tt = "Chỉ có trong 6.1 TTTT (phi 6.2 = 0)"
        elif c237_tot > 0:
            tt = "File 6.2 ghi 0 nhưng Mẫu 237.179 có HS (HT khác)"
        else:
            tt = "Chưa phát sinh phí / giao dịch TTTT"
        if c2 in active_by_c2:
            tinh_flag = f"Có trong 132 TTHC mở ({tinh_st['total'] if tinh_st else 0} HS)"
        elif c2 in meta_48:
            tinh_flag = f"Thuộc 48 TTHC Đóng status=0 ({tinh_st['total'] if tinh_st else 0} HS)"
        else:
            tinh_flag = "Không có trên iGate (ngoài tệp Tỉnh)"
        sh_c6_rows.append([
            idx, c2, ten, bo_ql, dv_bh, ngay_hl, ngay_ck,
            phi_file, phi_th, "Có" if r61 else "Không",
            c237_tot, c237_onl, c237_oth,
            tt, tinh_flag,
        ])

    # Build sheet for 51 Tỉnh TTHCs having fee>0 or 175 NVTC/TT sync
    tinh_51_rows = []
    for idx, (c2, st) in enumerate(
        sorted(
            ((k, v) for k, v in tthc_stats.items() if v["has_fee"] > 0 or v["tyc_ec0"] > 0 or v["dbtt_ec0"] > 0),
            key=lambda x: (-x[1]["dbtt_ec0"], -x[1]["has_fee"], -x[1]["total"]),
        ),
        1,
    ):
        tt_status = "Đã đóng (status=0)" if c2 in meta_48 else ("Đang mở (status=1)" if c2 in active_by_c2 else "Khác")
        in_233 = "Có (TTHC Đóng)" if c2 in c233_62 else "Không thuộc 233"
        tinh_51_rows.append([
            idx, c2, get_tthc_name(c2), tt_status, in_233,
            st["total"], st["has_fee"], st["igate_fee_onl"],
            st["tyc_ec0"], st["dbtt_ec0"], st["dbtt_ht2"], st["dbtt_other"],
            st["fee_no_175_nvtc"], st["c_nvtc"], st["c_onl"], st["c_oth"],
        ])

    # Build sheet for TTHC names in 237,179 Cổng sample that are NOT in 233 list
    names_233_set = {r[2].strip() for r in f62_233_rows}
    cong_40_rows = []
    for idx, (nm, tot) in enumerate(
        sorted(((n, cnt) for n, cnt in cong237_by_name.items() if n not in names_233_set), key=lambda x: -x[1]),
        1,
    ):
        onl_n = cong237_onl_by_name.get(nm, 0)
        oth_n = cong237_oth_by_name.get(nm, 0)
        cong_40_rows.append([idx, nm, tot, onl_n, oth_n, pct_str(onl_n, tot)])

    main_out = os.path.join(BASE_TT, "BaoCao_ThanhToanTrucTuyen_DuLieuTinh.xlsx")
    c233_headers = [
        "STT", "Mã TTHC", "Tên TTHC (trên Cổng 6.1 / 6.2)", "Bộ / Ngành ban hành", "Cán bộ / Đơn vị công bố",
        "Ngày hiệu lực", "Ngày công khai", "Số HS có phí (File 6.2)", "Số HS có phí (Tổng hợp 49)", "Đạt 6.1 TTTT?",
        "Mẫu 237.179 (khớp Tên)", "237k: TTTT", "237k: HT khác", "Phân loại 6.1 / 6.2", "Đối chiếu iGate Tỉnh",
    ]
    c233_widths = [6, 13, 54, 28, 32, 14, 20, 16, 16, 12, 16, 12, 12, 34, 30]
    saved_main = safe_write_multisheet([
        {"name": "TongHop_SoSanh_Cong_Tinh", "headers": sh1_headers, "widths": sh1_widths, "rows": sh1_rows},
        {"name": "PhanTich_TrangThai_175_Cong", "headers": ["Nhóm phân tích", "Trạng thái 175", "Hạng mục chi tiết", "Số lượng", "Diễn giải chi tiết"], "widths": [32, 30, 44, 13, 84], "rows": sh2_rows},
        {"name": "TongHop_Cong_TheoDonVi", "headers": ["Đơn vị (Cổng)", "Cấp", "Chỉ số", "Tỷ lệ (%)", "Số đạt", "Tổng số", "Còn lại"], "widths": [44, 18, 30, 12, 13, 13, 13], "rows": sh3_rows},
        {"name": "ThongKe_Tinh_TheoDonViCap1", "headers": ["STT", "Mã ĐV Cấp 1", "Đơn vị Cấp 1 / Cha chủ quản", "Cấp", *dv_headers], "widths": [6, 14, 42, 13, *dv_widths], "rows": sh_dv_root},
        {"name": "ThongKe_Tinh_TheoDonViChiTiet", "headers": ["STT", "Mã ĐV", "Tên đơn vị (chuẩn API)", "Mã ĐV Cha", "Tên ĐV Cha", "Mã ĐV Cấp 1", "Đơn vị Cấp 1 chủ quản", "Cấp", *dv_headers], "widths": [6, 15, 42, 14, 34, 14, 36, 12, *dv_widths], "rows": sh_dv_det},
        {"name": "ThongKe_TTHC_Tinh_Va_Cong", "headers": ["STT", "Mã TTHC", "Tên TTHC", "Trạng thái iGate", "Trong 6.2", "Trong 6.1", *dv_headers], "widths": [6, 13, 50, 18, 12, 12, *dv_widths], "rows": sh_tthc},
        {"name": "Cong_233_TTHC_6_1_6_2", "headers": c233_headers, "widths": c233_widths, "rows": sh_c6_rows},
    ], main_out)
    print(f"Saved main: {saved_main} ({os.path.getsize(saved_main):,} B)")

    os.makedirs(CHITIET_OUT_DIR, exist_ok=True)
    for old_fn in os.listdir(CHITIET_OUT_DIR):
        if old_fn.endswith(".xlsx"):
            try:
                os.remove(os.path.join(CHITIET_OUT_DIR, old_fn))
            except PermissionError:
                pass

    f1 = safe_write_multisheet([{
        "name": "175_DongBoThanhToan_12066",
        "headers": ["STT", "Mã hồ sơ", "Mã TTHC", "Tên TTHC", "Mã ĐV", "Tên đơn vị", "Mã ĐV Cấp 1", "Đơn vị Cấp 1", "Ngày tiếp nhận", "Trạng thái 1C", "Ngày ĐB TT 175", "HinhThucTT (175)", "SoTien (175)", "TongPhi iGate", "HTTT iGate", "Trạng thái Cổng"],
        "widths": [7, 24, 12, 44, 14, 34, 13, 32, 20, 18, 20, 16, 16, 13, 20, 32],
        "rows": rows_175_dbtt,
    }], os.path.join(CHITIET_OUT_DIR, "1_HS_175_DongBoThanhToan_12066.xlsx"))
    print(f"Saved F1: {f1} ({len(rows_175_dbtt):,} rows)")

    f2 = safe_write_large_single(
        "HS_CoPhi_Hoac_DB_NVTC_175",
        ["STT", "Mã hồ sơ", "Mã TTHC", "Tên TTHC", "Mã ĐV", "Tên đơn vị", "Mã ĐV Cấp 1", "Đơn vị Cấp 1", "Ngày tiếp nhận", "Trạng thái 1C", "Hình thức nộp", "TongPhi iGate", "HTTT iGate", "DaTTTT iGate", "Trạng thái 175 NVTC/TT", "Trạng thái Cổng"],
        [7, 24, 12, 44, 14, 34, 13, 32, 20, 18, 13, 13, 20, 12, 28, 34],
        rows_fee_all,
        os.path.join(CHITIET_OUT_DIR, "2_HS_Tinh_CoPhi_Va_NVTC_175_DoiChieu.xlsx"),
    )
    print(f"Saved F2: {f2} ({len(rows_fee_all):,} rows)")

    f3 = safe_write_large_single(
        "CoPhi_ChuaDongBoNVTC_175",
        ["STT", "Mã hồ sơ", "Mã TTHC", "Tên TTHC", "Mã ĐV", "Tên đơn vị", "Mã ĐV Cấp 1", "Đơn vị Cấp 1", "Ngày tiếp nhận", "Trạng thái 1C", "TongPhi iGate", "HTTT iGate", "DaTTTT iGate", "Chi tiết 175", "Trạng thái Cổng"],
        [7, 24, 12, 44, 14, 34, 13, 32, 20, 18, 13, 20, 12, 24, 34],
        rows_fee_no_175,
        os.path.join(CHITIET_OUT_DIR, "3_HS_CoPhi_ChuaDongBoThanhCongNVTC_175.xlsx"),
    )
    print(f"Saved F3: {f3} ({len(rows_fee_no_175):,} rows)")

    f4 = safe_write_large_single(
        "HS_Tinh_ThuocMauNVTC_Cong",
        ["STT", "Mã hồ sơ", "Mã TTHC", "Tên TTHC", "Mã ĐV", "Tên đơn vị", "Mã ĐV Cấp 1", "Đơn vị Cấp 1", "Ngày tiếp nhận", "Trạng thái 1C", "TongPhi iGate", "Trạng thái 175", "HTTT Cổng", "Hình thức nộp Cổng", "Kết quả 6.3 Cổng"],
        [7, 24, 12, 44, 14, 34, 13, 32, 20, 18, 13, 28, 14, 16, 22],
        rows_in_cong_nvtc,
        os.path.join(CHITIET_OUT_DIR, "4_HS_Tinh_ThuocMauNVTC_Cong_31073.xlsx"),
    )
    print(f"Saved F4: {f4} ({len(rows_in_cong_nvtc):,} rows)")

    f5 = safe_write_multisheet([
        {"name": "233_TTHC_Cong_6_1_6_2", "headers": c233_headers, "widths": c233_widths, "rows": sh_c6_rows},
        {
            "name": "51_TTHC_Tinh_CoPhi_175",
            "headers": [
                "STT", "Mã TTHC", "Tên TTHC", "Trạng thái iGate", "Thuộc 233 Cổng?",
                "Tổng HS Tỉnh", "iGate TongPhi>0", "iGate DaTTTT=1",
                "ĐB TaoYeuCauNVTC (175)", "ĐB DongBoTT (175)", "175 TTTT (HT=2)", "175 HT khác",
                "Có phí chưa ĐB 175", "Mẫu 237k Cổng", "Cổng 6.3 TTTT", "Cổng HT khác",
            ],
            "widths": [6, 13, 52, 20, 18, 13, 15, 15, 18, 16, 14, 13, 16, 14, 13, 13],
            "rows": tinh_51_rows,
        },
        {
            "name": "40_TenTTHC_237k_Ngoai_233",
            "headers": ["STT", "Tên TTHC trong Mẫu 237.179 (ngoài danh mục 233)", "Tổng HS Mẫu 237k", "TTTT 6.3", "HT khác", "Tỷ lệ TTTT"],
            "widths": [6, 70, 16, 13, 13, 12],
            "rows": cong_40_rows,
        },
    ], os.path.join(CHITIET_OUT_DIR, f"5_DoiChieu_233_TTHC_6_1_6_2_Va_{len(tinh_51_rows)}_TTHC_Tinh.xlsx"))
    print(f"Saved F5: {f5} ({len(sh_c6_rows)} / {len(tinh_51_rows)} / {len(cong_40_rows)} rows)")


if __name__ == "__main__":
    main()
