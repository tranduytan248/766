import csv
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter

SCRATCH = r"C:\Users\K\.gemini\antigravity\brain\fedb68f0-1620-4c50-abbe-e029b927ca6e\scratch"
OUT_DIR = r"c:\Users\K\Documents\1\out_766"
BASE_DV = r"C:\Users\K\Documents\1\766_DVCQG\766\Dịch vụ công trực tuyến"
CHITIET_OUT_DIR = os.path.join(BASE_DV, "ChiTiet_DuLieuTinh")

sys.path.append(SCRATCH)
import extract_766_province as exp  # noqa: E402
import build_766_tdgq_reports as b766  # noqa: E402
import apply_agency_tree_to_reports as aat  # noqa: E402
import load_combined_175_sync  # noqa: E402


def col_i(ref: str) -> int:
    idx = 0
    for ch in ref:
        if ch.isalpha():
            idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx - 1


def read_xlsx_sheet(fp: str, sheet_target: str, min_row: int = 4, ncols: int = 8) -> list[list[str]]:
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
    tthc_rows = list(csv.DictReader(open(os.path.join(OUT_DIR, "chi_tiet_tthc.csv"), encoding="utf-8-sig", newline="")))
    tthc_map = {r["MaTTHC"].strip(): r for r in tthc_rows}
    lv_map = {r["MaHoSo"].strip(): r for r in csv.DictReader(open(os.path.join(OUT_DIR, "DanhSach_LuuVet_XuLy_29-11-2026.csv"), encoding="utf-8-sig", newline=""))}
    tinfo = json.load(open(os.path.join(SCRATCH, "tthc_status_e1_nhom6.json"), encoding="utf-8"))
    meta_48 = json.load(open(os.path.join(SCRATCH, "meta_48_closed_tthc.json"), encoding="utf-8"))
    proc_common = json.load(open(os.path.join(SCRATCH, "cache_766_procedures.json"), encoding="utf-8")).get("byCode2", {})
    proc_all_3121 = json.load(open(os.path.join(SCRATCH, "cache_all_active_procedures_3121.json"), encoding="utf-8"))

    active_by_c2 = {}
    for p in proc_all_3121:
        raw = (p.get("code") or "").strip()
        if not raw:
            continue
        parts = raw.split(".")
        c2 = f"{parts[0]}.{parts[1]}" if len(parts) >= 2 else raw
        if c2 not in active_by_c2:
            active_by_c2[c2] = p

    # Load 175 KhoiTaoHoSoBN (dst=1) sync logs + Self-Gen XML (--send-dvcqg)
    kt_ec0, kt_any_last, kt_src = load_combined_175_sync.load_combined_khoitao_ec0()

    # Load Cổng DVCQG DVCTT datasets
    th_fp = os.path.join(BASE_DV, "Tổng hợp.xlsx")
    sh_31 = read_xlsx_sheet(th_fp, "xl/worksheets/sheet2.xml", min_row=5, ncols=5)
    sh_32 = read_xlsx_sheet(th_fp, "xl/worksheets/sheet3.xml", min_row=5, ncols=5)

    sub_dir = os.path.join(BASE_DV, "TỶ LỆ HỒ SƠ TTHC THEO HÌNH THỨC NỘP HỒ SƠ")
    onl_hs_rows = read_xlsx_sheet(os.path.join(sub_dir, "Hồ sơ nộp trực tuyến.xlsx"), "xl/worksheets/sheet2.xml", min_row=4, ncols=8)
    dir_hs_rows = read_xlsx_sheet(os.path.join(sub_dir, "Hồ sơ nộp trực tiếp và theo hình thức khác.xlsx"), "xl/worksheets/sheet2.xml", min_row=4, ncols=8)

    s_onl = {r[1].strip(): r for r in onl_hs_rows if r[1].strip()}
    s_dir = {r[1].strip(): r for r in dir_hs_rows if r[1].strip()}
    s_union = set(s_onl.keys()) | set(s_dir.keys())

    def get_tthc_name(c2: str, ma_hs: str = "") -> str:
        if c2 in active_by_c2 and active_by_c2[c2].get("name"):
            return exp.strip_html(active_by_c2[c2]["name"])
        if c2 in proc_common and proc_common[c2].get("name"):
            return proc_common[c2]["name"]
        if c2 in meta_48 and meta_48[c2].get("name"):
            return meta_48[c2]["name"]
        if ma_hs and ma_hs in s_onl:
            return s_onl[ma_hs][2].strip()
        if ma_hs and ma_hs in s_dir:
            return s_dir[ma_hs][2].strip()
        return ""

    dv_det_stats = {}
    dv_det_meta = {}
    dv_root_stats = {}
    tthc_stats = {}
    overall = Counter()

    rows_175_onl = []
    rows_175_dir = []
    rows_no_kt = []
    rows_mismatch = []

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

        k_ec0 = kt_ec0.get(c)
        k_any = kt_any_last.get(c)
        has_kt_ec0 = k_ec0 is not None
        is_selfgen = has_kt_ec0 and k_ec0.get("source", "").startswith("TuGen_XML")
        kenh = k_ec0["kenh"] if has_kt_ec0 else ""
        is_175_onl = has_kt_ec0 and kenh == "2"
        is_175_dir = has_kt_ec0 and kenh != "2"

        ht_igate = r["HinhThucNop"].strip()
        in_c_onl = c in s_onl
        in_c_dir = c in s_dir
        in_c_any = in_c_onl or in_c_dir

        overall["total"] += 1
        overall["kt_ec0"] += int(has_kt_ec0)
        overall["kt_logs_ec0"] += int(has_kt_ec0 and not is_selfgen)
        overall["kt_selfgen_ec0"] += int(has_kt_ec0 and is_selfgen)
        overall["kt_no_ec0"] += int(not has_kt_ec0)
        overall["s175_onl"] += int(is_175_onl)
        overall["s175_dir"] += int(is_175_dir)
        overall["c_any"] += int(in_c_any)
        overall["c_onl"] += int(in_c_onl)
        overall["c_dir"] += int(in_c_dir)
        overall["not_c"] += int(not in_c_any)
        overall["igate_vs_175_diff"] += int(has_kt_ec0 and ((ht_igate == "Trực tuyến") != is_175_onl))

        for st in (ds, rs, ts):
            st["total"] += 1
            st["kt_ec0"] += int(has_kt_ec0)
            st["kt_no_ec0"] += int(not has_kt_ec0)
            st["s175_onl"] += int(is_175_onl)
            st["s175_dir"] += int(is_175_dir)
            st["c_any"] += int(in_c_any)
            st["c_onl"] += int(in_c_onl)
            st["c_dir"] += int(in_c_dir)
            st["not_c"] += int(not in_c_any)

        t_name = get_tthc_name(c2, c)
        miss_reason = ""
        miss_group = ""
        if not in_c_any:
            miss_group, miss_reason, _ = b766.classify_missing_reason(r, lv_map.get(c), tinfo)

        c_status = (
            "Cổng: Trực tuyến" if in_c_onl else (
                "Cổng: Trực tiếp/hình thức khác" if in_c_dir else f"Chưa lên Cổng ({miss_reason})"
            )
        )

        kt_src_lbl = k_ec0.get("source", "175_logs_completed") if k_ec0 else ""
        kt_dt_lbl = str(k_ec0.get("dt", ""))[:19] if k_ec0 else ""

        if is_175_onl:
            rows_175_onl.append([
                len(rows_175_onl) + 1, c, c2, t_name,
                ac, ag["name"], ag["root_code"], ag["root_name"],
                r["NgayTiepNhan"], r["TrangThai"], kt_dt_lbl,
                "KenhThucHien=2 (Trực tuyến)", ht_igate, kt_src_lbl, c_status,
            ])
        elif is_175_dir:
            rows_175_dir.append([
                len(rows_175_dir) + 1, c, c2, t_name,
                ac, ag["name"], ag["root_code"], ag["root_name"],
                r["NgayTiepNhan"], r["TrangThai"], kt_dt_lbl,
                f"KenhThucHien={kenh} (Trực tiếp)", ht_igate, kt_src_lbl, c_status,
            ])
        else:
            kt_lbl = "Chỉ có KhoiTao ec=-1" if (k_any and k_any["ec"] == "-1" and not k_any["has_err"]) else ("KhoiTao FAILED 175" if k_any else "Chưa gửi KhoiTao 175")
            rows_no_kt.append([
                len(rows_no_kt) + 1, c, c2, t_name,
                ac, ag["name"], ag["root_code"], ag["root_name"],
                r["NgayTiepNhan"], r["TrangThai"], ht_igate, r["DaDongBo"],
                kt_lbl, c_status,
            ])

        if has_kt_ec0 and ((ht_igate == "Trực tuyến") != is_175_onl):
            rows_mismatch.append([
                len(rows_mismatch) + 1, c, c2, t_name,
                ac, ag["name"], ag["root_code"], ag["root_name"],
                r["NgayTiepNhan"], r["TrangThai"], ht_igate,
                f"KenhThucHien={kenh} ({'Trực tuyến' if is_175_onl else 'Trực tiếp'})",
                kt_src_lbl, c_status,
            ])

    assert overall["total"] == 172690
    print(f"Verified 175 DVCTT: kt_ec0={overall['kt_ec0']:,} (logs={overall['kt_logs_ec0']:,} + selfgen={overall['kt_selfgen_ec0']:,}), s175_onl={overall['s175_onl']:,}, s175_dir={overall['s175_dir']:,}, no_kt={overall['kt_no_ec0']:,}, igate_vs_175_diff={overall['igate_vs_175_diff']}")

    ext_onl = len(s_onl) - overall["c_onl"]
    ext_dir = len(s_dir) - overall["c_dir"]
    ext_tot = ext_onl + ext_dir
    sh1_headers = [
        "Mã chỉ tiêu", "Tên chỉ tiêu (nhóm Dịch vụ công trực tuyến)",
        "Tử số Cổng", "Mẫu số Cổng", "Tỷ lệ Cổng",
        "Số liệu đã đồng bộ lên 175 (Tỉnh)", "Đối chiếu tập Tỉnh trên Cổng",
        "Ngoài tệp Tỉnh (chỉ có trên Cổng)", "Ghi chú & nguyên nhân chênh lệch",
    ]
    sh1_widths = [12, 36, 13, 13, 12, 36, 32, 28, 58]
    sh1_rows = [
        [
            "3.1", "Tỷ lệ TTHC cung cấp dịch vụ công trực tuyến",
            0, 48, "0.00%",
            "23 / 132 TTHC dùng chung cấu hình MUCDO_3 (8) / MUCDO_4 (15)",
            "48 / 48 mã Sheet 3.1 Cổng trùng với 132 TTHC Tỉnh (4 mã có MUCDO_3/4 dưới iGate; 0 phát sinh HS)",
            "—",
            "48 TTHC mới (1.117xxx) trên Cổng đều gắn 'Chưa cung cấp DVCTT' (0/48).",
        ],
        [
            "3.2", "Tỷ lệ DVCTT có phát sinh hồ sơ trực tuyến",
            553, 2014, "27.46%",
            f"{sum(1 for st in tthc_stats.values() if st['s175_onl']>0)} / 104 TTHC phát sinh HS có KenhThucHien=2 đồng bộ lên 175",
            "80 dòng DVC trong 2.014 khớp tên chính xác với 132 TTHC Tỉnh (52 Có phát sinh, 28 Không phát sinh)",
            "Phần còn lại thuộc danh mục 2.014 DVC toàn địa bàn trên Cổng",
            "54-55 TTHC thực tế phát sinh hồ sơ trực tuyến đồng bộ qua 175.",
        ],
        [
            "3.3", "Tỷ lệ hồ sơ TTHC nộp trực tuyến",
            len(s_onl), len(s_union) - 1, "83.80% (Tổng hợp: 381.983/455.826) | Chi tiết: 83.83%",
            f"{overall['s175_onl']:,} / {overall['kt_ec0']:,} ({pct_str(overall['s175_onl'], overall['kt_ec0'])}) [logs/completed {overall['kt_logs_ec0']:,} + Tự gen XML {overall['kt_selfgen_ec0']:,}] | {overall['s175_dir']:,} Kenh=1",
            f"150.578 HS Tỉnh trên Cổng: {overall['c_onl']:,} Trực tuyến ({pct_str(overall['c_onl'], overall['c_any'])}) | {overall['c_dir']:,} Trực tiếp",
            f"{ext_onl:,} / {ext_tot:,} ({pct_str(ext_onl, ext_tot)}) (Trực tiếp chỉ {ext_dir:,})",
            f"Thẻ <KenhThucHien>=2 trong KhoiTaoHoSoBN (ec=0, gộp logs/completed + Tự gen XML) giải thích đúng {overall['igate_vs_175_diff']:,} HS lệch giữa iGate UI và Cổng!",
        ],
    ]

    sh2_rows = [
        ["1. Nguồn chuẩn 175 (KhoiTaoHoSoBN ec=0)", f"{overall['kt_ec0']:,} HS Tỉnh đã ĐB bước mới đăng ký lên 175", f"{overall['kt_logs_ec0']:,} logs/completed + {overall['kt_selfgen_ec0']:,} Tự gen XML (--send-dvcqg)", overall["kt_ec0"], f"Gồm {overall['s175_onl']:,} KenhThucHien=2 ({pct_str(overall['s175_onl'], overall['kt_ec0'])}) + {overall['s175_dir']:,} KenhThucHien=1. Toàn bộ gói Tự gen XML gửi KenhThucHien=2."],
        ["2. Lệch giữa Cờ UI iGate và XML gửi lên 175", "iGate ghi Trực tiếp nhưng KhoiTaoHoSoBN gửi KenhThucHien=2", "Giải thích chính xác nhóm hồ sơ lệch với Cổng", overall["igate_vs_175_diff"], "Khi đồng bộ lên 175 qua KhoiTaoHoSoBN (kể cả Tự gen XML), các HS này gửi thẻ <KenhThucHien>2</KenhThucHien> nên Cổng xếp vào nhóm Trực tuyến."],
        [f"3. Nhóm chưa đồng bộ KhoiTaoHoSoBN ec=0 ({overall['kt_no_ec0']:,} HS)", "Chưa có log ec=0 ở /logs/completed lẫn các file log Tự gen XML", f"Còn {overall['kt_no_ec0']:,} HS trong {overall['total']:,} HS Tỉnh", overall["kt_no_ec0"], "Chi tiết từng hồ sơ xem file 3_HS_ChuaDongBo_KhoiTao_175_ec0_*.xlsx trong ChiTiet_DuLieuTinh."],
        ["4. Ngoài tệp Tỉnh trên Cổng (307.206 HS)", "303.866 Trực tuyến (98,91%) / 3.340 Trực tiếp", "Hồ sơ chứng thực, hộ tịch trên Cổng DVCQG", ext_tot, "Là phần kéo tỷ lệ chung trên Cổng lên 83,8% (chú ý 1 HS H32.24.19.12-261028-0661 có trong tệp Trực tuyến nhưng thiếu trong Tổng số HS)."],
    ]

    sh_31_detail = []
    for r in sh_31:
        c2 = r[1].strip(); tr = tthc_map.get(c2, {})
        sh_31_detail.append([r[0], c2, r[2].strip(), r[3].strip(), r[4].strip(), tr.get("MaMucDo", "") or "(Chưa gắn)", tr.get("MucDo", "") or "(Chưa gắn)", "Có" if tr.get("CongKhai") == "1" else "Không", int(tr.get("TongHoSo", 0) or 0), int(tr.get("HoSoTrucTuyen", 0) or 0)])

    tinh_names_lower = {r["TenTTHC"].strip().lower(): r for r in tthc_rows}
    sh_32_detail = []
    for r in sh_32:
        matched = tinh_names_lower.get(r[4].strip().lower()) or tinh_names_lower.get(r[2].strip().lower())
        sh_32_detail.append([r[0], r[1].strip(), r[2].strip(), r[3].strip(), r[4].strip(), matched["MaTTHC"] if matched else "", matched["MaMucDo"] if matched else "", int(matched["TongHoSo"]) if matched else 0, int(matched["HoSoTrucTuyen"]) if matched else 0])

    dv_headers = [
        "Tổng HS Tỉnh", "Đã ĐB KhoiTao 175 (ec=0)", "175: Trực tuyến (Kenh=2)", "175: Trực tiếp (Kenh=1)", "Tỷ lệ TT 175",
        "Chưa ĐB KhoiTao ec=0", "Cổng: Đã lên Cổng", "Cổng: Trực tuyến", "Cổng: Trực tiếp", "Tỷ lệ TT Cổng", "Chưa lên Cổng",
    ]
    dv_widths = [12, 18, 18, 18, 13, 16, 15, 14, 14, 13, 13]

    def build_dv_row(idx, code, name, extra, st):
        return [
            idx, code, name, *extra,
            st["total"], st["kt_ec0"], st["s175_onl"], st["s175_dir"], pct_str(st["s175_onl"], st["kt_ec0"]),
            st["kt_no_ec0"], st["c_any"], st["c_onl"], st["c_dir"], pct_str(st["c_onl"], st["c_any"]), st["not_c"],
        ]

    sh_dv_root = [build_dv_row(idx, k[0], k[1], [k[2]], st) for idx, (k, st) in enumerate(sorted(dv_root_stats.items(), key=lambda x: (-x[1]["s175_onl"], -x[1]["total"])), 1)]
    sh_dv_det = [build_dv_row(idx, ac, dv_det_meta[ac]["name"], [dv_det_meta[ac]["parent_code"], dv_det_meta[ac]["parent_name"], dv_det_meta[ac]["root_code"], dv_det_meta[ac]["root_name"], dv_det_meta[ac].get("level", "")], st) for idx, (ac, st) in enumerate(sorted(dv_det_stats.items(), key=lambda x: (-x[1]["s175_onl"], -x[1]["total"])), 1)]
    sh_tthc = []
    for idx, (c2, st) in enumerate(sorted(tthc_stats.items(), key=lambda x: (-x[1]["s175_onl"], -x[1]["total"])), 1):
        tt_status = "Đã đóng (status=0)" if c2 in meta_48 else ("Đang mở (status=1)" if c2 in active_by_c2 else "Khác")
        muc = (tthc_map.get(c2, {})).get("MaMucDo", "") or "(Chưa gắn)"
        sh_tthc.append(build_dv_row(idx, c2, get_tthc_name(c2), [tt_status, muc], st))

    main_out = os.path.join(BASE_DV, "BaoCao_DichVuCongTrucTuyen_DuLieuTinh.xlsx")
    saved_main = safe_write_multisheet([
        {"name": "TongHop_SoSanh_Cong_Tinh", "headers": sh1_headers, "widths": sh1_widths, "rows": sh1_rows},
        {"name": "PhanTich_TrangThai_175_Cong", "headers": ["Nhóm phân tích", "Phân loại", "Hạng mục chi tiết", "Số lượng", "Diễn giải chi tiết"], "widths": [30, 30, 44, 13, 84], "rows": sh2_rows},
        {"name": "ChiTiet_3_1_48_TTHC", "headers": ["STT", "Mã TTHC", "Tên TTHC", "Mức DVCTT (Cổng)", "Đơn vị", "Mã mức độ (iGate)", "Tên mức độ", "Công khai", "Tổng HS Tỉnh", "HS TT Tỉnh"], "widths": [6, 13, 52, 22, 24, 15, 18, 12, 13, 14], "rows": sh_31_detail},
        {"name": "ChiTiet_3_2_DVC_2014", "headers": ["STT", "Mã DVC", "Tên DVC (Cổng)", "Phát sinh HS TT (Cổng)", "TTHC liên quan", "Khớp Mã TTHC Tỉnh", "Mức độ", "Tổng HS Tỉnh", "HS TT Tỉnh"], "widths": [6, 14, 52, 22, 48, 15, 14, 13, 14], "rows": sh_32_detail},
        {"name": "ThongKe_Tinh_TheoDonViCap1", "headers": ["STT", "Mã ĐV Cấp 1", "Đơn vị Cấp 1 / Cha chủ quản", "Cấp", *dv_headers], "widths": [6, 14, 42, 13, *dv_widths], "rows": sh_dv_root},
        {"name": "ThongKe_Tinh_TheoDonViChiTiet", "headers": ["STT", "Mã ĐV", "Tên đơn vị (chuẩn API)", "Mã ĐV Cha", "Tên ĐV Cha", "Mã ĐV Cấp 1", "Đơn vị Cấp 1 chủ quản", "Cấp", *dv_headers], "widths": [6, 15, 42, 14, 34, 14, 36, 12, *dv_widths], "rows": sh_dv_det},
        {"name": "ThongKe_TheoTTHC_104", "headers": ["STT", "Mã TTHC", "Tên TTHC", "Trạng thái iGate", "Mức độ iGate", *dv_headers], "widths": [6, 13, 50, 18, 14, *dv_widths], "rows": sh_tthc},
    ], main_out)
    print(f"Saved main: {saved_main} ({os.path.getsize(saved_main):,} B)")

    os.makedirs(CHITIET_OUT_DIR, exist_ok=True)
    for old_fn in os.listdir(CHITIET_OUT_DIR):
        if old_fn.endswith(".xlsx"):
            try:
                os.remove(os.path.join(CHITIET_OUT_DIR, old_fn))
            except PermissionError:
                pass

    f1 = safe_write_large_single(
        f"175_TrucTuyen_{len(rows_175_onl)}",
        ["STT", "Mã hồ sơ", "Mã TTHC", "Tên TTHC", "Mã ĐV", "Tên đơn vị", "Mã ĐV Cấp 1", "Đơn vị Cấp 1", "Ngày tiếp nhận", "Trạng thái 1C", "Ngày ĐB KhoiTao", "Thẻ 175", "HT iGate", "Nguồn ĐB KhoiTao", "Trạng thái Cổng"],
        [7, 24, 12, 44, 14, 34, 13, 32, 20, 18, 20, 24, 14, 24, 32],
        rows_175_onl,
        os.path.join(CHITIET_OUT_DIR, f"1_HS_175_NopTrucTuyen_Kenh2_{len(rows_175_onl)}.xlsx"),
    )
    print(f"Saved F1: {f1} ({len(rows_175_onl):,} rows)")

    f2 = safe_write_large_single(
        f"175_TrucTiep_{len(rows_175_dir)}",
        ["STT", "Mã hồ sơ", "Mã TTHC", "Tên TTHC", "Mã ĐV", "Tên đơn vị", "Mã ĐV Cấp 1", "Đơn vị Cấp 1", "Ngày tiếp nhận", "Trạng thái 1C", "Ngày ĐB KhoiTao", "Thẻ 175", "HT iGate", "Nguồn ĐB KhoiTao", "Trạng thái Cổng"],
        [7, 24, 12, 44, 14, 34, 13, 32, 20, 18, 20, 24, 14, 24, 32],
        rows_175_dir,
        os.path.join(CHITIET_OUT_DIR, f"2_HS_175_NopTrucTiep_Kenh1_{len(rows_175_dir)}.xlsx"),
    )
    print(f"Saved F2: {f2} ({len(rows_175_dir):,} rows)")

    f3 = safe_write_multisheet([{
        "name": "ChuaDongBo_KhoiTao175",
        "headers": ["STT", "Mã hồ sơ", "Mã TTHC", "Tên TTHC", "Mã ĐV", "Tên đơn vị", "Mã ĐV Cấp 1", "Đơn vị Cấp 1", "Ngày tiếp nhận", "Trạng thái 1C", "HT iGate", "DaDongBo", "Tình trạng KhoiTao 175", "Trạng thái Cổng"],
        "widths": [7, 24, 12, 44, 14, 34, 13, 32, 20, 18, 14, 10, 26, 32],
        "rows": rows_no_kt,
    }], os.path.join(CHITIET_OUT_DIR, f"3_HS_ChuaDongBo_KhoiTao_175_ec0_{len(rows_no_kt)}.xlsx"))
    print(f"Saved F3: {f3} ({len(rows_no_kt):,} rows)")

    f4 = safe_write_multisheet([{
        "name": "Lech_iGate_vs_175",
        "headers": ["STT", "Mã hồ sơ", "Mã TTHC", "Tên TTHC", "Mã ĐV", "Tên đơn vị", "Mã ĐV Cấp 1", "Đơn vị Cấp 1", "Ngày tiếp nhận", "Trạng thái 1C", "HT UI iGate", "Thẻ XML gửi 175", "Nguồn ĐB KhoiTao", "Trạng thái Cổng"],
        "widths": [7, 24, 12, 44, 14, 34, 13, 32, 20, 18, 16, 26, 24, 30],
        "rows": rows_mismatch,
    }], os.path.join(CHITIET_OUT_DIR, "4_HS_Lech_HinhThucNop_iGate_vs_175.xlsx"))
    print(f"Saved F4: {f4} ({len(rows_mismatch):,} rows)")


if __name__ == "__main__":
    main()
