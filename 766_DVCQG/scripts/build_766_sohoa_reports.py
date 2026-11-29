import csv
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter

SCRATCH = r"C:\Users\K\.gemini\antigravity\brain\fedb68f0-1620-4c50-abbe-e029b927ca6e\scratch"
OUT_DIR = r"c:\Users\K\Documents\1\out_766"
BASE_SH = r"C:\Users\K\Documents\1\766_DVCQG\766\Số hóa hồ sơ"
TDGQ_DIR = r"C:\Users\K\Documents\1\766_DVCQG\766\Tiến độ giải quyết"
CHITIET_OUT_DIR = os.path.join(BASE_SH, "ChiTiet_DuLieuTinh")

sys.path.append(SCRATCH)
import extract_766_province as exp  # noqa: E402
import build_766_tdgq_reports as b766  # noqa: E402
import apply_agency_tree_to_reports as aat  # noqa: E402
import load_combined_175_sync as lc175  # noqa: E402


def col_i(ref: str) -> int:
    idx = 0
    for ch in ref:
        if ch.isalpha():
            idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx - 1


def read_sheet_rows(fp: str, sheet_xml_path: str = "xl/worksheets/sheet1.xml", min_row: int = 8, ncols: int = 7) -> list[list[str]]:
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
        with z.open(sheet_xml_path) as f:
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

    # 1. Load standardized agency tree, Province dossiers, and procedures
    tree = json.load(open(os.path.join(SCRATCH, "agency_tree_60b87fb5.json"), encoding="utf-8"))
    cat = tree["catalog_by_code"]
    name_to_code = {v["name"].strip(): c for c, v in cat.items() if v.get("name")}

    ct_rows = list(csv.DictReader(open(os.path.join(OUT_DIR, "chi_tiet_ho_so.csv"), encoding="utf-8-sig", newline="")))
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

    # 2. Load 175 Sync Logs (logs/completed + Tự gen XML --send-dvcqg)
    dst1_recs = json.load(open(os.path.join(SCRATCH, "cache_175_dst1_all.json"), encoding="utf-8"))
    kt_ec0, kt_any_last, kt_src = lc175.load_combined_khoitao_ec0()
    kt_resync_nonerr = {}  # latest non-err (ec in '0', '-1') from logs/completed
    for r in dst1_recs:
        if r["svc"] == "KhoiTaoHoSoBN" and r["code"] and not r["has_err"] and r["st175"] != "FAILED":
            kt_resync_nonerr[r["code"]] = r

    kq_recs = json.load(open(os.path.join(SCRATCH, "cache_175_kq_dst9_10.json"), encoding="utf-8"))
    kq_ec0_any = set()
    kq_ec0_file = set()
    kq_trakq_file = set()
    for r in kq_recs:
        c = r["code"]
        if not c:
            continue
        if r["ec"] == "0" and not r["has_err"]:
            kq_ec0_any.add(c)
            if r["n_kq"] > 0:
                kq_ec0_file.add(c)
                if r["svc"] == "TraKetQuaBN":
                    kq_trakq_file.add(c)

    # 3. Load Cổng DVCQG TongHOp.xlsx & 12 Mẫu số / Tử số files
    th_rows = read_sheet_rows(os.path.join(BASE_SH, "TongHOp.xlsx"), "xl/worksheets/sheet1.xml", min_row=3, ncols=10)
    dir_41 = os.path.join(BASE_SH, "TỶ LỆ HỒ SƠ THỦ TỤC HÀNH CHÍNH CÓ CẤP KẾT QUẢ GIẢI QUYẾT THỦ TỤC HÀNH CHÍNH ĐIỆN TỬ - 5,43-6 điểm - 90,54%")
    dir_42 = os.path.join(BASE_SH, "TỶ LỆ HỒ SƠ THỦ TỤC HÀNH CHÍNH THỰC HIỆN SỐ HÓA HỒ SƠ - 3,53-4 điểm - 88,16%")
    dir_43 = os.path.join(BASE_SH, "TỶ LỆ HỒ SƠ KHAI THÁC, SỬ DỤNG LẠI THÔNG TIN, DỮ LIỆU SỐ HÓA - 1,79-2 điểm - 71,57%")
    dir_44 = os.path.join(BASE_SH, "TỶ LỆ HỒ SƠ TTHC ĐƯỢC SỐ HÓA CÓ KẾT NỐI, CHIA SẺ DỮ LIỆU PHỤC VỤ TÁI SỬ DỤNG - 1,28-4 điểm - 31,99%")
    dir_45h = os.path.join(BASE_SH, "TỶ LỆ HỒ SƠ TTHC CÓ SỬ DỤNG THÔNG TIN, DỮ LIỆU DÂN CƯ - 2-2 điểm - 99,8%")
    dir_45t = os.path.join(BASE_SH, "TỶ LỆ TTHC TRIỂN KHAI KẾT NỐI, CHIA SẺ DỮ LIỆU DÂN CƯ PHỤC VỤ GQ TTHC - 1,76-2 điểm - 88,10%")

    m41_set = {r[1].strip() for r in read_sheet_rows(os.path.join(dir_41, "Mẫu số - Tổng hồ sơ đủ điều kiện.xlsx"), min_row=8, ncols=7)}
    t41_set = {r[1].strip() for r in read_sheet_rows(os.path.join(dir_41, "Tử số - Hồ sơ có kết quả điện tử.xlsx"), min_row=8, ncols=7)}
    m42_set = {r[1].strip() for r in read_sheet_rows(os.path.join(dir_42, "Mẫu số - Tổng hồ sơ thuộc thẩm quyền.xlsx"), min_row=8, ncols=7)}
    t42_set = {r[1].strip() for r in read_sheet_rows(os.path.join(dir_42, "Tử số - Hồ sơ đã số hóa.xlsx"), min_row=8, ncols=7)}
    m43_rows = read_sheet_rows(os.path.join(dir_43, "Mẫu số - Tổng số hồ sơ tiếp nhận.xlsx"), min_row=8, ncols=7)
    m43_set = {r[1].strip() for r in m43_rows}
    t43_set = {r[1].strip() for r in read_sheet_rows(os.path.join(dir_43, "Tử số - Hồ sơ khai thác, sử dụng lại dữ liệu số hóa.xlsx"), min_row=8, ncols=7)}
    m44_rows = read_sheet_rows(os.path.join(dir_44, "Mẫu số - Tổng hồ sơ tiếp nhận.xlsx"), min_row=8, ncols=6)
    m44_set = {r[1].strip() for r in m44_rows}
    t44_set = {r[1].strip() for r in read_sheet_rows(os.path.join(dir_44, "Tử số - Hồ sơ đã số hóa có kết nối, chia sẻ dữ liệu.xlsx"), min_row=8, ncols=6)}
    m45h_rows = read_sheet_rows(os.path.join(dir_45h, "Mẫu số - Tổng hồ sơ thuộc phạm vi.xlsx"), min_row=8, ncols=7)
    t45h_rows = read_sheet_rows(os.path.join(dir_45h, "Tử số - Hồ sơ sử dụng dữ liệu dân cư.xlsx"), min_row=8, ncols=7)
    m45h_set = {r[1].strip() for r in m45h_rows}
    t45h_set = {r[1].strip() for r in t45h_rows}
    m45t_rows = read_sheet_rows(os.path.join(dir_45t, "Mẫu s - Tổng TTHC thuộc phạm vi.xlsx"), min_row=8, ncols=5)
    t45t_rows = read_sheet_rows(os.path.join(dir_45t, "Tử số - TTHC kết nối, chia sẻ dữ liệu dân cư.xlsx"), min_row=8, ncols=5)
    m45t_map = {r[1].strip(): r for r in m45t_rows}
    t45t_set = {r[1].strip() for r in t45t_rows}

    cong_dossier_meta = {}
    for r in m43_rows:
        c = r[1].strip()
        if c not in cong_dossier_meta:
            cong_dossier_meta[c] = r[2].strip()
    cong_tthc_name = {r[1].strip(): r[2].strip() for r in m45t_rows}

    def get_tthc_name(c2: str, ma_hs: str = "") -> str:
        if c2 in active_by_c2 and active_by_c2[c2].get("name"):
            return exp.strip_html(active_by_c2[c2]["name"])
        if c2 in proc_common and proc_common[c2].get("name"):
            return proc_common[c2]["name"]
        if c2 in meta_48 and meta_48[c2].get("name"):
            return meta_48[c2]["name"]
        if c2 in cong_tthc_name and cong_tthc_name[c2]:
            return cong_tthc_name[c2]
        if ma_hs and ma_hs in cong_dossier_meta:
            return cong_dossier_meta[ma_hs]
        return ""

    # 4. Aggregate ALL 172,690 Province dossiers using 175 Sync Ground Truth
    dv_det_stats = {}
    dv_det_meta = {}
    dv_root_stats = {}
    tthc_stats = {}
    overall = Counter()

    rows_175_fail_42 = []
    rows_175_fail_44 = []
    rows_175_no_khoitao = []
    rows_175_fail_41 = []
    master_rows = []

    for idx_hs, r in enumerate(ct_rows, 1):
        c = r["MaHoSo"].strip()
        c2 = r["MaTTHC_2Doan"].strip()
        ag = aat.resolve_agency(r, cat, name_to_code)
        ac = ag["code"]
        rk = (ag["root_code"], ag["root_name"], ag.get("level", ""))
        dv_det_meta[ac] = ag

        ds = dv_det_stats.setdefault(ac, Counter())
        rs = dv_root_stats.setdefault(rk, Counter())
        ts = tthc_stats.setdefault(c2, Counter())

        # 175 Trạng thái mới đăng ký (KhoiTaoHoSoBN ec=0)
        k_ec0 = kt_ec0.get(c)
        k_nonerr = kt_resync_nonerr.get(c)
        k_any = kt_any_last.get(c)

        has_kt_ec0 = k_ec0 is not None
        s175_42 = bool(k_ec0 and ("1" in k_ec0["dsh"]))
        s175_43 = bool(k_ec0 and any(v in ("1", "2") for v in k_ec0["tsd"]))
        s175_44 = bool(k_ec0 and ("1" in k_ec0["kho"]))
        s175_45 = bool(k_ec0 and ("1" in k_ec0["csdl"]))
        s175_resync_42 = bool((not s175_42) and k_nonerr and ("1" in k_nonerr["dsh"]))

        # 175 Kết quả điện tử (TT 9/10 ec=0)
        has_kq_sync = c in kq_ec0_any
        s175_41 = c in kq_ec0_file
        s175_41_trakq = c in kq_trakq_file

        # Cổng DVCQG
        in_m41, in_t41 = c in m41_set, c in t41_set
        in_m42, in_t42 = c in m42_set, c in t42_set
        in_m43, in_t43 = c in m43_set, c in t43_set
        in_m44, in_t44 = c in m44_set, c in t44_set
        in_m45h, in_t45h = c in m45h_set, c in t45h_set

        is_selfgen = bool(has_kt_ec0 and k_ec0.get("source", "").startswith("TuGen_XML"))
        kt_status_label = (
            f"Đã ĐB KhoiTao ({k_ec0.get('source', '175')})" if has_kt_ec0 else (
                "Chỉ có KhoiTao ec=-1 (tồn tại)" if (k_any and k_any["ec"] == "-1" and not k_any["has_err"]) else (
                    "Gửi KhoiTao FAILED trên 175" if k_any else "Chưa từng gửi KhoiTao lên 175"
                )
            )
        )

        overall["total"] += 1
        overall["kt_ec0"] += int(has_kt_ec0)
        overall["kt_logs_ec0"] += int(has_kt_ec0 and not is_selfgen)
        overall["kt_selfgen_ec0"] += int(is_selfgen)
        overall["kt_no_ec0"] += int(not has_kt_ec0)
        overall["kt_ec_neg1"] += int((not has_kt_ec0) and bool(k_any and k_any["ec"] == "-1" and not k_any["has_err"]))
        overall["kt_failed"] += int((not has_kt_ec0) and bool(k_any and (k_any["has_err"] or k_any["st175"] == "FAILED")))
        overall["kt_never"] += int(k_any is None)

        overall["s175_42"] += int(s175_42)
        overall["s175_42_fail"] += int(has_kt_ec0 and not s175_42)
        overall["s175_42_resync_ecneg1"] += int(s175_resync_42)
        overall["s175_43"] += int(s175_43)
        overall["s175_44"] += int(s175_44)
        overall["s175_45"] += int(s175_45)
        overall["has_kq_sync"] += int(has_kq_sync)
        overall["s175_41"] += int(s175_41)
        overall["s175_41_trakq"] += int(s175_41_trakq)
        overall["s175_41_nofile"] += int(has_kq_sync and not s175_41)

        overall["m41"] += int(in_m41); overall["t41"] += int(in_t41)
        overall["m42"] += int(in_m42); overall["t42"] += int(in_t42)
        overall["m43"] += int(in_m43); overall["t43"] += int(in_t43)
        overall["m44"] += int(in_m44); overall["t44"] += int(in_t44)
        overall["m45h"] += int(in_m45h); overall["t45h"] += int(in_t45h)

        for st in (ds, rs, ts):
            st["total"] += 1
            st["kt_ec0"] += int(has_kt_ec0)
            st["kt_no_ec0"] += int(not has_kt_ec0)
            st["has_kq_sync"] += int(has_kq_sync)
            st["s175_41"] += int(s175_41)
            st["s175_41_nofile"] += int(has_kq_sync and not s175_41)
            st["s175_42"] += int(s175_42)
            st["s175_42_fail"] += int(has_kt_ec0 and not s175_42)
            st["s175_43"] += int(s175_43)
            st["s175_44"] += int(s175_44)
            st["s175_45"] += int(s175_45)
            st["m41"] += int(in_m41); st["t41"] += int(in_t41)
            st["m42"] += int(in_m42); st["t42"] += int(in_t42)
            st["m43"] += int(in_m43); st["t43"] += int(in_t43)
            st["m44"] += int(in_m44); st["t44"] += int(in_t44)
            st["m45h"] += int(in_m45h); st["t45h"] += int(in_t45h)

        t_name = get_tthc_name(c2, c)
        miss_reason = ""
        if not in_m43:
            _, nct, _ = b766.classify_missing_reason(r, lv_map.get(c), tinfo)
            miss_reason = nct

        # Defect File 1: KhoiTaoHoSoBN ec=0 thiếu <TaiLieuNop>/<DuocSoHoa> (74,712)
        if has_kt_ec0 and not s175_42:
            rows_175_fail_42.append([
                len(rows_175_fail_42) + 1, c, c2, t_name,
                ac, ag["name"], ag["root_code"], ag["root_name"],
                r["NgayTiepNhan"], r["TrangThai"], k_ec0["dt"][:19],
                k_ec0["n_tln"], ",".join(k_ec0["dsh"]) or "(Không có)",
                "Có bản gửi lại ec=-1" if s175_resync_42 else "Chưa có bản ĐB số hóa",
                "Đạt 4.2 Cổng" if in_t42 else ("Chưa đạt 4.2 Cổng" if in_m42 else "Ngoài Mẫu 4.2 Cổng"),
                "iGate: KQ=" + r["CoKetQuaDienTu"] + ", TPHS=" + r["CoFileTPHS"],
            ])

        # Defect File 2: KhoiTaoHoSoBN ec=0 thiếu Kho/Tái sử dụng (106,799)
        if has_kt_ec0 and not s175_44:
            rows_175_fail_44.append([
                len(rows_175_fail_44) + 1, c, c2, t_name,
                ac, ag["name"], ag["root_code"], ag["root_name"],
                r["NgayTiepNhan"], r["TrangThai"], k_ec0["dt"][:19],
                k_ec0["n_tln"], ",".join(k_ec0["dsh"]) or "0/Trống",
                ",".join(k_ec0["tsd"]) or "0/Trống", ",".join(k_ec0["kho"]) or "0/Trống",
                "Đạt 4.3" if in_t43 else "Chưa đạt 4.3",
                "Đạt 4.4" if in_t44 else "Chưa đạt 4.4",
            ])

        # Defect File 3: Chưa đồng bộ KhoiTaoHoSoBN ec=0 (21,190)
        if not has_kt_ec0:
            rows_175_no_khoitao.append([
                len(rows_175_no_khoitao) + 1, c, c2, t_name,
                ac, ag["name"], ag["root_code"], ag["root_name"],
                r["NgayTiepNhan"], r["TrangThai"], r["HinhThucNop"], r["DaDongBo"],
                kt_status_label,
                k_any["dt"][:19] if k_any else "—",
                "Đã lên Mẫu 4.3-4.5 Cổng" if in_m43 else f"Chưa lên Cổng ({miss_reason})",
            ])

        # Defect File 4: Kết quả 175 / 4.1 thiếu file (1,970 đã gửi TT9/10 nhưng n_kq=0 + chưa đạt 4.1 trên Cổng)
        if (has_kq_sync and not s175_41) or (in_m41 and not in_t41):
            rows_175_fail_41.append([
                len(rows_175_fail_41) + 1, c, c2, t_name,
                ac, ag["name"], ag["root_code"], ag["root_name"],
                r["NgayTiepNhan"], r["TrangThai"],
                "Có (ec=0, KQ>0)" if s175_41 else ("Đã gửi TT9/10 nhưng n_kq=0" if has_kq_sync else "Chưa ĐB TT9/10 (ec=0)"),
                "Có" if r["CoKetQuaDienTu"] == "1" else "Không",
                "Đạt 4.1 Cổng" if in_t41 else ("Chưa đạt 4.1 Cổng" if in_m41 else "Ngoài Mẫu 4.1"),
            ])

        master_rows.append([
            idx_hs, c, c2, t_name,
            ac, ag["name"], ag["root_code"], ag["root_name"],
            r["NgayTiepNhan"], r["TrangThai"],
            kt_status_label,
            k_ec0["dt"][:19] if has_kt_ec0 else "",
            "Có" if s175_41 else ("Không có KQ" if has_kq_sync else "Chưa ĐB 9/10"),
            "Có" if s175_42 else ("Không" if has_kt_ec0 else "Chưa ĐB 1"),
            "Có" if s175_43 else ("Không" if has_kt_ec0 else "Chưa ĐB 1"),
            "Có" if s175_44 else ("Không" if has_kt_ec0 else "Chưa ĐB 1"),
            "Có" if s175_45 else ("Không" if has_kt_ec0 else "Chưa ĐB 1"),
            "Đạt 4.1" if in_t41 else ("Chưa đạt 4.1" if in_m41 else "Ngoài Mẫu"),
            "Đạt 4.2" if in_t42 else ("Chưa đạt 4.2" if in_m42 else "Ngoài Mẫu"),
            "Đạt 4.3" if in_t43 else ("Chưa đạt 4.3" if in_m43 else "Chưa lên Cổng"),
            "Đạt 4.4" if in_t44 else ("Chưa đạt 4.4" if in_m44 else "Chưa lên Cổng"),
            "Đạt 4.5" if in_t45h else ("Chưa đạt 4.5" if in_m45h else "Chưa lên Cổng"),
        ])

    assert overall["total"] == 172690
    print(f"Verified 175+TuGen Số hóa: kt_ec0={overall['kt_ec0']:,} (logs={overall['kt_logs_ec0']:,} + selfgen={overall['kt_selfgen_ec0']:,}), 4.1_175={overall['s175_41']:,}/{overall['has_kq_sync']:,}, 4.2={overall['s175_42']:,}, 4.3={overall['s175_43']:,}, 4.4={overall['s175_44']:,}, 4.5={overall['s175_45']:,}")

    # 5. Sheet 1: TongHop_SoSanh_Cong_Tinh (chuẩn 175 vs Cổng DVCQG)
    all_active_c2 = set(active_by_c2.keys())
    act_in_m45t = all_active_c2 & set(m45t_map.keys())
    act_in_t45t = all_active_c2 & t45t_set

    sh1_headers = [
        "Mã chỉ tiêu", "Tên chỉ tiêu (nhóm Số hóa hồ sơ)",
        "Tử số Cổng", "Mẫu số Cổng", "Tỷ lệ Cổng",
        "Đạt dưới Tỉnh (trên trục 175)", "Mẫu xét dưới Tỉnh (đã ĐB 175)", "Tỷ lệ Tỉnh trên 175",
        "Chưa đạt trên 175",
        "Tập Tỉnh trên Cổng (Đạt / Mẫu)",
        "Ghi chú nguồn trích xuất 175 & đối chiếu Cổng",
    ]
    sh1_widths = [12, 34, 13, 13, 12, 16, 16, 14, 15, 24, 62]
    sh1_rows = [
        [
            "4.1", "Kết quả giải quyết TTHC điện tử",
            len(t41_set), len(m41_set), "90.47%",
            overall["s175_41"], overall["has_kq_sync"], pct_str(overall["s175_41"], overall["has_kq_sync"]),
            overall["s175_41_nofile"],
            f"{overall['t41']:,} / {overall['m41']:,} ({pct_str(overall['t41'], overall['m41'])})",
            f"Lấy từ gói đồng bộ KQ lên 175 (TraKetQuaBN & TT9 ErrorCode=0 có <DanhSachGiayToKetQua>): {overall['s175_41']:,}/{overall['has_kq_sync']:,} (trong đó {overall['s175_41_trakq']:,} qua TraKetQuaBN); {overall['s175_41_nofile']:,} HS đã gửi TT9/10 nhưng không có thẻ giấy tờ KQ.",
        ],
        [
            "4.2", "Thực hiện số hóa hồ sơ TTHC",
            len(t42_set), len(m42_set), "88.20%",
            overall["s175_42"], overall["kt_ec0"], pct_str(overall["s175_42"], overall["kt_ec0"]),
            overall["s175_42_fail"],
            f"{overall['t42']:,} / {overall['m42']:,} ({pct_str(overall['t42'], overall['m42'])})",
            f"Từ KhoiTaoHoSoBN ec=0 ({overall['kt_logs_ec0']:,} từ 175 logs/completed + {overall['kt_selfgen_ec0']:,} từ Tự gen XML --send-dvcqg): {overall['s175_42']:,}/{overall['kt_ec0']:,} ({pct_str(overall['s175_42'], overall['kt_ec0'])}) có <TaiLieuNop>+<DuocSoHoa>=1; còn {overall['s175_42_fail']:,} HS thiếu thẻ số hóa.",
        ],
        [
            "4.3", "Khai thác, sử dụng lại dữ liệu số hóa",
            len(t43_set), len(m43_rows), "73.37%",
            overall["s175_43"], overall["kt_ec0"], pct_str(overall["s175_43"], overall["kt_ec0"]),
            overall["kt_ec0"] - overall["s175_43"],
            f"{overall['t43']:,} / {overall['m43']:,} ({pct_str(overall['t43'], overall['m43'])})",
            f"Từ KhoiTaoHoSoBN ec=0 (175 logs + Tự gen XML): {overall['s175_43']:,}/{overall['kt_ec0']:,} ({pct_str(overall['s175_43'], overall['kt_ec0'])}) gắn <DuocTaiSuDung>=2; còn lại gắn =0 hoặc thiếu <TaiLieuNop>.",
        ],
        [
            "4.4", "Kết nối, chia sẻ kho dữ liệu phục vụ tái sử dụng",
            len(t44_set), len(m44_rows), "32.80%",
            overall["s175_44"], overall["kt_ec0"], pct_str(overall["s175_44"], overall['kt_ec0']),
            overall["kt_ec0"] - overall["s175_44"],
            f"{overall['t44']:,} / {overall['m44']:,} ({pct_str(overall['t44'], overall['m44'])})",
            f"Từ KhoiTaoHoSoBN ec=0 (175 logs + Tự gen XML): {overall['s175_44']:,}/{overall['kt_ec0']:,} ({pct_str(overall['s175_44'], overall['kt_ec0'])}) gắn <DuocLayTuKhoDMQG>=1; còn lại gắn =0 hoặc thiếu <TaiLieuNop>.",
        ],
        [
            "4.5 (HS)", "Ứng dụng dữ liệu dân cư — Hồ sơ",
            len(t45h_rows), len(m45h_rows), "99.83%",
            overall["s175_45"], overall["kt_ec0"], pct_str(overall["s175_45"], overall["kt_ec0"]),
            overall["kt_ec0"] - overall["s175_45"],
            f"{overall['t45h']:,} / {overall['m45h']:,} ({pct_str(overall['t45h'], overall['m45h'])})",
            f"Lấy từ KhoiTaoHoSoBN (ec=0): 100% ({overall['s175_45']:,}/{overall['kt_ec0']:,}) gắn <DSKetNoiCSDL><MaCSDL>1</MaCSDL></DSKetNoiCSDL>; lưu ý <TaiKhoanDuocXacThucVoiVNeID>=0 toàn bộ.",
        ],
        [
            "4.5 (TTHC)", "Ứng dụng dữ liệu dân cư — Thủ tục HC",
            len(t45t_set), len(m45t_map), "88.10%",
            len(act_in_t45t), len(act_in_m45t), pct_str(len(act_in_t45t), len(act_in_m45t)),
            len(act_in_m45t - act_in_t45t),
            f"{len(act_in_t45t)} / {len(act_in_m45t)} (69/70 TTHC phát sinh HS)",
            "Trong 132 TTHC hoạt động status=1 dưới Tỉnh: 115 TTHC thuộc Mẫu 1.311 (67 Đạt, 48 Chưa đạt — chỉ 1 TTHC có phát sinh HS, 47 chưa phát sinh HS); 17 TTHC ngoài 1.311.",
        ],
    ]

    # Sheet 2: PhanTich_TrangThaiDongBo_175
    sh2_rows = [
        ["1. Phạm vi đồng bộ KhoiTaoHoSoBN (dst=1) trên 172.690 HS Tỉnh", "Tổng hợp đồng bộ KhoiTaoHoSoBN ec=0 (175 logs + Tự gen XML)", "Mẫu xét chính thức từ 175 + Tự gen XML (4.2–4.5)", overall["kt_ec0"], f"Gồm {overall['kt_logs_ec0']:,} HS từ /logs/completed (ec=0) + {overall['kt_selfgen_ec0']:,} HS từ các đợt tự gen XML (--send-dvcqg ngày 28–29/11 không ghi vào logs/completed)."],
        ["1a. Nguồn Tự gen XML (--send-dvcqg, không ghi logs/completed)", "Gói KhoiTaoHoSoBN tự gen XML nhận ErrorCode=0 từ DVCQG", "batch_2b, batch_2c, batch_464, tphs_modified, tphs_36, pilot_5, batch_750", overall["kt_selfgen_ec0"], "Khi đẩy qua /integration/dvcqg175/mapi/--send-dvcqg, DVCQG trả ErrorCode=0 thành công (đã gắn đủ DuocSoHoa=1, DuocTaiSuDung=2, DuocLayTuKhoDMQG=1, MaCSDL=1, KenhThucHien=2) nhưng iGate không lưu vào /logs/completed."],
        ["1b. Nhóm chưa có KhoiTaoHoSoBN ErrorCode=0", "Chỉ có KhoiTaoHoSoBN trả về ErrorCode=-1", "Hồ sơ đã tồn tại trên DVCQG", overall["kt_ec_neg1"], "Đã gửi gói KhoiTaoHoSoBN nhưng Cổng trả mã -1 'đã tồn tại, không thể đồng bộ'."],
        ["1c. Nhóm chưa có KhoiTaoHoSoBN ErrorCode=0", "Gửi KhoiTaoHoSoBN bị FAILED trên 175", "Lỗi đồng bộ bước khởi tạo", overall["kt_failed"], "Tất cả các lần gửi KhoiTaoHoSoBN đều thất bại (FAILED) và chưa được tự gen XML bù."],
        ["1d. Nhóm chưa có KhoiTaoHoSoBN ErrorCode=0", "Chưa từng phát sinh gói KhoiTaoHoSoBN", "Chủ yếu thuộc 48 TTHC Đóng (isSync175=0)", overall["kt_never"], "Gồm 9.600 HS thuộc 48 TTHC Đóng (status=0, isSync175=0) và hồ sơ Dừng/Hủy chưa đồng bộ."],
        ["2. Chỉ tiêu 4.2 trên KhoiTaoHoSoBN (ec=0)", "Có <TaiLieuNop> + <DuocSoHoa>1</DuocSoHoa>", "Đạt số hóa ngay tại bước khởi tạo (175 + Tự gen XML)", overall["s175_42"], f"Tỷ lệ đạt {pct_str(overall['s175_42'], overall['kt_ec0'])} trên tổng {overall['kt_ec0']:,} HS (trong đó {overall['s175_42_fail']:,} HS thiếu thẻ số hóa)."],
        ["3. Chỉ tiêu 4.3 & 4.4 trên KhoiTaoHoSoBN (ec=0)", "Gắn <DuocTaiSuDung>=2 & <DuocLayTuKhoDMQG>=1", "Đạt tái sử dụng & kho DMQG (175 + Tự gen XML)", overall["s175_44"], f"Tỷ lệ đạt {pct_str(overall['s175_44'], overall['kt_ec0'])} (gồm 44.701 từ logs/completed + gần toàn bộ {overall['kt_selfgen_ec0']:,} HS tự gen XML)."],
        ["4. Chỉ tiêu 4.1 Kết quả điện tử trên 175 (dst=9/10 ec=0)", "Gói TraKetQuaBN / TT9 ec=0 có <DanhSachGiayToKetQua>", "Đã đồng bộ tệp kết quả điện tử lên 175", overall["s175_41"], f"Trong {overall['has_kq_sync']:,} HS đã đồng bộ TT9/10 (ec=0), có {overall['s175_41']:,} HS có tệp KQĐT ({overall['s175_41_trakq']:,} qua TraKetQuaBN) và {overall['s175_41_nofile']:,} HS thiếu thẻ giấy tờ KQĐT (lưu ý gói 9/10 tự gen XML chỉ cập nhật trạng thái, chưa đính kèm DanhSachGiayToKetQua)."],
        ["5. Giao dịch 175 + Tự gen ngoài tệp 172.690 HS Tỉnh", "KhoiTaoHoSoBN ec=0 ngoài tệp 01/06–28/11", "Gồm HS ngày 29/11 hoặc ngoài kỳ trích xuất", 168081 - overall["kt_ec0"], f"Tổng hợp toàn bộ KhoiTaoHoSoBN ec=0 (175 logs + Tự gen XML) có 168.081 HS ({overall['kt_ec0']:,} thuộc tệp 172.690 HS Tỉnh)."],
    ]

    # Sheet 3: TongHop_Cong_TheoDonVi (546 rows)
    sh3_rows = [
        [r[0], r[1], r[2], r[3], r[4], r[5], int(float(r[6])) if r[6] else 0, int(float(r[7])) if r[7] else 0, int(float(r[8])) if r[8] else 0, r[9]]
        for r in th_rows
    ]

    # Sheets 4, 5, 6: Units & TTHC with 175 stats + Cổng stats
    m_headers = [
        "Tổng HS Tỉnh", "Đã ĐB KhoiTao (ec=0)", "Chưa ĐB KhoiTao (ec=0)",
        "ĐB KQ 9/10 (ec=0)", "Có file KQ 175 (4.1)", "Tỷ lệ 4.1 (175)",
        "Số hóa 175 (4.2)", "Thiếu SH 175", "Tỷ lệ 4.2 (175)",
        "Tái SD 175 (4.3)", "Tỷ lệ 4.3 (175)",
        "Kho DMQG 175 (4.4)", "Tỷ lệ 4.4 (175)",
        "CSDL Dân cư 175 (4.5)",
        "Cổng: Đạt/Mẫu 4.1", "Cổng: Đạt/Mẫu 4.2", "Cổng: Đạt/Mẫu 4.3", "Cổng: Đạt/Mẫu 4.4", "Cổng: Đạt/Mẫu 4.5",
    ]
    m_widths = [12, 16, 17, 15, 15, 13, 14, 13, 13, 14, 13, 15, 13, 16, 17, 17, 17, 17, 17]

    def build_row(idx, code, name, extra, st):
        return [
            idx, code, name, *extra,
            st["total"], st["kt_ec0"], st["kt_no_ec0"],
            st["has_kq_sync"], st["s175_41"], pct_str(st["s175_41"], st["has_kq_sync"]),
            st["s175_42"], st["s175_42_fail"], pct_str(st["s175_42"], st["kt_ec0"]),
            st["s175_43"], pct_str(st["s175_43"], st["kt_ec0"]),
            st["s175_44"], pct_str(st["s175_44"], st["kt_ec0"]),
            st["s175_45"],
            f"{st['t41']:,} / {st['m41']:,}", f"{st['t42']:,} / {st['m42']:,}",
            f"{st['t43']:,} / {st['m43']:,}", f"{st['t44']:,} / {st['m44']:,}", f"{st['t45h']:,} / {st['m45h']:,}",
        ]

    sh_dv_root = [
        build_row(idx, k[0], k[1], [k[2]], st)
        for idx, (k, st) in enumerate(sorted(dv_root_stats.items(), key=lambda x: (-x[1]["s175_42_fail"], -x[1]["total"])), 1)
    ]
    sh_dv_det = [
        build_row(
            idx, ac, dv_det_meta[ac]["name"],
            [dv_det_meta[ac]["parent_code"], dv_det_meta[ac]["parent_name"], dv_det_meta[ac]["root_code"], dv_det_meta[ac]["root_name"], dv_det_meta[ac].get("level", "")],
            st,
        )
        for idx, (ac, st) in enumerate(sorted(dv_det_stats.items(), key=lambda x: (-x[1]["s175_42_fail"], -x[1]["total"])), 1)
    ]
    sh_tthc = []
    for idx, (c2, st) in enumerate(sorted(tthc_stats.items(), key=lambda x: (-x[1]["s175_42_fail"], -x[1]["total"])), 1):
        tt_status = "Đã đóng (status=0)" if c2 in meta_48 else ("Đang mở (status=1)" if c2 in active_by_c2 else "Khác")
        st_45t = "Đạt (1.155)" if c2 in t45t_set else ("Chưa đạt (1.311)" if c2 in m45t_map else "Ngoài 1.311")
        sh_tthc.append(build_row(idx, c2, get_tthc_name(c2), [tt_status, st_45t], st))

    sh_t45_defects = []
    for c2 in sorted(act_in_m45t - act_in_t45t):
        p = active_by_c2[c2]
        m_row = m45t_map[c2]
        hs_cnt = tthc_stats[c2]["total"] if c2 in tthc_stats else 0
        sh_t45_defects.append([len(sh_t45_defects) + 1, c2, get_tthc_name(c2), p.get("sectorName", ""), "Thuộc Mẫu 1.311 — CHƯA đạt 1.155", m_row[3], m_row[4], hs_cnt, "Có phát sinh HS" if hs_cnt > 0 else "Chưa phát sinh HS"])
    for c2 in sorted(all_active_c2 - set(m45t_map.keys())):
        p = active_by_c2[c2]
        hs_cnt = tthc_stats[c2]["total"] if c2 in tthc_stats else 0
        sh_t45_defects.append([len(sh_t45_defects) + 1, c2, get_tthc_name(c2), p.get("sectorName", ""), "Ngoài Mẫu 1.311 Cổng DVCQG", "—", "—", hs_cnt, "Có phát sinh HS" if hs_cnt > 0 else "Chưa phát sinh HS"])

    main_out = os.path.join(BASE_SH, "BaoCao_SoHoaHoSo_DuLieuTinh.xlsx")
    saved_main = safe_write_multisheet([
        {"name": "TongHop_SoSanh_Cong_Tinh", "headers": sh1_headers, "widths": sh1_widths, "rows": sh1_rows},
        {"name": "PhanTich_TrangThaiDongBo_175", "headers": ["Nhóm phân tích", "Trạng thái 175", "Nội dung chi tiết", "Số lượng", "Diễn giải chi tiết"], "widths": [30, 32, 40, 13, 82], "rows": sh2_rows},
        {"name": "TongHop_Cong_TheoDonVi", "headers": ["Cấp đơn vị", "Mã đơn vị", "Tên đơn vị (Cổng)", "Năm", "Mã", "Chỉ số", "Tổng số", "Đạt", "Cần xét", "Tỷ lệ (%)"], "widths": [18, 15, 44, 8, 10, 42, 12, 14, 14, 12], "rows": sh3_rows},
        {"name": "ThongKe_Tinh_TheoDonViCap1", "headers": ["STT", "Mã ĐV Cấp 1", "Đơn vị Cấp 1 / Cha chủ quản", "Cấp", *m_headers], "widths": [6, 14, 42, 13, *m_widths], "rows": sh_dv_root},
        {"name": "ThongKe_Tinh_TheoDonViChiTiet", "headers": ["STT", "Mã ĐV", "Tên đơn vị (chuẩn API)", "Mã ĐV Cha", "Tên ĐV Cha", "Mã ĐV Cấp 1", "Đơn vị Cấp 1 chủ quản", "Cấp", *m_headers], "widths": [6, 15, 42, 14, 34, 14, 36, 12, *m_widths], "rows": sh_dv_det},
        {"name": "ThongKe_TheoTTHC", "headers": ["STT", "Mã TTHC", "Tên TTHC", "Trạng thái iGate", "4.5 TTHC Cổng", *m_headers], "widths": [6, 13, 50, 18, 20, *m_widths], "rows": sh_tthc},
        {"name": "DS_TTHC_4_5_ChuaDat", "headers": ["STT", "Mã TTHC", "Tên TTHC", "Lĩnh vực", "Phân loại 4.5 TTHC", "Ngày công khai", "Đơn vị ban hành (Cổng)", "Số HS Tỉnh", "Tình trạng phát sinh HS"], "widths": [6, 14, 56, 26, 30, 14, 34, 12, 22], "rows": sh_t45_defects},
    ], main_out)
    print(f"Saved main: {saved_main} ({os.path.getsize(saved_main):,} B)")

    # Write clean 175-based detail files in ChiTiet_DuLieuTinh (remove stale old files if present)
    os.makedirs(CHITIET_OUT_DIR, exist_ok=True)
    for old_fn in os.listdir(CHITIET_OUT_DIR):
        if old_fn.endswith(".xlsx"):
            try:
                os.remove(os.path.join(CHITIET_OUT_DIR, old_fn))
            except PermissionError:
                pass

    f1 = safe_write_large_single(
        "ThieuSoHoa_4_2_KhoiTao175",
        ["STT", "Mã hồ sơ", "Mã TTHC", "Tên TTHC", "Mã ĐV", "Tên đơn vị", "Mã ĐV Cấp 1", "Đơn vị Cấp 1", "Ngày tiếp nhận", "Trạng thái 1C", "Ngày ĐB KhoiTao", "Số TaiLieuNop", "Thẻ DuocSoHoa", "Bản gửi lại ec=-1", "Kết quả 4.2 Cổng", "Cờ iGate (KQ/TPHS)"],
        [7, 24, 12, 44, 14, 34, 13, 32, 20, 18, 20, 14, 16, 20, 20, 20],
        rows_175_fail_42,
        os.path.join(CHITIET_OUT_DIR, f"1_HS_175_KhoiTao_ThieuSoHoa_4_2_{len(rows_175_fail_42)}.xlsx"),
    )
    print(f"Saved F1: {f1} ({len(rows_175_fail_42):,} rows, {os.path.getsize(f1):,} B)")

    f2 = safe_write_large_single(
        "ThieuKho_4_4_KhoiTao175",
        ["STT", "Mã hồ sơ", "Mã TTHC", "Tên TTHC", "Mã ĐV", "Tên đơn vị", "Mã ĐV Cấp 1", "Đơn vị Cấp 1", "Ngày tiếp nhận", "Trạng thái 1C", "Ngày ĐB KhoiTao", "Số TaiLieuNop", "DuocSoHoa", "DuocTaiSuDung", "DuocLayTuKhoDMQG", "Kết quả 4.3 Cổng", "Kết quả 4.4 Cổng"],
        [7, 24, 12, 44, 14, 34, 13, 32, 20, 18, 20, 14, 12, 14, 18, 16, 16],
        rows_175_fail_44,
        os.path.join(CHITIET_OUT_DIR, f"2_HS_175_KhoiTao_ThieuKho_4_3_4_4_{len(rows_175_fail_44)}.xlsx"),
    )
    print(f"Saved F2: {f2} ({len(rows_175_fail_44):,} rows, {os.path.getsize(f2):,} B)")

    f3 = safe_write_multisheet([{
        "name": "ChuaDongBo_KhoiTao175",
        "headers": ["STT", "Mã hồ sơ", "Mã TTHC", "Tên TTHC", "Mã ĐV", "Tên đơn vị", "Mã ĐV Cấp 1", "Đơn vị Cấp 1", "Ngày tiếp nhận", "Trạng thái 1C", "Hình thức nộp", "DaDongBo iGate", "Tình trạng KhoiTao 175", "Lần gửi gần nhất", "Trạng thái trên Cổng"],
        "widths": [7, 24, 12, 44, 14, 34, 13, 32, 20, 18, 14, 12, 28, 20, 32],
        "rows": rows_175_no_khoitao,
    }], os.path.join(CHITIET_OUT_DIR, f"3_HS_ChuaDongBo_KhoiTao_175_ec0_{len(rows_175_no_khoitao)}.xlsx"))
    print(f"Saved F3: {f3} ({len(rows_175_no_khoitao):,} rows, {os.path.getsize(f3):,} B)")

    f4 = safe_write_multisheet([{
        "name": "ChuaDat_4_1_KQDT_175_Cong",
        "headers": ["STT", "Mã hồ sơ", "Mã TTHC", "Tên TTHC", "Mã ĐV", "Tên đơn vị", "Mã ĐV Cấp 1", "Đơn vị Cấp 1", "Ngày tiếp nhận", "Trạng thái 1C", "Trạng thái KQ 175 (9/10)", "CoKQDT iGate", "Kết quả 4.1 Cổng"],
        "widths": [7, 24, 12, 44, 14, 34, 13, 32, 20, 18, 28, 12, 20],
        "rows": rows_175_fail_41,
    }], os.path.join(CHITIET_OUT_DIR, "4_HS_ChuaDat_4_1_KQDT_175_Va_Cong.xlsx"))
    print(f"Saved F4: {f4} ({len(rows_175_fail_41):,} rows, {os.path.getsize(f4):,} B)")

    f5 = safe_write_large_single(
        "ToanBo_172690_HS_175_SoHoa",
        ["STT", "Mã hồ sơ", "Mã TTHC", "Tên TTHC", "Mã ĐV", "Tên đơn vị", "Mã ĐV Cấp 1", "Đơn vị Cấp 1", "Ngày tiếp nhận", "Trạng thái 1C", "Trạng thái KhoiTao 175", "Ngày ĐB KhoiTao ec=0", "175: 4.1 KQĐT", "175: 4.2 Số hóa", "175: 4.3 Tái SD", "175: 4.4 Kho DL", "175: 4.5 CSDL", "Cổng: 4.1", "Cổng: 4.2", "Cổng: 4.3", "Cổng: 4.4", "Cổng: 4.5"],
        [7, 24, 12, 42, 14, 34, 13, 32, 20, 18, 26, 20, 14, 14, 14, 14, 14, 15, 15, 15, 15, 15],
        master_rows,
        os.path.join(CHITIET_OUT_DIR, "5_ToanBo_172690_HS_Tinh_175_Va_Cong.xlsx"),
    )
    print(f"Saved F5: {f5} ({len(master_rows):,} rows, {os.path.getsize(f5):,} B)")


if __name__ == "__main__":
    main()
