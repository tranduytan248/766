import csv
import json
import os
import sys
from collections import Counter

SCRATCH = r"C:\Users\K\.gemini\antigravity\brain\fedb68f0-1620-4c50-abbe-e029b927ca6e\scratch"
OUT_DIR = r"c:\Users\K\Documents\1\out_766"
TARGET_DIR = r"C:\Users\K\Documents\1\766_DVCQG\766\Tiến độ giải quyết"
CHITIET_DIR = os.path.join(TARGET_DIR, "ChiTiet")

sys.path.append(SCRATCH)
import extract_766_province as exp  # noqa: E402
import build_766_tdgq_reports as b766  # noqa: E402


def resolve_agency(r: dict, cat: dict, name_to_code: dict) -> dict:
    mdv = (r.get("MaDonVi") or "").strip()
    ten = (r.get("TenDonVi") or "").strip()
    if mdv in cat:
        return cat[mdv]
    if ten in name_to_code and name_to_code[ten] in cat:
        return cat[name_to_code[ten]]
    pref = (r.get("MaHoSo") or "").split("-")[0].strip()
    if pref in cat:
        return cat[pref]
    return {
        "code": mdv or pref,
        "name": ten,
        "parent_code": mdv or pref,
        "parent_name": ten,
        "root_code": mdv or pref,
        "root_name": ten,
        "level": "",
    }


def main() -> None:
    tree = json.load(open(os.path.join(SCRATCH, "agency_tree_60b87fb5.json"), encoding="utf-8"))
    cat = tree["catalog_by_code"]
    name_to_code = {v["name"].strip(): c for c, v in cat.items() if v.get("name")}

    meta_48 = json.load(open(os.path.join(SCRATCH, "meta_48_closed_tthc.json"), encoding="utf-8"))
    tinfo = json.load(open(os.path.join(SCRATCH, "tthc_status_e1_nhom6.json"), encoding="utf-8"))
    ct_rows = list(csv.DictReader(open(os.path.join(OUT_DIR, "chi_tiet_ho_so.csv"), encoding="utf-8-sig", newline="")))
    lv_map = {r["MaHoSo"].strip(): r for r in csv.DictReader(open(os.path.join(OUT_DIR, "DanhSach_LuuVet_XuLy_29-11-2026.csv"), encoding="utf-8-sig", newline=""))}

    cong_rows = b766.read_cong_xlsx(os.path.join(CHITIET_DIR, "Tổng số hồ sơ.xlsx"))
    cong_map = {}
    for r in cong_rows:
        if r[1] not in cong_map:
            cong_map[r[1]] = r

    in_dvcqg, not_in_dvcqg = [], []
    han_tinh_in = Counter()
    nhom_lon_cnt, nhom_ct_cnt = Counter(), Counter()
    dv_det_stats = {}   # code -> Counter
    dv_det_meta = {}    # code -> agency dict
    dv_root_stats = {}  # (root_code, root_name, level) -> Counter
    tthc_stats = {}
    missing_detail_rows = []
    closed_rows = []
    closed_tthc_stats = {}
    closed_dv_det_stats = {}
    closed_dv_root_stats = {}

    for r in ct_rows:
        c = r["MaHoSo"].strip()
        kt = r["MaTTHC_2Doan"].strip()
        ag = resolve_agency(r, cat, name_to_code)
        ac = ag["code"]
        rk = (ag["root_code"], ag["root_name"], ag.get("level", ""))
        dv_det_meta[ac] = ag

        ds = dv_det_stats.setdefault(ac, Counter())
        rs = dv_root_stats.setdefault(rk, Counter())
        ts = tthc_stats.setdefault(kt, Counter())
        ds["total"] += 1
        rs["total"] += 1
        ts["total"] += 1

        if c in cong_map:
            in_dvcqg.append(r)
            han = cong_map[c][7]
            han_tinh_in[han] += 1
            ds["in_cong"] += 1
            rs["in_cong"] += 1
            ts["in_cong"] += 1
            hk = "qua_han" if han == "Quá hạn" else "dung_han"
            ds[hk] += 1
            rs[hk] += 1
            ts[hk] += 1
        else:
            not_in_dvcqg.append(r)
            ds["missing"] += 1
            rs["missing"] += 1
            ts["missing"] += 1
            nl, nct, desc = b766.classify_missing_reason(r, lv_map.get(c), tinfo)
            nhom_lon_cnt[nl] += 1
            nhom_ct_cnt[(nl, nct, desc)] += 1
            if nl.startswith("1."):
                mk = "m1_2911"
            elif nl.startswith("2."):
                mk = "m2_dong"
                closed_rows.append((r, ag, nct, desc))
                cs = closed_tthc_stats.setdefault(kt, Counter())
                cs["total"] += 1
                cs["d0" if r["DaDongBo"] == "0" else "d1"] += 1
                cds = closed_dv_det_stats.setdefault(ac, Counter())
                cds["total"] += 1
                cds["d0" if r["DaDongBo"] == "0" else "d1"] += 1
                crs = closed_dv_root_stats.setdefault(rk, Counter())
                crs["total"] += 1
                crs["d0" if r["DaDongBo"] == "0" else "d1"] += 1
            elif nl.startswith("3."):
                mk = "m3_dunghuy"
            else:
                mk = "m4_yctt_khac"
            ds[mk] += 1
            rs[mk] += 1
            ts[mk] += 1

            missing_detail_rows.append([
                len(missing_detail_rows) + 1, c, kt,
                ac, ag["name"], ag["parent_code"], ag["parent_name"], ag["root_code"], ag["root_name"],
                r["NgayTiepNhan"], r["TrangThai"], r["HinhThucNop"], r["DaDongBo"], nl, nct, desc,
            ])

    assert sum(st["total"] for st in dv_det_stats.values()) == 172690
    assert sum(st["total"] for st in dv_root_stats.values()) == 172690
    print(f"Standardized detail units={len(dv_det_stats)}, root Cấp 1 units={len(dv_root_stats)}")
    assert sum(c["total"] for c in closed_tthc_stats.values()) == 9600

    # 48-TTHC table rows
    headers_48 = [
        "STT", "Mã TTHC", "Mã thủ tục trên HT", "Mã công bố (NationCode)", "Tên thủ tục hành chính",
        "Lĩnh vực", "Trạng thái công bố", "Cấu hình đồng bộ 175",
        "HS chưa ĐB (DaDongBo=0)", "HS iGate ghi DaDongBo=1", "Tổng HS (TTHC đóng)",
        "Tỷ lệ / 9.600 HS", "Giải thích chi tiết phục vụ báo cáo",
    ]
    widths_48 = [6, 12, 22, 22, 54, 26, 20, 22, 16, 16, 15, 14, 52]
    rows_48_tthc = []
    for idx, (kt, st) in enumerate(sorted(closed_tthc_stats.items(), key=lambda x: (-x[1]["total"], x[0])), 1):
        m = meta_48.get(kt, {})
        note = (
            "Thủ tục đã đóng (status=0, ngừng đồng bộ 175=0); "
            + ("toàn bộ chưa phát sinh giao dịch 175 trên iGate." if st["d1"] == 0 else (
                "một phần iGate gắn DaDongBo=1 nhưng thủ tục đã đóng nên không tính trong báo cáo Tiến độ Cổng."
                if st["d0"] > 0 else "iGate gắn DaDongBo=1 nhưng thủ tục đã đóng (status=0) nên Cổng không ghi nhận."
            ))
        )
        rows_48_tthc.append([
            idx, kt, m.get("raw_code", ""), m.get("nationCode", ""), m.get("name", ""), m.get("sector", ""),
            f"Đã Đóng (status={m.get('status')})", f"Ngừng ĐB 175 (isSync175={m.get('isSync175')})",
            st["d0"], st["d1"], st["total"], f"{st['total']*100/9600:.2f}%", note,
        ])

    # Summary & detail sheets for BaoCao_TienDoGiaiQuyet_DanhChoTinh.xlsx
    dung_cong_cnt = sum(1 for r in cong_rows if r[7] == "Đúng/trong hạn")
    qua_cong_cnt = sum(1 for r in cong_rows if r[7] == "Quá hạn")
    sh1_rows = [
        ["I. SỐ LIỆU TRÊN CỔNG DVCQG (766/Tiến độ giải quyết)", "", "", ""],
        ["Tổng hồ sơ trên danh sách DVCQG (Tổng cổng)", len(cong_rows), "100.00%", f"{len(cong_map):,} mã duy nhất + 1 dòng trùng (H32.252-260609-180002)"],
        ["  + Đúng/trong hạn trên Cổng DVCQG", dung_cong_cnt, f"{dung_cong_cnt*100/len(cong_rows):.2f}%", "Tỷ lệ xử lý trước hạn, đúng hạn theo Tổng hợp.xlsx là 98.20%"],
        ["  + Quá hạn trên Cổng DVCQG", qua_cong_cnt, f"{qua_cong_cnt*100/len(cong_rows):.2f}%", "Khớp 100% với ChiTiet\\Quá hạn.xlsx (8.249 hồ sơ)"],
        ["  + Hồ sơ chỉ có trên Cổng (ngoài tệp chi tiết Tỉnh)", len(cong_map) - len(in_dvcqg), "", "Chủ yếu là TTHC Chứng thực và hồ sơ ngoài phạm vi trích xuất chi tiết Tỉnh"],
        ["II. SỐ LIỆU HỒ SƠ DƯỚI TỈNH (01/06 – 28/11/2026)", "", "", ""],
        ["Tổng số hồ sơ dưới Tỉnh (chi_tiet_ho_so.csv)", len(ct_rows), "100.00%", f"Chuẩn hóa cây đơn vị API tree-view: {len(dv_det_stats)} đơn vị tiếp nhận thuộc {len(dv_root_stats)} đơn vị Cấp 1 (Sở/Ban/Ngành/UBND cấp xã)"],
        ["Hồ sơ Tỉnh ĐÃ CÓ trên danh sách DVCQG", len(in_dvcqg), f"{len(in_dvcqg)*100/len(ct_rows):.2f}%", f"Đúng/trong hạn: {han_tinh_in['Đúng/trong hạn']:,} ({han_tinh_in['Đúng/trong hạn']*100/len(in_dvcqg):.2f}%) | Quá hạn: {han_tinh_in['Quá hạn']:,} ({han_tinh_in['Quá hạn']*100/len(in_dvcqg):.2f}%)"],
        ["Hồ sơ Tỉnh CHƯA CÓ trên danh sách DVCQG", len(not_in_dvcqg), f"{len(not_in_dvcqg)*100/len(ct_rows):.2f}%", "Gồm 11.100 HS vừa ĐB 29/11 + 9.600 HS thuộc 48 TTHC Đóng (status=0, isSync175=0) + 1.412 HS Dừng/Hủy"],
    ]

    sh2_rows = [
        [idx, nl, nct, cnt, f"{cnt*100/len(not_in_dvcqg):.2f}%", f"{cnt*100/len(ct_rows):.2f}%", desc]
        for idx, ((nl, nct, desc), cnt) in enumerate(sorted(nhom_ct_cnt.items(), key=lambda x: (x[0][0], -x[1])), 1)
    ]

    sh_dv_root = [
        [
            idx, k[0], k[1], k[2], st["total"], st["in_cong"], st["dung_han"], st["qua_han"],
            st["missing"], f"{st['missing']*100/st['total']:.2f}%", st["m1_2911"], st["m2_dong"], st["m3_dunghuy"],
        ]
        for idx, (k, st) in enumerate(sorted(dv_root_stats.items(), key=lambda x: (-x[1]["missing"], -x[1]["total"])), 1)
    ]

    sh_dv_det = []
    for idx, (ac, st) in enumerate(sorted(dv_det_stats.items(), key=lambda x: (-x[1]["missing"], -x[1]["total"])), 1):
        ag = dv_det_meta[ac]
        sh_dv_det.append([
            idx, ac, ag["name"], ag["parent_code"], ag["parent_name"], ag["root_code"], ag["root_name"], ag.get("level", ""),
            st["total"], st["in_cong"], st["dung_han"], st["qua_han"],
            st["missing"], f"{st['missing']*100/st['total']:.2f}%", st["m1_2911"], st["m2_dong"], st["m3_dunghuy"],
        ])

    sh_tthc = [
        [idx, k, st["total"], st["in_cong"], st["dung_han"], st["qua_han"], st["missing"], f"{st['missing']*100/st['total']:.2f}%", st["m1_2911"], st["m2_dong"], st["m3_dunghuy"]]
        for idx, (k, st) in enumerate(sorted(tthc_stats.items(), key=lambda x: (-x[1]["missing"], -x[1]["total"])), 1)
    ]

    bao_cao_path = os.path.join(TARGET_DIR, "BaoCao_TienDoGiaiQuyet_DanhChoTinh.xlsx")
    exp.write_multisheet_xlsx([
        {"name": "TongHop_BaoCao_Tinh", "headers": ["Chỉ tiêu báo cáo", "Số lượng hồ sơ", "Tỷ lệ", "Ghi chú chi tiết"], "widths": [56, 18, 16, 82], "rows": sh1_rows},
        {"name": "PhanTich_LyDo_ChuaCoDVCQG", "headers": ["STT", "Nhóm lý do chính", "Lý do chi tiết", "Số lượng", "Tỷ lệ / 22.112", "Tỷ lệ / Tổng Tỉnh", "Giải thích & hướng xử lý"], "widths": [7, 44, 52, 13, 15, 16, 72], "rows": sh2_rows},
        {"name": "DanhMuc_48_TTHC_DaDong", "headers": headers_48, "widths": widths_48, "rows": rows_48_tthc},
        {"name": "ThongKe_TheoDonViCap1", "headers": ["STT", "Mã ĐV Cấp 1", "Đơn vị Cấp 1 / Cha chủ quản", "Cấp", "Tổng HS Tỉnh", "Đã có DVCQG", "Đúng/trong hạn", "Quá hạn", "Chưa có DVCQG", "Tỷ lệ chưa có", "Vừa ĐB 29/11", "48 TTHC Đóng", "Dừng/Hủy"], "widths": [6, 14, 42, 14, 14, 14, 14, 12, 14, 14, 14, 14, 12], "rows": sh_dv_root},
        {"name": "ThongKe_TheoDonViChiTiet", "headers": ["STT", "Mã đơn vị", "Tên đơn vị (chuẩn API)", "Mã ĐV Cha", "Tên đơn vị Cha", "Mã ĐV Cấp 1", "Đơn vị Cấp 1 chủ quản", "Cấp", "Tổng HS", "Đã có DVCQG", "Đúng/trong hạn", "Quá hạn", "Chưa có", "Tỷ lệ chưa có", "Vừa ĐB 29/11", "48 TTHC Đóng", "Dừng/Hủy"], "widths": [6, 15, 42, 14, 36, 14, 36, 12, 12, 13, 14, 11, 12, 13, 13, 13, 11], "rows": sh_dv_det},
        {"name": "ThongKe_TheoTTHC", "headers": ["STT", "Mã TTHC", "Tổng HS Tỉnh", "Đã có DVCQG", "Đúng/trong hạn", "Quá hạn", "Chưa có DVCQG", "Tỷ lệ chưa có", "Vừa ĐB 29/11", "48 TTHC Đóng", "Dừng/Hủy"], "widths": [7, 16, 14, 14, 14, 12, 14, 14, 14, 14, 12], "rows": sh_tthc},
        {"name": "ChiTiet_22112_ChuaCoDVCQG", "headers": ["STT", "Mã hồ sơ", "Mã TTHC", "Mã ĐV", "Tên đơn vị (chuẩn)", "Mã ĐV Cha", "Tên đơn vị Cha", "Mã ĐV Cấp 1", "Đơn vị Cấp 1", "Ngày tiếp nhận", "Trạng thái 1C", "Hình thức", "DaDongBo", "Nhóm lý do", "Lý do chi tiết", "Giải thích"], "widths": [8, 25, 13, 14, 36, 14, 34, 13, 34, 21, 18, 12, 10, 38, 46, 56], "rows": missing_detail_rows},
    ], f"{bao_cao_path}.tmp")
    os.replace(f"{bao_cao_path}.tmp", bao_cao_path)
    print(f"Saved {bao_cao_path} ({os.path.getsize(bao_cao_path):,} B)", flush=True)

    # Also update BaoCao_ChiTiet_48_TTHC_DaDong_9600HS.xlsx with standardized & parent agencies
    closed_xlsx = os.path.join(TARGET_DIR, "BaoCao_ChiTiet_48_TTHC_DaDong_9600HS.xlsx")
    closed_root_rows = [
        [idx, k[0], k[1], k[2], st["d0"], st["d1"], st["total"], f"{st['total']*100/9600:.2f}%"]
        for idx, (k, st) in enumerate(sorted(closed_dv_root_stats.items(), key=lambda x: -x[1]["total"]), 1)
    ]
    closed_det_dv_rows = [
        [idx, ac, dv_det_meta[ac]["name"], dv_det_meta[ac]["parent_name"], dv_det_meta[ac]["root_name"], st["d0"], st["d1"], st["total"], f"{st['total']*100/9600:.2f}%"]
        for idx, (ac, st) in enumerate(sorted(closed_dv_det_stats.items(), key=lambda x: -x[1]["total"]), 1)
    ]
    closed_det_rows = [
        [
            idx, r["MaHoSo"], r["MaTTHC_2Doan"], (meta_48.get(r["MaTTHC_2Doan"].strip()) or {}).get("name", ""),
            ag["code"], ag["name"], ag["root_code"], ag["root_name"],
            r["NgayTiepNhan"], r["TrangThai"], r["DaDongBo"], nct, desc,
        ]
        for idx, (r, ag, nct, desc) in enumerate(closed_rows, 1)
    ]
    exp.write_multisheet_xlsx([
        {"name": "DanhMuc_48_TTHC_DaDong", "headers": headers_48, "widths": widths_48, "rows": rows_48_tthc},
        {"name": "TheoDonViCap1_9600HS", "headers": ["STT", "Mã ĐV Cấp 1", "Đơn vị Cấp 1 / Cha chủ quản", "Cấp", "DaDongBo=0", "DaDongBo=1", "Tổng HS", "Tỷ lệ / 9.600"], "widths": [7, 15, 44, 14, 14, 14, 14, 14], "rows": closed_root_rows},
        {"name": "TheoDonViChiTiet_9600HS", "headers": ["STT", "Mã ĐV", "Tên đơn vị (chuẩn)", "Đơn vị Cha", "Đơn vị Cấp 1", "DaDongBo=0", "DaDongBo=1", "Tổng HS", "Tỷ lệ / 9.600"], "widths": [7, 15, 40, 34, 34, 13, 13, 13, 14], "rows": closed_det_dv_rows},
        {"name": "ChiTiet_9600_HoSo", "headers": ["STT", "Mã hồ sơ", "Mã TTHC", "Tên TTHC", "Mã ĐV", "Tên đơn vị (chuẩn)", "Mã ĐV Cấp 1", "Đơn vị Cấp 1", "Ngày tiếp nhận", "Trạng thái 1C", "DaDongBo", "Phân loại", "Lý do chi tiết"], "widths": [8, 25, 13, 44, 15, 36, 13, 34, 21, 18, 10, 44, 54], "rows": closed_det_rows},
    ], f"{closed_xlsx}.tmp")
    os.replace(f"{closed_xlsx}.tmp", closed_xlsx)
    print(f"Saved {closed_xlsx} ({os.path.getsize(closed_xlsx):,} B)", flush=True)


if __name__ == "__main__":
    main()
