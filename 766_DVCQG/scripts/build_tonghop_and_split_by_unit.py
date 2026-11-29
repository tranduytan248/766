import csv
import json
import os
import re
import sys
import time
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter

SCRATCH = r"C:\Users\K\.gemini\antigravity\brain\fedb68f0-1620-4c50-abbe-e029b927ca6e\scratch"
OUT_DIR = r"c:\Users\K\Documents\1\out_766"
BASE_766 = r"C:\Users\K\Documents\1\766_DVCQG\766"
TTHC_DIR = r"c:\Users\K\Documents\1\TTHC"

SUMMARY_OUT = os.path.join(BASE_766, "BaoCao_TongHop_SoSanh_CongDVCQG_Va_1CuaTinh.xlsx")
UNIT_DIR = os.path.join(BASE_766, "HoSo_ChiTiet_TheoDonVi")
NNMT_BRANCH_DIR = os.path.join(UNIT_DIR, "ChiTiet_SoNNMT_TheoChiNhanh")

sys.path.append(SCRATCH)
import extract_766_province as exp  # noqa: E402
import build_766_tdgq_reports as b766  # noqa: E402
import apply_agency_tree_to_reports as aat  # noqa: E402
import load_combined_175_sync  # noqa: E402
import build_master_hop_01_12_reports as bmh  # noqa: E402

NS_M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def slug_vn(text: str, max_len: int = 55) -> str:
    s = text.replace("Đ", "D").replace("đ", "d")
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r"[^A-Za-z0-9]+", "_", s).strip("_")
    return s[:max_len].strip("_") or "DonVi"


def fast_read_cols(fp: str, cols_idx: tuple[int, ...], target_rel: str | None = None, min_row: int = 8) -> list[list[str]]:
    v_t, is_t, t_t, row_t, si_t = f"{{{NS_M}}}v", f"{{{NS_M}}}is", f"{{{NS_M}}}t", f"{{{NS_M}}}row", f"{{{NS_M}}}si"
    need = set(cols_idx)
    max_c = max(cols_idx) + 1
    out: list[list[str]] = []
    with zipfile.ZipFile(fp, "r") as z:
        sst: list[str] = []
        if "xl/sharedStrings.xml" in z.namelist():
            with z.open("xl/sharedStrings.xml") as sf:
                for _, el in ET.iterparse(sf, events=("end",)):
                    if el.tag == si_t:
                        sst.append("".join(x.text or "" for x in el.iter(t_t)))
                        el.clear()
        if target_rel is None:
            wb = ET.fromstring(z.read("xl/workbook.xml"))
            rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
            rmap = {r.attrib["Id"]: r.attrib["Target"] for r in rels}
            sh = wb.findall(f".//{{{NS_M}}}sheet")[0]
            tgt = "xl/" + rmap[sh.attrib[f"{{{NS_R}}}id"]].lstrip("/")
            if tgt.startswith("xl/xl/"):
                tgt = tgt[3:]
            target_rel = tgt
        with z.open(target_rel) as f:
            for _, el in ET.iterparse(f, events=("end",)):
                if el.tag == row_t:
                    rn = int(el.attrib.get("r", "0"))
                    if rn >= min_row:
                        vals = [""] * max_c
                        for c in el:
                            ci = bmh.col_i(c.attrib.get("r", ""))
                            if ci in need:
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
                        if any(vals[i].strip() for i in cols_idx):
                            out.append([vals[i].strip() for i in cols_idx])
                    el.clear()
    return out


def pct(num: int, den: int) -> str:
    return f"{num * 100 / den:.2f}%" if den > 0 else "0.00%"


def main() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    t0 = time.time()

    os.makedirs(UNIT_DIR, exist_ok=True)
    os.makedirs(NNMT_BRANCH_DIR, exist_ok=True)
    for d in (UNIT_DIR, NNMT_BRANCH_DIR):
        for fn in os.listdir(d):
            if fn.endswith(".xlsx"):
                try:
                    os.remove(os.path.join(d, fn))
                except PermissionError:
                    pass

    # 1. Load Province datasets + 175 logs + Self-gen XML + Agency Tree
    tree = json.load(open(os.path.join(SCRATCH, "agency_tree_60b87fb5.json"), encoding="utf-8"))
    cat = tree["catalog_by_code"]
    name_to_code = {v["name"].strip(): c for c, v in cat.items() if v.get("name")}

    ct_hs_list = list(csv.DictReader(open(os.path.join(OUT_DIR, "chi_tiet_ho_so.csv"), encoding="utf-8-sig", newline="")))
    ct_hs = {r["MaHoSo"].strip(): r for r in ct_hs_list}
    ct_tthc_list = list(csv.DictReader(open(os.path.join(OUT_DIR, "chi_tiet_tthc.csv"), encoding="utf-8-sig", newline="")))
    ct_tthc = {r["MaTTHC"].strip(): r for r in ct_tthc_list}
    lv_map = {r["MaHoSo"].strip(): r for r in csv.DictReader(open(os.path.join(OUT_DIR, "DanhSach_LuuVet_XuLy_29-11-2026.csv"), encoding="utf-8-sig", newline=""))}
    tinfo = json.load(open(os.path.join(SCRATCH, "tthc_status_e1_nhom6.json"), encoding="utf-8"))
    meta_48 = json.load(open(os.path.join(SCRATCH, "meta_48_closed_tthc.json"), encoding="utf-8"))
    proc_all_3121 = json.load(open(os.path.join(SCRATCH, "cache_all_active_procedures_3121.json"), encoding="utf-8"))
    active_c2 = {}
    for p in proc_all_3121:
        raw = (p.get("code") or "").strip()
        c2 = ".".join(raw.split(".")[:2]) if "." in raw else raw
        if c2 and c2 not in active_c2:
            active_c2[c2] = p

    kt_ec0, kt_any_last, kt_src = load_combined_175_sync.load_combined_khoitao_ec0()
    dst1_all = json.load(open(os.path.join(SCRATCH, "cache_175_dst1_all.json"), encoding="utf-8"))
    kq_all = json.load(open(os.path.join(SCRATCH, "cache_175_kq_dst9_10.json"), encoding="utf-8"))
    pay_all = json.load(open(os.path.join(SCRATCH, "cache_175_payment.json"), encoding="utf-8"))

    any175_meta: dict[str, dict] = {}
    kq_ec0_ok: dict[str, dict] = {}
    kq_ec0_nofile: dict[str, dict] = {}
    tyc_ec0: dict[str, dict] = {}
    tyc_fail: set[str] = set()
    dbtt_ec0: dict[str, dict] = {}

    for r in dst1_all:
        c = r.get("code", "")
        if c:
            m = any175_meta.setdefault(c, {"unit": "", "tthc": "", "dt": ""})
            if not m["unit"] and r.get("unit"):
                m["unit"] = r["unit"]
            if not m["tthc"] and r.get("tthc"):
                m["tthc"] = r["tthc"]
            if not m["dt"] and r.get("dt"):
                m["dt"] = r["dt"][:10]
    for c, rec in kt_ec0.items():
        m = any175_meta.setdefault(c, {"unit": "", "tthc": "", "dt": ""})
        if not m["unit"] and rec.get("unit"):
            m["unit"] = rec["unit"]
    for r in kq_all:
        c = r.get("code", "")
        if not c:
            continue
        any175_meta.setdefault(c, {"unit": c.split("-")[0], "tthc": "", "dt": ""})
        if not r["has_err"] and r["ec"] == "0":
            if r.get("n_kq", 0) > 0:
                if c not in kq_ec0_ok or r["svc"] == "TraKetQuaBN":
                    kq_ec0_ok[c] = r
            else:
                kq_ec0_nofile[c] = r
    for r in pay_all:
        c = r.get("code", "")
        if not c:
            continue
        any175_meta.setdefault(c, {"unit": c.split("-")[0], "tthc": "", "dt": ""})
        if r["svc"] == "TaoYeuCauThucHienNghiaVuTaiChinhBN":
            if not r["has_err"] and r["ec"] == "0":
                tyc_ec0[c] = r
            else:
                tyc_fail.add(c)
        elif r["svc"] == "DongBoThongTinThanhToanDVC":
            if not r["has_err"] and r["ec"] == "0":
                dbtt_ec0[c] = r

    # 2. Load Cổng sets fast (only needed columns!)
    print("Loading Cổng sets cleanly...", flush=True)
    td_rows = fast_read_cols(os.path.join(BASE_766, "Tiến độ giải quyết", "ChiTiet", "Tổng số hồ sơ.xlsx"), (1, 2, 3, 4, 5, 6, 7), min_row=8)
    td_map = {}
    td_ok_set = set()
    for b, t_raw, dv, ntn, nht, nkt, tth in td_rows:
        if b not in td_map:
            td_map[b] = (t_raw, dv, bmh.fmt_dt(ntn), bmh.fmt_dt(nht), bmh.fmt_dt(nkt), tth)
        if tth in ("Đúng/trong hạn", "Trước hạn", "Đúng hạn"):
            td_ok_set.add(b)
    td_all_set = set(td_map.keys())
    td_fail_set = td_all_set - td_ok_set

    dv_33_dir = os.path.join(BASE_766, "Dịch vụ công trực tuyến", "TỶ LỆ HỒ SƠ TTHC THEO HÌNH THỨC NỘP HỒ SƠ")
    c33_all = {r[0] for r in fast_read_cols(os.path.join(dv_33_dir, "Tổng số hồ sơ.xlsx"), (1,), "xl/worksheets/sheet2.xml", 4)}
    c33_ok = {r[0] for r in fast_read_cols(os.path.join(dv_33_dir, "Hồ sơ nộp trực tuyến.xlsx"), (1,), "xl/worksheets/sheet2.xml", 4)}

    d41 = os.path.join(BASE_766, "Số hóa hồ sơ", "TỶ LỆ HỒ SƠ THỦ TỤC HÀNH CHÍNH CÓ CẤP KẾT QUẢ GIẢI QUYẾT THỦ TỤC HÀNH CHÍNH ĐIỆN TỬ - 5,43-6 điểm - 90,54%")
    d42 = os.path.join(BASE_766, "Số hóa hồ sơ", "TỶ LỆ HỒ SƠ THỦ TỤC HÀNH CHÍNH THỰC HIỆN SỐ HÓA HỒ SƠ - 3,53-4 điểm - 88,16%")
    d43 = os.path.join(BASE_766, "Số hóa hồ sơ", "TỶ LỆ HỒ SƠ KHAI THÁC, SỬ DỤNG LẠI THÔNG TIN, DỮ LIỆU SỐ HÓA - 1,79-2 điểm - 71,57%")
    d44 = os.path.join(BASE_766, "Số hóa hồ sơ", "TỶ LỆ HỒ SƠ TTHC ĐƯỢC SỐ HÓA CÓ KẾT NỐI, CHIA SẺ DỮ LIỆU PHỤC VỤ TÁI SỬ DỤNG - 1,28-4 điểm - 31,99%")
    d45h = os.path.join(BASE_766, "Số hóa hồ sơ", "TỶ LỆ HỒ SƠ TTHC CÓ SỬ DỤNG THÔNG TIN, DỮ LIỆU DÂN CƯ - 2-2 điểm - 99,8%")

    c41_all = {r[0] for r in fast_read_cols(os.path.join(d41, "Mẫu số - Tổng hồ sơ đủ điều kiện.xlsx"), (1,), min_row=8)}
    c41_ok = {r[0] for r in fast_read_cols(os.path.join(d41, "Tử số - Hồ sơ có kết quả điện tử.xlsx"), (1,), min_row=8)}
    c42_all = {r[0] for r in fast_read_cols(os.path.join(d42, "Mẫu số - Tổng hồ sơ thuộc thẩm quyền.xlsx"), (1,), min_row=8)}
    c42_ok = {r[0] for r in fast_read_cols(os.path.join(d42, "Tử số - Hồ sơ đã số hóa.xlsx"), (1,), min_row=8)}
    c43_all = {r[0] for r in fast_read_cols(os.path.join(d43, "Mẫu số - Tổng số hồ sơ tiếp nhận.xlsx"), (1,), min_row=8)}
    c43_ok = {r[0] for r in fast_read_cols(os.path.join(d43, "Tử số - Hồ sơ khai thác, sử dụng lại dữ liệu số hóa.xlsx"), (1,), min_row=8)}
    c44_all = {r[0] for r in fast_read_cols(os.path.join(d44, "Mẫu số - Tổng hồ sơ tiếp nhận.xlsx"), (1,), min_row=8)}
    c44_ok = {r[0] for r in fast_read_cols(os.path.join(d44, "Tử số - Hồ sơ đã số hóa có kết nối, chia sẻ dữ liệu.xlsx"), (1,), min_row=8)}
    c45_all = {r[0] for r in fast_read_cols(os.path.join(d45h, "Mẫu số - Tổng hồ sơ thuộc phạm vi.xlsx"), (1,), min_row=8)}
    c45_ok = {r[0] for r in fast_read_cols(os.path.join(d45h, "Tử số - Hồ sơ sử dụng dữ liệu dân cư.xlsx"), (1,), min_row=8)}

    tt_hs_dir = os.path.join(BASE_766, "Thanh toán trực tuyến", "Tỷ lệ hồ sơ thanh toán trực tuyến")
    c63_all = {r[0] for r in fast_read_cols(os.path.join(tt_hs_dir, "Tổng số hồ sơ phát sinh nghĩa vụ tài chính.xlsx"), (1,), min_row=5)}
    c63_ok = {r[0] for r in fast_read_cols(os.path.join(tt_hs_dir, "Hồ sơ thanh toán trực tuyến.xlsx"), (1,), min_row=5)}

    # Also read exact summary rows from already-verified BaoCao_TongHop_766_QuanTriCong_1CuaTinh_Va_HeThongBo.xlsx
    hop_main_fp = os.path.join(BASE_766, "BaoCao_Hop_01_12_TTPVHCC", "BaoCao_TongHop_766_QuanTriCong_1CuaTinh_Va_HeThongBo.xlsx")
    hop_sh1 = fast_read_cols(hop_main_fp, tuple(range(15)), "xl/worksheets/sheet1.xml", 2)
    hop_sh2 = fast_read_cols(hop_main_fp, (0, 1, 2, 3, 4), "xl/worksheets/sheet2.xml", 2)

    print(f"Loaded sets in {time.time()-t0:.1f}s. Building 1 cửa Tỉnh universe...", flush=True)

    # 3. Union of ALL 1 cửa Tỉnh dossiers:
    #    - 172,690 in chi_tiet_ho_so.csv
    #    - ~4,072 in 175 logs on Cổng (outside 172,690)
    #    - 2 pre-01/06 iGate dossiers on Cổng (000.00.19.H32-...)
    ext_175_on_cong = sorted((set(any175_meta) | {c for c in td_all_set if c.startswith("000.00.19.H32")}) & td_all_set - set(ct_hs))
    all_1cua_codes = [r["MaHoSo"].strip() for r in ct_hs_list] + ext_175_on_cong
    print(f"Total 1 cửa Tỉnh dossiers: {len(ct_hs_list):,} (iGate CSV) + {len(ext_175_on_cong):,} (log 175/trước 01/06 trên Cổng) = {len(all_1cua_codes):,}")

    def get_tthc_info(c2: str, ma_hs: str) -> str:
        if ma_hs in td_map and td_map[ma_hs][0]:
            return td_map[ma_hs][0]
        if c2 in active_c2 and active_c2[c2].get("name"):
            return f"{c2} - {exp.strip_html(active_c2[c2]['name'])}"
        if c2 in ct_tthc and ct_tthc[c2].get("TenTTHC"):
            return f"{c2} - {ct_tthc[c2]['TenTTHC']}"
        if c2 in meta_48 and meta_48[c2].get("name"):
            return f"{c2} - {meta_48[c2]['name']}"
        return c2

    # Per-unit aggregations & dossier lists
    root_stats: dict[tuple[str, str, str], Counter] = {}
    det_stats: dict[str, Counter] = {}
    det_meta: dict[str, dict] = {}
    unit_all_rows: dict[tuple[str, str, str], list[list]] = {}
    unit_fail_rows: dict[tuple[str, str, str], list[list]] = {}
    unit_det_stats: dict[tuple[str, str, str], dict[str, Counter]] = {}
    nnmt_branch_all: dict[str, list[list]] = {}
    nnmt_branch_fail: dict[str, list[list]] = {}

    overall_1cua = Counter()

    def explain_fail(code: str, crit: str) -> tuple[str, str]:
        r_hs = ct_hs.get(code)
        k = kt_ec0.get(code)
        if crit == "TDGQ":
            if r_hs:
                tt = r_hs["TrangThai"]
                if tt in ("Đang xử lý", "Chờ bổ sung", "Yêu cầu thanh toán"):
                    return (f"Hồ sơ 1 cửa '{tt}' quá hạn hẹn trả", "Đôn đốc hoàn tất xử lý trên iGate và ĐB kết thúc lên 175")
                return (f"Kết thúc quá hạn ('{tt}')", "Đôn đốc đơn vị rút ngắn thời gian xử lý hồ sơ mới")
            return ("Hồ sơ 1 cửa log 175 ngoài 172.690 bị Cổng tính quá hạn", "Kiểm tra hạn xử lý trên iGate và ĐB kết thúc lên 175")
        if crit == "4.1":
            if code in kq_ec0_nofile:
                return ("Đã gửi TT9/TraKetQuaBN nhưng thiếu <DanhSachGiayToKetQua>", "Đính kèm file KQ ký số trên iGate và ĐB lại TraKetQuaBN")
            if code not in kq_ec0_ok:
                return ("Chưa có TraKetQuaBN/TT9 có tệp KQĐT trên 175", "Ký số/đính kèm file KQ và đẩy TraKetQuaBN (dst=10) lên 175")
            return ("Đã đẩy tệp KQĐT lên 175 nhưng Cổng chưa ghi nhận", "Kiểm tra định dạng/chữ ký số và đẩy đồng bộ lại TraKetQuaBN")
        if crit == "4.2":
            if k:
                if k["n_tln"] == 0:
                    return ("KhoiTaoHoSoBN thiếu <TaiLieuNop>", "Đính kèm <TaiLieuNop><DuocSoHoa>1</DuocSoHoa> và ĐB cập nhật")
                if "1" not in k["dsh"]:
                    return (f"KhoiTaoHoSoBN gắn DuocSoHoa={','.join(k['dsh'])}", "Chuẩn hóa <DuocSoHoa>1</DuocSoHoa> và đồng bộ cập nhật")
                return ("Đã gắn DuocSoHoa=1 (gói mới đẩy 28–29/11 chờ Cổng chốt)", "Đối soát lại trên quantricong ở kỳ chốt kế tiếp")
            return ("Chưa có KhoiTaoHoSoBN (ec=0) trên 175", "Đẩy KhoiTaoHoSoBN kèm <TaiLieuNop><DuocSoHoa>1</DuocSoHoa>")
        if crit == "4.3":
            if k and k["n_tln"] == 0:
                return ("HS tháng 06/2026 thiếu <TaiLieuNop> & đang dở dang", "Hoàn tất quy trình trên iGate hoặc cập nhật <DuocTaiSuDung>2")
            return ("Chưa gắn <DuocTaiSuDung>2</DuocTaiSuDung> trên KhoiTao 175", "Bật tái sử dụng số hóa và đồng bộ cập nhật")
        if crit == "4.4":
            if k and k["n_tln"] == 0:
                return ("KhoiTaoHoSoBN thiếu <TaiLieuNop> & <DuocLayTuKhoDMQG>1", "Bật kết nối kho DMQG và cập nhật <DuocLayTuKhoDMQG>1</DuocLayTuKhoDMQG>")
            if k and "1" not in k["kho"]:
                return ("KhoiTaoHoSoBN gắn <DuocLayTuKhoDMQG>0</DuocLayTuKhoDMQG>", "Chạy cập nhật <DuocLayTuKhoDMQG>1</DuocLayTuKhoDMQG> cho hồ sơ tồn")
            return ("Đã gắn kho=1/chờ ĐB cập nhật lên Cổng", "Kiểm tra đối soát kỳ chốt kế tiếp")
        if crit == "4.5_HS":
            return ("Gắn <TaiKhoanDuocXacThucVoiVNeID>0</TaiKhoanDuocXacThucVoiVNeID>", "Chuẩn hóa định danh VNeID và đồng bộ lại CSDL dân cư")
        if crit == "6.3":
            if code in dbtt_ec0 and dbtt_ec0[code]["httt"] != "2":
                return (f"DongBoTT HT='{dbtt_ec0[code]['httt'] or 'trống'}' (không phải HT=2)", "Hướng dẫn nộp TTTT qua Cổng cho hồ sơ mới")
            if code in dbtt_ec0:
                return ("Đã ĐB HT=2 lên 175 nhưng mẫu Cổng chưa ghi nhận", "Đối soát giao dịch trên cổng thanh toán DVCQG")
            if r_hs and float(r_hs["TongPhi"] or 0) == 0:
                return ("TongPhi=0 trên iGate (GDBĐ/cước) hoặc chưa cấu hình NVTC", "Rà soát gán biểu phí NVTC đúng hồ sơ phát sinh phí")
            if code in tyc_ec0:
                return ("Đã đẩy TaoYeuCauNVTC nhưng chưa ĐB TT HT=2", "Hướng dẫn thanh toán online và đẩy DongBoTT HT=2")
            if code in tyc_fail:
                return ("TaoYeuCauNVTC trên 175 bị FAILED", "Sửa lỗi bản tin NVTC và đẩy lại TTTT")
            return ("Có phí nhưng chưa ĐB DongBoTT HT=2 lên 175", "Đẩy DongBoThongTinThanhToanDVC (HT=2) lên 175")
        return ("Chưa đạt", "Kiểm tra đối soát iGate và quantricong")

    for code in all_1cua_codes:
        r = ct_hs.get(code)
        if r:
            ag = aat.resolve_agency(r, cat, name_to_code)
            c2 = r["MaTTHC_2Doan"].strip()
            ntn = r["NgayTiepNhan"].strip()
            tt1c = r["TrangThai"].strip()
            ht_igate = r["HinhThucNop"].strip()
            fee = float(r["TongPhi"] or 0.0)
            src_1cua = "iGate CSV (172.690)"
        else:
            m175 = any175_meta.get(code, {})
            u_code = m175.get("unit") or code.split("-")[0]
            if code.startswith("000.00.19.H32"):
                ag = {"code": "H32.18", "name": "Sở Y tế Khánh Hòa", "parent_code": "H32.18", "parent_name": "Sở Y tế Khánh Hòa", "root_code": "H32.18", "root_name": "Sở Y tế Khánh Hòa", "level": "Sở/Ban/Ngành"}
            else:
                ag = aat.resolve_agency({"MaDonVi": u_code, "TenDonVi": td_map.get(code, ("", ""))[1]}, cat, name_to_code)
            raw_t = m175.get("tthc") or (td_map[code][0].split(" - ")[0] if code in td_map and " - " in td_map[code][0] else "")
            c2 = ".".join(raw_t.split(".")[:2]) if "." in raw_t else raw_t
            ntn = td_map[code][2] if code in td_map else m175.get("dt", "")
            tt1c = "Ngoài kỳ trích xuất iGate"
            ht_igate = ""
            fee = 0.0
            src_1cua = "Log 175 / Trước 01/06"

        root_level = (cat.get(ag["root_code"], {})).get("level") or ag.get("level", "")
        rk = (ag["root_code"], ag["root_name"], root_level)
        ac = ag["code"]
        det_meta[ac] = ag
        rs = root_stats.setdefault(rk, Counter())
        ds = det_stats.setdefault(ac, Counter())
        uds = unit_det_stats.setdefault(rk, {}).setdefault(ac, Counter())

        # Cổng status
        on_cong = code in td_all_set
        cong_td_ok = code in td_ok_set
        cong_td_fail = code in td_fail_set
        cong_33_in = code in c33_all
        cong_33_ok = code in c33_ok
        cong_41_in = code in c41_all
        cong_41_ok = code in c41_ok
        cong_42_in = code in c42_all
        cong_42_ok = code in c42_ok
        cong_43_in = code in c43_all
        cong_43_ok = code in c43_ok
        cong_44_in = code in c44_all
        cong_44_ok = code in c44_ok
        cong_45_in = code in c45_all
        cong_45_ok = code in c45_ok
        cong_63_in = code in c63_all
        cong_63_ok = code in c63_ok

        # 175 / Tự gen XML status
        k_ec0 = kt_ec0.get(code)
        has_kt = k_ec0 is not None
        s175_33_onl = bool(has_kt and k_ec0["kenh"] == "2")
        s175_41_ok = code in kq_ec0_ok
        s175_42_ok = bool(has_kt and ("1" in k_ec0["dsh"]))
        s175_43_ok = bool(has_kt and ("2" in k_ec0["tsd"]))
        s175_44_ok = bool(has_kt and ("1" in k_ec0["kho"]))
        s175_45_ok = bool(has_kt and ("1" in k_ec0["csdl"]))
        has_tyc = code in tyc_ec0
        has_dbtt = code in dbtt_ec0
        s175_63_ok = bool(has_dbtt and dbtt_ec0[code]["httt"] == "2")

        # Update stats
        for st in (overall_1cua, rs, ds, uds):
            st["tot"] += 1
            st["on_cong"] += int(on_cong)
            st["not_cong"] += int(not on_cong)
            st["c_td_ok"] += int(cong_td_ok)
            st["c_td_fail"] += int(cong_td_fail)
            st["c_33_in"] += int(cong_33_in); st["c_33_ok"] += int(cong_33_ok); st["c_33_fail"] += int(cong_33_in and not cong_33_ok)
            st["c_41_in"] += int(cong_41_in); st["c_41_ok"] += int(cong_41_ok); st["c_41_fail"] += int(cong_41_in and not cong_41_ok)
            st["c_42_in"] += int(cong_42_in); st["c_42_ok"] += int(cong_42_ok); st["c_42_fail"] += int(cong_42_in and not cong_42_ok)
            st["c_43_in"] += int(cong_43_in); st["c_43_ok"] += int(cong_43_ok); st["c_43_fail"] += int(cong_43_in and not cong_43_ok)
            st["c_44_in"] += int(cong_44_in); st["c_44_ok"] += int(cong_44_ok); st["c_44_fail"] += int(cong_44_in and not cong_44_ok)
            st["c_45_in"] += int(cong_45_in); st["c_45_ok"] += int(cong_45_ok); st["c_45_fail"] += int(cong_45_in and not cong_45_ok)
            st["c_63_in"] += int(cong_63_in); st["c_63_ok"] += int(cong_63_ok); st["c_63_fail"] += int(cong_63_in and not cong_63_ok)

            st["s175_kt"] += int(has_kt)
            st["s175_33_ok"] += int(s175_33_onl)
            st["s175_kq_in"] += int((code in kq_ec0_ok) or (code in kq_ec0_nofile))
            st["s175_41_ok"] += int(s175_41_ok)
            st["s175_42_ok"] += int(s175_42_ok)
            st["s175_43_ok"] += int(s175_43_ok)
            st["s175_44_ok"] += int(s175_44_ok)
            st["s175_45_ok"] += int(s175_45_ok)
            st["s175_tyc"] += int(has_tyc)
            st["s175_dbtt"] += int(has_dbtt)
            st["s175_63_ok"] += int(s175_63_ok)
            st["igate_fee"] += int(fee > 0)

        # Build failure flags + reason for this dossier
        fail_tags = []
        reasons = []
        solutions = []
        if not on_cong and r:
            _, mr, _ = b766.classify_missing_reason(r, lv_map.get(code), tinfo)
            fail_tags.append("Chưa lên Cổng")
            reasons.append(f"Chưa lên Cổng: {mr}")
            solutions.append("Đẩy/đồng bộ lại gói KhoiTaoHoSoBN (trừ TTHC đóng status=0 hoặc Dừng/Hủy)")
        if cong_td_fail:
            fail_tags.append("TDGQ Quá hạn")
            ly, gp = explain_fail(code, "TDGQ")
            reasons.append(f"[TDGQ] {ly}"); solutions.append(gp)
        if cong_41_in and not cong_41_ok:
            fail_tags.append("4.1 Thiếu KQĐT")
            ly, gp = explain_fail(code, "4.1")
            reasons.append(f"[4.1] {ly}"); solutions.append(gp)
        if cong_42_in and not cong_42_ok:
            fail_tags.append("4.2 Thiếu Số hóa")
            ly, gp = explain_fail(code, "4.2")
            reasons.append(f"[4.2] {ly}"); solutions.append(gp)
        if cong_43_in and not cong_43_ok:
            fail_tags.append("4.3 Thiếu Tái SD")
            ly, gp = explain_fail(code, "4.3")
            reasons.append(f"[4.3] {ly}"); solutions.append(gp)
        if cong_44_in and not cong_44_ok:
            fail_tags.append("4.4 Thiếu Kho")
            ly, gp = explain_fail(code, "4.4")
            reasons.append(f"[4.4] {ly}"); solutions.append(gp)
        if cong_45_in and not cong_45_ok:
            fail_tags.append("4.5 Dân cư")
            ly, gp = explain_fail(code, "4.5_HS")
            reasons.append(f"[4.5] {ly}"); solutions.append(gp)
        if cong_63_in and not cong_63_ok:
            fail_tags.append("6.3 Chưa TTTT")
            ly, gp = explain_fail(code, "6.3")
            reasons.append(f"[6.3] {ly}"); solutions.append(gp)
        if cong_33_in and not cong_33_ok:
            fail_tags.append("3.3 Trực tiếp")

        # Note actionable failures (excluding pure "3.3 Trực tiếp" when nothing else fails, unless nothing else failed so staff knows why 3.3 != X)
        has_actionable = any(t != "3.3 Trực tiếp" for t in fail_tags)
        for st in (overall_1cua, rs, ds, uds):
            st["hs_co_loi"] += int(has_actionable)

        def fmt_io(in_m: bool, ok_m: bool) -> str:
            return "Đạt" if ok_m else ("Chưa đạt" if in_m else "Ngoài mẫu")

        t_name = get_tthc_info(c2, code)
        s175_sum = (
            f"KT={'OK' if has_kt else 'Không'}"
            f"{'(Tự gen)' if (k_ec0 and k_ec0.get('source','').startswith('TuGen')) else ''}"
            f" | Kenh={k_ec0['kenh'] if has_kt else '-'}"
            f" | SH={'1' if s175_42_ok else '0'}"
            f" | Kho={'1' if s175_44_ok else '0'}"
            f" | KQĐT={'OK' if s175_41_ok else 'Chưa'}"
            f" | TTTT={'HT2' if s175_63_ok else ('ĐB' if has_dbtt else ('NVTC' if has_tyc else '-'))}"
        )

        all_list = unit_all_rows.setdefault(rk, [])
        all_list.append([
            len(all_list) + 1, code, c2, t_name, ac, ag["name"],
            ntn, tt1c, ht_igate, int(fee) if fee.is_integer() else round(fee, 2), src_1cua,
            "Đã lên Cổng" if on_cong else "Chưa lên Cổng",
            "Đúng hạn" if cong_td_ok else ("Quá hạn" if cong_td_fail else "Chưa lên"),
            "Trực tuyến" if cong_33_ok else ("Trực tiếp" if cong_33_in else "Ngoài mẫu"),
            fmt_io(cong_41_in, cong_41_ok),
            fmt_io(cong_42_in, cong_42_ok),
            fmt_io(cong_43_in, cong_43_ok),
            fmt_io(cong_44_in, cong_44_ok),
            fmt_io(cong_45_in, cong_45_ok),
            fmt_io(cong_63_in, cong_63_ok),
            s175_sum,
            ", ".join(fail_tags) if fail_tags else "Đạt hết",
            " | ".join(reasons[:3]),
            " | ".join(dict.fromkeys(solutions[:2])),
        ])

        if fail_tags:
            flist = unit_fail_rows.setdefault(rk, [])
            flist.append([
                len(flist) + 1, code, c2, t_name, ac, ag["name"], ntn, tt1c,
                "X" if not on_cong else "",
                "X" if cong_td_fail else "",
                "X" if (cong_33_in and not cong_33_ok) else "",
                "X" if (cong_41_in and not cong_41_ok) else "",
                "X" if (cong_42_in and not cong_42_ok) else "",
                "X" if (cong_43_in and not cong_43_ok) else "",
                "X" if (cong_44_in and not cong_44_ok) else "",
                "X" if (cong_45_in and not cong_45_ok) else "",
                "X" if (cong_63_in and not cong_63_ok) else "",
                ", ".join(fail_tags),
                s175_sum,
                " | ".join(reasons),
                " | ".join(dict.fromkeys(solutions)),
            ])

        if ag["root_code"] == "H32.24":
            ba = nnmt_branch_all.setdefault(ac, [])
            ba.append([len(ba) + 1, *all_list[-1][1:]])
            if fail_tags:
                bf = nnmt_branch_fail.setdefault(ac, [])
                bf.append([len(bf) + 1, *unit_fail_rows[rk][-1][1:]])

    # 4. Write per-unit Excel files (73 Đơn vị Cấp 1)
    unit_headers_all = [
        "STT", "Mã hồ sơ", "Mã TTHC", "Tên TTHC", "Mã ĐV tiếp nhận", "Đơn vị tiếp nhận",
        "Ngày tiếp nhận", "Trạng thái 1C", "HT iGate", "Tổng phí iGate", "Nguồn dữ liệu 1 cửa",
        "Trạng thái Cổng", "Cổng: TDGQ", "Cổng: 3.3 DVCTT", "Cổng: 4.1 KQĐT", "Cổng: 4.2 Số hóa",
        "Cổng: 4.3 Tái SD", "Cổng: 4.4 Kho", "Cổng: 4.5 Dân cư", "Cổng: 6.3 TTTT",
        "Trạng thái đồng bộ 175 (dưới 1 cửa)", "Các tiêu chí chưa đạt", "Lý do chi tiết", "Giải pháp xử lý",
    ]
    unit_widths_all = [7, 24, 12, 46, 15, 34, 18, 18, 13, 13, 20, 15, 13, 14, 14, 14, 14, 14, 14, 14, 44, 30, 52, 52]

    unit_headers_fail = [
        "STT", "Mã hồ sơ", "Mã TTHC", "Tên TTHC", "Mã ĐV tiếp nhận", "Đơn vị tiếp nhận", "Ngày tiếp nhận", "Trạng thái 1C",
        "Chưa lên Cổng", "Quá hạn TDGQ", "3.3 Trực tiếp", "4.1 Thiếu KQĐT", "4.2 Thiếu Số hóa", "4.3 Thiếu Tái SD",
        "4.4 Thiếu Kho", "4.5 Dân cư", "6.3 Chưa TTTT",
        "Tất cả tiêu chí chưa đạt", "Trạng thái 175 (1 cửa)", "Lý do chưa đạt", "Giải pháp xử lý",
    ]
    unit_widths_fail = [7, 24, 12, 46, 15, 34, 18, 18, 13, 13, 12, 13, 14, 13, 13, 12, 13, 30, 44, 54, 54]

    def build_unit_summary_rows(st: Counter, det_dict: dict[str, Counter]) -> list[list]:
        rows = [
            ["TỔNG QUAN ĐƠN VỊ", st["tot"], st["on_cong"], st["not_cong"], st["hs_co_loi"],
             f"{st['c_td_ok']}/{st['on_cong']} ({pct(st['c_td_ok'], st['on_cong'])})", st["c_td_fail"],
             f"{st['c_33_ok']}/{st['c_33_in']} ({pct(st['c_33_ok'], st['c_33_in'])})", f"{st['s175_33_ok']}/{st['s175_kt']} ({pct(st['s175_33_ok'], st['s175_kt'])})",
             f"{st['c_41_ok']}/{st['c_41_in']} ({pct(st['c_41_ok'], st['c_41_in'])})", f"{st['s175_41_ok']}/{st['s175_kq_in']} ({pct(st['s175_41_ok'], st['s175_kq_in'])})",
             f"{st['c_42_ok']}/{st['c_42_in']} ({pct(st['c_42_ok'], st['c_42_in'])})", f"{st['s175_42_ok']}/{st['s175_kt']} ({pct(st['s175_42_ok'], st['s175_kt'])})",
             f"{st['c_43_ok']}/{st['c_43_in']}", f"{st['c_44_ok']}/{st['c_44_in']} ({pct(st['c_44_ok'], st['c_44_in'])})", f"{st['s175_44_ok']}/{st['s175_kt']} ({pct(st['s175_44_ok'], st['s175_kt'])})",
             f"{st['c_63_ok']}/{st['c_63_in']} ({pct(st['c_63_ok'], st['c_63_in'])})", f"{st['s175_63_ok']}/{st['s175_dbtt'] or st['igate_fee']}"]
        ]
        for ac, dst in sorted(det_dict.items(), key=lambda x: -x[1]["tot"]):
            dname = det_meta[ac]["name"]
            rows.append([
                f"{ac} - {dname}", dst["tot"], dst["on_cong"], dst["not_cong"], dst["hs_co_loi"],
                f"{dst['c_td_ok']}/{dst['on_cong']} ({pct(dst['c_td_ok'], dst['on_cong'])})", dst["c_td_fail"],
                f"{dst['c_33_ok']}/{dst['c_33_in']} ({pct(dst['c_33_ok'], dst['c_33_in'])})", f"{dst['s175_33_ok']}/{dst['s175_kt']} ({pct(dst['s175_33_ok'], dst['s175_kt'])})",
                f"{dst['c_41_ok']}/{dst['c_41_in']} ({pct(dst['c_41_ok'], dst['c_41_in'])})", f"{dst['s175_41_ok']}/{dst['s175_kq_in']} ({pct(dst['s175_41_ok'], dst['s175_kq_in'])})",
                f"{dst['c_42_ok']}/{dst['c_42_in']} ({pct(dst['c_42_ok'], dst['c_42_in'])})", f"{dst['s175_42_ok']}/{dst['s175_kt']} ({pct(dst['s175_42_ok'], dst['s175_kt'])})",
                f"{dst['c_43_ok']}/{dst['c_43_in']}", f"{dst['c_44_ok']}/{dst['c_44_in']} ({pct(dst['c_44_ok'], dst['c_44_in'])})", f"{dst['s175_44_ok']}/{dst['s175_kt']} ({pct(dst['s175_44_ok'], dst['s175_kt'])})",
                f"{dst['c_63_ok']}/{dst['c_63_in']} ({pct(dst['c_63_ok'], dst['c_63_in'])})", f"{dst['s175_63_ok']}/{dst['s175_dbtt'] or dst['igate_fee']}"
            ])
        return rows

    u_sum_headers = [
        "Phạm vi / Đơn vị tiếp nhận", "Tổng HS 1 cửa", "Đã lên Cổng", "Chưa lên Cổng", "HS cần xử lý (trừ 3.3)",
        "Cổng TDGQ Đạt", "Cổng TDGQ Quá hạn", "Cổng 3.3 TT", "175 Kenh=2 (3.3)",
        "Cổng 4.1 KQĐT", "175 KQĐT (4.1)", "Cổng 4.2 Số hóa", "175 Số hóa (4.2)",
        "Cổng 4.3 Tái SD", "Cổng 4.4 Kho", "175 Kho DMQG (4.4)", "Cổng 6.3 TTTT", "175 TTTT HT=2 (6.3)",
    ]
    u_sum_widths = [38, 13, 13, 13, 18, 18, 15, 18, 18, 18, 18, 18, 18, 15, 18, 18, 18, 16]

    unit_file_map: dict[tuple[str, str, str], str] = {}
    sorted_roots = sorted(root_stats.items(), key=lambda x: -x[1]["tot"])
    for idx, (rk, st) in enumerate(sorted_roots, 1):
        fn = f"{idx:02d}_{rk[0]}_{slug_vn(rk[1])}_{st['tot']}HS.xlsx"
        fp = os.path.join(UNIT_DIR, fn)
        sum_rows = build_unit_summary_rows(st, unit_det_stats[rk])
        frows = unit_fail_rows.get(rk, [])
        arows = unit_all_rows.get(rk, [])
        bmh.safe_write_multisheet([
            {"name": "TongHop_DonVi", "headers": u_sum_headers, "widths": u_sum_widths, "rows": sum_rows},
            {"name": "HS_CanXuLy_ChuaDat", "headers": unit_headers_fail, "widths": unit_widths_fail, "rows": frows},
            {"name": "ToanBo_HS_CuaDonVi", "headers": unit_headers_all, "widths": unit_widths_all, "rows": arows},
        ], fp)
        unit_file_map[rk] = fn

    # Also write sub-branch files for Sở NN&MT (H32.24) so Sở can hand each Chi nhánh VPĐKĐĐ its own file
    for bidx, (ac, arows) in enumerate(sorted(nnmt_branch_all.items(), key=lambda x: -len(x[1])), 1):
        dname = det_meta[ac]["name"]
        fn = f"{bidx:02d}_{ac}_{slug_vn(dname)}_{len(arows)}HS.xlsx"
        fp = os.path.join(NNMT_BRANCH_DIR, fn)
        sum_rows = build_unit_summary_rows(det_stats[ac], {ac: det_stats[ac]})
        bmh.safe_write_multisheet([
            {"name": "TongHop_ChiNhanh", "headers": u_sum_headers, "widths": u_sum_widths, "rows": sum_rows},
            {"name": "HS_CanXuLy_ChuaDat", "headers": unit_headers_fail, "widths": unit_widths_fail, "rows": nnmt_branch_fail.get(ac, [])},
            {"name": "ToanBo_HS_ChiNhanh", "headers": unit_headers_all, "widths": unit_widths_all, "rows": arows},
        ], fp)

    print(f"Wrote {len(sorted_roots)} Cấp 1 unit files + {len(nnmt_branch_all)} Sở NN&MT branch files.", flush=True)

    # 5. Build 1 Standalone Summary Report (BaoCao_TongHop_SoSanh_CongDVCQG_Va_1CuaTinh.xlsx)
    # Prepare exact 175 metrics dict mapped to each of the 13 criteria from our verified 175 reports
    s175_by_crit = {
        "1.1 Tiến độ giải quyết": ("145.924 / 150.578 (tập 172.690 đã lên Cổng) + 22.112 chưa lên Cổng", "96,91% (Cổng tập Tỉnh)", "95,91% tổng 154.652 HS (gồm 4.072 log 175 ngoài 172.690 có 1.677 quá hạn)", "Cổng cao hơn 1 cửa (98,20% vs 95,91%) do 303.133 HS Hệ thống Bộ đạt 99,37%. Dưới 1 cửa còn 6.331 HS quá hạn (chủ yếu 3.000 treo Chờ bổ sung, 1.677 ngoài kỳ 172.690, 652 Đang xử lý)."),
        "3.1 DVCTT (TTHC)": ("23 / 132 TTHC mở gắn MUCDO_3/4 dưới iGate (4 mã nằm trong 48 TTHC mới)", "17,42% (23/132)", "0,00% trên 48 TTHC mới 1.117xxx", "48 TTHC mới đặc thù tỉnh Khánh Hòa gắn 'Chưa cung cấp DVCTT' trên Cổng dù 4 mã đã mở MUCDO_3/4 dưới iGate (chưa cấu hình đồng bộ DVCTT lên DVCQG)."),
        "3.2 DVCTT (DVC)": ("58 / 104 TTHC phát sinh HS có KenhThucHien=2 gửi 175", "55,77%", "56 / 87 DVC 1 cửa khớp tên (64,37%)", "Trên Cổng có 1.927 DVC thuộc các Bộ (chỉ 25,79% phát sinh); riêng 1 cửa Tỉnh đạt 64,37%."),
        "3.3 DVCTT (Hồ sơ)": ("90.089 / 161.551 (gồm 151.500 logs + 10.051 Tự gen XML)", "55,77%", "Tập 172.690: 79.899/150.577 (53,06%); Tổng 1 cửa trên Cổng: 83.639/154.651 (54,08%)", "Cổng cao hơn 1 cửa (83,83% vs 54,08%) vì 303.133 HS Hệ thống Bộ nộp trực tuyến tới 99,01%. Thẻ <KenhThucHien>=2 trong 175 khớp gần tuyệt đối với Cổng (chênh ~10k gói Tự gen mới đẩy 28–29/11 đang chờ Cổng chốt)."),
        "4.1 Kết quả điện tử": ("114.542 / 116.512 (TraKetQuaBN/TT9 có <DanhSachGiayToKetQua>)", "98,31%", "Cổng 1 cửa: 103.785/114.029 (91,02%)", "Trên 175 có 1.970 HS gửi TT9/10 thiếu <DanhSachGiayToKetQua>; trên Cổng 1 cửa thiếu 10.244 HS (4.867 thiếu file KQĐT trong 175, 5.250 đã đẩy file nhưng Cổng chưa ghi nhận, 127 chưa đẩy TraKetQuaBN)."),
        "4.2 Số hóa hồ sơ": ("86.838 / 161.551 (151.500 logs + 10.051 Tự gen XML có <DuocSoHoa>1)", "53,75%", "Cổng 1 cửa: 69.056/114.029 (60,56%)", "Cổng chung đạt 88,20% do 285.526 HS Bộ đạt 99,24%; riêng 1 cửa trên Cổng chỉ đạt 60,56% (44.973 HS chưa đạt do KhoiTaoHoSoBN giai đoạn trước thiếu <TaiLieuNop>; 753 HS mới tự gen XML đang chờ snapshot)."),
        "4.3 Tái sử dụng": ("54.751 / 161.551 (gắn <DuocTaiSuDung>2 trong KhoiTaoHoSoBN ec=0)", "33,89%", "Cổng 1 cửa: 152.850/154.652 (98,83%)", "Từ 01/07/2026 Cổng ghi nhận đạt 100% tập 1 cửa dù log KhoiTaoHoSoBN cũ gửi tsd=[] hoặc =0 (chỉ còn 1.802 HS tháng 06 chưa đạt); ngược lại 120.106 HS chưa đạt trên Cổng thuộc Bộ Tư pháp (119.187)."),
        "4.4 Kho dữ liệu": ("54.751 / 161.551 (gắn <DuocLayTuKhoDMQG>1 trong KhoiTaoHoSoBN ec=0)", "33,89%", "Cổng 1 cửa: 72.542/154.652 (46,91%)", "Từ 03/10/2026 100% HS có <DuocLayTuKhoDMQG>=1 đều đạt; 82.110 HS 1 cửa chưa đạt trên Cổng chủ yếu do hồ sơ tháng 06–09/2026 gửi thiếu <TaiLieuNop> hoặc <DuocLayTuKhoDMQG>=0."),
        "4.5 Dân cư (Hồ sơ)": ("161.551 / 161.551 (100% KhoiTaoHoSoBN gắn <MaCSDL>1</MaCSDL>)", "100,00%", "Cổng 1 cửa: 154.404/154.652 (99,84%)", "Khớp rất sát; chỉ còn 248 HS 1 cửa chưa đạt trên Cổng do gắn <TaiKhoanDuocXacThucVoiVNeID>=0."),
        "4.5 Dân cư (TTHC)": ("67 / 115 TTHC mở thuộc mẫu 1.311 đã ĐB <MaCSDL>1", "58,26%", "Cổng 1 cửa: 69/117 (58,97%)", "48 TTHC 1 cửa thuộc mẫu 1.311 chưa đạt do không phát sinh hồ sơ trong kỳ."),
        "6.1 TTTT (TTHC)": ("20 / 22 TTHC ĐB NVTC 175 đã ĐB DongBoTT HT=2", "90,91% (trên nhóm 175)", "0 / 0 trên danh mục 233 (thuộc hệ thống Bộ)", "Danh mục 233 TTHC Cổng toàn bộ thuộc Bộ/Ngành (công khai từ 27/03/2026); 22 TTHC Đất đai Tỉnh ĐB lên 175 chưa nằm trong 233."),
        "6.2 NVTC (TTHC)": ("22 / 104 TTHC Tỉnh đã ĐB TaoYeuCauNVTC 175 (51 TTHC có phí iGate)", "21,15% (trên 104 TTHC)", "0 / 0 trên danh mục 233 (thuộc hệ thống Bộ)", "File 6.2 có 49 TTHC phi>0 (chủ yếu Chứng thực, Hộ tịch Bộ Tư pháp) và 33 TTHC ghi 0 phí nhưng lại có 5.751 HS trong Mẫu 237.179."),
        "6.3 TTTT (Hồ sơ)": ("9.970 / 12.066 HS ĐB DongBoTT HT=2 (trên 30.311 TaoYeuCauNVTC ec=0; 40.183 HS có phí chưa ĐB 175)", "82,63% (trên 12.066 ĐB)", "Cổng 1 cửa: 3.096/31.135 (9,94%)", "Cổng đạt 74,43% nhờ 206.044 HS Hệ thống Bộ đạt 84,17% (Chứng thực, Hộ tịch); 1 cửa Tỉnh đạt 9,94% (28.039 chưa đạt gồm 19.630 HS GDBĐ TongPhi=0 + 8.401 HS có phí chưa ĐB TTTT HT=2 lên 175)."),
    }

    sh1_summary_rows = []
    for r in hop_sh1:
        crit_id = r[0]
        m175_txt, p175_txt, s_note, diff_txt = s175_by_crit.get(crit_id, ("", "", "", ""))
        sh1_summary_rows.append([
            crit_id, r[1],
            int(r[2]), int(r[3]), int(r[4]), r[5],
            f"{int(r[7]):,} / {int(r[6]):,} ({r[9]})", int(r[8]),
            f"{int(r[11]):,} / {int(r[10]):,} ({r[13]})", int(r[12]),
            m175_txt, p175_txt,
            diff_txt,
        ])

    # Sheet 2: 73 Đơn vị Cấp 1 summary (Cổng vs 1 cửa 175)
    sh2_cap1_rows = []
    for idx, (rk, st) in enumerate(sorted_roots, 1):
        sh2_cap1_rows.append([
            idx, rk[0], rk[1], rk[2],
            st["tot"], st["on_cong"], st["not_cong"], st["hs_co_loi"],
            st["c_td_ok"], st["c_td_fail"], pct(st["c_td_ok"], st["on_cong"]),
            st["c_33_ok"], st["c_33_fail"], pct(st["c_33_ok"], st["c_33_in"]),
            st["s175_33_ok"], st["s175_kt"], pct(st["s175_33_ok"], st["s175_kt"]),
            st["c_41_ok"], st["c_41_fail"], pct(st["c_41_ok"], st["c_41_in"]),
            st["s175_41_ok"], st["s175_kq_in"],
            st["c_42_ok"], st["c_42_fail"], pct(st["c_42_ok"], st["c_42_in"]),
            st["s175_42_ok"], pct(st["s175_42_ok"], st["s175_kt"]),
            st["c_43_ok"], st["c_43_fail"], pct(st["c_43_ok"], st["c_43_in"]),
            st["c_44_ok"], st["c_44_fail"], pct(st["c_44_ok"], st["c_44_in"]),
            st["s175_44_ok"], pct(st["s175_44_ok"], st["s175_kt"]),
            st["c_45_ok"], st["c_45_fail"],
            st["c_63_ok"], st["c_63_fail"], pct(st["c_63_ok"], st["c_63_in"]),
            st["s175_63_ok"], st["s175_dbtt"], st["igate_fee"],
            unit_file_map[rk],
        ])

    # Sheet 3: All detail units (~87 units)
    sh3_det_rows = []
    for idx, (ac, st) in enumerate(sorted(det_stats.items(), key=lambda x: -x[1]["tot"]), 1):
        ag = det_meta[ac]
        sh3_det_rows.append([
            idx, ac, ag["name"], ag["root_code"], ag["root_name"], ag.get("level", ""),
            st["tot"], st["on_cong"], st["not_cong"], st["hs_co_loi"],
            st["c_td_ok"], st["c_td_fail"], pct(st["c_td_ok"], st["on_cong"]),
            st["c_33_ok"], st["c_33_fail"], pct(st["c_33_ok"], st["c_33_in"]), st["s175_33_ok"],
            st["c_41_ok"], st["c_41_fail"], pct(st["c_41_ok"], st["c_41_in"]), st["s175_41_ok"],
            st["c_42_ok"], st["c_42_fail"], pct(st["c_42_ok"], st["c_42_in"]), st["s175_42_ok"],
            st["c_43_ok"], st["c_43_fail"],
            st["c_44_ok"], st["c_44_fail"], pct(st["c_44_ok"], st["c_44_in"]), st["s175_44_ok"],
            st["c_45_ok"], st["c_45_fail"],
            st["c_63_ok"], st["c_63_fail"], pct(st["c_63_ok"], st["c_63_in"]), st["s175_63_ok"],
        ])

    # Sheet 4: Reasons & Solutions cleanly
    sh4_reason_rows = [[int(r[0]), r[1], int(r[2]), r[3], r[4]] for r in hop_sh2]

    saved_sum = bmh.safe_write_multisheet([
        {
            "name": "TongHop_SoSanh_Cong_1Cua",
            "headers": [
                "Mã tiêu chí", "Tên tiêu chí 766",
                "Mẫu số Cổng", "Đạt trên Cổng", "Chưa đạt Cổng", "Tỷ lệ Cổng (%)",
                "Cổng: Tập 1 cửa Tỉnh (Đạt/Mẫu)", "1 cửa Chưa đạt (Cổng)",
                "Cổng: Tập Hệ thống Bộ (Đạt/Mẫu)", "Bộ Chưa đạt (Cổng)",
                "Dưới 1 cửa Tỉnh (Trục 175 + Tự gen XML)", "Tỷ lệ 175 Tỉnh (%)",
                "Giải thích chênh lệch Cổng vs 1 cửa & Hướng xử lý",
            ],
            "widths": [18, 38, 13, 14, 13, 12, 26, 15, 26, 15, 38, 16, 68],
            "rows": sh1_summary_rows,
        },
        {
            "name": "TongHop_73_DonViCap1",
            "headers": [
                "STT", "Mã ĐV Cấp 1", "Đơn vị Cấp 1 (Sở/Ban/Ngành/Xã)", "Cấp",
                "Tổng HS 1 cửa", "Đã lên Cổng", "Chưa lên Cổng", "HS cần xử lý (trừ 3.3)",
                "Cổng TDGQ Đúng hạn", "Cổng TDGQ Quá hạn", "Tỷ lệ Đúng hạn Cổng",
                "Cổng 3.3 TT", "Cổng 3.3 Trực tiếp", "Tỷ lệ TT Cổng", "175 Kenh=2", "175 Đã ĐB KT", "Tỷ lệ TT 175",
                "Cổng 4.1 KQĐT", "Cổng 4.1 Thiếu", "Tỷ lệ 4.1 Cổng", "175 KQĐT (có file)", "175 Đã ĐB KQ",
                "Cổng 4.2 Số hóa", "Cổng 4.2 Thiếu", "Tỷ lệ 4.2 Cổng", "175 Số hóa", "Tỷ lệ 4.2 (175)",
                "Cổng 4.3 Tái SD", "Cổng 4.3 Thiếu", "Tỷ lệ 4.3 Cổng",
                "Cổng 4.4 Kho", "Cổng 4.4 Thiếu", "Tỷ lệ 4.4 Cổng", "175 Kho=1", "Tỷ lệ 4.4 (175)",
                "Cổng 4.5 Đạt", "Cổng 4.5 Thiếu",
                "Cổng 6.3 TTTT", "Cổng 6.3 HT Khác", "Tỷ lệ 6.3 Cổng", "175 TTTT HT=2", "175 ĐB TT", "iGate Có phí",
                "File chi tiết đơn vị",
            ],
            "widths": [6, 13, 38, 13, 13, 12, 13, 16, 14, 14, 14, 12, 14, 12, 12, 12, 12, 13, 13, 13, 14, 12, 13, 13, 13, 12, 13, 13, 13, 13, 13, 13, 13, 12, 13, 12, 12, 12, 13, 13, 12, 11, 12, 42],
            "rows": sh2_cap1_rows,
        },
        {
            "name": "TongHop_DonViChiTiet",
            "headers": [
                "STT", "Mã ĐV tiếp nhận", "Tên đơn vị tiếp nhận", "Mã ĐV Cấp 1", "Đơn vị Cấp 1 chủ quản", "Cấp",
                "Tổng HS 1 cửa", "Đã lên Cổng", "Chưa lên Cổng", "HS cần xử lý (trừ 3.3)",
                "Cổng TDGQ Đúng hạn", "Cổng TDGQ Quá hạn", "Tỷ lệ Đúng hạn Cổng",
                "Cổng 3.3 TT", "Cổng 3.3 Trực tiếp", "Tỷ lệ TT Cổng", "175 Kenh=2",
                "Cổng 4.1 KQĐT", "Cổng 4.1 Thiếu", "Tỷ lệ 4.1 Cổng", "175 KQĐT",
                "Cổng 4.2 Số hóa", "Cổng 4.2 Thiếu", "Tỷ lệ 4.2 Cổng", "175 Số hóa",
                "Cổng 4.3 Đạt", "Cổng 4.3 Thiếu",
                "Cổng 4.4 Kho", "Cổng 4.4 Thiếu", "Tỷ lệ 4.4 Cổng", "175 Kho=1",
                "Cổng 4.5 Đạt", "Cổng 4.5 Thiếu",
                "Cổng 6.3 TTTT", "Cổng 6.3 Khác", "Tỷ lệ 6.3 Cổng", "175 HT=2",
            ],
            "widths": [6, 15, 38, 13, 36, 12, 13, 12, 13, 16, 14, 14, 14, 12, 14, 12, 12, 13, 13, 13, 12, 13, 13, 13, 12, 12, 12, 13, 13, 13, 12, 12, 12, 12, 12, 13, 12],
            "rows": sh3_det_rows,
        },
        {
            "name": "LyDo_GiaiPhap_1CuaTinh",
            "headers": ["STT", "Tiêu chí", "Số lượng 1 cửa Chưa đạt", "Lý do chưa đạt (175 / iGate / Cổng)", "Giải pháp xử lý cụ thể"],
            "widths": [6, 14, 20, 62, 66],
            "rows": sh4_reason_rows,
        },
    ], SUMMARY_OUT)
    print(f"DONE standalone summary: {saved_sum} ({os.path.getsize(saved_sum):,} B) in {time.time()-t0:.1f}s", flush=True)


if __name__ == "__main__":
    main()
