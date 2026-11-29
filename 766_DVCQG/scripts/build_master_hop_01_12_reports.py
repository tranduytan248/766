import csv
import json
import os
import re
import sys
import time
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import datetime, timedelta

SCRATCH = r"C:\Users\K\.gemini\antigravity\brain\fedb68f0-1620-4c50-abbe-e029b927ca6e\scratch"
OUT_DIR = r"c:\Users\K\Documents\1\out_766"
BASE_766 = r"C:\Users\K\Documents\1\766_DVCQG\766"
TTHC_DIR = r"c:\Users\K\Documents\1\TTHC"
HOP_DIR = os.path.join(BASE_766, "BaoCao_Hop_01_12_TTPVHCC")
CHITIET_DIR = os.path.join(HOP_DIR, "ChiTiet_TungTieuChi")

sys.path.append(SCRATCH)
import extract_766_province as exp  # noqa: E402
import build_766_tdgq_reports as b766  # noqa: E402
import apply_agency_tree_to_reports as aat  # noqa: E402
import load_combined_175_sync  # noqa: E402

EXCEL_EPOCH = datetime(1899, 12, 30)
NS_M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def fmt_dt(v: str) -> str:
    if not v or v in ("—", "-"):
        return v
    try:
        n = float(v)
        if 40000 < n < 60000:
            if abs(n - int(n)) < 1e-6:
                return (EXCEL_EPOCH + timedelta(days=n)).strftime("%d/%m/%Y")
            return (EXCEL_EPOCH + timedelta(days=n)).strftime("%d/%m/%Y %H:%M:%S")
    except ValueError:
        pass
    return v


def col_i(ref: str) -> int:
    idx = 0
    for ch in ref:
        if ch.isalpha():
            idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx - 1


def read_xlsx_sheet(fp: str, target_rel: str | None = None, min_row: int = 1, ncols: int = 10) -> list[list[str]]:
    v_t, is_t, t_t, row_t, si_t = f"{{{NS_M}}}v", f"{{{NS_M}}}is", f"{{{NS_M}}}t", f"{{{NS_M}}}row", f"{{{NS_M}}}si"
    rows: list[list[str]] = []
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


def pct_str(num: int, den: int) -> str:
    return f"{num * 100 / den:.2f}%" if den > 0 else "0.00%"


def norm_ministry(raw_bo: str) -> str:
    b = exp.strip_html(raw_bo).strip()
    if not b or b in ("—", "-"):
        return ""
    if "Tư pháp" in b:
        return "Bộ Tư pháp"
    if "Nông nghiệp" in b or "Môi trường" in b or "đất đai" in b or "Biển" in b or "tài nguyên nước" in b:
        return "Bộ Nông nghiệp và Môi trường"
    if "Y tế" in b:
        return "Bộ Y tế"
    if "Tài chính" in b or "Thuế" in b or "Hải quan" in b or "Kho bạc" in b or "Bảo hiểm xã hội" in b:
        return "Bộ Tài chính"
    if "Nội vụ" in b:
        return "Bộ Nội vụ"
    if "Xây dựng" in b or "Giao thông" in b:
        return "Bộ Xây dựng"
    if "Giáo dục" in b:
        return "Bộ Giáo dục và Đào tạo"
    if "Công thương" in b or "Công Thương" in b:
        return "Bộ Công Thương"
    if "Văn hóa" in b or "Bưu chính" in b:
        return "Bộ Văn hóa, Thể thao và Du lịch" if "Văn hóa" in b else "Bộ Khoa học và Công nghệ"
    if "Khoa học" in b:
        return "Bộ Khoa học và Công nghệ"
    if "Dân tộc" in b or "Tôn giáo" in b:
        return "Bộ Dân tộc và Tôn giáo"
    if "Công an" in b:
        return "Bộ Công an"
    if "Quốc phòng" in b:
        return "Bộ Quốc phòng"
    if "Ngoại giao" in b:
        return "Bộ Ngoại giao"
    if "Thanh tra" in b:
        return "Thanh tra Chính phủ"
    if "Ngân hàng" in b:
        return "Ngân hàng Nhà nước"
    if "UBND tỉnh Khánh Hòa" in b:
        return "UBND tỉnh Khánh Hòa"
    return b


def safe_write_multisheet(sheets: list[dict], out_path: str) -> str:
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    tmp = f"{out_path}.tmp"
    exp.write_multisheet_xlsx(sheets, tmp)
    try:
        os.replace(tmp, out_path)
        return out_path
    except PermissionError:
        stem, ext = os.path.splitext(out_path)
        fb = f"{stem}_capnhat{ext}"
        os.replace(tmp, fb)
        return fb


def safe_write_large_single(sheet_name: str, headers: list[str], widths: list[int], rows: list[list], out_path: str) -> str:
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    try:
        b766.write_large_single_sheet_xlsx(sheet_name, headers, widths, rows, out_path)
        return out_path
    except PermissionError:
        stem, ext = os.path.splitext(out_path)
        fb = f"{stem}_capnhat{ext}"
        b766.write_large_single_sheet_xlsx(sheet_name, headers, widths, rows, fb)
        return fb


def main() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    t0 = time.time()

    os.makedirs(HOP_DIR, exist_ok=True)
    os.makedirs(CHITIET_DIR, exist_ok=True)

    # 1. Load Province ground truth (iGate CSV + 175 logs + Self-gen XML + Agency Tree)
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

    # Load all 175 logs + self-gen XML
    kt_ec0, kt_any_last, kt_src = load_combined_175_sync.load_combined_khoitao_ec0()
    dst1_all = json.load(open(os.path.join(SCRATCH, "cache_175_dst1_all.json"), encoding="utf-8"))
    kq_all = json.load(open(os.path.join(SCRATCH, "cache_175_kq_dst9_10.json"), encoding="utf-8"))
    pay_all = json.load(open(os.path.join(SCRATCH, "cache_175_payment.json"), encoding="utf-8"))

    any175_unit: dict[str, str] = {}
    any175_tthc: dict[str, str] = {}
    kq_ec0_ok: dict[str, dict] = {}
    kq_ec0_nofile: dict[str, dict] = {}
    tyc_ec0: dict[str, dict] = {}
    tyc_fail: set[str] = set()
    dbtt_ec0: dict[str, dict] = {}

    for r in dst1_all:
        c = r.get("code", "")
        if c:
            if r.get("unit"):
                any175_unit.setdefault(c, r["unit"])
            if r.get("tthc"):
                any175_tthc.setdefault(c, r["tthc"])
    for c in kt_ec0:
        if kt_ec0[c].get("unit"):
            any175_unit.setdefault(c, kt_ec0[c]["unit"])
    for r in kq_all:
        c = r.get("code", "")
        if not c:
            continue
        any175_unit.setdefault(c, c.split("-")[0])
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
        any175_unit.setdefault(c, c.split("-")[0])
        if r["svc"] == "TaoYeuCauThucHienNghiaVuTaiChinhBN":
            if not r["has_err"] and r["ec"] == "0":
                tyc_ec0[c] = r
            else:
                tyc_fail.add(c)
        elif r["svc"] == "DongBoThongTinThanhToanDVC":
            if not r["has_err"] and r["ec"] == "0":
                dbtt_ec0[c] = r

    any175_codes = set(kt_ec0) | set(kt_any_last) | set(any175_unit)

    def classify_dossier(code: str) -> tuple[str, str, str, str, str]:
        """Return (HeThongChinh, HeThongChiTiet, MaDV_Cap1, DonVi_Cap1, DonVi_TiepNhan)"""
        if code in ct_hs:
            r = ct_hs[code]
            ag = aat.resolve_agency(r, cat, name_to_code)
            return ("1 cửa Tỉnh (iGate)", "1 cửa Tỉnh (iGate Khánh Hòa)", ag["root_code"], ag["root_name"], ag["name"])
        if code in any175_codes:
            u = any175_unit.get(code) or code.split("-")[0]
            fake_r = {"MaDonVi": u, "TenDonVi": ""}
            ag = aat.resolve_agency(fake_r, cat, name_to_code)
            return ("1 cửa Tỉnh (iGate)", "1 cửa Tỉnh (iGate — log 175 ngoài 172.690)", ag["root_code"], ag["root_name"], ag["name"])
        suf = code.split("-")[-1] if "-" in code else code
        if suf.isdigit():
            if len(suf) == 4:
                if suf.startswith(("2", "4")):
                    return ("Hệ thống Bộ", "Bộ Tài chính", "", "", "")
                if suf.startswith("0") and code.startswith("000."):
                    return ("1 cửa Tỉnh (iGate)", "1 cửa Tỉnh (iGate trước 01/06)", "", "Sở Y tế Khánh Hòa", "Sở Y tế")
            elif len(suf) == 6:
                p2 = suf[:2]
                mp = {
                    "15": "Bộ Tư pháp",
                    "99": "Bộ Tư pháp",
                    "10": "Bộ Nông nghiệp và Môi trường",
                    "18": "Bộ Y tế",
                    "17": "Bộ Xây dựng",
                    "09": "Bộ Nội vụ",
                    "12": "Bộ Tài chính",
                    "03": "Bộ Giáo dục và Đào tạo",
                    "06": "Bộ Khoa học và Công nghệ",
                    "21": "Bộ Dân tộc và Tôn giáo",
                    "00": "Bộ Tài chính",
                }
                if p2 in mp:
                    return ("Hệ thống Bộ", mp[p2], "", "", "")
            elif len(suf) == 7:
                if suf.startswith("02"):
                    return ("Hệ thống Bộ", "Bộ Công Thương", "", "", "")
                if suf.startswith("00"):
                    return ("Hệ thống Bộ", "Bộ Nông nghiệp và Môi trường", "", "", "")
        elif suf.startswith("G16"):
            return ("Hệ thống Bộ", "Bộ Văn hóa, Thể thao và Du lịch", "", "", "")
        return ("Hệ thống Bộ", "Hệ thống Bộ/Ngành khác", "", "", "")

    def explain_1cua_fail(code: str, crit: str, cong_status: str = "") -> tuple[str, str]:
        """Return (LyDo_ChuaDat_1Cua, GiaiPhap_XuLy) verified from 175 logs & iGate."""
        r = ct_hs.get(code)
        k = kt_ec0.get(code)
        k_any = kt_any_last.get(code)

        if crit == "TDGQ":
            if r:
                tt = r["TrangThai"]
                if tt in ("Đang xử lý", "Chờ bổ sung", "Yêu cầu thanh toán"):
                    return (
                        f"Hồ sơ 1 cửa đang ở trạng thái '{tt}' quá hạn hẹn trả trên hệ thống (chưa kết thúc quy trình)",
                        "Đôn đốc đơn vị tiếp nhận hoàn tất xử lý/trả kết quả trên iGate và đồng bộ ngay bước kết thúc/trả kết quả lên 175",
                    )
                return (
                    f"Hồ sơ 1 cửa hoàn thành/kết thúc quá hạn hẹn trả (Trạng thái: '{tt}')",
                    "Rà soát lại khâu giải quyết quá hạn tại đơn vị, đôn đốc thực hiện đúng hạn với các hồ sơ phát sinh mới",
                )
            return (
                "Hồ sơ 1 cửa trên log 175 (ngoài kỳ lọc 172.690) bị Cổng ghi nhận Quá hạn",
                "Kiểm tra chi tiết hạn xử lý hồ sơ này trên iGate và đồng bộ ngày kết thúc/tạm dừng (nếu có) lên 175",
            )

        if crit == "3.3":
            if k:
                return (
                    f"Gói KhoiTaoHoSoBN (ec=0) gửi lên 175 mang thẻ <KenhThucHien>{k['kenh']}</KenhThucHien> (Nộp trực tiếp/Dịch vụ bưu chính)",
                    "Không sửa hồi tố hình thức nộp trực tiếp; tăng cường hướng dẫn nộp trực tuyến ngay từ đầu để XML gửi <KenhThucHien>2</KenhThucHien>",
                )
            return (
                "Chưa có gói KhoiTaoHoSoBN (ec=0) hoặc đồng bộ ở bước tiếp nhận với KenhThucHien != 2",
                "Kiểm tra XML bước khởi tạo trước khi đồng bộ lên 175 (chỉ tính trực tuyến với hồ sơ nộp qua Cổng)",
            )

        if crit == "4.1":
            if code in kq_ec0_nofile:
                return (
                    "Đã gửi TT9/TraKetQuaBN (ec=0) lên 175 nhưng XML thiếu thẻ <DanhSachGiayToKetQua> (n_kq=0)",
                    "Yêu cầu đơn vị đính kèm file kết quả điện tử (ký số) vào đúng nhóm kết quả trên iGate và đồng bộ lại gói TraKetQuaBN kèm <DanhSachGiayToKetQua>",
                )
            if code not in kq_ec0_ok:
                return (
                    "Chưa có gói TraKetQuaBN / TT9 (ec=0) đính kèm <DanhSachGiayToKetQua> được đẩy thành công lên 175",
                    "Hoàn thiện ký số/đính kèm file kết quả điện tử trên iGate và chạy đồng bộ bổ sung gói TraKetQuaBN (dst=10) có <DanhSachGiayToKetQua> lên 175",
                )
            return (
                "Đã có TraKetQuaBN kèm tệp KQĐT trên log 175 nhưng Cổng DVCQG chưa cập nhật kịp (hoặc tệp KQ không hợp lệ theo chuẩn Cổng)",
                "Kiểm tra định dạng/chữ ký số tệp kết quả đính kèm và đẩy đồng bộ lại TraKetQuaBN lên DVCQG",
            )

        if crit == "4.2":
            if k:
                if k["n_tln"] == 0:
                    return (
                        "Gói KhoiTaoHoSoBN (ec=0) gửi lên 175 KHÔNG có thẻ <TaiLieuNop> (giai đoạn chưa gắn thành phần hồ sơ số hóa)",
                        "Đính kèm đầy đủ file thành phần hồ sơ số hóa (<TaiLieuNop><DuocSoHoa>1</DuocSoHoa>) và chạy đồng bộ bổ sung/cập nhật lên DVCQG",
                    )
                if "1" not in k["dsh"]:
                    return (
                        f"Gói KhoiTaoHoSoBN (ec=0) có <TaiLieuNop> nhưng gắn <DuocSoHoa>{','.join(k['dsh'])}</DuocSoHoa> (khác 1)",
                        "Chuẩn hóa cấu hình số hóa thành phần hồ sơ (<DuocSoHoa>1</DuocSoHoa>) trên iGate và đồng bộ cập nhật lên DVCQG",
                    )
                return (
                    "Gói KhoiTaoHoSoBN có <DuocSoHoa>1</DuocSoHoa> nhưng gói tự gen mới đẩy 28–29/11 chưa phản ánh trên snapshot Cổng hoặc bị Cổng loại",
                    "Chờ đồng bộ phiên kết xuất mới nhất trên quantricong; nếu vẫn thiếu, kiểm tra mã tệp đính kèm gửi qua --send-dvcqg",
                )
            return (
                "Chưa có KhoiTaoHoSoBN (ec=0) thành công trong logs 175 (bị lỗi/chưa đồng bộ)",
                "Khắc phục lỗi đồng bộ KhoiTaoHoSoBN trên iGate và gửi đầy đủ <TaiLieuNop><DuocSoHoa>1</DuocSoHoa>",
            )

        if crit == "4.3":
            if k:
                if k["n_tln"] == 0:
                    return (
                        "Gói KhoiTaoHoSoBN tháng 06/2026 không có <TaiLieuNop>, lại đang vướng trạng thái dở dang (Chờ bổ sung/Đang xử lý) nên chưa được Cổng ghi nhận tái sử dụng",
                        "Hoàn tất xử lý & trả kết quả trên iGate hoặc đồng bộ cập nhật đầy đủ thành phần hồ sơ số hóa có <DuocTaiSuDung>2</DuocTaiSuDung>",
                    )
                return (
                    f"KhoiTaoHoSoBN gửi <DuocTaiSuDung>{','.join(k['tsd']) or 'trống'}</DuocTaiSuDung> (chưa gắn =2)",
                    "Bật tham số tái sử dụng dữ liệu số hóa (<DuocTaiSuDung>2</DuocTaiSuDung>) trên 1 cửa iGate và đồng bộ cập nhật",
                )
            return (
                "Chưa đồng bộ KhoiTaoHoSoBN (ec=0) có <DuocTaiSuDung>2</DuocTaiSuDung>",
                "Đẩy đồng bộ KhoiTaoHoSoBN kèm <DuocTaiSuDung>2</DuocTaiSuDung>",
            )

        if crit == "4.4":
            if k:
                if k["n_tln"] == 0:
                    return (
                        "KhoiTaoHoSoBN giai đoạn đầu không có thẻ <TaiLieuNop> và không gắn <DuocLayTuKhoDMQG>1</DuocLayTuKhoDMQG>",
                        "Bật kết nối kho dữ liệu số hóa cá nhân/tổ chức trên iGate và đồng bộ cập nhật <DuocLayTuKhoDMQG>1</DuocLayTuKhoDMQG> cho các hồ sơ tồn",
                    )
                if "1" not in k["kho"]:
                    return (
                        f"KhoiTaoHoSoBN (ec=0) gắn <DuocLayTuKhoDMQG>{','.join(k['kho']) or '0'}</DuocLayTuKhoDMQG> (chưa gắn =1 trước 03/10/2026)",
                        "Cấu hình mặc định lấy từ kho DMQG (<DuocLayTuKhoDMQG>1</DuocLayTuKhoDMQG>) và chạy cập nhật lại XML hồ sơ còn thiếu",
                    )
                return (
                    "Đã gắn <DuocLayTuKhoDMQG>1</DuocLayTuKhoDMQG> (hoặc vừa tự gen XML 28–29/11) nhưng snapshot Cổng chưa kịp ghi nhận",
                    "Chờ phiên đồng bộ/chốt số liệu Cổng kế tiếp để kiểm tra lại (các hồ sơ iGate gắn kho=1 trước 28/11 đều đã đạt 100%)",
                )
            return (
                "Chưa có KhoiTaoHoSoBN (ec=0) gắn <DuocLayTuKhoDMQG>1</DuocLayTuKhoDMQG>",
                "Đồng bộ KhoiTaoHoSoBN kèm thẻ <DuocLayTuKhoDMQG>1</DuocLayTuKhoDMQG>",
            )

        if crit == "4.5_HS":
            if k:
                if "1" not in k["csdl"]:
                    return (
                        "Gói KhoiTaoHoSoBN thiếu thẻ <DSKetNoiCSDL><MaCSDL>1</MaCSDL></DSKetNoiCSDL>",
                        "Bổ sung <MaCSDL>1</MaCSDL> vào XML đồng bộ trên iGate",
                    )
                if k.get("vneid") == "0":
                    return (
                        "Đã gửi <MaCSDL>1</MaCSDL> nhưng gắn <TaiKhoanDuocXacThucVoiVNeID>0</TaiKhoanDuocXacThucVoiVNeID> (chưa xác thực VNeID)",
                        "Kiểm tra/chuẩn hóa thông tin định danh công dân VNeID khi tiếp nhận và đồng bộ cập nhật sang Cổng",
                    )
            return (
                "Chưa đồng bộ đủ thông tin kết nối CSDL dân cư trên 175",
                "Rà soát và đồng bộ lại gói có <MaCSDL>1</MaCSDL> lên DVCQG",
            )

        if crit == "6.3":
            if code in dbtt_ec0:
                ht_v = dbtt_ec0[code]["httt"] or "trống"
                if ht_v != "2":
                    return (
                        f"Đã ĐB DongBoThongTinThanhToanDVC (ec=0) nhưng HinhThucThanhToan='{ht_v}' (nộp trực tiếp/khác, không phải =2 TTTT)",
                        "Với hồ sơ thu phí trực tiếp không chuyển sang TTTT được; tập trung hướng dẫn/cấu hình luồng TTTT qua DVCQG cho hồ sơ mới",
                    )
                return (
                    "Đã ĐB DongBoTT HT=2 lên 175 nhưng trạng thái trên mẫu Cổng chưa ghi nhận TTTT (độ trễ đồng bộ/đối soát biên lai)",
                    "Kiểm tra đối soát giao dịch trên cổng thanh toán DVCQG và đẩy lại DongBoThongTinThanhToanDVC (HinhThucThanhToan=2)",
                )
            if r and float(r["TongPhi"] or 0) == 0:
                return (
                    "Hồ sơ không thu phí trên iGate (TongPhi=0, chủ yếu cước GDBĐ/thẩm định chưa cấu hình phí qua cổng DVCQG) hoặc nằm trong nhóm đồng bộ TaoYeuCauNVTC lỗi",
                    "Rà soát cấu hình nghĩa vụ tài chính/biên lai trên iGate (chỉ đẩy TaoYeuCauNVTC với hồ sơ có phát sinh phí thực tế) và xử lý luồng TTTT qua DVCQG",
                )
            if code in tyc_ec0:
                return (
                    "Đã đẩy TaoYeuCauNVTC (ec=0) lên 175 nhưng chưa có bước DongBoThongTinThanhToanDVC HT=2 (người dân nộp tiền trực tiếp / chưa thanh toán online)",
                    "Hướng dẫn người dân/doanh nghiệp thanh toán trực tuyến qua link/QR DVCQG sau khi nhận thông báo NVTC",
                )
            if code in tyc_fail:
                return (
                    "Đồng bộ TaoYeuCauNVTC lên 175 bị FAILED (lỗi XML/mã phí) nên không phát sinh giao dịch TTTT trên Cổng",
                    "Sửa lỗi bản tin TaoYeuCauNVTC trên iGate và đẩy lại đồng bộ thanh toán trực tuyến",
                )
            return (
                "Phát sinh nghĩa vụ tài chính nhưng chưa ĐB thành công bước TTTT (HT=2) lên 175",
                "Kiểm tra lại trạng thái thanh toán trên iGate/Kho bạc và đồng bộ DongBoThongTinThanhToanDVC (HT=2) lên 175",
            )

        return ("Chưa đạt theo tiêu chí Cổng", "Kiểm tra đối soát giữa iGate và quantricong")

    # 2. Load ALL 13 Quantricong Criteria (Sample + Numerator)
    print("Loading all Quantricong files...", flush=True)
    # G1: Tien do giai quyet
    td_all_rows = read_xlsx_sheet(os.path.join(BASE_766, "Tiến độ giải quyết", "ChiTiet", "Tổng số hồ sơ.xlsx"), min_row=8, ncols=8)
    td_ok_set = {r[1].strip() for r in read_xlsx_sheet(os.path.join(BASE_766, "Tiến độ giải quyết", "ChiTiet", "Hồ sơ đúng hạn - trong hạn.xlsx"), min_row=8, ncols=8) if r[1].strip()}

    # G2: DVCTT
    dv_th_fp = os.path.join(BASE_766, "Dịch vụ công trực tuyến", "Tổng hợp.xlsx")
    dv_31_rows = read_xlsx_sheet(dv_th_fp, "xl/worksheets/sheet2.xml", min_row=5, ncols=5)
    dv_32_rows = read_xlsx_sheet(dv_th_fp, "xl/worksheets/sheet3.xml", min_row=5, ncols=5)
    dv_33_dir = os.path.join(BASE_766, "Dịch vụ công trực tuyến", "TỶ LỆ HỒ SƠ TTHC THEO HÌNH THỨC NỘP HỒ SƠ")
    dv_33_all_rows = read_xlsx_sheet(os.path.join(dv_33_dir, "Tổng số hồ sơ.xlsx"), "xl/worksheets/sheet2.xml", min_row=4, ncols=8)
    dv_33_onl_set = {r[1].strip() for r in read_xlsx_sheet(os.path.join(dv_33_dir, "Hồ sơ nộp trực tuyến.xlsx"), "xl/worksheets/sheet2.xml", min_row=4, ncols=8) if r[1].strip()}

    # G3: So hoa ho so
    d41 = os.path.join(BASE_766, "Số hóa hồ sơ", "TỶ LỆ HỒ SƠ THỦ TỤC HÀNH CHÍNH CÓ CẤP KẾT QUẢ GIẢI QUYẾT THỦ TỤC HÀNH CHÍNH ĐIỆN TỬ - 5,43-6 điểm - 90,54%")
    d42 = os.path.join(BASE_766, "Số hóa hồ sơ", "TỶ LỆ HỒ SƠ THỦ TỤC HÀNH CHÍNH THỰC HIỆN SỐ HÓA HỒ SƠ - 3,53-4 điểm - 88,16%")
    d43 = os.path.join(BASE_766, "Số hóa hồ sơ", "TỶ LỆ HỒ SƠ KHAI THÁC, SỬ DỤNG LẠI THÔNG TIN, DỮ LIỆU SỐ HÓA - 1,79-2 điểm - 71,57%")
    d44 = os.path.join(BASE_766, "Số hóa hồ sơ", "TỶ LỆ HỒ SƠ TTHC ĐƯỢC SỐ HÓA CÓ KẾT NỐI, CHIA SẺ DỮ LIỆU PHỤC VỤ TÁI SỬ DỤNG - 1,28-4 điểm - 31,99%")
    d45h = os.path.join(BASE_766, "Số hóa hồ sơ", "TỶ LỆ HỒ SƠ TTHC CÓ SỬ DỤNG THÔNG TIN, DỮ LIỆU DÂN CƯ - 2-2 điểm - 99,8%")
    d45t = os.path.join(BASE_766, "Số hóa hồ sơ", "TỶ LỆ TTHC TRIỂN KHAI KẾT NỐI, CHIA SẺ DỮ LIỆU DÂN CƯ PHỤC VỤ GQ TTHC - 1,76-2 điểm - 88,10%")

    m41_rows = read_xlsx_sheet(os.path.join(d41, "Mẫu số - Tổng hồ sơ đủ điều kiện.xlsx"), min_row=8, ncols=7)
    t41_set = {r[1].strip() for r in read_xlsx_sheet(os.path.join(d41, "Tử số - Hồ sơ có kết quả điện tử.xlsx"), min_row=8, ncols=7) if r[1].strip()}
    m42_rows = read_xlsx_sheet(os.path.join(d42, "Mẫu số - Tổng hồ sơ thuộc thẩm quyền.xlsx"), min_row=8, ncols=7)
    t42_set = {r[1].strip() for r in read_xlsx_sheet(os.path.join(d42, "Tử số - Hồ sơ đã số hóa.xlsx"), min_row=8, ncols=7) if r[1].strip()}
    m43_rows = read_xlsx_sheet(os.path.join(d43, "Mẫu số - Tổng số hồ sơ tiếp nhận.xlsx"), min_row=8, ncols=7)
    t43_set = {r[1].strip() for r in read_xlsx_sheet(os.path.join(d43, "Tử số - Hồ sơ khai thác, sử dụng lại dữ liệu số hóa.xlsx"), min_row=8, ncols=7) if r[1].strip()}
    m44_rows = read_xlsx_sheet(os.path.join(d44, "Mẫu số - Tổng hồ sơ tiếp nhận.xlsx"), min_row=8, ncols=6)
    t44_set = {r[1].strip() for r in read_xlsx_sheet(os.path.join(d44, "Tử số - Hồ sơ đã số hóa có kết nối, chia sẻ dữ liệu.xlsx"), min_row=8, ncols=6) if r[1].strip()}
    m45h_rows = read_xlsx_sheet(os.path.join(d45h, "Mẫu số - Tổng hồ sơ thuộc phạm vi.xlsx"), min_row=8, ncols=7)
    t45h_set = {r[1].strip() for r in read_xlsx_sheet(os.path.join(d45h, "Tử số - Hồ sơ sử dụng dữ liệu dân cư.xlsx"), min_row=8, ncols=7) if r[1].strip()}
    m45t_rows = read_xlsx_sheet(os.path.join(d45t, "Mẫu s - Tổng TTHC thuộc phạm vi.xlsx"), min_row=8, ncols=5)
    t45t_set = {r[1].strip() for r in read_xlsx_sheet(os.path.join(d45t, "Tử số - TTHC kết nối, chia sẻ dữ liệu dân cư.xlsx"), min_row=8, ncols=5) if r[1].strip()}

    # G4: Thanh toan truc tuyen
    tt_th_fp = os.path.join(BASE_766, "Thanh toán trực tuyến", "Tổng hợp.xlsx")
    c61_set = {r[1].strip() for r in read_xlsx_sheet(tt_th_fp, "xl/worksheets/sheet2.xml", min_row=5, ncols=8) if r[1].strip()}
    c62_map = {r[1].strip(): r for r in read_xlsx_sheet(tt_th_fp, "xl/worksheets/sheet3.xml", min_row=5, ncols=6) if r[1].strip()}
    f61_233 = [r for r in read_xlsx_sheet(os.path.join(TTHC_DIR, "UBND_tỉnh_Khánh_Hòa_Tỷ_lệ_TTHC_có_giao_dịch_thanh_toán_trực_tuyến.xlsx"), min_row=3, ncols=8) if r[0].strip().isdigit() and r[1].strip()]
    f62_233 = [r for r in read_xlsx_sheet(os.path.join(TTHC_DIR, "UBND_tỉnh_Khánh_Hòa_Tỷ_lệ_TTHC_có_yêu_cầu_nghĩa_vụ_tài_chính_được.xlsx"), min_row=3, ncols=6) if r[0].strip().isdigit() and r[1].strip()]
    tt_hs_dir = os.path.join(BASE_766, "Thanh toán trực tuyến", "Tỷ lệ hồ sơ thanh toán trực tuyến")
    c63_all_rows = read_xlsx_sheet(os.path.join(tt_hs_dir, "Tổng số hồ sơ phát sinh nghĩa vụ tài chính.xlsx"), min_row=5, ncols=7)
    c63_onl_set = {r[1].strip() for r in read_xlsx_sheet(os.path.join(tt_hs_dir, "Hồ sơ thanh toán trực tuyến.xlsx"), min_row=5, ncols=7) if r[1].strip()}

    # Build lookup map from ALL dossier files for TTHC code -> predominant system & Ministry
    tthc_min_map: dict[str, str] = {}
    tthc_name_to_c2: dict[str, str] = {}
    for r in m45t_rows:
        c2 = r[1].strip()
        nm = r[2].strip()
        bo = norm_ministry(r[4].split("/")[-1] if "/" in r[4] else r[4])
        if c2 and bo:
            tthc_min_map[c2] = bo
        if nm and c2:
            tthc_name_to_c2[nm.lower()] = c2
    for r in f61_233:
        c2 = r[1].strip()
        nm = r[2].strip()
        bo = norm_ministry(r[7].split("/")[-1] if "/" in r[7] else r[7])
        if c2 and bo and c2 not in tthc_min_map:
            tthc_min_map[c2] = bo
        if nm and c2 and nm.lower() not in tthc_name_to_c2:
            tthc_name_to_c2[nm.lower()] = c2
    for c2, p in active_c2.items():
        bo = norm_ministry(str(p.get("agencyAccept") or ""))
        if c2 and bo and c2 not in tthc_min_map:
            tthc_min_map[c2] = bo
        nm = exp.strip_html(str(p.get("name") or "")).strip()
        if nm and c2 and nm.lower() not in tthc_name_to_c2:
            tthc_name_to_c2[nm.lower()] = c2
    for c2, mrec in meta_48.items():
        nm = (mrec.get("name") or "").strip()
        if nm and c2 and nm.lower() not in tthc_name_to_c2:
            tthc_name_to_c2[nm.lower()] = c2

    # Build TTHC empirical breakdown from td_all_rows (457,785): for each TTHC code or name, count 1 cửa vs Bộ
    tthc_code_sys: dict[str, Counter] = {}
    tthc_name_sys: dict[str, Counter] = {}
    tthc_code_cnt: Counter = Counter()
    td_sys_cache: dict[str, tuple[str, str, str, str, str]] = {}
    for r in td_all_rows:
        code = r[1].strip()
        t_raw = r[2].strip()
        info = classify_dossier(code)
        td_sys_cache[code] = info
        c2 = t_raw.split(" - ")[0].strip() if " - " in t_raw else ""
        nm = t_raw.split(" - ", 1)[1].strip() if " - " in t_raw else t_raw
        if c2:
            tthc_code_sys.setdefault(c2, Counter())[(info[0], info[1])] += 1
            tthc_code_cnt[c2] += 1
            if nm and nm.lower() not in tthc_name_to_c2:
                tthc_name_to_c2[nm.lower()] = c2
        if nm:
            tthc_name_sys.setdefault(nm.lower(), Counter())[(info[0], info[1])] += 1

    print(f"Loaded all Cổng datasets in {time.time()-t0:.1f}s. Processing criteria...", flush=True)

    summary_rows = []
    matrix_rows = []
    fail_unit_stats: dict[tuple[str, str], Counter] = {}
    tthc_summary: dict[tuple[str, str, str], Counter] = {}
    reason_stats: dict[tuple[str, str, str], int] = Counter()

    def record_dossier_metric(crit_label: str, rows_data: list, code_idx: int, tthc_idx: int, unit_idx: int, dt_idxs: tuple[int, ...], extra_idxs: tuple[int, ...], ok_set: set[str], out_fn: str, sheet_name: str, extra_headers: list[str], extra_widths: list[int], is_tdgq: bool = False):
        out_rows = []
        tot_all = len(rows_data)
        tot_ok = 0
        sys_stats: dict[tuple[str, str], list[int]] = {}  # [total, ok, fail]
        seen_codes = set()
        for idx, r in enumerate(rows_data, 1):
            code = r[code_idx].strip()
            t_raw = r[tthc_idx].strip()
            unit_c = r[unit_idx].strip() if unit_idx >= 0 and len(r) > unit_idx else ""
            # handle duplicate MaHoSo cleanly (if duplicate in Mẫu số, e.g. TDGQ 457,785 has 1 duplicate)
            is_dup = code in seen_codes
            seen_codes.add(code)

            info = td_sys_cache.get(code) or classify_dossier(code)
            nhom_ht, ten_ht, dv_c1_code, dv_c1_name, dv_tn = info
            if is_tdgq:
                ok = r[7].strip() in ("Đúng/trong hạn", "Trước hạn", "Đúng hạn") or (code in ok_set)
            else:
                ok = code in ok_set

            mark = "X" if ok else ""
            tt_str = "Đạt" if ok else "Chưa đạt"

            if not ok and nhom_ht == "1 cửa Tỉnh (iGate)":
                lydo, giaiphap = explain_1cua_fail(code, crit_label)
                reason_stats[(crit_label, lydo, giaiphap)] += 1
                uk = (dv_c1_code or "KHAC", dv_c1_name or unit_c or "Đơn vị Tỉnh")
                fail_unit_stats.setdefault(uk, Counter())[crit_label] += 1
            elif not ok:
                lydo = f"Hồ sơ thuộc hệ thống dùng chung của {ten_ht} chưa đạt trên Cổng"
                giaiphap = f"Tổng hợp báo cáo/kiến nghị {ten_ht} kiểm tra luồng đồng bộ hoặc nghiệp vụ trên hệ thống Bộ"
            else:
                lydo = ""
                giaiphap = ""

            tot_ok += int(ok)
            st = sys_stats.setdefault((nhom_ht, ten_ht), [0, 0, 0])
            st[0] += 1
            st[1] += int(ok)
            st[2] += int(not ok)

            c2 = t_raw.split(" - ")[0].strip() if " - " in t_raw else (ct_hs[code]["MaTTHC_2Doan"] if code in ct_hs else tthc_name_to_c2.get(t_raw.lower(), ""))
            tk = (c2 or "(Theo tên)", t_raw[:120], ten_ht)
            ts = tthc_summary.setdefault(tk, Counter())
            ts[f"{crit_label}_tot"] += 1
            if not ok:
                ts[f"{crit_label}_fail"] += 1

            extras = []
            for ei in dt_idxs:
                extras.append(fmt_dt(r[ei].strip()) if len(r) > ei else "")
            for ei in extra_idxs:
                extras.append(r[ei].strip() if len(r) > ei else "")

            out_rows.append([
                idx, code, t_raw, unit_c or dv_tn or dv_c1_name, *extras,
                mark, tt_str, nhom_ht, ten_ht,
                dv_c1_name if nhom_ht == "1 cửa Tỉnh (iGate)" else "",
                lydo, giaiphap,
            ])

        headers = [
            "STT", "Mã hồ sơ", "Thủ tục hành chính", "Đơn vị / Cán bộ (Cổng)",
            *extra_headers,
            "Đạt tử số (X)", "Kết quả", "Phân loại luồng", "Thuộc hệ thống (1 cửa Tỉnh / Bộ nào)",
            "Đơn vị Cấp 1 (1 cửa Tỉnh)", "Lý do chưa đạt (với 1 cửa Tỉnh)", "Giải pháp xử lý",
        ]
        widths = [7, 25, 48, 34, *extra_widths, 13, 12, 18, 30, 32, 48, 52]
        saved = safe_write_large_single(sheet_name, headers, widths, out_rows, os.path.join(CHITIET_DIR, out_fn))
        print(f"  Saved {out_fn}: total={tot_all:,}, ok={tot_ok:,}, fail={tot_all-tot_ok:,} -> {saved}", flush=True)

        p1 = [sum(v[i] for (nh, _), v in sys_stats.items() if nh == "1 cửa Tỉnh (iGate)") for i in range(3)]
        pb = [sum(v[i] for (nh, _), v in sys_stats.items() if nh == "Hệ thống Bộ") for i in range(3)]
        bo_desc = "; ".join(
            f"{th}: {v[1]:,}/{v[0]:,} ({v[2]:,} chưa đạt)"
            for (nh, th), v in sorted(sys_stats.items(), key=lambda x: -x[1][2])
            if nh == "Hệ thống Bộ" and (v[2] > 0 or v[0] >= 1000)
        )
        for (nh, th), v in sorted(sys_stats.items(), key=lambda x: (0 if x[0][0].startswith("1 ") else 1, -x[1][0])):
            matrix_rows.append([crit_label, nh, th, v[0], v[1], v[2], pct_str(v[1], v[0])])

        return tot_all, tot_ok, tot_all - tot_ok, p1, pb, bo_desc

    # Helper to classify TTHC / DVC level rows
    def classify_tthc_row(c2: str, nm: str, fallback_bo: str = "") -> tuple[str, str]:
        if c2 and c2 in tthc_code_sys:
            top = tthc_code_sys[c2].most_common(1)[0][0]
            # if present in 1 cửa Tỉnh and also Hệ thống Bộ, check if it has active 1 cửa TTHC
            if c2 in active_c2 or c2 in ct_tthc:
                return ("1 cửa Tỉnh (iGate)", "1 cửa Tỉnh (iGate Khánh Hòa)")
            return top
        if nm and nm.lower() in tthc_name_sys:
            top = tthc_name_sys[nm.lower()].most_common(1)[0][0]
            return top
        if c2 and (c2 in active_c2 or c2 in ct_tthc):
            return ("1 cửa Tỉnh (iGate)", "1 cửa Tỉnh (iGate Khánh Hòa)")
        bo = norm_ministry(fallback_bo) or tthc_min_map.get(c2, "")
        if bo and bo != "UBND tỉnh Khánh Hòa":
            return ("Hệ thống Bộ", bo)
        if bo == "UBND tỉnh Khánh Hòa" or (c2 and c2.startswith("1.117")):
            return ("1 cửa Tỉnh (iGate)", "1 cửa Tỉnh (TTHC địa phương)")
        return ("Hệ thống Bộ", "Hệ thống Bộ/Ngành khác")

    # === RUN ALL 13 CRITERIA ===
    # 01: TDGQ
    t01 = record_dossier_metric(
        "TDGQ", td_all_rows, 1, 2, 3, (4, 5, 6), (7,), td_ok_set,
        f"01_TienDoGiaiQuyet_{len(td_all_rows)}.xlsx", "TDGQ_457785",
        ["Ngày tiếp nhận", "Ngày hẹn trả", "Ngày kết thúc", "Tình trạng hạn (Cổng)"], [18, 18, 18, 18], is_tdgq=True,
    )
    summary_rows.append(["1.1 Tiến độ giải quyết", "Tỷ lệ hồ sơ giải quyết đúng hạn / trong hạn", t01[0], t01[1], t01[2], pct_str(t01[1], t01[0]), *t01[3], pct_str(t01[3][1], t01[3][0]), *t01[4], pct_str(t01[4][1], t01[4][0]), t01[5]])

    # 02: DVCTT 3.1 (48 TTHC)
    r31_out = []
    s31_sys: dict[tuple[str, str], list[int]] = {}
    for idx, r in enumerate(dv_31_rows, 1):
        c2, nm, muc, dv = r[1].strip(), r[2].strip(), r[3].strip(), r[4].strip()
        ok = muc not in ("Chưa cung cấp DVCTT", "", "—")
        nh, th = ("1 cửa Tỉnh (iGate)", "1 cửa Tỉnh (iGate Khánh Hòa)") if (c2 in active_c2 or c2 in ct_tthc or dv == "UBND tỉnh Khánh Hòa") else classify_tthc_row(c2, nm, dv)
        st = s31_sys.setdefault((nh, th), [0, 0, 0]); st[0] += 1; st[1] += int(ok); st[2] += int(not ok)
        if not ok and nh.startswith("1 "):
            in_gate = "Đang cấu hình MUCDO_3/4 dưới iGate (0 HS)" if (c2 in ct_tthc and ct_tthc[c2].get("MaMucDo") in ("MUCDO_3", "MUCDO_4")) else "TTHC mới 1.117xxx (đặc thù địa phương) chưa cấu hình/công bố dịch vụ công trực tuyến trên DVCQG"
            reason_stats[("3.1", in_gate, "Cấu hình dịch vụ công trực tuyến mức độ 3/4 và công khai biểu mẫu điện tử lên Cổng DVCQG cho 48 TTHC mới")] += 1
            gp = "Cấu hình mức DVCTT toàn trình/một phần trên iGate và đồng bộ cấu hình dịch vụ công trực tuyến lên DVCQG"
        else:
            in_gate = "" if ok else f"TTHC thuộc {th} chưa cung cấp DVCTT"
            gp = "" if ok else f"Kiến nghị {th} công bố DVCTT"
        r31_out.append([idx, c2, nm, muc, dv, "X" if ok else "", "Đạt" if ok else "Chưa đạt", nh, th, in_gate, gp])
    safe_write_multisheet([{
        "name": "3_1_TTHC_48",
        "headers": ["STT", "Mã TTHC", "Tên TTHC", "Mức DVCTT (Cổng)", "Đơn vị thực hiện", "Đạt tử số (X)", "Kết quả", "Phân loại luồng", "Thuộc hệ thống", "Lý do chưa đạt", "Giải pháp xử lý"],
        "widths": [6, 13, 56, 22, 26, 13, 12, 18, 28, 46, 50],
        "rows": r31_out,
    }], os.path.join(CHITIET_DIR, f"02_DVCTT_3_1_TTHC_{len(dv_31_rows)}.xlsx"))
    p1 = [sum(v[i] for (nh, _), v in s31_sys.items() if nh.startswith("1 ")) for i in range(3)]
    pb = [sum(v[i] for (nh, _), v in s31_sys.items() if not nh.startswith("1 ")) for i in range(3)]
    for (nh, th), v in s31_sys.items():
        matrix_rows.append(["3.1 TTHC", nh, th, v[0], v[1], v[2], pct_str(v[1], v[0])])
    summary_rows.append(["3.1 DVCTT (TTHC)", "Tỷ lệ TTHC cung cấp dịch vụ công trực tuyến", len(dv_31_rows), p1[1]+pb[1], len(dv_31_rows)-(p1[1]+pb[1]), pct_str(p1[1]+pb[1], len(dv_31_rows)), *p1, pct_str(p1[1], p1[0]), *pb, pct_str(pb[1], pb[0]), "48 TTHC mới (1.117xxx) đặc thù tỉnh Khánh Hòa gắn 'Chưa cung cấp DVCTT'"])

    # 03: DVCTT 3.2 (2,014 DVC)
    r32_out = []
    s32_sys: dict[tuple[str, str], list[int]] = {}
    tthc_names_tinh_lower = {r["TenTTHC"].strip().lower(): r for r in ct_tthc_list}
    for idx, r in enumerate(dv_32_rows, 1):
        ma_dvc, nm_dvc, ps, t_lq = r[1].strip(), r[2].strip(), r[3].strip(), r[4].strip()
        ok = ps == "Có phát sinh"
        c2_guess = tthc_name_to_c2.get(t_lq.lower()) or tthc_name_to_c2.get(nm_dvc.lower()) or ""
        matched_tinh = tthc_names_tinh_lower.get(t_lq.lower()) or tthc_names_tinh_lower.get(nm_dvc.lower())
        if matched_tinh:
            nh, th = ("1 cửa Tỉnh (iGate)", "1 cửa Tỉnh (iGate Khánh Hòa)")
        else:
            nh, th = classify_tthc_row(c2_guess, t_lq or nm_dvc)
        st = s32_sys.setdefault((nh, th), [0, 0, 0]); st[0] += 1; st[1] += int(ok); st[2] += int(not ok)
        if not ok and nh.startswith("1 "):
            lydo = "DVC trực tuyến của 1 cửa Tỉnh chưa phát sinh hồ sơ nộp trực tuyến trong kỳ"
            gp = "Tuyên truyền/hướng dẫn người dân nộp trực tuyến và đồng bộ đầy đủ KenhThucHien=2"
            reason_stats[("3.2", lydo, gp)] += 1
        elif not ok:
            lydo = f"DVC thuộc {th} không phát sinh hồ sơ trực tuyến trên Cổng"
            gp = "Theo dõi/phân tích nhu cầu phát sinh thực tế theo Bộ quản lý"
        else:
            lydo, gp = "", ""
        r32_out.append([idx, ma_dvc, nm_dvc, t_lq, c2_guess, ps, "X" if ok else "", "Đạt" if ok else "Chưa đạt", nh, th, lydo, gp])
    safe_write_multisheet([{
        "name": "3_2_DVC_2014",
        "headers": ["STT", "Mã DVC", "Tên dịch vụ công", "TTHC liên quan", "Mã TTHC khớp", "Trạng thái (Cổng)", "Đạt tử số (X)", "Kết quả", "Phân loại luồng", "Thuộc hệ thống", "Lý do chưa đạt", "Giải pháp xử lý"],
        "widths": [6, 14, 48, 46, 13, 18, 13, 12, 18, 28, 44, 48],
        "rows": r32_out,
    }], os.path.join(CHITIET_DIR, f"03_DVCTT_3_2_DVC_{len(dv_32_rows)}.xlsx"))
    p1 = [sum(v[i] for (nh, _), v in s32_sys.items() if nh.startswith("1 ")) for i in range(3)]
    pb = [sum(v[i] for (nh, _), v in s32_sys.items() if not nh.startswith("1 ")) for i in range(3)]
    for (nh, th), v in sorted(s32_sys.items(), key=lambda x: -x[1][0]):
        matrix_rows.append(["3.2 DVC", nh, th, v[0], v[1], v[2], pct_str(v[1], v[0])])
    bo32_desc = "; ".join(f"{th}: {v[1]:,}/{v[0]:,}" for (nh, th), v in sorted(s32_sys.items(), key=lambda x: -x[1][0]) if not nh.startswith("1 "))
    summary_rows.append(["3.2 DVCTT (DVC)", "Tỷ lệ DVCTT có phát sinh hồ sơ trực tuyến", len(dv_32_rows), p1[1]+pb[1], len(dv_32_rows)-(p1[1]+pb[1]), pct_str(p1[1]+pb[1], len(dv_32_rows)), *p1, pct_str(p1[1], p1[0]), *pb, pct_str(pb[1], pb[0]), bo32_desc])

    # 04: DVCTT 3.3 (HS nộp trực tuyến)
    t33 = record_dossier_metric(
        "3.3", dv_33_all_rows, 1, 2, 6, (), (3, 4, 5, 7), dv_33_onl_set,
        f"04_DVCTT_3_3_HS_NopTrucTuyen_{len(dv_33_all_rows)}.xlsx", "3_3_HS_NopTrucTuyen",
        ["Ngày tiếp nhận", "Ngày hẹn trả", "Ngày kết thúc", "Hình thức nộp (Cổng)"], [20, 20, 20, 18],
    )
    summary_rows.append(["3.3 DVCTT (Hồ sơ)", "Tỷ lệ hồ sơ TTHC nộp trực tuyến", t33[0], t33[1], t33[2], pct_str(t33[1], t33[0]), *t33[3], pct_str(t33[3][1], t33[3][0]), *t33[4], pct_str(t33[4][1], t33[4][0]), t33[5]])

    # 05: So hoa 4.1
    t41 = record_dossier_metric(
        "4.1", m41_rows, 1, 2, 6, (), (3, 4, 5), t41_set,
        f"05_SoHoa_4_1_KQDT_{len(m41_rows)}.xlsx", "4_1_KQDT_399555",
        ["Ngày tiếp nhận", "Ngày hẹn trả", "Ngày kết thúc"], [14, 14, 14],
    )
    summary_rows.append(["4.1 Kết quả điện tử", "Tỷ lệ hồ sơ TTHC cấp kết quả giải quyết điện tử", t41[0], t41[1], t41[2], pct_str(t41[1], t41[0]), *t41[3], pct_str(t41[3][1], t41[3][0]), *t41[4], pct_str(t41[4][1], t41[4][0]), t41[5]])

    # 06: So hoa 4.2
    t42 = record_dossier_metric(
        "4.2", m42_rows, 1, 2, 6, (), (3, 4, 5), t42_set,
        f"06_SoHoa_4_2_SoHoaHS_{len(m42_rows)}.xlsx", "4_2_SoHoaHS_399555",
        ["Ngày tiếp nhận", "Ngày hẹn trả", "Ngày kết thúc"], [14, 14, 14],
    )
    summary_rows.append(["4.2 Số hóa hồ sơ", "Tỷ lệ hồ sơ TTHC thực hiện số hóa hồ sơ, giấy tờ", t42[0], t42[1], t42[2], pct_str(t42[1], t42[0]), *t42[3], pct_str(t42[3][1], t42[3][0]), *t42[4], pct_str(t42[4][1], t42[4][0]), t42[5]])

    # 07: So hoa 4.3
    t43 = record_dossier_metric(
        "4.3", m43_rows, 1, 2, 6, (), (3, 4, 5), t43_set,
        f"07_SoHoa_4_3_TaiSuDung_{len(m43_rows)}.xlsx", "4_3_TaiSuDung_457785",
        ["Ngày tiếp nhận", "Ngày hẹn trả", "Ngày kết thúc"], [14, 14, 14],
    )
    summary_rows.append(["4.3 Tái sử dụng", "Tỷ lệ hồ sơ khai thác, sử dụng lại dữ liệu số hóa", t43[0], t43[1], t43[2], pct_str(t43[1], t43[0]), *t43[3], pct_str(t43[3][1], t43[3][0]), *t43[4], pct_str(t43[4][1], t43[4][0]), t43[5]])

    # 08: So hoa 4.4
    t44 = record_dossier_metric(
        "4.4", m44_rows, 1, 2, 5, (), (3, 4), t44_set,
        f"08_SoHoa_4_4_KhoDuLieu_{len(m44_rows)}.xlsx", "4_4_KhoDuLieu_457785",
        ["Ngày tiếp nhận", "Ngày kết thúc"], [14, 14],
    )
    summary_rows.append(["4.4 Kho dữ liệu", "Tỷ lệ HS được số hóa có kết nối, chia sẻ dữ liệu tái sử dụng", t44[0], t44[1], t44[2], pct_str(t44[1], t44[0]), *t44[3], pct_str(t44[3][1], t44[3][0]), *t44[4], pct_str(t44[4][1], t44[4][0]), t44[5]])

    # 09: So hoa 4.5 HS
    t45h = record_dossier_metric(
        "4.5_HS", m45h_rows, 1, 2, 6, (), (3, 4, 5), t45h_set,
        f"09_SoHoa_4_5_DanCu_HS_{len(m45h_rows)}.xlsx", "4_5_DanCu_HS_457785",
        ["Ngày tiếp nhận", "Ngày hẹn trả", "Ngày kết thúc"], [14, 14, 14],
    )
    summary_rows.append(["4.5 Dân cư (Hồ sơ)", "Tỷ lệ hồ sơ TTHC có sử dụng thông tin, dữ liệu dân cư", t45h[0], t45h[1], t45h[2], pct_str(t45h[1], t45h[0]), *t45h[3], pct_str(t45h[3][1], t45h[3][0]), *t45h[4], pct_str(t45h[4][1], t45h[4][0]), t45h[5]])

    # 10: So hoa 4.5 TTHC (1,311)
    r45t_out = []
    s45t_sys: dict[tuple[str, str], list[int]] = {}
    for idx, r in enumerate(m45t_rows, 1):
        c2, nm, nck, dv = r[1].strip(), r[2].strip(), fmt_dt(r[3].strip()), r[4].strip()
        ok = c2 in t45t_set
        nh, th = classify_tthc_row(c2, nm, dv)
        st = s45t_sys.setdefault((nh, th), [0, 0, 0]); st[0] += 1; st[1] += int(ok); st[2] += int(not ok)
        if not ok and nh.startswith("1 "):
            hs_cnt = ct_tthc.get(c2, {}).get("TongHoSo", "0")
            if int(hs_cnt or 0) > 0:
                lydo = f"TTHC 1 cửa Tỉnh đang mở có phát sinh {hs_cnt} HS nhưng chưa được Cổng tính kết nối CSDL dân cư"
                gp = "Kiểm tra cấu hình kết nối CSDL dân cư (MaCSDL=1) và đẩy lại hồ sơ phát sinh của TTHC này"
            else:
                lydo = "TTHC 1 cửa Tỉnh thuộc danh mục 1.311 nhưng không phát sinh hồ sơ trong kỳ nên chưa ghi nhận giao dịch <MaCSDL>1</MaCSDL>"
                gp = "Khi phát sinh hồ sơ đầu tiên hoặc thử nghiệm đồng bộ chuẩn <MaCSDL>1</MaCSDL> lên DVCQG"
            reason_stats[("4.5_TTHC", lydo, gp)] += 1
        elif not ok:
            lydo = f"TTHC thuộc {th} chưa có giao dịch sử dụng dữ liệu dân cư trên Cổng"
            gp = f"Kiến nghị {th} triển khai kết nối CSDL quốc gia về dân cư cho TTHC này"
        else:
            lydo, gp = "", ""
        r45t_out.append([idx, c2, nm, nck, dv, "X" if ok else "", "Đạt" if ok else "Chưa đạt", nh, th, lydo, gp])
    safe_write_multisheet([{
        "name": "4_5_DanCu_TTHC_1311",
        "headers": ["STT", "Mã TTHC", "Tên TTHC", "Ngày công khai", "Cán bộ / Đơn vị ban hành", "Đạt tử số (X)", "Kết quả", "Phân loại luồng", "Thuộc hệ thống", "Lý do chưa đạt", "Giải pháp xử lý"],
        "widths": [6, 13, 54, 18, 30, 13, 12, 18, 28, 48, 50],
        "rows": r45t_out,
    }], os.path.join(CHITIET_DIR, f"10_SoHoa_4_5_DanCu_TTHC_{len(m45t_rows)}.xlsx"))
    p1 = [sum(v[i] for (nh, _), v in s45t_sys.items() if nh.startswith("1 ")) for i in range(3)]
    pb = [sum(v[i] for (nh, _), v in s45t_sys.items() if not nh.startswith("1 ")) for i in range(3)]
    for (nh, th), v in sorted(s45t_sys.items(), key=lambda x: -x[1][0]):
        matrix_rows.append(["4.5 TTHC", nh, th, v[0], v[1], v[2], pct_str(v[1], v[0])])
    bo45_desc = "; ".join(f"{th}: {v[1]:,}/{v[0]:,}" for (nh, th), v in sorted(s45t_sys.items(), key=lambda x: -x[1][0]) if not nh.startswith("1 ") and v[2] > 0)
    summary_rows.append(["4.5 Dân cư (TTHC)", "Tỷ lệ TTHC triển khai kết nối, chia sẻ CSDL dân cư", len(m45t_rows), p1[1]+pb[1], len(m45t_rows)-(p1[1]+pb[1]), pct_str(p1[1]+pb[1], len(m45t_rows)), *p1, pct_str(p1[1], p1[0]), *pb, pct_str(pb[1], pb[0]), bo45_desc])

    # 11 & 12: TTTT 6.1 & 6.2 (233 TTHC from TTHC folder)
    for crit_id, crit_title, ok_tthc_set, fname in [
        ("6.1 TTTT (TTHC)", "Tỷ lệ TTHC có giao dịch thanh toán trực tuyến (File chi tiết 233)", c61_set, f"11_TTTT_6_1_TTHC_{len(f61_233)}.xlsx"),
        ("6.2 NVTC (TTHC)", "Tỷ lệ TTHC có yêu cầu nghĩa vụ tài chính được ĐB (File chi tiết 233)", set(c62_map.keys()), f"12_TTTT_6_2_TTHC_NVTC_{len(f62_233)}.xlsx"),
    ]:
        rows_src = f61_233 if "6.1" in crit_id else f62_233
        r_out = []
        s_sys: dict[tuple[str, str], list[int]] = {}
        for idx, r in enumerate(rows_src, 1):
            c2 = r[1].strip()
            nm = r[2].strip()
            ok = c2 in ok_tthc_set
            dv_bh = (r[7] if "6.1" in crit_id and len(r) > 7 else (r[4] if len(r) > 4 else "")).strip()
            nck = fmt_dt((r[6] if "6.1" in crit_id and len(r) > 6 else (r[3] if len(r) > 3 else "")).strip())
            phi62 = int(float(r[5])) if ("6.2" in crit_id and len(r) > 5 and r[5].strip()) else 0
            # Note: 3 closed iGate TTHCs (2.000815, 2.000635, 1.001612) moved to Bộ Tư pháp / Bộ Tài chính DVCQG platform -> classify strictly by Ministry if not in 132 active iGate!
            bo = norm_ministry(dv_bh.split("/")[-1] if "/" in dv_bh else dv_bh) or tthc_min_map.get(c2, "")
            nh, th = ("1 cửa Tỉnh (iGate)", "1 cửa Tỉnh (iGate Khánh Hòa)") if c2 in active_c2 else ("Hệ thống Bộ", bo or "Hệ thống Bộ/Ngành khác")
            st = s_sys.setdefault((nh, th), [0, 0, 0]); st[0] += 1; st[1] += int(ok); st[2] += int(not ok)
            if not ok:
                if "6.1" in crit_id and c2 in c62_map:
                    lydo = f"Thuộc {th}: có phí NVTC ({c62_map[c2][5]} HS ở 6.2) nhưng chưa có giao dịch TTTT"
                else:
                    lydo = f"TTHC dùng chung của {th} chưa phát sinh phí / giao dịch TTTT trong kỳ (0/{len(rows_src)} mã trùng 132 TTHC đang mở 1 cửa Tỉnh)"
                gp = f"Theo dõi giao dịch phát sinh trên hệ thống {th} (1 cửa Tỉnh có 22 TTHC Đất đai ĐB NVTC 175 nhưng nằm ngoài danh mục 233)"
            else:
                lydo, gp = "", ""
            r_out.append([idx, c2, nm, nck, dv_bh, phi62 if "6.2" in crit_id else "", "X" if ok else "", "Đạt" if ok else "Chưa đạt", nh, th, lydo, gp])
        safe_write_multisheet([{
            "name": "6_1" if "6.1" in crit_id else "6_2",
            "headers": ["STT", "Mã TTHC", "Tên TTHC", "Ngày công khai", "Cán bộ / Đơn vị ban hành", "Số HS có phí (6.2)" if "6.2" in crit_id else "Ghi chú", "Đạt tử số (X)", "Kết quả", "Phân loại luồng", "Thuộc hệ thống", "Lý do chưa đạt", "Giải pháp xử lý"],
            "widths": [6, 13, 54, 18, 30, 16, 13, 12, 18, 28, 48, 50],
            "rows": r_out,
        }], os.path.join(CHITIET_DIR, fname))
        p1 = [sum(v[i] for (nh, _), v in s_sys.items() if nh.startswith("1 ")) for i in range(3)]
        pb = [sum(v[i] for (nh, _), v in s_sys.items() if not nh.startswith("1 ")) for i in range(3)]
        for (nh, th), v in sorted(s_sys.items(), key=lambda x: -x[1][0]):
            matrix_rows.append([crit_id, nh, th, v[0], v[1], v[2], pct_str(v[1], v[0])])
        bo_desc = "; ".join(f"{th}: {v[1]:,}/{v[0]:,}" for (nh, th), v in sorted(s_sys.items(), key=lambda x: -x[1][0]))
        summary_rows.append([crit_id, crit_title, len(rows_src), p1[1]+pb[1], len(rows_src)-(p1[1]+pb[1]), pct_str(p1[1]+pb[1], len(rows_src)), *p1, pct_str(p1[1], p1[0]), *pb, pct_str(pb[1], pb[0]), bo_desc])

    # 13: TTTT 6.3 (237,179 HS)
    t63 = record_dossier_metric(
        "6.3", c63_all_rows, 1, 2, 6, (4,), (3, 5), c63_onl_set,
        f"13_TTTT_6_3_HS_TTTT_{len(c63_all_rows)}.xlsx", "6_3_HS_TTTT_237179",
        ["Ngày tiếp nhận", "Hình thức TT (Cổng)", "Hình thức nộp"], [18, 16, 16],
    )
    summary_rows.append(["6.3 TTTT (Hồ sơ)", "Tỷ lệ hồ sơ thanh toán trực tuyến", t63[0], t63[1], t63[2], pct_str(t63[1], t63[0]), *t63[3], pct_str(t63[3][1], t63[3][0]), *t63[4], pct_str(t63[4][1], t63[4][0]), t63[5]])

    # Build Report Workbook sheets
    sh_reason_rows = []
    for idx, ((crit, lydo, gp), cnt) in enumerate(sorted(reason_stats.items(), key=lambda x: (x[0][0], -x[1])), 1):
        sh_reason_rows.append([idx, crit, cnt, lydo, gp])

    all_crit_cols = ["TDGQ", "3.3", "4.1", "4.2", "4.3", "4.4", "4.5_HS", "6.3"]
    sh_unit_rows = []
    for idx, (uk, cntr) in enumerate(sorted(fail_unit_stats.items(), key=lambda x: -sum(x[1].values())), 1):
        tot_u = sum(cntr.values())
        sh_unit_rows.append([idx, uk[0], uk[1], tot_u, *(cntr.get(c, 0) for c in all_crit_cols)])

    sh_tthc_rows = []
    for idx, ((c2, nm, ten_ht), cntr) in enumerate(sorted(tthc_summary.items(), key=lambda x: -sum(v for k, v in x[1].items() if k.endswith("_fail"))), 1):
        tot_f = sum(v for k, v in cntr.items() if k.endswith("_fail"))
        if tot_f == 0:
            continue
        sh_tthc_rows.append([idx, c2, nm, ten_ht, tot_f, *(cntr.get(f"{c}_fail", 0) for c in all_crit_cols)])

    main_fp = os.path.join(HOP_DIR, "BaoCao_TongHop_766_QuanTriCong_1CuaTinh_Va_HeThongBo.xlsx")
    saved_main = safe_write_multisheet([
        {
            "name": "TongHop_13_TieuChi_766",
            "headers": [
                "Mã tiêu chí", "Tên tiêu chí 766 (Quantricong)",
                "Tổng Mẫu số", "Tử số Đạt (X)", "Chưa đạt", "Tỷ lệ đạt (%)",
                "1 cửa Tỉnh: Mẫu số", "1 cửa Tỉnh: Đạt (X)", "1 cửa Tỉnh: Chưa đạt", "Tỷ lệ 1 cửa (%)",
                "Hệ thống Bộ: Mẫu số", "Hệ thống Bộ: Đạt (X)", "Hệ thống Bộ: Chưa đạt", "Tỷ lệ Bộ (%)",
                "Bóc tách chi tiết Hệ thống Bộ",
            ],
            "widths": [18, 42, 13, 14, 12, 12, 16, 16, 16, 12, 16, 16, 16, 12, 64],
            "rows": summary_rows,
        },
        {
            "name": "1CuaTinh_ChuaDat_LyDo_GiaiPhap",
            "headers": ["STT", "Tiêu chí", "Số lượng 1 cửa Chưa đạt", "Lý do chưa đạt (đối chiếu từ 175 / iGate / Cổng)", "Giải pháp xử lý cụ thể"],
            "widths": [6, 14, 20, 62, 66],
            "rows": sh_reason_rows,
        },
        {
            "name": "BocTach_Theo_HeThongBo",
            "headers": ["Tiêu chí", "Phân loại luồng", "Tên hệ thống (1 cửa / Bộ nào)", "Mẫu số", "Đạt (X)", "Chưa đạt", "Tỷ lệ đạt (%)"],
            "widths": [18, 20, 32, 14, 14, 14, 13],
            "rows": matrix_rows,
        },
        {
            "name": "1CuaTinh_ChuaDat_TheoDonVi",
            "headers": ["STT", "Mã ĐV Cấp 1", "Đơn vị Cấp 1 (Sở/Ban/Ngành/Xã)", "Tổng lượt chưa đạt", *all_crit_cols],
            "widths": [6, 14, 42, 16, *(10 for _ in all_crit_cols)],
            "rows": sh_unit_rows,
        },
        {
            "name": "ChuaDat_TheoTTHC_1Cua_Va_Bo",
            "headers": ["STT", "Mã TTHC", "Tên TTHC", "Hệ thống (1 cửa / Bộ nào)", "Tổng lượt HS chưa đạt", *all_crit_cols],
            "widths": [6, 13, 52, 28, 16, *(10 for _ in all_crit_cols)],
            "rows": sh_tthc_rows,
        },
    ], main_fp)
    print(f"\nDONE ALL! Main report: {saved_main} ({os.path.getsize(saved_main):,} B) in {time.time()-t0:.1f}s", flush=True)


if __name__ == "__main__":
    main()
