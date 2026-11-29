import csv
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import datetime, timedelta
from xml.sax.saxutils import escape

SCRATCH = r"C:\Users\K\.gemini\antigravity\brain\fedb68f0-1620-4c50-abbe-e029b927ca6e\scratch"
OUT_DIR = r"c:\Users\K\Documents\1\out_766"
TARGET_DIR = r"C:\Users\K\Documents\1\766_DVCQG\766\Tiến độ giải quyết"
CHITIET_DIR = os.path.join(TARGET_DIR, "ChiTiet")

sys.path.append(SCRATCH)
import extract_766_province as exp  # noqa: E402

EXCEL_EPOCH = datetime(1899, 12, 30)
XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def clean_str(val) -> str:
    if val is None:
        return ""
    return CTRL_RE.sub("", str(val))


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


def read_cong_xlsx(fp: str) -> list[list[str]]:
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
        with z.open("xl/worksheets/sheet1.xml") as f:
            for _, el in ET.iterparse(f, events=("end",)):
                if el.tag == row_t:
                    rn = int(el.attrib.get("r", "0"))
                    if rn >= 8:
                        vals = [""] * 8
                        for c in el:
                            ci = col_i(c.attrib.get("r", ""))
                            if 0 <= ci < 8:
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
                        if vals[1].strip():
                            vals[1] = vals[1].strip()
                            vals[4] = fmt_dt(vals[4])
                            vals[5] = fmt_dt(vals[5])
                            vals[6] = fmt_dt(vals[6])
                            rows.append(vals)
                    el.clear()
    return rows


def write_large_single_sheet_xlsx(sheet_name: str, headers: list[str], widths: list[int], rows: list[list], out_path: str) -> None:
    """Fast streaming OOXML writer suitable for up to 500k rows with shared low-cardinality strings."""
    tmp = f"{out_path}.tmp"
    sst_items: list[str] = []
    sst_map: dict[str, int] = {}
    sst_refs = 0

    def add_sst(s: str) -> int:
        nonlocal sst_refs
        s = clean_str(s)
        sst_refs += 1
        idx = sst_map.get(s)
        if idx is None:
            idx = len(sst_items)
            sst_items.append(s)
            sst_map[s] = idx
        return idx

    last_col = exp.col_letter(len(headers))
    total_rows = max(1, len(rows) + 1)
    cols_xml = "".join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>' for i, w in enumerate(widths, 1))
    col_letters = [exp.col_letter(ci) for ci in range(1, len(headers) + 1)]
    # Use SST for repeating columns (TTHC=col2, DonVi=col3, TinhTrangHan=col7, ThuocTinh=col8) and inlineStr for unique codes/dates
    sst_cols = {2, 3, 7, 8}

    ws_tmp = f"{out_path}.ws.tmp"
    with open(ws_tmp, "w", encoding="utf-8") as wf:
        wf.write(
            f"{XML_DECL}"
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'<dimension ref="A1:{last_col}{total_rows}"/>'
            '<sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>'
            '<sheetFormatPr defaultRowHeight="16"/>'
            f"<cols>{cols_xml}</cols><sheetData>"
        )
        h_cells = "".join(
            f'<c r="{col_letters[ci]}1" t="s" s="1"><v>{add_sst(h)}</v></c>'
            for ci, h in enumerate(headers)
        )
        wf.write(f'<row r="1">{h_cells}</row>')

        buf = []
        for idx, row in enumerate(rows, start=2):
            parts = [f'<row r="{idx}">']
            for ci, val in enumerate(row):
                ref = f"{col_letters[ci]}{idx}"
                if isinstance(val, (int, float)) and not isinstance(val, bool):
                    parts.append(f'<c r="{ref}" s="3"><v>{val}</v></c>')
                else:
                    sv = clean_str(val)
                    if not sv:
                        parts.append(f'<c r="{ref}" s="2"/>')
                    elif ci in sst_cols:
                        parts.append(f'<c r="{ref}" t="s" s="2"><v>{add_sst(sv)}</v></c>')
                    else:
                        parts.append(f'<c r="{ref}" t="inlineStr" s="2"><is><t>{escape(sv)}</t></is></c>')
            parts.append("</row>")
            buf.append("".join(parts))
            if len(buf) >= 5000:
                wf.write("".join(buf))
                buf.clear()
        if buf:
            wf.write("".join(buf))
        wf.write(f'</sheetData><autoFilter ref="A1:{last_col}{total_rows}"/></worksheet>')

    content_types = (
        f"{XML_DECL}"
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
        "</Types>"
    )
    root_rels = (
        f"{XML_DECL}"
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    workbook_xml = (
        f"{XML_DECL}"
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets><sheet name="{escape(sheet_name)}" sheetId="1" r:id="rId1"/></sheets>'
        "</workbook>"
    )
    workbook_rels = (
        f"{XML_DECL}"
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
        "</Relationships>"
    )
    styles_xml = (
        f"{XML_DECL}"
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2"><font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/></font>'
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font></fonts>'
        '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFCE7A58"/></patternFill></fill></fills>'
        '<borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border>'
        '<border><left style="thin"><color rgb="FF999999"/></left><right style="thin"><color rgb="FF999999"/></right><top style="thin"><color rgb="FF999999"/></top><bottom style="thin"><color rgb="FF999999"/></bottom><diagonal/></border>'
        '<border><left style="thin"><color rgb="FFCCCCCC"/></left><right style="thin"><color rgb="FFCCCCCC"/></right><top style="thin"><color rgb="FFCCCCCC"/></top><bottom style="thin"><color rgb="FFCCCCCC"/></bottom><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="4">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="2" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment wrapText="1" vertical="center"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="2" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>'
        '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
    )
    sst_xml = (
        f"{XML_DECL}"
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{sst_refs}" uniqueCount="{len(sst_items)}">'
        + "".join(f"<si><t>{escape(x)}</t></si>" for x in sst_items)
        + "</sst>"
    )

    with zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels.encode("utf-8"))
        zf.writestr("xl/workbook.xml", workbook_xml.encode("utf-8"))
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels.encode("utf-8"))
        zf.writestr("xl/styles.xml", styles_xml.encode("utf-8"))
        zf.writestr("xl/sharedStrings.xml", sst_xml.encode("utf-8"))
        zf.write(ws_tmp, "xl/worksheets/sheet1.xml")
    os.remove(ws_tmp)
    os.replace(tmp, out_path)


def classify_missing_reason(r: dict, lv_row: dict | None, tinfo: dict) -> tuple[str, str, str]:
    """Return (nhom_lon, nhom_chi_tiet, giai_thich)."""
    tt_db = r["TrangThaiDongBoDVCQG"]
    da_db = r["DaDongBo"]
    st_1c = r["TrangThai"]
    tthc = r["MaTTHC_2Doan"]

    if da_db == "0":
        if "Dừng gửi do bước tiên quyết" in tt_db:
            return (
                "2. TTHC đã Đóng / ngừng áp dụng (Chưa đồng bộ 175)",
                "2c. TTHC đã Đóng (status=0) – Dừng gửi bước tiên quyết (HTTT H32 -2)",
                "TTHC đã đóng trên danh mục công bố của Tỉnh/Quốc gia; iGate dừng đồng bộ do bước khởi tạo báo mã HTTT H32 -2.",
            )
        if "WebHook" in tt_db:
            return (
                "2. TTHC đã Đóng / ngừng áp dụng (Chưa đồng bộ 175)",
                "2d. TTHC đã Đóng (status=0) – Đã phát sinh 175 nhưng lỗi/từ chối WebHook",
                "TTHC đã đóng trên danh mục; giao dịch 175 phát sinh trước đó bị WebHook Cổng từ chối hoặc không phản hồi.",
            )
        return (
            "2. TTHC đã Đóng / ngừng áp dụng (Chưa đồng bộ 175)",
            "2a. TTHC đã Đóng (status=0) – Chưa phát sinh 175 / Ngừng áp dụng",
            "TTHC đã đóng trên iGate/Cổng DVCQG (diện loại trừ, không đẩy đồng bộ 175).",
        )

    # DaDongBo == "1"
    if "29/11" in tt_db:
        if st_1c in ("Dừng xử lý", "Đã hủy", "Từ chối từ chuyên ngành"):
            return (
                "3. Hồ sơ Dừng xử lý / Đã hủy (Cổng loại khỏi chỉ số Tiến độ)",
                f"3a. Hồ sơ trạng thái '{st_1c}' (đã đồng bộ ngày 29/11)",
                "Đã đồng bộ lên DVCQG ngày 29/11 đúng trạng thái Một Cửa, nhưng theo quy chuẩn 766 Cổng DVCQG không tính hồ sơ Dừng xử lý/Đã hủy vào danh sách Tiến độ.",
            )
        src = (lv_row or {}).get("NguonDotXuLy", "Chiến dịch đồng bộ ngày 29/11")
        return (
            "1. Vừa đồng bộ / cập nhật bổ sung ngày 29/11 (chưa kịp vào bản xuất Cổng 13h31)",
            "1a. Đã đẩy/xác nhận EC=0 trong ngày 29/11 – chờ kỳ tổng hợp báo cáo DVCQG tiếp theo",
            f"Đã xử lý đồng bộ đúng trạng thái Một Cửa trong ngày 29/11 ({src}), chưa kịp đồng bộ sang kho báo cáo chi tiết Tiến độ tại thời điểm xuất file.",
        )

    if st_1c in ("Dừng xử lý", "Đã hủy", "Từ chối từ chuyên ngành"):
        return (
            "3. Hồ sơ Dừng xử lý / Đã hủy (Cổng loại khỏi chỉ số Tiến độ)",
            f"3a. Hồ sơ trạng thái '{st_1c}'",
            "Hồ sơ đã đồng bộ iGate nhưng đang ở trạng thái Dừng xử lý / Đã hủy nên bị loại khỏi chỉ số Tỷ lệ hồ sơ đúng hạn/quá hạn của Cổng DVCQG.",
        )

    if st_1c == "Yêu cầu thanh toán":
        return (
            "4. Hồ sơ đang Yêu cầu thanh toán (chờ hoàn tất NVTC/thu phí)",
            "4a. Hồ sơ Một Cửa đang 'Yêu cầu thanh toán' (chưa có dữ liệu phí NVTC)",
            "Chưa đẩy bước xử lý tiếp theo để tránh bỏ qua bước thu phí/nghĩa vụ tài chính; cần xác nhận thu phí trước khi đồng bộ tiếp.",
        )

    # Remaining DaDongBo=1 in open/closed statuses (1,900 TTHC closed status=0)
    ti = tinfo.get(tthc)
    t_st = ti[1] if ti else 0
    if t_st == 0:
        return (
            "2. TTHC đã Đóng / ngừng áp dụng (dù iGate ghi DaDongBo=1)",
            f"2b. TTHC đã Đóng (status=0, chủ yếu 1.012789) dù iGate ghi DaDongBo=1",
            f"Mã TTHC {tthc} đã đóng trong danh mục (status=0); dù iGate gắn DaDongBo=1 nhưng Cổng DVCQG không đưa vào báo cáo Tiến độ kỳ hiện tại.",
        )

    return (
        "5. Trường hợp cần rà soát khác",
        f"5a. {tt_db} ({st_1c})",
        "Cần tra cứu thêm trên hệ thống iGate và Cổng DVCQG.",
    )


def main():
    print("1. Reading ChiTiet\\Tổng số hồ sơ.xlsx...", flush=True)
    cong_rows = read_cong_xlsx(os.path.join(CHITIET_DIR, "Tổng số hồ sơ.xlsx"))
    assert len(cong_rows) == 457785, f"Expected 457785, got {len(cong_rows)}"

    cong_map = {}
    for r in cong_rows:
        if r[1] not in cong_map:
            cong_map[r[1]] = r
    print(f"   Loaded {len(cong_rows):,} rows ({len(cong_map):,} unique codes).", flush=True)

    print("2. Reading Province chi_tiet_ho_so.csv & audit metadata...", flush=True)
    tinh_rows = list(csv.DictReader(open(os.path.join(OUT_DIR, "chi_tiet_ho_so.csv"), encoding="utf-8-sig", newline="")))
    lv_map = {r["MaHoSo"].strip(): r for r in csv.DictReader(open(os.path.join(OUT_DIR, "DanhSach_LuuVet_XuLy_29-11-2026.csv"), encoding="utf-8-sig", newline=""))}
    tinfo = json.load(open(os.path.join(SCRATCH, "tthc_status_e1_nhom6.json"), encoding="utf-8"))
    assert len(tinh_rows) == 172690

    tinh_code_set = {r["MaHoSo"].strip() for r in tinh_rows}

    in_dvcqg = []
    not_in_dvcqg = []
    han_tinh_in = Counter()
    nhom_lon_cnt = Counter()
    nhom_ct_cnt = Counter()

    dv_stats = {}  # (ma_dv, ten_dv) -> dict of counters
    tthc_stats = {}  # ma_tthc -> dict of counters
    missing_detail_rows = []

    def get_dv(r):
        k = (r["MaDonVi"].strip(), r["TenDonVi"].strip())
        if k not in dv_stats:
            dv_stats[k] = Counter()
        return dv_stats[k]

    def get_tthc(r):
        k = r["MaTTHC_2Doan"].strip()
        if k not in tthc_stats:
            tthc_stats[k] = Counter()
        return tthc_stats[k]

    for r in tinh_rows:
        c = r["MaHoSo"].strip()
        ds = get_dv(r)
        ts = get_tthc(r)
        ds["total"] += 1
        ts["total"] += 1
        if c in cong_map:
            in_dvcqg.append(r)
            han = cong_map[c][7]
            han_tinh_in[han] += 1
            ds["in_cong"] += 1
            ts["in_cong"] += 1
            if han == "Quá hạn":
                ds["qua_han"] += 1
                ts["qua_han"] += 1
            else:
                ds["dung_han"] += 1
                ts["dung_han"] += 1
        else:
            not_in_dvcqg.append(r)
            ds["missing"] += 1
            ts["missing"] += 1
            nl, nct, desc = classify_missing_reason(r, lv_map.get(c), tinfo)
            nhom_lon_cnt[nl] += 1
            nhom_ct_cnt[(nl, nct, desc)] += 1
            if nl.startswith("1."):
                ds["m1_2911"] += 1
                ts["m1_2911"] += 1
            elif nl.startswith("2."):
                ds["m2_dong"] += 1
                ts["m2_dong"] += 1
            elif nl.startswith("3."):
                ds["m3_dunghuy"] += 1
                ts["m3_dunghuy"] += 1
            else:
                ds["m4_yctt_khac"] += 1
                ts["m4_yctt_khac"] += 1
            missing_detail_rows.append([
                len(missing_detail_rows) + 1,
                c,
                r["MaTTHC_2Doan"],
                r["MaDonVi"],
                r["TenDonVi"],
                r["NgayTiepNhan"],
                r["TrangThai"],
                r["HinhThucNop"],
                r["DaDongBo"],
                nl,
                nct,
                desc,
            ])

    print(f"   Province: total={len(tinh_rows):,}, in_DVCQG={len(in_dvcqg):,} (DungHan={han_tinh_in['Đúng/trong hạn']:,}, QuaHan={han_tinh_in['Quá hạn']:,}), missing={len(not_in_dvcqg):,}", flush=True)
    for k, v in sorted(nhom_lon_cnt.items()):
        print(f"     {v:6,} | {k}")
    for k, v in sorted(nhom_ct_cnt.items(), key=lambda x: -x[1]):
        print(f"       {v:6,} | {k[1]}")

    # 3. Build BaoCao_TienDoGiaiQuyet_DanhChoTinh.xlsx in TARGET_DIR
    print("3. Writing BaoCao_TienDoGiaiQuyet_DanhChoTinh.xlsx...", flush=True)
    bao_cao_path = os.path.join(TARGET_DIR, "BaoCao_TienDoGiaiQuyet_DanhChoTinh.xlsx")
    dung_cong_cnt = sum(1 for r in cong_rows if r[7] == "Đúng/trong hạn")
    qua_cong_cnt = sum(1 for r in cong_rows if r[7] == "Quá hạn")

    sh1_rows = [
        ["I. SỐ LIỆU TRÊN CỔNG DVCQG (766/Tiến độ giải quyết)", "", "", ""],
        ["Tổng hồ sơ trên danh sách DVCQG (Tổng cổng)", len(cong_rows), "100.00%", f"{len(cong_map):,} mã duy nhất + 1 dòng trùng (H32.252-260609-180002)"],
        ["  + Đúng/trong hạn trên Cổng DVCQG", dung_cong_cnt, f"{dung_cong_cnt*100/len(cong_rows):.2f}%", "Tỷ lệ xử lý trước hạn, đúng hạn theo Tổng hợp.xlsx là 98.20%"],
        ["  + Quá hạn trên Cổng DVCQG", qua_cong_cnt, f"{qua_cong_cnt*100/len(cong_rows):.2f}%", "Khớp 100% với ChiTiet\\Quá hạn.xlsx (8.249 hồ sơ)"],
        ["  + Hồ sơ chỉ có trên Cổng (ngoài tệp chi tiết Tỉnh)", len(cong_map) - len(in_dvcqg), "", "Chủ yếu là TTHC Chứng thực và hồ sơ ngoài phạm vi trích xuất chi tiết Tỉnh"],
        ["II. SỐ LIỆU HỒ SƠ DƯỚI TỈNH (01/06 – 28/11/2026)", "", "", ""],
        ["Tổng số hồ sơ dưới Tỉnh (chi_tiet_ho_so.csv)", len(tinh_rows), "100.00%", "Gồm 164.990 HS đánh dấu đã đồng bộ (DaDongBo=1) và 7.700 HS TTHC đã đóng (DaDongBo=0)"],
        ["Hồ sơ Tỉnh ĐÃ CÓ trên danh sách DVCQG", len(in_dvcqg), f"{len(in_dvcqg)*100/len(tinh_rows):.2f}%", f"Đúng/trong hạn: {han_tinh_in['Đúng/trong hạn']:,} ({han_tinh_in['Đúng/trong hạn']*100/len(in_dvcqg):.2f}%) | Quá hạn: {han_tinh_in['Quá hạn']:,} ({han_tinh_in['Quá hạn']*100/len(in_dvcqg):.2f}%)"],
        ["Hồ sơ Tỉnh CHƯA CÓ trên danh sách DVCQG", len(not_in_dvcqg), f"{len(not_in_dvcqg)*100/len(tinh_rows):.2f}%", f"Gồm {sum(1 for r in not_in_dvcqg if r['DaDongBo']=='1'):,} HS đã đồng bộ/xử lý + {sum(1 for r in not_in_dvcqg if r['DaDongBo']=='0'):,} HS TTHC đã Đóng (diện loại trừ)"],
    ]

    sh2_rows = []
    for idx, ((nl, nct, desc), cnt) in enumerate(sorted(nhom_ct_cnt.items(), key=lambda x: (x[0][0], -x[1])), 1):
        sh2_rows.append([idx, nl, nct, cnt, f"{cnt*100/len(not_in_dvcqg):.2f}%", f"{cnt*100/len(tinh_rows):.2f}%", desc])

    sh3_rows = []
    for idx, ((ma_dv, ten_dv), st) in enumerate(sorted(dv_stats.items(), key=lambda x: (-x[1]["missing"], -x[1]["total"])), 1):
        sh3_rows.append([
            idx, ma_dv, ten_dv, st["total"], st["in_cong"], st["dung_han"], st["qua_han"],
            st["missing"], f"{st['missing']*100/st['total']:.2f}%",
            st["m1_2911"], st["m2_dong"], st["m3_dunghuy"], st["m4_yctt_khac"],
        ])

    sh4_rows = []
    for idx, (ma_t, st) in enumerate(sorted(tthc_stats.items(), key=lambda x: (-x[1]["missing"], -x[1]["total"])), 1):
        sh4_rows.append([
            idx, ma_t, st["total"], st["in_cong"], st["dung_han"], st["qua_han"],
            st["missing"], f"{st['missing']*100/st['total']:.2f}%",
            st["m1_2911"], st["m2_dong"], st["m3_dunghuy"], st["m4_yctt_khac"],
        ])

    exp.write_multisheet_xlsx([
        {"name": "TongHop_BaoCao_Tinh", "headers": ["Chỉ tiêu báo cáo", "Số lượng hồ sơ", "Tỷ lệ", "Ghi chú chi tiết"], "widths": [56, 18, 16, 78], "rows": sh1_rows},
        {"name": "PhanTich_LyDo_ChuaCoDVCQG", "headers": ["STT", "Nhóm lý do chính", "Lý do chi tiết", "Số lượng", "Tỷ lệ / 22.112", "Tỷ lệ / Tổng Tỉnh", "Giải thích & hướng xử lý"], "widths": [7, 44, 52, 13, 15, 16, 72], "rows": sh2_rows},
        {"name": "ThongKe_TheoDonVi", "headers": ["STT", "Mã đơn vị", "Tên đơn vị", "Tổng HS Tỉnh", "Đã có DVCQG", "Đúng/trong hạn", "Quá hạn", "Chưa có DVCQG", "Tỷ lệ chưa có", "Vừa ĐB 29/11", "TTHC Đóng", "Dừng/Hủy", "YCTT/Khác"], "widths": [7, 16, 44, 14, 14, 14, 12, 14, 14, 14, 12, 12, 12], "rows": sh3_rows},
        {"name": "ThongKe_TheoTTHC", "headers": ["STT", "Mã TTHC", "Tổng HS Tỉnh", "Đã có DVCQG", "Đúng/trong hạn", "Quá hạn", "Chưa có DVCQG", "Tỷ lệ chưa có", "Vừa ĐB 29/11", "TTHC Đóng", "Dừng/Hủy", "YCTT/Khác"], "widths": [7, 16, 14, 14, 14, 12, 14, 14, 14, 12, 12, 12], "rows": sh4_rows},
        {"name": "ChiTiet_22112_ChuaCoDVCQG", "headers": ["STT", "Mã hồ sơ", "Mã TTHC", "Mã đơn vị", "Tên đơn vị", "Ngày tiếp nhận", "Trạng thái Một Cửa", "Hình thức nộp", "DaDongBo", "Nhóm lý do chính", "Lý do chi tiết", "Giải thích"], "widths": [8, 25, 13, 15, 38, 22, 18, 13, 10, 40, 48, 60], "rows": missing_detail_rows},
    ], f"{bao_cao_path}.tmp")
    os.replace(f"{bao_cao_path}.tmp", bao_cao_path)
    print(f"   Saved {bao_cao_path} ({os.path.getsize(bao_cao_path):,} B)", flush=True)

    # 4. Split into 3 clean files inside ChiTiet\: Tổng cổng.xlsx, Đúng hạn.xlsx, Quá hạn.xlsx
    print("4. Writing 3 split files in ChiTiet\\ (Tổng cổng, Đúng hạn, Quá hạn)...", flush=True)
    hdr_ct = ["STT", "Mã hồ sơ", "Thủ tục hành chính", "Đơn vị giải quyết", "Ngày tiếp nhận", "Ngày hẹn trả", "Ngày kết thúc", "Tình trạng hạn", "Thuộc danh sách Tỉnh"]
    w_ct = [9, 25, 52, 42, 21, 21, 21, 18, 22]

    rows_tong = []
    rows_dung = []
    rows_qua = []
    for idx, r in enumerate(cong_rows, 1):
        in_t = "Có (DS Tỉnh)" if r[1] in tinh_code_set else "Ngoài DS Tỉnh"
        rows_tong.append([idx, r[1], r[2], r[3], r[4], r[5], r[6], r[7], in_t])
        if r[7] == "Quá hạn":
            rows_qua.append([len(rows_qua) + 1, r[1], r[2], r[3], r[4], r[5], r[6], r[7], in_t])
        else:
            rows_dung.append([len(rows_dung) + 1, r[1], r[2], r[3], r[4], r[5], r[6], r[7], in_t])

    assert len(rows_tong) == 457785
    assert len(rows_dung) == 449536
    assert len(rows_qua) == 8249

    p_tong = os.path.join(CHITIET_DIR, "Tổng cổng.xlsx")
    p_dung = os.path.join(CHITIET_DIR, "Đúng hạn.xlsx")
    p_qua = os.path.join(CHITIET_DIR, "Quá hạn.xlsx")

    write_large_single_sheet_xlsx("TongCong", hdr_ct, w_ct, rows_tong, p_tong)
    print(f"   Saved {p_tong} ({os.path.getsize(p_tong):,} B, {len(rows_tong):,} rows)", flush=True)
    write_large_single_sheet_xlsx("DungHan", hdr_ct, w_ct, rows_dung, p_dung)
    print(f"   Saved {p_dung} ({os.path.getsize(p_dung):,} B, {len(rows_dung):,} rows)", flush=True)
    write_large_single_sheet_xlsx("QuaHan", hdr_ct, w_ct, rows_qua, p_qua)
    print(f"   Saved {p_qua} ({os.path.getsize(p_qua):,} B, {len(rows_qua):,} rows)", flush=True)

    print("ALL DONE!", flush=True)


if __name__ == "__main__":
    main()
