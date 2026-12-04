# Báo cáo & Đối soát Bộ chỉ số 766 — UBND tỉnh Khánh Hòa

Kho lưu trữ dữ liệu đối soát Bộ chỉ số 766 từ Cổng DVCQG (`quantricong`), dữ liệu đồng bộ trục `175` (`/integration/dvcqg175/logs/completed`, `/integration/dvcqg175/logs` + các đợt `Tự gen XML` qua `--send-dvcqg`) và Hệ thống 1 cửa `iGate Khánh Hòa`.

## Đọc nhanh dành cho AI / Trợ lý kỹ thuật
1. [`766_DVCQG/HUONG_DAN_KHAI_THAC_API_IGATE_VA_TOKEN.md`](./766_DVCQG/HUONG_DAN_KHAI_THAC_API_IGATE_VA_TOKEN.md) — Cách lấy/gia hạn Bearer Token, API iGate/trục `175`, cấu trúc XML `--send-dvcqg` và quy chuẩn chạy batch an toàn.
2. [`766_DVCQG/KINH_NGHIEM_DONG_BO_175_VA_DOI_SOAT_766.md`](./766_DVCQG/KINH_NGHIEM_DONG_BO_175_VA_DOI_SOAT_766.md) — Đúc kết kinh nghiệm kỹ thuật & nghiệp vụ đối soát 766, đa `HoSoBoSungId`, Ma trận 10 trạng thái, và điều kiện chấm điểm `6.3`.
3. [`766_DVCQG/NHAT_KY_VAN_HANH_VA_HOI_THOAI_AI.md`](./766_DVCQG/NHAT_KY_VAN_HANH_VA_HOI_THOAI_AI.md) — **Sổ tay tra cứu theo tình huống & Nhật ký lịch sử vận hành/trao đổi (29/11 – 02/12/2026)**.
4. [`766_DVCQG/HUONG_DAN_BAO_CAO_4_TIEU_CHI_766.md`](./766_DVCQG/HUONG_DAN_BAO_CAO_4_TIEU_CHI_766.md) — **Quy trình làm 4 báo cáo 766 theo nhóm tiêu chí**: tải dữ liệu từ `quantricong` (Đánh giá chất lượng phục vụ → Quản lý import/export), script `nap_du_lieu_quantricong.py` tự giải nén/gộp/đặt file vào `766/`, công thức & cách quy điểm, cách tách Dưới tỉnh / Cổng, kinh nghiệm.

## Cấu trúc chính

- `766_DVCQG/766/BaoCao_Hop_01_12_TTPVHCC/` — **Bộ báo cáo điều hành phục vụ họp 16h 01/12 cùng TTPVHCC**:
  - `BaoCao_TongHop_766_QuanTriCong_1CuaTinh_Va_HeThongBo.xlsx` — Tổng hợp 13 tiêu chí từ `quantricong` (trừ Công bố công khai và PAKN), bóc tách `1 cửa Tỉnh (iGate)` vs từng `Hệ thống Bộ/Ngành`, tổng hợp lý do & giải pháp xử lý phần `1 cửa Tỉnh` chưa đạt, và thống kê theo `73` đơn vị Cấp 1 / TTHC.
  - `ChiTiet_TungTieuChi/` — Đầy đủ **13 file Mẫu số & Tử số** (đánh dấu `X` Tử số đã đạt, còn lại Chưa đạt, bóc tách `1 cửa Tỉnh` vs `Hệ thống Bộ nào`, kèm lý do & giải pháp từng dòng cho `1 cửa Tỉnh`).
    - `01a_TienDoGiaiQuyet_1CuaTinh_QuaHan_5329_TheoNguyenNhan_0312.xlsx` — 5.329 HS 1 cửa Tỉnh bị Cổng tính quá hạn (1.1) theo số liệu Cổng xuất 03/12/2026, mỗi HS một nguyên nhân chính (nhóm A–E) xác định từ log trục 175 và lịch sử xử lý (API 03/12/2026), kèm quy tắc 766 và điểm mất; sheet tổng hợp, theo đơn vị và một sheet cho mỗi nguyên nhân. Script: `766_DVCQG/scripts/tdgq_6331/0312/`.
- `766_DVCQG/766/BaoCao_4TieuChi_0312/` — **4 báo cáo theo nhóm tiêu chí** (01 Tiến độ giải quyết, 02 Dịch vụ công trực tuyến, 03 Số hóa hồ sơ, 04 Thanh toán trực tuyến), số liệu Cổng xuất 03/12/2026. Mỗi file có 3 sheet: `Tổng hợp` (bản rút gọn cho Trung tâm PVHCC: số lượng HS/TTHC trên Cổng và dưới tỉnh; nguyên nhân chung chia "Do dưới tỉnh" / "Tỉnh đúng – Cổng ghi sau/khác" / "Chưa đối chiếu", hướng xử lý ngắn), `Đơn vị` (chỉ số liệu: mỗi đơn vị × phần × mã nguyên nhân) và `Danh sách chi tiết` (từng HS, nguyên nhân ngắn + chi tiết + căn cứ). Tên nguyên nhân rút gọn ở `short.py`. Script: `766_DVCQG/scripts/bao_cao_4_tieu_chi_0312/` (hướng dẫn chạy lại: `766_DVCQG/HUONG_DAN_BAO_CAO_4_TIEU_CHI_766.md`).
- `766_DVCQG/766/UBND tỉnh Khánh Hòa_Tỷ lệ hồ sơ xử lý trước hạn, đúng hạn_Năm 2026_Thời điểm xuất 14h28 01-12-2026/` — Dữ liệu xuất Cổng `01/12/2026` (`472,439` HS), báo cáo đối chiếu `1 cửa` vs `Cổng`, kết quả đẩy `--send-dvcqg` `90` HS và đợt 1 Hủy & Gửi lại `1,202` HS `Chờ bổ sung` T06–07/2026.
- `766_DVCQG/766/Tiến độ giải quyết/` — Báo cáo Tiến độ giải quyết dành cho Tỉnh, danh sách quá hạn `08h01 02-12-2026` (`9,373` HS) và kết quả đợt 2 Hủy & Gửi lại `2,154` HS `Chờ bổ sung` (`T08–11/2026` & `T06–07` còn sót: `2,018/2,025` thành công).
- `766_DVCQG/766/Số hóa hồ sơ/` — Báo cáo Số hóa hồ sơ trên trục `175` (gộp `logs/completed` + `Tự gen XML`) và đối chiếu Cổng.
- `766_DVCQG/766/Thanh toán trực tuyến/` — Báo cáo Thanh toán trực tuyến (`175` + đối chiếu danh mục `233` TTHC `6.1` & `6.2`).
- `766_DVCQG/766/Dịch vụ công trực tuyến/` — Báo cáo DVCTT (`175` + `Tự gen XML` + phân tích `KenhThucHien`).
- `TTHC/` — Danh mục `233` TTHC xuất từ mục `6.1` và `6.2` trên Cổng DVCQG.
- `vb/` — Hồ sơ văn bản triển khai Công văn `14499/UBND-PVHCC` (`5070/TTDLQG-P4`), tài liệu kỹ thuật kèm theo, **Công văn báo cáo của Viễn thông Khánh Hòa**, **Phụ lục số liệu đồng bộ theo TTHC/Đơn vị/Dịch vụ**, và **Danh sách chi tiết `1,970` HS thiếu tệp KQĐT & `31,138` HS có phí Sở NN&MT**.
- `766_DVCQG/scripts/` — Mã nguồn Python tổng hợp & đối soát báo cáo.
- `766_DVCQG/HTTT_GQ_TTHC_Hệ_thống_Giải_quyết_TTHC_V20260828.docx` — Tài liệu đặc tả kỹ thuật tích hợp Cổng DVCQG (schema XML các API).
- `766_DVCQG/KINH_NGHIEM_DONG_BO_175_VA_DOI_SOAT_766.md` — **Tài liệu đúc kết kinh nghiệm kỹ thuật & nghiệp vụ**.
- `766_DVCQG/HUONG_DAN_KHAI_THAC_API_IGATE_VA_TOKEN.md` — **Hướng dẫn khai thác dữ liệu iGate, lấy/gia hạn Bearer Token & truy vấn trục 175**.
- `766_DVCQG/NHAT_KY_VAN_HANH_VA_HOI_THOAI_AI.md` — **Nhật ký vận hành, sổ tay tra cứu & lịch sử trao đổi AI**.
