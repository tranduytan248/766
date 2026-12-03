# Báo cáo & Đối soát Bộ chỉ số 766 — UBND tỉnh Khánh Hòa

Kho lưu trữ dữ liệu đối soát Bộ chỉ số 766 từ Cổng DVCQG (`quantricong`), dữ liệu đồng bộ trục `175` (`/integration/dvcqg175/logs/completed` + các đợt `Tự gen XML` qua `--send-dvcqg`) và Hệ thống 1 cửa `iGate Khánh Hòa`.

## Cấu trúc chính

- `766_DVCQG/766/BaoCao_Hop_01_12_TTPVHCC/` — **Bộ báo cáo điều hành phục vụ họp 16h 01/12 cùng TTPVHCC**:
  - `BaoCao_TongHop_766_QuanTriCong_1CuaTinh_Va_HeThongBo.xlsx` — Tổng hợp 13 tiêu chí từ `quantricong` (trừ Công bố công khai và PAKN), bóc tách `1 cửa Tỉnh (iGate)` vs từng `Hệ thống Bộ/Ngành`, tổng hợp lý do & giải pháp xử lý phần `1 cửa Tỉnh` chưa đạt, và thống kê theo `73` đơn vị Cấp 1 / TTHC.
  - `ChiTiet_TungTieuChi/` — Đầy đủ **13 file Mẫu số & Tử số** (đánh dấu `X` Tử số đã đạt, còn lại Chưa đạt, bóc tách `1 cửa Tỉnh` vs `Hệ thống Bộ nào`, kèm lý do & giải pháp từng dòng cho `1 cửa Tỉnh`).
    - `01a_TienDoGiaiQuyet_1CuaTinh_QuaHan_5329_TheoNguyenNhan_0312.xlsx` — 5.329 HS 1 cửa Tỉnh bị Cổng tính quá hạn (1.1) theo số liệu Cổng xuất 03/12/2026, mỗi HS một nguyên nhân chính (nhóm A–E) xác định từ log trục 175 và lịch sử xử lý (API 03/12/2026), kèm quy tắc 766 và điểm mất; sheet tổng hợp, theo đơn vị và một sheet cho mỗi nguyên nhân. Script: `766_DVCQG/scripts/tdgq_6331/0312/`.
- `766_DVCQG/766/Tiến độ giải quyết/` — Báo cáo Tiến độ giải quyết dành cho Tỉnh & danh sách chi tiết.
- `766_DVCQG/766/Số hóa hồ sơ/` — Báo cáo Số hóa hồ sơ trên trục `175` (gộp `logs/completed` + `Tự gen XML`) và đối chiếu Cổng.
- `766_DVCQG/766/Thanh toán trực tuyến/` — Báo cáo Thanh toán trực tuyến (`175` + đối chiếu danh mục `233` TTHC `6.1` & `6.2`).
- `766_DVCQG/766/Dịch vụ công trực tuyến/` — Báo cáo DVCTT (`175` + `Tự gen XML` + phân tích `KenhThucHien`).
- `TTHC/` — Danh mục `233` TTHC xuất từ mục `6.1` và `6.2` trên Cổng DVCQG.
- `vb/` — Hồ sơ văn bản triển khai Công văn `14499/UBND-PVHCC` (`5070/TTDLQG-P4`), tài liệu kỹ thuật kèm theo, **Công văn báo cáo của Viễn thông Khánh Hòa**, **Phụ lục số liệu đồng bộ theo TTHC/Đơn vị/Dịch vụ**, và **Danh sách chi tiết `1,970` HS thiếu tệp KQĐT & `31,138` HS có phí Sở NN&MT**.
- `766_DVCQG/scripts/` — Mã nguồn Python tổng hợp & đối soát báo cáo.
- `766_DVCQG/KINH_NGHIEM_DONG_BO_175_VA_DOI_SOAT_766.md` — **Tài liệu đúc kết kinh nghiệm kỹ thuật & nghiệp vụ** (đồng bộ trục `175`, `--send-dvcqg`, CV `5070/TTDLQG-P4`, giải mã chênh lệch 766 và tối ưu xử lý dữ liệu lớn).
- `766_DVCQG/HUONG_DAN_KHAI_THAC_API_IGATE_VA_TOKEN.md` — **Hướng dẫn khai thác dữ liệu iGate, lấy/gia hạn Bearer Token & truy vấn trục 175** (SSO Keycloak, MAPI Login, API tìm hồ sơ, phí, TTHC, log `175`, `--sync-by-code` và `--send-dvcqg`).
