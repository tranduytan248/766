# Nhật ký Vận hành, Tra cứu Dữ liệu & Lịch sử Trao đổi AI (Bộ chỉ số 766 — Khánh Hòa)

Tài liệu này là **điểm khởi đầu cho AI / kỹ sư vận hành** khi tiếp quản công việc đối soát Bộ chỉ số 766, tra cứu dữ liệu giữa `iGate Khánh Hòa`, `trục 175`, và `Cổng DVCQG (quantricong)`. Toàn bộ số liệu, câu lệnh và quy tắc dưới đây đã được kiểm chứng thực tế từ `29/11/2026` đến `02/12/2026`.

---

## 1. Hướng dẫn khởi động nhanh cho AI (AI Onboarding)

### 1.1. Thứ tự đọc tài liệu
1. **[HUONG_DAN_KHAI_THAC_API_IGATE_VA_TOKEN.md](./HUONG_DAN_KHAI_THAC_API_IGATE_VA_TOKEN.md)**: Cách lấy/gia hạn Bearer JWT Token, các endpoint API `iGate` & `trục 175`, và mẫu XML chuẩn cho `--send-dvcqg`.
2. **[KINH_NGHIEM_DONG_BO_175_VA_DOI_SOAT_766.md](./KINH_NGHIEM_DONG_BO_175_VA_DOI_SOAT_766.md)**: Quy tắc nghiệp vụ 766, bóc tách `1 cửa Tỉnh` vs `11 Hệ thống Bộ/Ngành`, xử lý lỗi `EC=-1`, đa `HoSoBoSungId`, và đặc thù các chỉ tiêu `1.1`, `3.x`, `4.x`, `6.x`.
3. **[NHAT_KY_VAN_HANH_VA_HOI_THOAI_AI.md](./NHAT_KY_VAN_HANH_VA_HOI_THOAI_AI.md)** *(file này)*: Sổ tay tra cứu theo tình huống, lịch sử chi tiết các đợt xử lý và danh sách tồn đọng cần theo dõi tiếp.
4. **Tài liệu đặc tả gốc Cổng DVCQG**: [HTTT_GQ_TTHC_Hệ_thống_Giải_quyết_TTHC_V20260828.docx](./HTTT_GQ_TTHC_Hệ_thống_Giải_quyết_TTHC_V20260828.docx) và `Mô tả công thức tính chỉ số 766`.

### 1.2. Quy tắc an toàn bắt buộc
- **Không lưu/commit bí mật**: Tuyệt đối không đưa mật khẩu, `access_token`, `refresh_token`, `NDOP-Secret` vào code hoặc Git. Đọc token từ biến môi trường (`KH_TOKEN` / `KH_USER` / `KH_PASS`) hoặc file `.dvcqg_token_cache.json` (đã chặn trong `.gitignore`).
- **Git trên Windows với tên file tiếng Việt dài**: Đường dẫn trong `766_DVCQG/766/...` có thể vượt `260` ký tự -> luôn dùng `git -c core.longpaths=true ...`.
- **An toàn khi chạy `--send-dvcqg` hàng loạt**:
  1. Luôn **quét (`--scan`)** và lưu cache `.jsonl` từng dòng trước.
  2. Chạy **cổng kiểm duyệt (`--pilot`)** trên `2–4` hồ sơ đại diện các nhóm/tháng; chỉ chạy tiếp nếu đạt `100%` `HTTP 200 | ErrorCode=0`.
  3. Chạy **`--batch`** (mỗi batch `50` hồ sơ, nghỉ `12–15s` giữa các bước phụ thuộc nhau như `Hủy -> Tạo` hoặc `TT=9 -> TT=10`), bật **circuit breaker** tự dừng nếu tỷ lệ lỗi batch `> 30%`.
  4. Không đẩy tắt qua các bước vi phạm Ma trận 10 trạng thái và **không đồng bộ lại `48` TTHC đã đóng (`status=0`, `isSync175=0`)**.

---

## 2. Sổ tay tra cứu nhanh theo tình huống (Quick Diagnostic Playbook)

### Tình huống A — Tra cứu toàn bộ thông tin 1 mã hồ sơ cụ thể
> Lưu ý: Endpoint `GET /pa/dossier/{dossier_id}` trên gateway hiện hành trả **HTTP `405`**. Luôn dùng `/pa/dossier/search` theo mã hồ sơ.

1. **Thông tin gốc dưới 1 cửa iGate**:
   `GET https://api.vpub.khanhhoa.gov.vn/pa/dossier/search?page=0&size=5&spec=page&code-match=<MA_HO_SO>&isAgencySearch=true`
   - Các trường quan trọng cần đọc: `dossierStatus`, `agency` (`code`, `name`), `procedure.code`, `acceptedDate`, `appointmentDate`, `completedDate`, `returnedDate`, `updatedDate`, `accepter`, `additionalRequirementDetail.latestAdditionalDate`, `attachment[]` (`id`, `filename`, `uuid`), `extendQNM.tongTien`.
2. **Trạng thái hàng đợi & xác nhận của trục 175**:
   `GET https://api.vpub.khanhhoa.gov.vn/integration/dvcqg175/logs/state?dossier-code=<MA_HO_SO>`
   - Đọc `state.confirmedStatus`, `state.inflight`, `queued[]`, `lastError`.
3. **Lịch sử toàn bộ gói XML đã đẩy (phải gọi CẢ HAI endpoint)**:
   - `GET /integration/dvcqg175/logs/completed?page=0&size=100&dossier-code=<MA_HO_SO>` *(gói qua hàng đợi chuẩn iGate)*.
   - `GET /integration/dvcqg175/logs?page=0&size=100&dossier-code=<MA_HO_SO>` *(gói gửi trực tiếp qua `--send-dvcqg` nằm ở đây với `status=4`, `status175=None`, kết quả `<ErrorCode>` nằm trong `message`)*.
   - Coi gói là thành công nếu `status175 == "SUCCESS"` **HOẶC** `message` chứa `<ErrorCode>0</ErrorCode>`.

### Tình huống B — Hồ sơ `Chờ bổ sung` (`TT=5`) bị báo Quá hạn giả sau đợt resync
- **Dấu hiệu**: Ngày tiếp nhận đã lâu (T06–T11/2026), trên iGate vẫn đang `Chờ bổ sung`, nhưng trên Cổng DVCQG bị tính quá hạn do các đợt resync (`20–30/11`) ghi đè `<NgayYeuCauBoSung>` thành ngày mới (`> Ngày hẹn trả`), hoặc tạo **nhiều `HoSoBoSungId` cùng đang mở**.
- **Cách xử lý chuẩn**:
  1. Gộp cả `/logs/completed` và `/logs` live, sắp xếp theo `createdDate`, dựng tập `open_hids` (các `HoSoBoSungId` từ `TaoYeuCauBoSungHoSoBN` thành công chưa có `HuyYeuCauBoSungHoSoBN` thành công tương ứng).
  2. Tìm `orig_nybs` (ngày YCBS gốc chân thực) theo thứ tự ưu tiên:
     - `175_comp_early_success` -> `175_comp_early_any` (bản ghi `/logs/completed` sớm trước đợt resync) -> `1C_latestAdditionalDate` / `1C_updatedDate` (từ `/pa/dossier/search`, đảm bảo `>= acceptedDate` và `< latest_nybs`) -> `175_comp_earlier` (cho HS T11 YCBS lần đầu sau `15/11` rồi bị resync cuối T11).
     - Tránh lấy nhầm ngày giả lập từ `/logs` live đợt `29/11` làm ngày gốc nếu đã có nguồn thực.
  3. **Hủy TẤT CẢ `HoSoBoSungId` trong `open_hids`** (nghỉ `1.0s` giữa từng lệnh `HuyYeuCauBoSungHoSoBN` nếu có nhiều ID).
  4. Nghỉ `15s` rồi gửi **1 gói `TaoYeuCauBoSungHoSoBN` duy nhất** với `HoSoBoSungId` UUID mới và `<NgayYeuCauBoSung>{orig_nybs}</NgayYeuCauBoSung>`, `<TrangThaiBoSung>2</TrangThaiBoSung>`.

### Tình huống C — Hồ sơ đã xử lý xong / đã hủy / dừng xử lý nhưng Cổng chưa có `Ngày kết thúc`
- **Nếu iGate là `Đã hủy` (`TT=7`) hoặc `Dừng xử lý` (`TT=8`)**: Đẩy `CapNhatTienTrinhXuLyHoSoBN` với `<TrangThai>7</TrangThai>` (hoặc `8`), `<ThoiDiemXuLy>` lấy theo mốc thật (`updatedDate` trên iGate), kèm `<ThongTinDungXuLy>`.
- **Nếu iGate là `Có kết quả` (`TT=9`) hoặc `Đã trả kết quả` (`TT=10`)**:
  - Đẩy bước 1 `CapNhatTienTrinhXuLyHoSoBN` (`<TrangThai>9</TrangThai>`, `<ThoiDiemXuLy>=completedDate`), nghỉ `10–12s`, rồi đẩy bước 2 `TraKetQuaBN` (`<TrangThaiHoSo>10</TrangThaiHoSo>`, `<NgayTra>=returnedDate`, `<NgayKetThucXuLy>=completedDate`, kèm đầy đủ `<DanhSachGiayToKetQua>` nếu có).
  - Nếu gặp lỗi `"Không thể chuyển trạng thái hồ sơ từ PENDING_SUBMISSION sang COMPLETED/FINISHED"` (do trên Cổng đang kẹt ở `TT=6` — Chờ kết quả/Nghĩa vụ tài chính): cần đẩy bước trung gian `TT=4` (Đang xử lý) trước khi đẩy `TT=9` -> `TT=10`.

### Tình huống D — Kiểm tra hồ sơ có đạt chỉ tiêu `6.3` Thanh toán trực tuyến
- **Nguyên tắc quan trọng**: Chỉ tiêu `6.3` **KHÔNG** yêu cầu TTHC phải nằm trong danh mục `233` TTHC của `6.1`/`6.2` (thực tế `56,168` HS thuộc `40` TTHC ngoài danh mục `233` vẫn tính vào mẫu số `6.3` và `12,232` HS đạt `X`).
- **Đủ 3 điều kiện để đạt `X` (`6.3`)**:
  1. `KhoiTaoHoSoBN`: `<DuocThanhToanTrucTuyen>1</DuocThanhToanTrucTuyen>` (qua DVCQG) hoặc `2` (qua Cổng BNĐP). *(Chỉ có thẻ này mà thiếu 2 bước dưới vẫn bị Cổng chấm **Chưa đạt / Trực tiếp**.)*
  2. `TaoYeuCauThucHienNghiaVuTaiChinhBN` (`EC=0`): Có `<SessionID>` và `<DanhSachLePhi>` với `<Gia> > 0` *(nếu mọi `Gia=0` bị loại khỏi mẫu số)*.
  3. `DongBoThongTinThanhToanDVC` hoặc `DongBoThongTinThanhToanBN` (`EC=0`): Khớp `<SessionID>`, có `<TransactionID>` khác rỗng, `<SoTien> > 0`, `<CN_ID>` hoặc `<DN_ID>`, và **`<HinhThucThanhToan>2</HinhThucThanhToan>`** *(2 = Trực tuyến; 1 = Tiền mặt tại một cửa thì không đạt `6.3`)*.

### Tình huống E — Phân biệt dữ liệu `1 cửa Tỉnh` vs `Hệ thống Bộ/Ngành`
- Luôn đối chiếu `MaHoSo` với tập hồ sơ thực tế của iGate và cây đơn vị `agency_tree_60b87fb5.json` (`resolve_agency`).
- Trên Cổng DVCQG có `11` Hệ thống Bộ/Ngành đẩy thẳng không qua iGate (lớn nhất là Bộ Tư pháp, Bộ NN&MT, Bộ Y tế, Bộ Tài chính). Các hồ sơ này thường có đuôi mã kiểu `1500xx` / `9900xx` và không có log trên `iGate`/`175`.

---

## 3. Nhật ký lịch sử trao đổi & kết quả các đợt triển khai

### Đợt 29–30/11/2026 — Bộ báo cáo họp 01/12 & hồ sơ phúc đáp CV `14499/UBND-PVHCC`
- Tổng hợp bộ 13 tiêu chí từ `quantricong` (`457,785` HS) đối chiếu tập iGate (`172,690` HS) và log `175` (`151,500` logs + `10,051` Tự gen XML = `161,551`), xuất báo cáo phục vụ họp TTPVHCC ngày `01/12/2026` tại [BaoCao_Hop_01_12_TTPVHCC](./766/BaoCao_Hop_01_12_TTPVHCC/).
- Lập bộ hồ sơ phúc đáp CV `14499/UBND-PVHCC` (`5070/TTDLQG-P4`) và CV `1116` tại [vb/](../vb/), kèm danh sách `1,970` HS thiếu KQĐT và `31,138` HS có phí Sở NN&MT.

### Đợt 01/12/2026 — Đối soát `14h28 01-12` & xử lý 90 HS + 1,202 HS YCBS T06–07
1. **Đối soát kỳ xuất `14h28 01-12-2026`** (`472,439` HS toàn địa bàn, `462,168` đúng hạn, `10,271` quá hạn; trong đó `1 cửa Tỉnh` chiếm `162,608` HS trong kỳ + `4,073` ngoài kỳ):
   - File tổng hợp: [BaoCao_DoiChieu_1Cua_Va_CongDVCQG_01_12_2026.xlsx](./766/UBND%20t%E1%BB%89nh%20Kh%C3%A1nh%20H%C3%B2a_T%E1%BB%B7%20l%E1%BB%87%20h%E1%BB%93%20s%C6%A1%20x%E1%BB%AD%20l%C3%BD%20tr%C6%B0%E1%BB%9Bc%20h%E1%BA%A1n,%20%C4%91%C3%BAng%20h%E1%BA%A1n_N%C4%83m%202026_Th%E1%BB%9Di%20%C4%91i%E1%BB%83m%20xu%E1%BA%A5t%2014h28%2001-12-2026/BaoCao_DoiChieu_1Cua_Va_CongDVCQG_01_12_2026.xlsx)
   - Phân tích quá hạn ngoài T11: [PhanTich_QuaHan_NgoaiThang11_01_12_2026.xlsx](./766/UBND%20t%E1%BB%89nh%20Kh%C3%A1nh%20H%C3%B2a_T%E1%BB%B7%20l%E1%BB%87%20h%E1%BB%93%20s%C6%A1%20x%E1%BB%AD%20l%C3%BD%20tr%C6%B0%E1%BB%9Bc%20h%E1%BA%A1n,%20%C4%91%C3%BAng%20h%E1%BA%A1n_N%C4%83m%202026_Th%E1%BB%9Di%20%C4%91i%E1%BB%83m%20xu%E1%BA%A5t%2014h28%2001-12-2026/PhanTich_QuaHan_NgoaiThang11_01_12_2026.xlsx)
2. **Đẩy `--send-dvcqg` cho 90 HS đã có trạng thái kết thúc trên iGate** (`11` HS Nhóm A T11 + `79` HS Đã hủy/Dừng xử lý ngoài T11: `84` Đã hủy, `2` Dừng xử lý, `2` Có kết quả, `2` Đã trả kết quả):
   - Kết quả: [KetQua_XuLy_90_HS_SendDVCQG_01_12_2026.xlsx](./766/UBND%20t%E1%BB%89nh%20Kh%C3%A1nh%20H%C3%B2a_T%E1%BB%B7%20l%E1%BB%87%20h%E1%BB%93%20s%C6%A1%20x%E1%BB%AD%20l%C3%BD%20tr%C6%B0%E1%BB%9Bc%20h%E1%BA%A1n,%20%C4%91%C3%BAng%20h%E1%BA%A1n_N%C4%83m%202026_Th%E1%BB%9Di%20%C4%91i%E1%BB%83m%20xu%E1%BA%A5t%2014h28%2001-12-2026/KetQua_XuLy_90_HS_SendDVCQG_01_12_2026.xlsx)
3. **Đợt 1 Hủy & Gửi lại YCBS ngày gốc cho T06–07/2026 (`1,202` HS)**:
   - Đầu vào (`2,815` HS quá hạn T06–07, trong đó `1,202` HS `Chờ bổ sung`): [DanhSach_HoSo_QuaHan_Thang06_07_2026.xlsx](./766/UBND%20t%E1%BB%89nh%20Kh%C3%A1nh%20H%C3%B2a_T%E1%BB%B7%20l%E1%BB%87%20h%E1%BB%93%20s%C6%A1%20x%E1%BB%AD%20l%C3%BD%20tr%C6%B0%E1%BB%9Bc%20h%E1%BA%A1n,%20%C4%91%C3%BAng%20h%E1%BA%A1n_N%C4%83m%202026_Th%E1%BB%9Di%20%C4%91i%E1%BB%83m%20xu%E1%BA%A5t%2014h28%2001-12-2026/DanhSach_HoSo_QuaHan_Thang06_07_2026.xlsx)
   - Kết quả: **`1,160 / 1,160` đủ ĐK thành công `HTTP 200 | EC=0`** (`1,100` HS có ngày YCBS gốc `<= Hẹn trả`, `60` HS quá hạn thật `> Hẹn trả`, `42` HS bỏ qua) -> [KetQua_HuyVaGuiLai_ChoBoSung_T06_07_01_12_2026.xlsx](./766/UBND%20t%E1%BB%89nh%20Kh%C3%A1nh%20H%C3%B2a_T%E1%BB%B7%20l%E1%BB%87%20h%E1%BB%93%20s%C6%A1%20x%E1%BB%AD%20l%C3%BD%20tr%C6%B0%E1%BB%9Bc%20h%E1%BA%A1n,%20%C4%91%C3%BAng%20h%E1%BA%A1n_N%C4%83m%202026_Th%E1%BB%9Di%20%C4%91i%E1%BB%83m%20xu%E1%BA%A5t%2014h28%2001-12-2026/KetQua_HuyVaGuiLai_ChoBoSung_T06_07_01_12_2026.xlsx)

### Đợt 02/12/2026 — Kiểm chứng sáng `08h01`, xử lý triệt để YCBS T08–T11 + T06–07 sót, và `H32.241-260630-0001`
1. **Kiểm chứng file xuất `08h01 02-12-2026`** (`9,373` HS `Quá hạn` toàn Tỉnh: `T06=853`, `T07=831`, `T08=2,210`, `T09=1,771`, `T10=924`, `T11=2,782`, `T12=2`):
   - File nguồn: [UBND tỉnh Khánh Hòa_Tỷ lệ hồ sơ xử lý trước hạn, đúng hạn_Năm 2026_Thời điểm xuất 08h01 02-12-2026.xlsx](./766/Tiến%20độ%20giải%20quyết/UBND%20tỉnh%20Khánh%20Hòa_Tỷ%20lệ%20hồ%20sơ%20xử%20lý%20trước%20hạn,%20đúng%20hạn_Năm%202026_Thời%20điểm%20xuất%2008h01%2002-12-2026.xlsx)
   - Trong `1,202` HS YCBS T06–07 xử lý hôm `01/12`: **`1,099` HS (`91.4%`) đã thoát danh sách quá hạn**; riêng nhóm `1,100` HS `ELIGIBLE + <= Hẹn trả` thoát **`1,077` HS (`97.9%`)**, chỉ còn `23` HS sót.
   - Chẩn đoán `23` HS sót: `20` HS vẫn trạng thái `5` do **còn `1–3` `HoSoBoSungId` mở khác** nằm ở `/logs/completed` hoặc `/logs` live mà đợt 1 chỉ hủy 1 ID cuối nên chưa hủy hết; `2` HS chuyển `cs=4`; `1` HS kết thúc `cs=9`.
2. **Đợt 2 Hủy toàn bộ HID mở & Gửi lại YCBS gốc cho `2,154` HS (`2,131` HS `Chờ bổ sung` T08–T11 + `23` HS T06–07 còn sót)**:
   - Chi tiết đầu vào: `T06=7`, `T07=16`, `T08=840`, `T09=829`, `T10=264`, `T11=198`.
   - Quét gộp `/logs/completed` + `/logs`: `2,025` HS đủ ĐK (`1,679` HS có `>= 2` HID mở), `129` HS bỏ qua (`122` không còn TT5, `5` đã đúng ngày gốc, `2` thiếu HID).
   - Pilot `4/4` HS (`T06`, `T08`, `T10`, `T11`) đạt `100%` -> Batch `41` lượt đạt **`2,018 / 2,025` HS (`99.65%`) thành công `HTTP 200 | EC=0`** (gồm **`1,672` HS hủy `>= 2` HID**, **`1,951` HS ngày gốc `<= Hẹn trả`**).
   - Có `7` HS lỗi `EC=-1` (`6` lỗi khi Hủy 1 trong các HID, `1` lỗi khi Tạo): `H32.212-261110-0002`, `H32.225-261110-0005`, `H32.261-260925-0014`, `H32.260-260925-0008`, `H32.252-260911-0011`, `H32.252-260817-0003`, `H32.204-260804-0002`.
   - Báo cáo kết quả: [KetQua_HuyVaGuiLai_ChoBoSung_T08_T11_Va_T06_07ConSot_02_12_2026.xlsx](./766/Tiến%20độ%20giải%20quyết/KetQua_HuyVaGuiLai_ChoBoSung_T08_T11_Va_T06_07ConSot_02_12_2026.xlsx)
3. **Xử lý đơn lẻ `H32.241-260630-0001`**:
   - Hồ sơ trên iGate đã `Đã trả kết quả` (`completedDate=04/08/2026 08:55:03`, `returnedDate=04/08/2026 14:34:16`), nhưng trên 175 trước đó bị `FAILED` khi đẩy TT=9/10 từ `PENDING_SUBMISSION`.
   - Đã GenXML theo dữ liệu thật của hồ sơ và đẩy thành công 2 bước qua `--send-dvcqg`:
     - `CapNhatTienTrinhXuLyHoSoBN` (`TT=9`, `RequestId=01a2346c-9f6b-7759-83a9-2eafb5dd4136`, `HTTP 200 | EC=0`)
     - Nghỉ 12s -> `TraKetQuaBN` (`TT=10`, kèm 2 tệp KQĐT `pctt thu.pdf` & `GCN 205 Đặng Ngọc Lợi_0001.signed-KQ.pdf`, `RequestId=01a2346c-e9cd-72ce-977e-73c0ceebfae8`, `HTTP 200 | EC=0`).
4. **Giải đáp nghiệp vụ chỉ tiêu `6.3` Thanh toán trực tuyến**:
   - Đã chứng minh bằng công thức 766 và đối chiếu `237,179` HS thực tế: không cần thuộc danh mục `233` TTHC `6.1`/`6.2`, nhưng bắt buộc phải có đủ 3 nhóm dữ liệu (`KhoiTaoHoSoBN` + `TaoYeuCauThucHienNghiaVuTaiChinhBN` `Gia>0` + `DongBoThongTinThanhToanDVC`/`BN` với `TransactionID`, `SoTien>0`, `HinhThucThanhToan=2`).

---

## 4. Danh mục việc cần theo dõi tiếp theo

1. **Đối soát sau kỳ chốt tiếp theo của Cổng DVCQG**: Kiểm tra tỷ lệ thoát quá hạn thực tế của `2,018` HS YCBS đợt `02/12` và hồ sơ `H32.241-260630-0001`.
2. **Xử lý `7` HS lỗi `EC=-1`** ở đợt 2 (kiểm tra từng `HoSoBoSungId` còn lại trên `/logs/state` và Cổng xem đã bị hủy ở giao dịch trước hoặc đã chuyển trạng thái chưa).
3. **Xử lý các nhóm quá hạn `1 cửa Tỉnh` còn lại**:
   - Nhóm `122` HS YCBS bị `SKIP_NOT_STATUS_5` (đặc biệt `113` HS ở `status=4` Đang xử lý).
   - Nhóm hồ sơ trên iGate đã `Đã trả kết quả` (`~1,205` HS trên toàn bộ T06–T11 trong tập quá hạn sáng `02/12`) và `Có kết quả` (`~257` HS) nhưng Cổng chưa ghi nhận `Ngày kết thúc`.
   - Nhóm `Dừng xử lý` / `Đã hủy` trong T08–T10 nếu cần đẩy bù tương tự đợt `79` HS ngày `01/12`.
