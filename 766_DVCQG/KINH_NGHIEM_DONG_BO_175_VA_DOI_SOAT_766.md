# Kinh nghiệm Thực chiến: Đồng bộ Trục 175, Tự gen XML (`--send-dvcqg`) & Đối soát Bộ chỉ số 766 với Cổng DVCQG

Tài liệu đúc kết toàn bộ kinh nghiệm kỹ thuật và nghiệp vụ trong quá trình xây dựng chức năng theo Công văn `14499/UBND-PVHCC` (`5070/TTDLQG-P4`), xử lý đồng bộ bổ sung lên trục `175`, đối soát dữ liệu `quantricong.dichvucong.gov.vn` (`457,785` hồ sơ toàn địa bàn) với Hệ thống 1 cửa `iGate Khánh Hòa` (`172,690` hồ sơ trong kỳ `01/06–28/11/2026`), và lập bộ báo cáo điều hành cho TTPVHCC / UBND tỉnh.

---

## 1. Nguyên tắc cốt lõi khi đối soát 1 cửa Tỉnh — Trục 175 — Cổng DVCQG

1. **Không dùng cờ `DaDongBo` hay trạng thái nội bộ iGate để kết luận kết quả Bộ chỉ số 766**:
   - Cổng DVCQG chỉ chấm điểm dựa trên **nội dung XML thực tế đã đẩy qua trục 175 với `ErrorCode=0`**.
   - Một hồ sơ có thể đã ghi nhận ở bước khởi tạo trên iGate nhưng trên 175 lại trả `ErrorCode=-1`, `FAILED`, hoặc thiếu thẻ XML thành phần số hóa/tệp kết quả/thanh toán. Vì vậy **nguồn chân lý bắt buộc phải đọc từ payload XML các gói `175` thành công**.

2. **Bắt buộc hợp nhất (`merge`) log `/logs/completed` và các đợt `Tự gen XML` (`--send-dvcqg`)**:
   - Các gói tự tạo/chỉnh sửa XML gửi trực tiếp qua endpoint `POST /integration/dvcqg175/mapi/--send-dvcqg` **KHÔNG tự ghi lại vào `/integration/dvcqg175/logs/completed`**.
   - Nếu chỉ truy vấn `/logs/completed`, số liệu sẽ bị thiếu toàn bộ đợt đẩy bù (`10,051` gói `KhoiTaoHoSoBN ec=0` từ Tự gen XML; tổng thực tế là `151,500 logs + 10,051 Tự gen XML = 161,551`).
   - Module chuẩn hóa việc gộp 2 nguồn được đóng gói tại [load_combined_175_sync.py](scripts/load_combined_175_sync.py).

3. **Giải mã hiện tượng *"Cổng DVCQG có hồ sơ nhưng 1 cửa Tỉnh không có log"* (`303,133 / 457,785` hồ sơ)**:
   - Trên `quantricong`, có tới **`303,133` hồ sơ (`66,22%`)** do **Hệ thống tập trung của 11 Bộ/Ngành** đẩy thẳng lên Cổng, hoàn toàn không đi qua iGate Tỉnh (nên iGate và trục 175 Tỉnh không có log). Ví dụ lớn nhất: Bộ Tư pháp (`221,338`), Bộ NN&MT (`27,996`), Bộ Y tế (`18,267`), Bộ Tài chính (`14,610`).
   - Chỉ **`154,652` hồ sơ** trên Cổng thuộc **Tập 1 cửa Tỉnh** (`150,578` nằm trong CSV `172,690` trong kỳ + `4,074` đồng bộ 175/trước `01/06`).
   - **Bài học báo cáo**: Mọi bảng tổng hợp gửi Lãnh đạo/TTPVHCC phải **bóc tách song song `Tập 1 cửa Tỉnh` và từng `Hệ thống Bộ/Ngành`** (như cách làm trong [build_master_hop_01_12_reports.py](scripts/build_master_hop_01_12_reports.py)) để phân định rõ trách nhiệm.

---

## 2. Kinh nghiệm kỹ thuật đồng bộ API trục 175 & Công văn `5070/TTDLQG-P4`

1. **Cấu trúc gọi `--send-dvcqg` an toàn & không trùng gói**:
   - Endpoint: `POST https://api.vpub.khanhhoa.gov.vn/integration/dvcqg175/mapi/--send-dvcqg` với header `Accept: application/xml`, `Content-Type: application/xml`.
   - Trước khi gửi, luôn:
     1. Sinh mới `<MessageId>` (UUID v4) để tránh trùng message ID cũ.
     2. Kiểm tra XML well-formed bằng `xml.etree.ElementTree.fromstring()` trước khi POST.
     3. Với chuỗi nhiều bước liên tiếp cho cùng 1 hồ sơ (VD bước `1_KhoiTaoHoSoBN` -> bước `2_TiepNhanHoSoBN`), cần **chờ khoảng 10 giây** sau bước 1 (`ec=0`) để DVCQG persist bản ghi trước khi đẩy bước tiếp theo (đã kiểm chứng thực tế tại `test_fix_neg1_dossier.py`).

2. **Xử lý lỗi `ErrorCode=-1` ("Hồ sơ đã tồn tại, không thể đồng bộ")**:
   - Khi hồ sơ đã từng tồn tại trên DVCQG, nếu tiếp tục dùng `KhoiTaoHoSoBN` để đẩy bổ sung thông tin (ngày hẹn trả, số hóa...) sẽ bị trả **`ErrorCode=-1`** (trong log phát sinh `140,622` lượt `ec=-1`, còn `168` hồ sơ chưa có bản ghi khởi tạo `ec=0`).
   - Giải pháp chuẩn theo Phụ lục 1 Công văn `5070/TTDLQG-P4`: Dùng đúng API **`DongBoLaiThongTinHoSoBN`** thay cho `KhoiTaoHoSoBN` khi cập nhật bổ sung; với `168` hồ sơ bị treo đặc biệt cần gửi danh sách phối hợp C12 — Bộ Công an đối soát.

3. **Không được đồng bộ lại nhóm TTHC đã đóng (`status=0`, `isSync175=0`)**:
   - Hệ thống iGate có **`48` TTHC đã đóng/hết hiệu lực hoặc chuyển sang Hệ thống Bộ** (Chứng thực, Hộ tịch, Thành lập hộ kinh doanh...) với **`9,600` hồ sơ** trong kỳ `172,690`, được cấu hình `isSync175=0`.
   - Phải giữ nguyên khóa đồng bộ để tránh ghi đè dữ liệu Bộ trên DVCQG, đồng thời tách riêng nhóm `9,600` này trong mọi báo cáo giải trình tỷ lệ chưa đồng bộ.

4. **Lọc thẻ `<TaiLieuNop>` lỗi định dạng `HCC.` trước khi gửi XML**:
   - Thực tế debug hồ sơ bị từ chối cho thấy một số `<TaiLieuNop>` chứa mã/tiền tố `HCC.` (VD `HCC. 2.000889-03`) làm gói khởi tạo bị lỗi. Cần regex lọc bỏ block `<TaiLieuNop>` lỗi này trước khi tái gửi `KhoiTaoHoSoBN` qua `--send-dvcqg`.

5. **Tuân thủ Ma trận 10 trạng thái (Phụ lục 2 CV `5070/TTDLQG-P4` & TT `60/2026/TT-BKHCN`)**:
   - Không đẩy tắt bước `TraKetQuaBN` khi hồ sơ chưa hoàn tất bước khởi tạo/tiếp nhận hoặc hồ sơ đã `Dừng xử lý`/`Hủy` trên 1 cửa (`1,412` hồ sơ chưa lên Cổng do dừng/hủy sớm).
   - **Lỗi kẹt `PENDING_SUBMISSION` (`TT=6`)**: Khi hồ sơ trên Cổng đang ở `PENDING_SUBMISSION`, đẩy trực tiếp `TT=9` hoặc `TraKetQuaBN` (`TT=10`) có thể bị lỗi `"Không thể chuyển trạng thái hồ sơ từ PENDING_SUBMISSION sang COMPLETED/FINISHED"` (như trường hợp `H32.241-260630-0001`). Cần đảm bảo luồng trạng thái chuyển qua bước xử lý (`TT=4`) trước khi đẩy `TT=9` -> nghỉ `10–12s` -> `TT=10` kèm `<DanhSachGiayToKetQua>` thật.

6. **Xử lý hiện tượng *"Đa `HoSoBoSungId` đang mở"* ở hồ sơ `Chờ bổ sung` (`TT=5`)**:
   - Khi iGate resync nhiều đợt (`20–30/11`), một hồ sơ có thể phát sinh **2–4 `HoSoBoSungId` cùng đang mở**, rải rác cả ở `/logs/completed` và `/logs` live (`--send-dvcqg`). Nếu chỉ hủy 1 ID cuối, Cổng DVCQG vẫn giữ trạng thái quá hạn theo các ID mở còn lại.
   - **Giải pháp triệt để**: Quét gộp cả `/logs/completed` + `/logs`, hủy **toàn bộ `HoSoBoSungId` đang mở**, nghỉ `15s`, rồi mới gửi 1 gói `TaoYeuCauBoSungHoSoBN` mới với đúng ngày YCBS gốc.
   - **Cách chọn ngày YCBS gốc cho đa tháng (`T06–T11`)**: Không dùng ngưỡng cứng `< 20261115000000` (vì HS T10–T11 có ngày YCBS gốc hợp lệ sau `15/11`); ưu tiên log `/logs/completed` sớm -> `additionalRequirementDetail.latestAdditionalDate` / `updatedDate` trên iGate -> log `/logs/completed` sớm hơn `latest_nybs`, và tránh lấy ngày giả lập ở `/logs` live đợt `29/11`.

---

## 3. Kinh nghiệm kiểm tra XML theo từng nhóm chỉ tiêu 766

### 3.1. Nhóm Tiến độ giải quyết (`1.1`)
- Nhóm hồ sơ mới đẩy bổ sung đợt `28–29/11` (`11,100` hồ sơ, gồm `10,051` Tự gen XML `ec=0`) dù đã có `ErrorCode=0` trên trục 175 nhưng **vẫn chưa xuất hiện trong file xuất `quantricong` ngày `29/11`** do độ trễ chốt snapshot của Cổng — phải tách riêng thành nhóm `"Vừa ĐB 28–29/11 chờ Cổng chốt"` để không tính nhầm là lỗi không đồng bộ.
- Tập 1 cửa quá hạn (`6,331` HS ngày `29/11`, `10,271` toàn Cổng ngày `01/12`) tập trung lớn ở các hồ sơ **`Chờ bổ sung`** bị resync ghi đè ngày mới. Kiểm chứng thực chiến ngày `02/12` (`08h01`) cho thấy sau khi Hủy & Gửi lại ngày YCBS gốc cho `1,202` HS `T06–07/2026` hôm `01/12`, đã có **`1,099 / 1,202` HS (`91.4%`) thoát khỏi danh sách quá hạn** (riêng nhóm ngày gốc `<= Hẹn trả` thoát **`1,077 / 1,100 = 97.9%`**).
- Sau khi phát hiện và nâng cấp thuật toán hủy **tất cả `HoSoBoSungId` mở**, đợt 2 ngày `02/12` đã xử lý thành công **`2,018 / 2,025` HS (`99.65%`)** cho toàn bộ `T08–11/2026` và `23` HS `T06–07` còn sót (trong đó `1,672` HS hủy `>= 2` HID).
- Đối với các hồ sơ `Đã hủy` (`TT=7`) / `Dừng xử lý` (`TT=8`) hoặc `Có kết quả` (`TT=9`) / `Đã trả kết quả` (`TT=10`) chưa có `Ngày kết thúc` trên Cổng: có thể dựng XML với mốc thời gian thật trên iGate gửi qua `--send-dvcqg` (đã xử lý thành công `90` HS ngày `01/12` và `H32.241-260630-0001` ngày `02/12`).

### 3.2. Nhóm Dịch vụ công trực tuyến (`3.1`, `3.2`, `3.3`)
- Chỉ tiêu `3.3` được quyết định bởi thẻ **`<KenhThucHien>2</KenhThucHien>`** trong gói `KhoiTaoHoSoBN ec=0` (`90,089 / 161,551` dưới 175 vs `83,639 / 176,763` trên Cổng; phần chênh khớp với lô ~10k Tự gen XML mới đẩy).
- Cần kiểm tra riêng cột đối chiếu giữa **`HinhThucNop` trên iGate** và **`<KenhThucHien>` gửi 175** (`build_766_dvctt_reports.py`) vì hai trường này có thể không đồng nhất.
- Ở chỉ tiêu `3.1`: `48` TTHC mới đặc thù trên Cổng đang chấm `0/48` dù dưới iGate đã mở `MUCDO_3/4` cho 4 mã (do chưa đồng bộ cấu hình mức độ DVCTT lên Cổng).

### 3.3. Nhóm Số hóa hồ sơ (`4.1`–`4.5`)
- **`4.1` Kết quả điện tử**: Lấy từ `TraKetQuaBN` (ưu tiên hơn nếu trùng) và `CapNhatTienTrinhXuLyHoSoBN` (TT `9`/`10`, `ec=0`) có thẻ **`<DanhSachGiayToKetQua>`** (`n_kq > 0`). Phát hiện **`1,970` hồ sơ** đã gửi TT `9`/`10` thành công nhưng thiếu thẻ tệp kết quả đính kèm; trên Cổng 1 cửa thiếu `10,244` HS (`4,867` thiếu file KQĐT trong 175, `5,250` đã đẩy file nhưng Cổng chưa ghi nhận, `127` chưa đẩy `TraKetQuaBN`).
- **`4.2` Số hóa hồ sơ**: Lấy từ `<TaiLieuNop>` có **`<DuocSoHoa>1</DuocSoHoa>`** trong `KhoiTaoHoSoBN ec=0` (`86,838 / 161,551` = `53,75%`). Khoảng trống `44,973` HS trên Cổng tập trung ở giai đoạn tháng `06–09/2026` do gửi thiếu `<TaiLieuNop>`.
- **`4.3` Tái sử dụng & `4.4` Kho DMQG**: Kiểm tra **`<DuocTaiSuDung>2</DuocTaiSuDung>`** và **`<DuocLayTuKhoDMQG>1</DuocLayTuKhoDMQG>`**. Từ `01/07/2026` Cổng ghi nhận gần như toàn bộ tập 1 cửa cho `4.3` (`152,850` đạt, chỉ thiếu `1,802` HS tháng `06`); từ `03/10/2026` trở đi, **100%** hồ sơ bật `<DuocLayTuKhoDMQG>1</DuocLayTuKhoDMQG>` đều đạt `4.4` trên Cổng (`82,110` HS chưa đạt thuộc giai đoạn `06–09`).
- **`4.5` Kết nối CSDL dân cư**: Kiểm tra **`<MaCSDL>1</MaCSDL>`** đạt `161,551 / 161,551` (`100%` dưới 175); trên Cổng đạt `154,404 / 176,764`, chỉ `248` HS thiếu (gắn `<TaiKhoanDuocXacThucVoiVNeID>0`). Riêng `4.5 (TTHC)` có mẫu số `115` TTHC (trong `1,311` toàn địa bàn), đạt `67 / 115` (còn `47` TTHC chưa phát sinh hồ sơ).

### 3.4. Nhóm Thanh toán trực tuyến (`6.1`, `6.2`, `6.3`)
- Phải bóc tách 2 bước log:
  1. `TaoYeuCauThucHienNghiaVuTaiChinhBN` (`ec=0`: gửi yêu cầu NVTC);
  2. `DongBoThongTinThanhToanDVC` (`ec=0`): xác nhận giao dịch thanh toán, trong đó **`<HinhThucThanhToan>2</HinhThucThanhToan>`** là **Thanh toán trực tuyến** (`9,970 / 12,066` lượt đồng bộ TT là `HT=2`).
- Điểm nghẽn lớn nhất dưới Tỉnh: **`40,183` hồ sơ có `TongPhi > 0` trên iGate nhưng chưa đồng bộ yêu cầu NVTC lên 175** (chủ yếu do chưa gắn chuẩn biểu phí NVTC trên iGate hoặc nộp trực tiếp tại quầy).
- Khi tính `6.1` & `6.2` cấp TTHC, **bắt buộc đối chiếu với 2 file mẫu chuẩn `233` TTHC xuất từ Cổng DVCQG** trong thư mục [TTHC/](../TTHC/) thay vì chỉ tính trên tập `104` TTHC của iGate.
- **Điều kiện tính điểm chỉ tiêu `6.3` (Tỷ lệ hồ sơ thanh toán trực tuyến)**:
  - **Không bắt buộc TTHC phải nằm trong danh mục `233` TTHC của `6.1`/`6.2`**: Đối chiếu `237,179` HS mẫu số `6.3` trên Cổng cho thấy có **`56,168` HS thuộc `40` TTHC ngoài danh mục `233`** vẫn được Cổng tính mẫu số và **`12,232` HS đạt `X`** (như Đăng ký/Xóa biện pháp bảo đảm, Khai tử, Khai sinh...).
  - **Chỉ gắn `<DuocThanhToanTrucTuyen>1</DuocThanhToanTrucTuyen>` lúc `KhoiTaoHoSoBN` là chưa đủ**: Thực tế kiểm tra `H32.24.19.07-261128-0023` có `<DuocThanhToanTrucTuyen>1</DuocThanhToanTrucTuyen>` nhưng không gửi NVTC & giao dịch thanh toán nên vẫn bị Cổng chấm **Chưa đạt / Trực tiếp**. Hồ sơ muốn đạt `X` bắt buộc phải có đủ: `TaoYeuCauThucHienNghiaVuTaiChinhBN` (`<Gia> > 0`) + `DongBoThongTinThanhToanDVC`/`DongBoThongTinThanhToanBN` (`<TransactionID>` khác rỗng, khớp `<SessionID>`, `<SoTien> > 0`, **`<HinhThucThanhToan>2</HinhThucThanhToan>`**).

---

## 4. Kinh nghiệm xử lý dữ liệu lớn, cây đơn vị & xuất file Office bằng Python chuẩn

1. **Hợp nhất cây đơn vị 2 tầng (`Cấp 1` ↔ `Đơn vị tiếp nhận chi tiết`)**:
   - Dùng bảng cây chuẩn `agency_tree_60b87fb5.json` qua `resolve_agency` ([apply_agency_tree_to_reports.py](scripts/apply_agency_tree_to_reports.py)):
     - Gom **`16` Chi nhánh VPĐKĐĐ** (và các phòng chuyên môn trực thuộc) về đơn vị Cấp 1 **Sở Nông nghiệp và Môi trường (`H32.24`, `128,840` HS)**.
     - Ánh xạ đầu mã `000.00.19.H32` về **`H32.18` (Sở Y tế Khánh Hòa)**.
   - Xuất đồng thời cả **file theo `72` Đơn vị Cấp 1** để báo cáo UBND tỉnh/TTPVHCC và **thư mục con `16` Chi nhánh Sở NN&MT** để đôn đốc xử lý hồ sơ đất đai.

2. **Đọc/ghi XLSX quy mô hàng trăm nghìn dòng không cần `openpyxl`/`pandas`**:
   - Dùng `xml.etree.ElementTree.iterparse` + `el.clear()` để đọc các file `457,785` dòng từ `quantricong` chỉ tốn vài trăm MB RAM; quy đổi ngày giờ Excel serial (`40000 < n < 60000`) bằng `datetime(1899, 12, 30) + timedelta(days=n)`.
   - Khi ghi file lớn (`write_large_single_sheet_xlsx`): đưa các cột ít giá trị duy nhất (Mã TTHC, Đơn vị, Trạng thái) vào `sharedStrings`, còn mã hồ sơ và ngày giờ ghi dạng `inlineStr`; luôn lọc bỏ ký tự điều khiển XML (`[\x00-\x08\x0b\x0c\x0e-\x1f]`).
   - **Chống lỗi khóa file trên Windows**: Mọi thao tác ghi phải ghi ra file `.tmp` rồi `os.replace(tmp, out_path)`; nếu dính `PermissionError` (người dùng đang mở Excel/Word), tự động fallback lưu bản `_capnhat` thay vì làm sập script chạy lâu.

3. **Sinh văn bản Word (`.docx`) giữ nguyên quốc hiệu & thể thức công văn**:
   - Đọc trực tiếp file `.docx` mẫu đã duyệt bằng `zipfile`, giữ nguyên toàn bộ `styles.xml`, ảnh, `sectPr`, header/footer và thay thế `<w:body>`.
   - **Lưu ý quan trọng**: Trong OOXML, một dòng text như `"V/v: Phúc đáp văn bản số 1222/..."` thường bị Word tách thành **nhiều thẻ `<w:t>` rời nhau** (VD `'V/v: Phúc đáp văn bản số'` và `' 1222/...'`). Cần kiểm tra từng `<w:t>` hoặc từng `<w:r>` khi replace để không bị sót tiêu đề công văn cũ.
