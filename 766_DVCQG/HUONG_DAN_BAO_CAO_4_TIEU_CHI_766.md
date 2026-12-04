# Hướng dẫn làm 4 báo cáo 766 theo nhóm tiêu chí (Cổng DVCQG ↔ Hệ thống 1 cửa tỉnh)

Tài liệu này ghi lại cách làm bộ 4 báo cáo trong `766/BaoCao_4TieuChi_0312/`:

- nội dung từng báo cáo;
- công thức tính;
- cách lấy dữ liệu online từ Cổng và thư mục đặt dữ liệu;
- các lệnh chạy;
- kinh nghiệm rút ra trong đợt 29/11 – 04/12/2026.

Làm lại đợt mới thì đi theo mục 2 → 4 → 5.

---

## 1. Sản phẩm

Có 4 file, một file cho mỗi nhóm tiêu chí của Cổng. Tất cả nằm trong `766_src/766_DVCQG/766/BaoCao_4TieuChi_0312/`.

| File | Nhóm tiêu chí | Chỉ tiêu |
|---|---|---|
| `01_TienDoGiaiQuyet_SoSanhCongDVCQG_Va_HeThongTinh_0312.xlsx` | Tiến độ giải quyết | 1.1 |
| `02_DichVuCongTrucTuyen_…` | Dịch vụ công trực tuyến | 3.1, 3.2, 3.3 |
| `03_SoHoaHoSo_…` | Số hóa hồ sơ | 4.1, 4.2, 4.3, 4.4, 4.5 (TTHC và hồ sơ) |
| `04_ThanhToanTrucTuyen_…` | Thanh toán trực tuyến | 6.1, 6.2, 6.3 |

Mỗi file có 3 sheet.

**1. `Tổng hợp`** là bản rút gọn gửi Trung tâm PVHCC.
- **Phần I – Số liệu.** Cho mỗi chỉ tiêu:
  - Cổng: tổng số và số chưa đạt;
  - Dưới tỉnh (Hệ thống 1 cửa): tổng số và số chưa đạt;
  - dòng "Trong đó chưa có dữ liệu tỉnh để chấm" (hồ sơ mới từ 29/11), nếu có.
- **Phần II – Nguyên nhân và hướng xử lý.** Nguyên nhân chia 3 phần:
  1. **Do dưới tỉnh**: hồ sơ vẫn chưa đạt khi chấm lại theo công thức 766 trên dữ liệu tỉnh;
  2. **Tỉnh đúng – Cổng ghi sau/khác**;
  3. **Chưa đối chiếu**.

  Mỗi nguyên nhân có các cột: `Mã | Nguyên nhân | Số | Đơn vị / Sở, ngành cần làm | VNPT cần làm | C12 (Cổng DVCQG) cần làm | Kết quả sau khi xử lý`. Ô "—" nghĩa là bên đó không phải làm gì.
- **Phần III – Tóm tắt việc cần làm theo từng bên**: Đơn vị/Sở, VNPT, C12.

**2. `Đơn vị`** chỉ chứa số liệu: mỗi đơn vị cấp 1 × phần × mã nguyên nhân × số hồ sơ.

**3. `Danh sách chi tiết`** liệt kê từng hồ sơ/TTHC:
- nguyên nhân ngắn và nguyên nhân chi tiết;
- căn cứ (gói 175, log, ngày giờ);
- 4 cột việc cần làm theo từng bên;
- hướng xử lý kỹ thuật.

**Quy ước người dùng đã chốt:**
- Chỉ nêu nguyên nhân và giải pháp cho hồ sơ **1 cửa Tỉnh**. Hồ sơ của hệ thống Bộ/ngành chỉ đếm, không phân tích.
- **Hướng xử lý phải nói rõ từng bên làm gì** (Đơn vị/Sở – VNPT – C12). Không viết chung chung kiểu "VNPT rà soát".
- Hồ sơ đã giải quyết nhưng chưa có kết quả điện tử (4.1, 4.2: nhóm A41a, A42b): theo quy định, đơn vị yêu cầu cán bộ xử lý **ký số và đính kèm tệp kết quả vào mục kết quả**, kể cả hồ sơ đã trả kết quả. Lỗi này không thuộc C12.
- Hồ sơ dừng xử lý, hủy hoặc từ chối (A41c): theo quy định phải có **văn bản nêu lý do** trong mục kết quả. Đơn vị yêu cầu cán bộ đính kèm văn bản đó; sau đó VNPT gửi lại gói kết thúc (trạng thái 7/8) kèm tệp trong `DanhSachGiayToKetQua`.
- **Tổng số "Dưới tỉnh (Hệ thống 1 cửa)"** = số hồ sơ 1 cửa Tỉnh trong danh sách Cổng xuất ngày 03/12. Ví dụ: Số hóa 4.1 là 126.164. Không lấy theo bản trích 28–29/11.

---

## 2. Lấy dữ liệu online từ Cổng (quantricong)

Dữ liệu 766 lấy tại **https://quantricong.dichvucong.gov.vn/bao-cao-thong-ke/danh-gia-chat-luong-phuc-vu**. Cần tài khoản quản trị Cổng của tỉnh. Người dùng tự đăng nhập; AI không đăng nhập thay và không lưu mật khẩu.

### 2.1. Các bước

1. Vào trang **Đánh giá chất lượng phục vụ**.
2. Chọn **Tỉnh/Thành phố: Khánh Hòa** (cấp tỉnh — *không* chọn sở hay xã), kỳ **Năm 2026**.
3. Chọn lần lượt **4 tiêu chí**: *Tiến độ giải quyết*, *Số hóa hồ sơ*, *Dịch vụ công trực tuyến*, *Thanh toán trực tuyến*.
4. Mỗi tiêu chí có **dữ liệu tổng hợp** (nút xuất của cả nhóm) và **dữ liệu chi tiết** (danh sách Mẫu số / Tử số / Còn lại của từng chỉ tiêu). Bấm tải từng mục theo bảng ở 2.2.
5. Cổng báo yêu cầu **đã vào hàng đợi**. Vào **https://quantricong.dichvucong.gov.vn/bao-cao-thong-ke/quan-ly-import-export**, chờ trạng thái hoàn thành rồi **tải xuống**. File về thư mục `Downloads`.
6. Kiểm tra file vừa tải:
   - danh sách lớn về dạng **.zip** gồm nhiều phần `…_phan_N_trong_M.xlsx`;
   - danh sách nhỏ về dạng **.xlsx**;
   - **không đổi tên file**, vì script đọc thời điểm xuất từ tên file;
   - tải **đủ mọi mục trong cùng một buổi**, để số tổng hợp và số dòng danh sách khớp nhau.
7. Chạy script nạp ở mục 3. Script giải nén, gộp các phần, nhận dạng từng file thuộc chỉ tiêu nào và ghi đè vào đúng chỗ trong `766/`.

### 2.2. Cần tải những gì

Tên file Cổng đặt có 2 dạng:
- `UBND tỉnh Khánh Hòa_<Tên>_Năm 2026_Thời điểm xuất HHhMM DD-MM-YYYY.zip`
- `H32_<Nhóm>_DDMMYYYY_HHMMSS.zip|.xlsx`

| Tiêu chí | Mục cần tải | Tên file Cổng (ví dụ) | Ghi vào `766/…` |
|---|---|---|---|
| Tiến độ giải quyết | Tổng hợp nhóm | `UBND tỉnh Khánh Hòa_Tiến độ giải quyết_…zip` | `Tiến độ giải quyết/Tổng hợp.xlsx` |
| | 1.1 Mẫu số (tổng HS kỳ) | `…_Tỷ lệ hồ sơ xử lý trước hạn, đúng hạn_…zip` | `Tiến độ giải quyết/ChiTiet/Mẫu số - Tổng số hồ sơ.xlsx` |
| | 1.1 Tử số (đúng/trong hạn) | như trên (thường có hậu tố `(1)`) | `…/ChiTiet/Tử số - Hồ sơ đúng hạn - trong hạn.xlsx` |
| | 1.1 Còn lại (quá hạn) | như trên | `…/ChiTiet/Còn lại - Quá hạn.xlsx` |
| Số hóa hồ sơ | Tổng hợp nhóm (7 sheet) | `H32_SoHoaHoSo_…zip` | `Số hóa hồ sơ/TongHop.xlsx` |
| | 4.1 Mẫu, Tử | `H32_SoHoaHoSo_…zip` | `Số hóa hồ sơ/TỶ LỆ HỒ SƠ … CÓ CẤP KẾT QUẢ … ĐIỆN TỬ - …/` |
| | 4.2 Mẫu, Tử | | `…/TỶ LỆ HỒ SƠ … THỰC HIỆN SỐ HÓA HỒ SƠ - …/` |
| | 4.3 Mẫu, Tử | | `…/TỶ LỆ HỒ SƠ KHAI THÁC, SỬ DỤNG LẠI … - …/` |
| | 4.4 Mẫu, Tử | | `…/TỶ LỆ HỒ SƠ TTHC ĐƯỢC SỐ HÓA CÓ KẾT NỐI … - …/` |
| | 4.5 Hồ sơ Mẫu, Tử | | `…/TỶ LỆ HỒ SƠ TTHC CÓ SỬ DỤNG THÔNG TIN, DỮ LIỆU DÂN CƯ - …/` |
| | 4.5 TTHC Mẫu, Tử | `H32_SoHoaHoSo_…xlsx` | `…/TỶ LỆ TTHC TRIỂN KHAI KẾT NỐI … DÂN CƯ … - …/` |
| Dịch vụ công trực tuyến | Tổng hợp nhóm (gồm danh sách 3.1, 3.2, 3.3) | `H32_DichVuCongTrucTuyen_…zip` | `Dịch vụ công trực tuyến/Tổng hợp.xlsx` |
| | 3.1 Mẫu, Còn lại | | `…/TỶ LỆ TTHC CUNG CẤP DỊCH VỤ CÔNG TRỰC TUYẾN/` |
| | 3.3 Mẫu, Tử, Còn lại | `H32_DichVuCongTrucTuyen_…zip` | `…/TỶ LỆ HỒ SƠ TTHC THEO HÌNH THỨC NỘP HỒ SƠ/` |
| Thanh toán trực tuyến | Tổng hợp nhóm | `UBND tỉnh Khánh Hòa_Thanh toán trực tuyến_…zip` | `Thanh toán trực tuyến/Tổng hợp.xlsx` |
| | 6.1 Mẫu, Tử, Còn lại | `…_Tỷ lệ TTHC có giao dịch thanh toán trực tuyến_…xlsx` | `…/Tỷ lệ TTHC có giao dịch thanh toán trực tuyến/` |
| | 6.2 Mẫu, Tử, Còn lại | `…_Tỷ lệ TTHC có yêu cầu nghĩa vụ tài chính_…xlsx` | `…/Tỷ lệ TTHC có yêu cầu nghĩa vụ tài chính/` |
| | 6.3 Mẫu, Tử, Còn lại | `…_Tỷ lệ hồ sơ thanh toán trực tuyến_…zip` | `…/Tỷ lệ hồ sơ thanh toán trực tuyến/` |

**Thư mục con của Số hóa.** Tên có hậu tố `- <điểm>-<tối đa> điểm - <tỷ lệ>%`, lấy theo trang chấm điểm của Cổng. Script khớp theo phần đầu tên nên **không đổi tên thư mục**. Muốn cập nhật điểm thì đổi tên tay.

**3.2 không có thư mục riêng.** Danh sách 3.2 nằm ở sheet `3.2 DVC` của `Dịch vụ công trực tuyến/Tổng hợp.xlsx`. Nếu tải riêng, script tạo thư mục `TỶ LỆ DVCTT CÓ PHÁT SINH HỒ SƠ TRỰC TUYẾN/`.

---

## 3. Nạp dữ liệu Cổng vào thư mục 766 (script làm thay)

Script: `766_DVCQG/scripts/bao_cao_4_tieu_chi_0312/nap_du_lieu_quantricong.py`.

```powershell
cd E:\Project\VNPT\iGate\Source\766_src\766_DVCQG\scripts\bao_cao_4_tieu_chi_0312
```

**Bước 1 — Xem kế hoạch (không ghi gì).** Chỉ lấy file xuất từ ngày đợt mới:

```powershell
python -X utf8 nap_du_lieu_quantricong.py --tu-ngay 03/12/2026
```

**Bước 2 — Ghi đè** khi kế hoạch đúng:

```powershell
python -X utf8 nap_du_lieu_quantricong.py --tu-ngay 03/12/2026 --ghi
```

**Tùy chọn:**
- `--nguon <thư mục>`: thư mục chứa file tải về (mặc định `~/Downloads`).
- `--dich <thư mục 766>`.
- `--file <tên1> <tên2>`: chỉ nạp vài file.
- `--don-vi "UBND tỉnh Khánh Hòa"`: mặc định đã bỏ qua file xuất của xã hoặc sở.
- `--so-luong 3`: số tiến trình gộp song song.

**Script làm gì:**

1. **Tìm file Cổng** theo 2 mẫu tên ở mục 2.2 và đọc thời điểm xuất từ tên file.
2. **Kiểm tra zip đủ phần**: mọi phần `_phan_1…M_trong_M` phải có mặt. Thiếu phần thì báo "tải lại".
3. **Nhận dạng** file:
   - **File tổng hợp nhóm**: nhận theo bộ sheet.
     - `Tổng hợp` + `Kết quả xử lý hồ sơ` → Tiến độ.
     - `Tổng hợp` + `4.1…` → Số hóa.
     - `Tổng hợp` + `3.1 TTHC` + `3.2 DVC` → DVCTT.
     - `Tổng hợp 6.x` → TTTT.
   - **Danh sách Số hóa**: dòng `Chỉ số` / `Danh sách` / `Số liệu` ghi sẵn Mẫu số hay Tử số.
   - **Danh sách khác** không ghi Mẫu/Tử. Script xét theo thứ tự:
     1. **So số dòng** với bảng tổng hợp cùng đợt — trong file, trong file tổng hợp nhóm vừa tải, hoặc trong `Tổng hợp.xlsx` đang có ở `766/`.
     2. Nếu không khớp, **xét cột trạng thái**:
        - toàn "đạt" → Tử;
        - toàn "không đạt" → Còn lại;
        - lẫn cả hai → Mẫu.
        - Cột dùng để xét: `Tình trạng hạn` (1.1), `Hình thức nộp` (3.3), `Hình thức TT` (6.3), `Số hồ sơ có phí` (6.2).
   - 3.1 có Tử = 0, nên Mẫu = Còn lại. File được ghi vào cả hai chỗ.
   - 6.1 chỉ phân biệt được bằng số dòng, nên **phải tải kèm file Tổng hợp Thanh toán trực tuyến cùng đợt**.
4. **Chọn bản mới nhất** khi có nhiều file cùng đích. Bản cũ hơn hoặc trùng được liệt kê ở mục "BỎ QUA".
5. **Gộp các phần**:
   - giữ các dòng tiêu đề và dòng trống của phần 1;
   - nối dữ liệu các phần sau, bỏ phần tiêu đề lặp lại;
   - sheet tổng hợp (không có dòng `STT | Mã…`) chỉ lấy ở phần 1;
   - giữ kiểu số và kiểu ngày.
6. **Ghi đè**:
   - bản cũ chuyển vào `766/_BanCu/<yyyymmdd_hhmmss>/` (cùng đường dẫn);
   - ghi nhật ký nguồn vào `766/_nguon_du_lieu_cong.json`: file Cổng nào, xuất lúc nào, bao nhiêu dòng;
   - in số dòng gộp được và cảnh báo nếu số thứ tự (STT) không liên tục.

**Đã kiểm tra ngày 04/12/2026** trên các file xuất 02–03/12: file gộp khớp từng ô với file đang có trong `766/` (3.3 Còn lại, 6.3 Còn lại, Tiến độ Tổng hợp, Số hóa TongHop sheet 4.4 / 4.5 TTHC).

**Thời gian chạy:** khoảng 1,5 phút để xem kế hoạch toàn bộ Downloads, khoảng 4 phút để gộp 5 file lớn. Danh sách 480 nghìn dòng mất khoảng 1–2 phút mỗi file.

---

## 4. Thư mục và file

```
766_src/766_DVCQG/
├── 766/                                   ← dữ liệu Cổng (script nạp ghi vào đây) + báo cáo
│   ├── Tiến độ giải quyết/   Tổng hợp.xlsx, ChiTiet/{Mẫu số…, Tử số…, Còn lại…}.xlsx
│   ├── Số hóa hồ sơ/         TongHop.xlsx, 6 thư mục con «TỶ LỆ … - điểm - %»/{Mẫu số…, Tử số…}.xlsx
│   ├── Dịch vụ công trực tuyến/  Tổng hợp.xlsx, «TỶ LỆ HỒ SƠ TTHC THEO HÌNH THỨC NỘP HỒ SƠ»/, «TỶ LỆ TTHC CUNG CẤP DVCTT»/
│   ├── Thanh toán trực tuyến/    Tổng hợp.xlsx, 3 thư mục con 6.1 / 6.2 / 6.3
│   ├── */ChiTiet_DuLieuTinh/ … ← báo cáo phía tỉnh từ đợt 29–30/11 (không do script nạp)
│   ├── BaoCao_4TieuChi_0312/ ← 4 báo cáo đầu ra
│   ├── _BanCu/<thời điểm>/   ← bản cũ bị thay khi nạp
│   └── _nguon_du_lieu_cong.json
└── scripts/bao_cao_4_tieu_chi_0312/
    ├── nap_du_lieu_quantricong.py  ← bước 3: zip/xlsx Cổng → 766/
    ├── trich_json.py               ← bước 5a: 766/ → danh_sach_cong/l*.json
    ├── fastx.py                    ← đọc nhanh xlsx của Cổng
    ├── common.py                   ← đường dẫn, đơn vị cấp 1, hàm dùng chung
    ├── classify4.py                ← bước 5b: tách nguyên nhân → reports.pkl
    ├── short.py                    ← tên ngắn nguyên nhân, công thức ngắn, việc từng bên (TDA, CA)
    ├── build4.py                   ← bước 5c: reports.pkl → 4 file xlsx
    ├── dump_tdgq.py                ← chấm lại 1.1 trên dữ liệu tỉnh → du_lieu_tinh/tdgq_res.json
    ├── fetch_tinh_0312.py          ← (tùy chọn) người dùng tự chạy để kéo dữ liệu tỉnh qua API
    ├── danh_sach_cong/             ← l11_mau.json, l41_tu.json, … (sinh ra, chạy lại được)
    └── du_lieu_tinh/               ← dữ liệu Hệ thống tỉnh trích 28–29/11 (xem 5.3)
```

---

## 5. Chạy lại báo cáo

Chạy trong thư mục `scripts/bao_cao_4_tieu_chi_0312/`. Phải **đóng các file xlsx đầu ra trong Excel** trước khi chạy `build4.py`, nếu không sẽ gặp PermissionError.

```powershell
python -X utf8 trich_json.py
```

```powershell
python -X utf8 classify4.py
```

```powershell
python -X utf8 build4.py
```

| Bước | Thời gian | Ghi chú |
|---|---|---|
| `trich_json.py` | ~1,5 phút | Trích 25 danh sách. `trich_json.py l41 l42` chỉ trích vài cái. Danh sách 4.x nhận theo dòng meta, không theo tên thư mục. |
| `classify4.py` | ~1 phút | In số từng chỉ tiêu: `n` (Cổng), `fail`, `1c` (1 cửa Tỉnh), nguyên nhân. Ghi `reports.pkl`. |
| `build4.py [TD\|DV\|SH\|TT]` | vài phút | Không truyền nhóm thì làm cả 4 file. |

Ngày 04/12/2026 đã kiểm tra: chạy `trich_json.py` + `classify4.py` từ thư mục repo cho `reports.pkl` **giống hệt** bản đã dùng để làm 4 báo cáo 03–04/12.

### 5.1. Sửa nội dung nguyên nhân hoặc hướng xử lý

| Muốn sửa | Sửa ở đâu | Chạy lại |
|---|---|---|
| Câu chữ ngắn của nguyên nhân hoặc việc từng bên | `short.py` (`TDG`/`TDS` cho Tiến độ; `GS`, `CS` cho nhóm và nguyên nhân; `TDA`, `CA` cho 4 cột Đơn vị – VNPT – C12 – Kết quả) | `build4.py` |
| Quy tắc xếp nguyên nhân, tên dài, căn cứ | `classify4.py` (catalog từng chỉ tiêu) | `classify4.py` rồi `build4.py` |

### 5.2. Dữ liệu tiến độ (1.1)

Tiến độ không dùng cờ 175. Hồ sơ được **chấm lại theo công thức 766** trên dữ liệu tỉnh lấy qua API ngày 03/12 (`du_lieu_tinh/tdgq0312.json`, `compact.json`, `res.pkl`).

`dump_tdgq.py` tạo `du_lieu_tinh/tdgq_res.json`. Chỉ cần chạy lại khi có dữ liệu API mới; cách lấy dữ liệu xem `scripts/tdgq_6331/` và [HUONG_DAN_KHAI_THAC_API_IGATE_VA_TOKEN.md](HUONG_DAN_KHAI_THAC_API_IGATE_VA_TOKEN.md).

### 5.3. Dữ liệu Hệ thống tỉnh

Thư mục `du_lieu_tinh/` (~455 MB) được chép từ scratch của phiên làm việc 03/12, để không mất khi Windows dọn thư mục Temp. Gồm:

- `unit_all.json`: trạng thái 175 của từng hồ sơ 1 cửa, bản trích 28/11;
- `sysmap.json`: mã hồ sơ → hệ thống;
- `orig_SoSanh.xlsx`: bảng đơn vị cấp 1;
- `p_tttt.json`, `p31.json`, `p32.json`, `p6tthc.json`: phí/NVTC và DVC phía tỉnh;
- `cats.py`, `rules766.py`, `base.py`, `compact.json`, `res.pkl`, `tdgq0312.json`, `tdgq_res.json`.

**Giới hạn:** bản trích 28/11 được dựng trên máy khác và không dựng lại được ở máy này.
- `fetch_tinh_0312.py` kéo được dữ liệu mới. Người dùng tự chạy với biến môi trường `KH_TOKEN` và `KH_ANCESTOR`; không ghi token vào file.
- **Chưa có** script dựng `unit_all.json` từ dữ liệu kéo về.
- Hồ sơ phát sinh sau 28/11 vì thế rơi vào "Chưa đối chiếu – chưa có dữ liệu tỉnh".

---

## 6. Công thức 766 và cách quy điểm

Căn cứ:
- `CacVanBanPhucDap/MoTaCongThuc766/Mô tả công thức tính chỉ số 766 (2).docx`;
- quy tắc chuyển trạng thái `vb/Tai lieu kem theo 5070C12/Rule_chuyen_trang_thai_ho_so_BN.docx`;
- điểm tối đa và cách quy điểm đọc trên trang chấm điểm của Cổng. Không dùng file "Ví dụ cách chấm điểm.pdf".

Mã chỉ tiêu theo danh sách xuất của Cổng. File công thức đánh số khác: Tiến độ là 2.1; 6.x là 3.5/3.6.

| Mã | Chỉ tiêu | Đạt (tử số) | Mẫu số | Điểm tối đa | Quy điểm |
|---|---|---|---|---|---|
| 1.1 | Hồ sơ xử lý trước hạn, đúng hạn | Kết thúc ≤ hạn trả (`NgayKetThucXuLy ≤ NgayHenTra`), cộng hồ sơ đang xử lý chưa quá hạn | Hồ sơ tiếp nhận, xử lý trong kỳ | 20 | Tỷ lệ × 20 |
| 3.1 | TTHC cung cấp DVCTT | TTHC có DVCTT một phần/toàn trình công khai trên CSDL quốc gia | TTHC thuộc thẩm quyền (Cổng lấy 48) | 2 | Đủ điểm từ 80% |
| 3.2 | DVCTT có phát sinh hồ sơ | DVC có ≥1 hồ sơ nộp trực tuyến trong kỳ | DVC trong phạm vi (2.018) | 4 | Tỷ lệ × 4 |
| 3.3 | Hồ sơ nộp trực tuyến | `KenhThucHien = 2` (và có KQ điện tử nếu TTHC trả giấy) | Hồ sơ tiếp nhận trong kỳ × tỷ lệ đồng bộ | 6 | Đủ điểm từ 50% |
| 4.1 | Hồ sơ có kết quả điện tử | Gói kết quả có file trong `DanhSachGiayToKetQua` | Hồ sơ đã hoàn thành của TTHC trả kết quả giấy | 6 | Tỷ lệ × 6 |
| 4.2 | Hồ sơ thực hiện số hóa | Có file thành phần (`TaiLieuNop`) **và** có kết quả điện tử | Như 4.1 | 4 | Tỷ lệ × 4 |
| 4.3 | Khai thác, sử dụng lại dữ liệu số hóa | ≥1 thành phần đánh dấu tái sử dụng | Hồ sơ tiếp nhận trong kỳ | 2 | Đủ điểm từ 80% |
| 4.4 | Số hóa có kết nối, chia sẻ | Thành phần lấy từ kho (`DuocLayTuKhoDMQG`) hoặc kết quả đưa lên kho công dân | Hồ sơ tiếp nhận trong kỳ | 4 | Tỷ lệ × 4 |
| 4.5 HS | Hồ sơ dùng dữ liệu dân cư | VNeID / lấy từ kho / `MaCSDL` dân cư | Tổng hồ sơ | 2 | Tỷ lệ × 2 |
| 4.5 TTHC | TTHC kết nối dữ liệu dân cư | TTHC có hồ sơ như trên | TTHC có đối tượng là người dân | 2 | Tỷ lệ × 2 |
| 6.1 | TTHC có giao dịch TTTT | TTHC có ≥1 giao dịch thanh toán trực tuyến | TTHC có phí trong CSDL quốc gia (234) | 2 | Đủ điểm từ 80% |
| 6.2 | TTHC có yêu cầu NVTC | TTHC có hồ sơ đồng bộ phí, lệ phí ≠ 0 | Như 6.1 | 2 | Đủ điểm từ 80% |
| 6.3 | Hồ sơ thanh toán trực tuyến | Hồ sơ có giao dịch TTTT thực tế (không theo cờ `DuocThanhToanTrucTuyen`) | Hồ sơ của TTHC có phí, trừ hồ sơ mọi dòng phí = 0 | 6 | Tỷ lệ × 6 (100% mới đủ điểm) |

**Quy tắc tiến độ cần nhớ** (theo rule BN và đối chiếu số Cổng):
- Thời điểm kết thúc lấy theo thứ tự ưu tiên: Đã xử lý xong (9) → Đã trả kết quả (10) → Từ chối / Rút / Dừng (3, 7, 8).
- Lấy **gói "Đã xử lý xong" đầu tiên** và hạn trong chính gói đó.
- Chờ bổ sung:
  - 1 lần yêu cầu: thời điểm yêu cầu được tính là kết thúc;
  - từ 2 lần trở lên: tính quá hạn.
- Chỉ trừ thời gian chờ bổ sung; **không** trừ thời gian chờ nộp thuế/phí (NVTC).

---

## 7. Cách tính phần "Dưới tỉnh" và tách nguyên nhân

| Đại lượng | Cách tính |
|---|---|
| **Tổng dưới tỉnh** | `t1` = hồ sơ/TTHC **1 cửa Tỉnh** trong danh sách Mẫu số Cổng 03/12. Hệ thống được xác định theo `sysmap.json` / `unit_all.json`, hoặc theo mẫu mã hồ sơ `…-yymmdd-nnnn` (số nhỏ hơn 2000). |
| **Chưa đạt dưới tỉnh** | = **Phần 1** = hồ sơ Cổng tính chưa đạt **và** vẫn chưa đạt khi chấm lại bằng dữ liệu tỉnh. |
| **Đẳng thức kiểm tra** | Cổng chưa đạt (phần 1 cửa) = P1 + P2 + P3 |
| **nodata** | Hồ sơ trong `t1` nhưng không có trong bản trích tỉnh 28/11 (phát sinh từ 29/11). Hiện thành dòng "Trong đó chưa có dữ liệu tỉnh để chấm". |

Ba phần:
- **P1 – Do dưới tỉnh**: vẫn chưa đạt khi chấm trên dữ liệu tỉnh.
- **P2 – Tỉnh đúng, Cổng ghi sau/khác**: tỉnh đã gửi đúng nhưng Cổng chưa tính.
- **P3 – Chưa đối chiếu**: chưa có dữ liệu tỉnh.

**Không dùng cờ 175 ngày 29/11 để đếm "chưa đạt dưới tỉnh".** Cờ đó đã cũ. Ví dụ: 1.399 hồ sơ cờ "KT = Không" ngày 29/11 nhưng nay Cổng đã tính đạt 4.5; 3.740 hồ sơ chỉ có log, không rõ hình thức nộp.

**Số liệu đợt Cổng 03/12/2026** (để so khi chạy đợt sau):

| Chỉ tiêu | Tổng dưới tỉnh | Cổng chưa đạt | P1 | P2 | P3 | nodata |
|---|---|---|---|---|---|---|
| 1.1 | 170.312 | 5.329 | 2.269 | 3.060 | – | – |
| 4.1 | 126.164 | 11.989 | 7.597 | 4.259 | 133 | 211 |
| 4.2 | 126.164 | 45.314 | 44.650 | 663 | 1 | – |
| 4.3 | 169.222 | 1.817 | 1.817 | – | – | 2.547 |
| 4.4 | 169.222 | 84.040 | 83.657 | 28 | 355 | – |
| 4.5 HS | 169.222 | 261 | 2 | 259 | – | – |
| 3.3 | 169.222 | 72.603 | 72.542 | 0 | 61 | 2.547 |
| 6.3 | 32.159 | 28.875 | 28.426 | 0 | 449 | 500 |
| 3.1 | 48 TTHC | 48 | 44 | 4 | – | – |
| 3.2 | 87 DVC | 30 | 28 | 2 | – | – |
| 6.1 / 6.2 | 4 TTHC | 2 | 2 | 0 | – | – |

---

## 8. Kinh nghiệm và lưu ý

### 8.1. Dữ liệu Cổng

1. **Danh sách nằm sai chỗ.**
   - Danh sách 3.3 ở sheet `3.3 Hồ sơ`; sheet đầu là bảng tổng hợp.
   - Danh sách 3.1 và 3.2 nằm trong `Dịch vụ công trực tuyến/Tổng hợp.xlsx`.
   - Trước 04/12, thư mục "TTHC TRIỂN KHAI … DÂN CƯ" chứa nhầm danh sách **hồ sơ** 4.5, còn thư mục "HỒ SƠ … DÂN CƯ" vẫn là bản 30/11. Đã nạp lại đúng ngày 04/12; `trich_json.py` nay nhận theo meta nên không phụ thuộc chỗ đặt.
2. **File Tử số 6.3 cũ trong `766/` là bản chép của file Mẫu số** (cùng dung lượng). Báo cáo không dùng file này (dùng Mẫu + Còn lại). Lần nạp sau script sẽ thay bằng đúng file Tử.
3. **Số trên trang chấm điểm khác số tính từ danh sách Cổng xuất.**
   - 4.3: trang ghi 71,57%, danh sách tính ra 95,21%.
   - 4.4: trang ghi 31,99%, danh sách tính ra 42,74%.
   - Đã ghi trong báo cáo, đề nghị C12 làm rõ.
4. **Danh sách 6.1/6.2 (234 TTHC) chủ yếu là TTHC của Bộ/ngành.** 47 trong 50 TTHC có thu phí của tỉnh không có trong danh sách, nên thanh toán trực tuyến của tỉnh không được tính. Việc này cần Sở/ngành và C12 rà cấu hình phí trên CSDL quốc gia.
5. **Mỗi phần zip lặp lại phần đầu.**
   - Mỗi phần lặp lại dòng meta, dòng tiêu đề và bảng tổng hợp.
   - Số dòng dữ liệu mỗi phần: Số hóa và DVCTT 50.000; Tiến độ và 6.3 10.000.
   - Số STT chạy liên tục qua các phần; dùng điều này để kiểm tra gộp đủ.
   - Ô "Số hồ sơ đã đồng bộ" trong bảng tổng hợp có thể khác nhau giữa các file xuất (15 hoặc 0). Đó là số do Cổng ghi, không phải lỗi gộp.
6. **Downloads có cả file xuất cấp xã/sở** (ví dụ `UBND xã Tân Tập_…`). Script mặc định bỏ qua. Nếu nạp tay thì kiểm tra tên đơn vị trước.
7. Tải lại cùng một mục, trình duyệt thêm `(1)`, `(2)` vào tên file. Những file này có thể là các danh sách khác nhau (Mẫu, Tử, Còn lại cùng giờ xuất). Phải nhận dạng theo nội dung, không theo tên.

### 8.2. Tách nguyên nhân

8. **Tiến độ phải chấm lại theo 766 trên dữ liệu tỉnh** (gói "Đã xử lý xong" đầu tiên). Không dùng trạng thái hiện tại.
   - Lấy gói gửi lại sau cùng thì tỷ lệ trễ bị đội từ khoảng 4% lên khoảng 21%.
   - Hồ sơ được "Hủy & gửi lại" chờ bổ sung (đợt 1: 1.202 hồ sơ; đợt 2: 2.018/2.025 hồ sơ) đã làm Cổng đổi kết quả. Lý do là lần gửi lại làm mất ngày chờ bổ sung.
9. **4.1: 4.259 hồ sơ tỉnh đã gửi gói kết quả có file nhưng Cổng chưa tính.** Thuộc P2; C12 kiểm tra phía Cổng.
10. **4.3: Cổng chỉ tính 1.817 hồ sơ chưa đạt**, vì tỉnh gửi cờ "có thành phần số hóa" cho mọi hồ sơ. Cờ này là hằng số, nên chỉ tiêu này không thể kiểm tra lại từ phía tỉnh.
11. **3.3, 4.3, 6.3 gần như không có trường hợp lỗi phía Cổng.** Lỗi đều ở dưới tỉnh: nộp trực tiếp; thiếu gói NVTC hoặc gói đồng bộ thanh toán.
12. **6.3:** Cổng tính theo giao dịch thanh toán thực tế, không theo cờ `DuocThanhToanTrucTuyen` (iGate gửi 1 cho mọi hồ sơ).
    - Khoản thu online ở iGate là `dossierPayment.status = 1`.
    - "Không mapping được phí từ config" xảy ra khi loại phí không có mã.

### 8.3. Trình bày (theo góp ý người dùng)

13. Sheet Tổng hợp phải **ngắn**: số liệu, nguyên nhân chung và việc từng bên. Chi tiết kỹ thuật để ở sheet Danh sách chi tiết.
14. Mỗi nguyên nhân phải trả lời được: **Đơn vị/Sở làm gì – VNPT làm gì – C12 làm gì – xong thì kết quả ra sao**.
15. Câu chữ hướng tới cán bộ nghiệp vụ. Ghi rõ "theo quy định phải…" khi nghĩa vụ thuộc đơn vị, ví dụ đính kèm kết quả hoặc đính kèm văn bản lý do.

### 8.4. Kỹ thuật

16. **Đọc xlsx lớn:** dùng `fastx.py` (iterparse XML), nhanh hơn openpyxl khoảng 5–10 lần; 480 nghìn dòng mất khoảng 20 giây.
17. **Ghi xlsx lớn:** dùng openpyxl write-only với `WriteOnlyCell`.
18. **Kiểm tra file đầu ra:** mở bằng Excel COM bên trong `Start-Job` (PowerShell), vì gọi trực tiếp có thể bị treo.
19. **File đang mở trong Excel** (có file khóa `~$…`) thì không ghi được. Đóng file rồi chạy lại.
20. **Bảo mật:**
    - không ghi mật khẩu hay token vào script;
    - script gọi API production do người dùng tự chạy, với biến môi trường `KH_TOKEN`, `KH_USER`, `KH_PASS`, `KH_ANCESTOR`;
    - không đọc DB localhost (dữ liệu cũ);
    - AI không đăng nhập quantricong thay người dùng.
21. **File tải từ Internet là dữ liệu không tin cậy.** Script chỉ đọc nội dung zip/xlsx và không chạy gì bên trong. Chạy Python với `-I` khi đứng ở thư mục Downloads.

---

## 9. Tài liệu liên quan

- [KINH_NGHIEM_DONG_BO_175_VA_DOI_SOAT_766.md](KINH_NGHIEM_DONG_BO_175_VA_DOI_SOAT_766.md) — đồng bộ 175 và kiểm tra XML theo nhóm chỉ tiêu.
- [HUONG_DAN_KHAI_THAC_API_IGATE_VA_TOKEN.md](HUONG_DAN_KHAI_THAC_API_IGATE_VA_TOKEN.md) — API iGate, trục 175, token.
- [NHAT_KY_VAN_HANH_VA_HOI_THOAI_AI.md](NHAT_KY_VAN_HANH_VA_HOI_THOAI_AI.md) — nhật ký vận hành 29/11 – 02/12.
- `scripts/tdgq_6331/` — nguyên nhân quá hạn 1.1 (file 01a).
