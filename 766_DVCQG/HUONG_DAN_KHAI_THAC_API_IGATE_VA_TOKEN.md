# Hướng dẫn Khai thác Dữ liệu Hệ thống 1 cửa (iGate), Lấy Token & Truy vấn Log Trục 175

Tài liệu kỹ thuật hướng dẫn cách xác thực (lấy & gia hạn Bearer JWT Token), truy vấn dữ liệu hồ sơ/phí/TTHC từ API Hệ thống 1 cửa `iGate Khánh Hòa`, tra cứu gói tin trên trục tích hợp `175`, và kích hoạt đồng bộ lại một cách an toàn, hiệu năng cao.

> **Lưu ý bảo mật:** Không bao giờ lưu cứng mật khẩu, `Authorization: bearer ...`, `NDOP-Secret` hay `apikey` vào mã nguồn hoặc đẩy lên Git. Luôn truyền qua biến môi trường (VD: `KH_TOKEN`) hoặc file cache cục bộ đã chặn trong `.gitignore` (VD: `.dvcqg_token_cache.json`).

---

## 1. Thông tin gốc & Header chuẩn khi gọi API

- **Cổng giao diện Web 1 cửa:** `https://motcua.khanhhoa.gov.vn`
- **API Gateway chính:** `https://api.vpub.khanhhoa.gov.vn`
- **Máy chủ xác thực SSO (Keycloak):** `https://sso.vpub.khanhhoa.gov.vn/auth/realms/digo/protocol/openid-connect/token`

Mọi request JSON tới `api.vpub.khanhhoa.gov.vn` cần truyền kèm header:

```python
headers_json = {
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "vi",
    "Authorization": f"bearer {token}",
    "Origin": "https://motcua.khanhhoa.gov.vn",
    "Referer": "https://motcua.khanhhoa.gov.vn/",
}
```

Với các endpoint nhận XML (đẩy gói trực tiếp hoặc đăng nhập MAPI), dùng `Accept: application/xml` và `Content-Type: application/xml`.

---

## 2. Các cách lấy và tự động gia hạn Token (`Bearer JWT`)

### Cách 1: Lấy Token qua SSO (Keycloak OpenID Connect — Khuyên dùng cho script tự động)
Gửi request `POST` `x-www-form-urlencoded` tới endpoint token của realm `digo`:

```python
import json, urllib.parse, urllib.request

SSO_TOKEN_URL = "https://sso.vpub.khanhhoa.gov.vn/auth/realms/digo/protocol/openid-connect/token"

body = urllib.parse.urlencode({
    "grant_type": "password",
    "username": "<USERNAME>",
    "password": "<PASSWORD>",
    "client_id": "<CLIENT_ID>",
}).encode("utf-8")

req = urllib.request.Request(
    SSO_TOKEN_URL,
    data=body,
    headers={"Content-Type": "application/x-www-form-urlencoded", "Accept": "application/json"},
    method="POST",
)
with urllib.request.urlopen(req, timeout=20) as resp:
    data = json.loads(resp.read().decode("utf-8"))
access_token = data["access_token"]
```

### Cách 2: Đăng nhập qua Adapter MAPI (`/ad/dvcqg175/mapi/login`)
Dùng khi tài khoản sử dụng luồng tích hợp DVCQG 175:

- **Endpoint:** `POST https://api.vpub.khanhhoa.gov.vn/ad/dvcqg175/mapi/login`
- **Headers:** `Content-Type: application/xml`, `Accept: application/xml`, kèm các khóa tích hợp `NDOP-Id`, `NDOP-Secret`, `NDOP-Sender-Id`, `NDOP-Receiver-Id`, `apikey`.
- **Body XML:**
```xml
<?xml version="1.0" encoding="UTF-8"?>
<LoginRequest xmlns="http://dichvucong.gov.vn/api/v1">
    <Username>&lt;MAPI_USERNAME&gt;</Username>
    <Password>&lt;MAPI_PASSWORD&gt;</Password>
</LoginRequest>
```
Token trả về nằm trong thẻ `<Token>...</Token>` (hoặc chuỗi JWT `eyJ...`).

### Cách 3: Lấy nhanh thủ công từ trình duyệt (DevTools)
1. Đăng nhập vào `https://motcua.khanhhoa.gov.vn` trên Chrome/Edge.
2. Mở **DevTools (`F12`) -> tab Network -> Fetch/XHR**, chọn một request bất kỳ gọi về `api.vpub.khanhhoa.gov.vn`.
3. Copy giá trị sau chữ `bearer ` trong Request Header **`Authorization`**, lưu vào biến môi trường `KH_TOKEN` hoặc file `.dvcqg_token_cache.json`.

### Cách kiểm tra hạn Token (`exp`) & tự refresh khi dính HTTP `401`/`403`
JWT gồm 3 phần ngăn bởi dấu `.` (`header.payload.signature`). Có thể giải mã `payload` bằng Base64URL để biết trước thời điểm hết hạn `exp` (Unix timestamp) và tự động đăng nhập lại khi còn dưới `600` giây hoặc khi server trả HTTP `401/403`:

```python
import base64, json, time

def decode_jwt_exp(tok: str) -> int:
    pts = (tok or "").split(".")
    if len(pts) != 3:
        return 0
    padded = pts[1] + "=" * ((4 - len(pts[1]) % 4) % 4)
    return int(json.loads(base64.urlsafe_b64decode(padded)).get("exp", 0))

def is_token_usable(tok: str, buffer_sec: int = 600) -> bool:
    return decode_jwt_exp(tok) > time.time() + buffer_sec
```

---

## 3. Các Endpoint khai thác dữ liệu bên dưới iGate

### 3.1. Tìm kiếm & trích xuất toàn bộ Hồ sơ 1 cửa
- **Endpoint:** `GET https://api.vpub.khanhhoa.gov.vn/pa/dossier/search`
- **Tra cứu 1 hồ sơ theo mã:**
  ```text
  /pa/dossier/search?page=0&size=1&spec=page&code-match=<MA_HO_SO>&isAgencySearch=true
  ```
- **Quét hàng loạt toàn tỉnh theo ngày tiếp nhận (`accepted-from` / `accepted-to` định dạng `dd/mm/yyyy`):**
  ```text
  /pa/dossier/search?page={page}&size=50&spec=page&accepted-from=01%2F06%2F2026&accepted-to=01%2F06%2F2026&ancestor-agency-id=<ANCESTOR_AGENCY_ID>&remove-status=18&isAgencySearch=true&include-actual-payment-method=true&sort=_id,asc
  ```
- **Kinh nghiệm tối ưu khi kéo dữ liệu lớn (>150k hồ sơ):**
  - Chia nhỏ theo **từng ngày (`day_dmy`)** thay vì kéo 1 khoảng thời gian dài để tránh quá tải/timeout và dễ cache theo từng ngày (`cache/days/YYYY-MM-DD.json`).
  - Luôn giữ `sort=_id,asc` (với Spring `spec=page`) để không bị trùng/sót bản ghi khi phân trang.
  - Tham số `remove-status=18` loại bỏ hồ sơ nháp/đã xóa logic trên iGate; `include-actual-payment-method=true` trả kèm hình thức thanh toán thực tế (`actualPaymentMethod`).

### 3.2. Lấy thông tin Phí / Lệ phí của hồ sơ
- **Lấy hàng loạt tối đa `50` hồ sơ/lần (rất nhanh, tránh N+1 query):**
  ```text
  GET https://api.vpub.khanhhoa.gov.vn/pa/dossier-fee/--by-dossiers?dossier-ids={id1},{id2},...
  ```
  - Trả về mảng JSON; tổng phí mỗi hồ sơ tính bằng `sum(float(amount or 0) * float(quantity if quantity is not None else 1))` nhóm theo `item["dossier"]["id"]`.
- **Tra cứu chi tiết 1 hồ sơ đơn lẻ:**
  - **Khuyên dùng (đầy đủ nhất):** `GET /pa/dossier/search?page=0&size=5&spec=page&code-match=<MA_HO_SO>&isAgencySearch=true` — trả đầy đủ `id`, `dossierStatus`, `agency`, `acceptedDate`, `appointmentDate`, `completedDate`, `returnedDate`, `updatedDate`, `accepter`, `additionalRequirementDetail`, `attachment[]`, `extendQNM.tongTien`. *(Lưu ý: `GET /pa/dossier/{dossier_id}` trả HTTP `405 Method Not Allowed` trên gateway hiện hành.)*
  - `GET /pa/dossier-fee-kha/by-dossier/{dossier_id}`
  - `GET /pa/dossier-fee?dossier-id={dossier_id}`

### 3.3. Đối chiếu Báo cáo Tiếp nhận & Trả kết quả (Statistic)
Khi cần rà soát lại các hồ sơ ngoài danh sách `/pa/dossier/search` theo ngày tiếp nhận (VD hồ sơ tiếp nhận trước kỳ nhưng giải quyết trong kỳ):
- **Đếm tổng (`page=0&size=1`):**
  ```text
  GET /pa/dossier-statistic/--statistic-reception-and-result?spec=page&page=0&size=1&start-date=2026-06-01T00:00:00.0Z&to-date=2026-11-28T23:59:59.0Z&is-returned=false&agency-id=<ANCESTOR_AGENCY_ID>
  ```
- **Tải danh sách đầy đủ (chia nhỏ từng cụm 7 ngày để không timeout):**
  ```text
  GET /pa/dossier-statistic/--statistic-reception-and-result-get-all?start-date=2026-06-01T00:00:00.0Z&to-date=2026-06-07T23:59:59.0Z&is-returned=false&agency-id=<ANCESTOR_AGENCY_ID>
  ```

### 3.4. Tra cứu Danh mục Thủ tục hành chính (TTHC) & cấu hình đồng bộ `isSync175`
- **Tìm kiếm / liệt kê TTHC đang mở (`status=1`) hoặc tất cả (`status=-1`):**
  ```text
  GET /bd/procedure/--search?page=0&size=50&spec=page&keyword={keyword}&status=1
  ```
- **Xem chi tiết 1 TTHC theo ID (kiểm tra cấu hình `status`, `isSync175`, `agencyAccept`, `nationCode`):**
  - `GET /pa/procedures/{pid}` (hoặc `GET /procedures/{pid}`)
  - Lưu ý quan trọng: Nếu `status=0` và `isSync175=0`, đây là TTHC đã đóng/chuyển về Hệ thống Bộ -> iGate sẽ chủ động không đẩy đồng bộ lên trục `175`.

---

## 4. Khai thác Log, Trạng thái Hàng đợi & Đẩy lại trên Trục 175

### 4.1. Lấy toàn bộ Log gói tin đã đồng bộ lên 175 (`/logs/completed` và `/logs`)
- **Lấy theo khoảng thời gian & trạng thái (`dossier-status=1`, `9`, `10`...):**
  ```text
  GET https://api.vpub.khanhhoa.gov.vn/integration/dvcqg175/logs/completed?page={pg}&size=500&from-date=2026-06-01T00:00:00&to-date=2026-06-01T23:59:59&dossier-status=1
  ```
  - **Mẹo tốc độ cao:** Chia theo **từng ngày** + `ThreadPoolExecutor(max_workers=8..12)`.
  - Mỗi item có các trường chính: `id`, `dossierCode`, `originalService` (tên API như `KhoiTaoHoSoBN`, `TraKetQuaBN`, `CapNhatTienTrinhXuLyHoSoBN`, `TaoYeuCauThucHienNghiaVuTaiChinhBN`, `DongBoThongTinThanhToanDVC`), `createdDate`, `status`, `status175`, `error`, `message` (chứa XML phản hồi `<ErrorCode>0</ErrorCode>` hoặc `-1`), và **`data`** (toàn bộ XML payload gốc đã gửi đi!).
- **Tra cứu log cho 1 mã hồ sơ cụ thể (cả bảng đã hoàn tất & bảng hiện hành):**
  - `GET /integration/dvcqg175/logs/completed?page=0&size=100&dossier-code=<MA_HO_SO>`
  - `GET /integration/dvcqg175/logs?page=0&size=100&dossier-code=<MA_HO_SO>`

### 4.2. Kiểm tra trạng thái đồng bộ sống (`/logs/state`)
- **Endpoint:**
  ```text
  GET https://api.vpub.khanhhoa.gov.vn/integration/dvcqg175/logs/state?dossier-code=<MA_HO_SO>
  ```
- Dùng để biết iGate đang xếp hàng (`QUEUED`), đã gửi thành công (`SUCCESS`), hay đang báo lỗi gì với mã hồ sơ đó.

### 4.3. Hai cơ chế đẩy đồng bộ lại từ iGate lên DVCQG
1. **Kích hoạt lại hàng đợi đồng bộ chuẩn của iGate (`--sync-by-code`):**
   - **Endpoint:** `POST https://api.vpub.khanhhoa.gov.vn/pa/re-sync-dossier/--sync-by-code?isLGSPHCM=false&resync-type=1&function-sync=0`
   - **Body JSON:** Mảng tối đa **20 mã hồ sơ/lần** (`["H32....-0001", ...]`), trả về `affectedRows`.
   - Giao dịch đi qua worker nền của iGate và có ghi nhận vào `/logs/completed`.

2. **Đẩy trực tiếp gói XML tự dựng/đã chỉnh sửa (`--send-dvcqg`):**
   - **Endpoint:** `POST https://api.vpub.khanhhoa.gov.vn/integration/dvcqg175/mapi/--send-dvcqg`
   - **Body:** Chuỗi XML hoàn chỉnh (đã đổi `<MessageId>` UUID mới và validate bằng `ET.fromstring`).
   - **Cảnh báo quan trọng khi đối soát log 175:** Các giao dịch gửi qua `--send-dvcqg` **KHÔNG tự ghi vào `/integration/dvcqg175/logs/completed`**, nhưng **CÓ ghi vào bảng hiện hành `/integration/dvcqg175/logs`** với `status=4`, `status175=None` và XML phản hồi (`<ErrorCode>0</ErrorCode>` hoặc `-1`) nằm trong trường `message`. Vì vậy:
     - Khi tổng hợp báo cáo đối soát diện rộng, cần lưu log kết quả chạy `--send-dvcqg` và gộp cùng `/logs/completed`.
     - Khi kiểm tra từng hồ sơ (VD xác định mọi `HoSoBoSungId` đang mở), **bắt buộc quét gộp cả `/logs/completed` và `/logs`**, nhận diện thành công theo `status175 == "SUCCESS"` **hoặc** `<ErrorCode>0</ErrorCode>` trong `message`.

### 4.4. Cấu trúc XML chuẩn đã kiểm chứng thực tế qua `--send-dvcqg`
Tham chiếu đầy đủ schema trong [HTTT_GQ_TTHC_Hệ_thống_Giải_quyết_TTHC_V20260828.docx](./HTTT_GQ_TTHC_H%E1%BB%87_th%E1%BB%91ng_Gi%E1%BA%A3i_quy%E1%BA%BFt_TTHC_V20260828.docx). Mọi gói gửi lên đều bọc trong `<Envelope xmlns="http://dichvucong.gov.vn/api/v1"><Content Id="SignedData"><MessageId>UUID</MessageId><UnitCode>...</UnitCode><Service>...</Service><Data>...</Data></Content></Envelope>`:

- **`HuyYeuCauBoSungHoSoBN` (Hủy YCBS):** `<MaHoSo>`, `<TrangThaiHoSo>4</TrangThaiHoSo>`, `<DanhSachHoSoBoSung>` (`<HoSoBoSungId>`, `<TrangThaiBoSung>2</TrangThaiBoSung>`, `<NgayHuyBoSung>yyyyMMddHHmmss</NgayHuyBoSung>`, `<NguoiYeuCauHuyBoSung>`, `<NoiDungHuyBoSung>`, thông tin cán bộ).
- **`TaoYeuCauBoSungHoSoBN` (Tạo YCBS theo ngày gốc):** Clone `<Data>` từ log gốc, cấp UUID mới cho `<HoSoBoSungId>`, đặt `<NgayYeuCauBoSung>` về đúng mốc gốc `yyyyMMddHHmmss` và `<TrangThaiBoSung>2</TrangThaiBoSung>`.
- **`CapNhatTienTrinhXuLyHoSoBN` (`TT=7` Đã hủy / `TT=8` Dừng xử lý / `TT=9` Có kết quả):** `<MaHoSo>`, thông tin người/đơn vị xử lý (`<NguoiXuLy>`, `<SoDinhDanhNguoiXuLy>`, `<PhongBanXuLy>`, `<MaDonViXuLy>`, `<TenDonViXuLy>`), `<ThoiDiemXuLy>`, `<NoiDungXuLy>`, `<TrangThai>`, `<NgayBatDau>`, `<NgayKetThucTheoQuyDinh>`.
  - Với `TT=7`/`8`: kèm `<ThongTinDungXuLy><LyDoDung>...</LyDoDung><GhiChu/><VanBanTuChoi/></ThongTinDungXuLy>`.
  - Với `TT=9`: kèm `<ThongTinTra><HinhThuc>0</HinhThuc><NgayHenTra>...</NgayHenTra><ThanhToanLePhi>1</ThanhToanLePhi></ThongTinTra>`.
- **`TraKetQuaBN` (`TT=10` Đã trả kết quả):** `<MaHoSo>`, thông tin người/đơn vị xử lý, `<NgayTra>`, `<TrangThaiHoSo>10</TrangThaiHoSo>`, `<ThongTinTra>` (có `<NgayKetThucXuLy>`), và các thẻ `<DanhSachGiayToKetQua>` (`<TenGiayTo>`, `<GiayToId>`, `<MaGiayToKetQua>`, `<PhuongThucTaiFile>GET_PUBLIC_URL</PhuongThucTaiFile>`, `<Checksum>`, `<ThuatToanHash>SHA-256</ThuatToanHash>`).
- **Thanh toán trực tuyến (`TaoYeuCauThucHienNghiaVuTaiChinhBN` -> `DongBoThongTinThanhToanBN`):** Yêu cầu NVTC truyền `<SessionID>` và `<DanhSachLePhi>` (`<Gia> > 0`); gói xác nhận thanh toán truyền `<MaHoSo>`, `<DoiTuongThucHien>`, `<CN_ID>` hoặc `<DN_ID>`, `<ThoiDiemXuLy>`, `<TransactionID>`, `<SessionID>`, **`<HinhThucThanhToan>2</HinhThucThanhToan>`** (`2` = Trực tuyến), `<DanhSachThanhToan>` (`<MaDonVi>`, `<NoiDung>`, `<PhiLePhi>` có `<SoTien> > 0`).

---

## 5. Quy tắc vàng khi vận hành & cào dữ liệu
1. **Cache từng bước ra đĩa (`.json` / `.jsonl`) với atomic replace (`.tmp` -> `os.replace`)** để tránh mất dữ liệu giữa chừng khi chạy hàng trăm nghìn bản ghi.
2. **Backoff & Retry thông minh:** Chỉ retry với lỗi mạng, HTTP `429`, `5xx`; **ngừng retry ngay** và gọi hàm refresh token nếu gặp HTTP `401/403`.
3. **Không dùng chung dữ liệu Bộ/Ngành vào tập 1 cửa:** Luôn giữ mã đơn vị (`agency_tree`) và đối chiếu với danh sách hồ sơ thực tế của iGate để tách bạch dữ liệu của Tỉnh với dữ liệu Hệ thống tập trung của các Bộ.
4. **Quy chuẩn chạy batch `--send-dvcqg` an toàn:** Luôn chạy qua 3 cổng `--scan` (cache `.jsonl`) -> `--pilot` (`2–4` hồ sơ mẫu, yêu cầu đạt `100%` `200/0`) -> `--batch` (`50` HS/lượt, `sleep(15)` giữa 2 bước nối tiếp, circuit breaker dừng nếu tỷ lệ lỗi batch `> 30%`).
5. **Thao tác Git trên Windows với tên file dài:** Luôn dùng `git -c core.longpaths=true ...` khi `add`/`commit`/`push` các file báo cáo tiếng Việt dài quá `260` ký tự.
