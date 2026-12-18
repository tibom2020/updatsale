# Workflow: Xử lý báo cáo trả thưởng (ZIP trong `trathuong` → `UPDATE TRA THUONG dd.mm.yyyy.xlsx` trong `trathuong`)

**Thư mục làm việc:** `c:\LINH\minimax\trathuong` — đặt file **ZIP** vào đây khi chạy; sau khi script **hoàn thành**, ZIP và thư mục giải nén bị **xóa**, chỉ còn file **`UPDATE TRA THUONG dd.mm.yyyy.xlsx`** trong thư mục này.

## Mạch công việc đã làm (theo thời gian)

1. **Giải nén** file ZIP vào thư mục cùng tên.  
2. **Đổi tên** file `.xls` → `UPDATE TRA THUONG 27.3.xls`.  
3. **Chuyển** `.xls` sang bản xlsx tạm trong thư mục giải nén (xử lý nội bộ).  
4. **Xử lý dữ liệu:** xóa 3 cột đầu; Remark: chứa **CALCIUM** → toàn ô **`LOCAL`**; chứa **ENTEROGERMINA** → toàn ô **`IMPORT`** (nếu cùng ô có cả hai → **`ALL`**); xóa cột từ `Status` đến hết; **`RemainAmount` = 0 → thay bằng `RemainFOC`**; xóa `Area`, `Regional`, `TotalQtyFOC`, `PaidFOC`, `RemainFOC`.  
5. **Ghép `CodeRep.xlsx`:** inner join `CustCode`, xóa dòng không khớp; cột **REP** cuối file, **chỉ text** (không công thức).  
6. **Định dạng:** `RemainAmount` (kế toán); `Remark`: `LOCAL` nền xanh nhạt, `IMPORT` nền đỏ nhạt, `ALL` nền vàng nhạt.  
7. **Sheet2:** bảng tổng hợp theo **`CustCode`**: cột **`IMPORT`** / **`LOCAL`** / **`ALL`** (tổng `RemainAmount` theo Remark), **`Grand Total`** = IMPORT + LOCAL + ALL; ô giá trị **0** để **trống**; sắp xếp `CustCode` tăng dần; cột số dùng cùng kiểu format kế toán như `RemainAmount`.  
8. **Chỉnh sửa sau:** REP luôn là text (không VLOOKUP trong file).  
9. **Webhook n8n (tùy chọn — mặc định tắt):** chỉ POST khi opt-in `--webhook` hoặc `--webhook-url`. Multipart: **`flow`** (text) + `metadata` JSON + `file`; **`flow` = `tra_thuong`**.  
10. **Dọn dẹp (script):** xóa **ZIP** và **thư mục giải nén**; chỉ giữ file xlsx chuyển đổi trong `trathuong` (+ bản sao trong `saletotal`).

---

Tài liệu này mô tả **toàn bộ quy trình** trên để bạn **lặp lại** hoặc gọi Agent/script. Bạn có thể:

- **Gọi nhanh trong chat (Cursor):** chỉ cần nhắc kiểu *“update trả thưởng nhé”*, *“chạy tra thưởng”*, *“làm workflow bonus”* — Agent trong project này có rule `.cursor/rules/tra-thuong-bonus-workflow.mdc` (`alwaysApply: true`) và được hướng dẫn **tự chạy** script khi gặp các cụm đó. Nếu bạn muốn **không** nạp rule mỗi phiên: đặt `alwaysApply: false` trong file rule và khi cần gõ `@tra-thuong` / chọn rule trong Cursor.  
- **Gọi Agent** và dán nội dung mục *“Prompt gọi Agent”* ở cuối file (khi cần mô tả đặc biệt), hoặc  
- **Chạy script** `scripts/run_tra_thuong_pipeline.py` trực tiếp trong PowerShell.

---

## Điều kiện cần

| Thành phần | Ghi chú |
|------------|---------|
| File ZIP | Copy vào **`c:\LINH\minimax\trathuong`** (ví dụ `Zip_2026-Mar-28-154731.zip`); bên trong thường có file `.xls` (ví dụ `BonusPaymentReport.xls`). |
| `CodeRep.xlsx` | Mặc định script: **`c:\LINH\minimax\CodeRep.xlsx`** (gốc repo). Có thể truyền `--code-rep` nếu bạn để bản copy trong `trathuong`. Sheet `Sheet1`, cột **CustCode** + **REP**. |
| Python 3 | `pandas`, `openpyxl`, **`lxml`** — nhiều báo cáo có đuôi `.xls` nhưng thực chất là **HTML** (bảng web); `read_html` cần `lxml`. |
| Tuỳ chọn | `python-calamine` hoặc `xlrd` nếu file `.xls` là **nhị phân** thật; Excel (Windows) là bước cuối khi script không đọc được. |
| Mạng + n8n | **Mặc định không gửi webhook.** Opt-in `--webhook` hoặc `--webhook-url`. Khi gửi: workflow n8n phải **Active**, máy có internet. Lỗi webhook chỉ in **cảnh báo** — file local vẫn được lưu. |

---

## Luồng xử lý (theo thứ tự)

### Bước 1 — Giải nén ZIP

- ZIP nằm trong **`c:\LINH\minimax\trathuong`** (khi chạy script mặc định).  
- Giải nén vào thư mục con **cùng tên file ZIP** (bỏ đuôi `.zip`), ví dụ:  
  `trathuong\Zip_2026-Mar-28-154731.zip` → `trathuong\Zip_2026-Mar-28-154731\`.

### Bước 2 — Đổi tên file nguồn

- Đổi tên file `.xls` trong thư mục vừa giải nén thành:  
  **`UPDATE TRA THUONG 27.3.xls`**

### Bước 3 — Chuyển sang `.xlsx` (bước trung gian)

- Đọc `UPDATE TRA THUONG 27.3.xls` và chuyển sang định dạng xlsx thật (file tạm trong thư mục giải nén, không phải tên kết quả cuối).

### Bước 4 — Chỉnh sửa bảng dữ liệu (pandas)

1. **Xóa 3 cột đầu:** `OrderID`, `SupplierCode`, `SupplierName`.
2. **Cột `Remark`** (không phân biệt hoa thường, thay **toàn bộ nội dung ô**):  
   - Có **ENTEROGERMINA** → **`IMPORT`**.  
   - Có **CALCIUM** (và không áp dụng dòng trên) → **`LOCAL`**.  
   - Cùng một ô có cả hai từ khóa → **`ALL`**.
3. **Xóa từ cột `Status` đến hết** (gồm cả `Status`):  
   `Status`, `Uploader`, `UploadDate`, `ID`, `OrderID2`, `FOC`, `Qty`, `SoID`, `SONumber`, `Amount`, `FOCCode`, `CreatedDate`, `LastModifiedDate`.

### Bước 5 — Thay RemainAmount = 0 bằng RemainFOC, rồi xóa thêm cột

- **Trước khi xóa cột:** dòng nào có **`RemainAmount` = 0** (hoặc trống) → gán **`RemainAmount` = `RemainFOC`** của dòng đó.
- Sau đó xóa **`Area`**, **`Regional`**, **`TotalQtyFOC`**, **`PaidFOC`**, **`RemainFOC`**.

### Bước 6 — Ghép `CodeRep`, lọc dòng, định dạng, cột REP

1. **Inner join** `CustCode` với `CodeRep.xlsx` (cột `REP`).  
   - Các dòng **không khớp** (tương đương `#N/A` khi VLOOKUP) → **xóa nguyên hàng**.
2. Cột **`REP`** đặt **cuối cùng**, giá trị là **text** (tên REP), **không để công thức** — map trực tiếp từ `CustCode` ↔ `CodeRep`.
3. **`RemainAmount`:** format số  
   `_(* #,##0_);_(* (#,##0);_(* "-"??_);_(@_)`
4. **`Remark`:**  
   - **`LOCAL`** → nền xanh nhạt (`#D9EAD3`)  
   - **`IMPORT`** → nền đỏ nhạt (`#F4CCCC`)  
   - **`ALL`** → nền vàng nhạt (`#FFF2CC`)

5. **Sheet2 (`Sheet2`):** pivot theo khách — mỗi dòng một **`CustCode`**, cột **`IMPORT`** / **`LOCAL`** / **`ALL`** là **tổng `RemainAmount`** của các dòng chi tiết có `Remark` tương ứng (CALCIUM→LOCAL, ENTEROGERMINA→IMPORT, cả hai→ALL). **`Grand Total`** = IMPORT + LOCAL + ALL (theo từng `CustCode`). Giá trị **0** không ghi số (ô trống). Thứ tự cột: `CustCode` | `IMPORT` | `LOCAL` | `ALL` | `Grand Total`.

### Bước 7 — Lưu file kết quả (thư mục `trathuong` + bản sao `saletotal`)

- Lưu **bản chính** vào **`c:\LINH\minimax\trathuong`**, tên theo **ngày hệ thống**:  
  **`UPDATE TRA THUONG dd.mm.yyyy.xlsx`**  
  Ví dụ chạy ngày 28/03/2026 → `UPDATE TRA THUONG 28.03.2026.xlsx`.  
- **Bản sao** (cùng tên file) được script chép thêm vào **`c:\LINH\minimax\saletotal`**.  
- File gồm **hai sheet:** **`Sheet1`** (chi tiết đã xử lý + REP), **`Sheet2`** (tổng theo `CustCode` như trên).

### Bước 8 — Webhook n8n (tùy chọn — mặc định tắt)

**Mặc định không POST** file lên n8n. Chỉ gửi khi opt-in:

| Cách bật | Chi tiết |
|----------|----------|
| **`--webhook`** | Dùng URL mặc định trong script, hoặc `TRA_THUONG_WEBHOOK_URL` |
| **`--webhook-url URL`** | Gửi tới URL chỉ định |

Khi gửi: **POST** `multipart/form-data` tới Webhook n8n:

| Phần form | Nội dung |
|-----------|----------|
| **`flow`** | Chuỗi text **`tra_thuong`** |
| **`metadata`** | JSON: `{"workflow":"tra_thuong_bonus","flow":"tra_thuong","filename":"<tên file xlsx>"}` |
| **`file`** | Nội dung nhị phân **`UPDATE TRA THUONG dd.mm.yyyy.xlsx`** |

- **Timeout:** `--webhook-timeout` (giây, mặc định 300).  
- Lỗi webhook: **cảnh báo** trên stderr — file local vẫn được lưu.

Bước này (nếu bật) chạy **trước** bước xóa ZIP / thư mục giải nén.

### Bước 9 — Dọn dẹp sau khi pipeline thành công (script tự động)

- **Xóa** file **ZIP** đã dùng và **toàn bộ thư mục giải nén** (cùng tên ZIP, không đuôi `.zip`).  
- Trong **`trathuong`** chỉ còn **file chuyển đổi** `UPDATE TRA THUONG dd.mm.yyyy.xlsx` (và các file kết quả khác nếu bạn tự để thêm). Bản sao trong **`saletotal`** không bị xóa.  
- Nếu không xóa được (file đang mở, quyền): script in **cảnh báo** nhưng vẫn coi pipeline **thành công**.

---

## Thiết lập workflow trên n8n (nhận file → tuỳ ý gửi Zalo / lưu Drive)

Dưới đây là cách cấu hình **một workflow n8n** để Webhook nhận đúng định dạng mà script gửi, rồi bạn nối thêm node Zalo / Telegram / Google Drive tùy nhu cầu.

### 1. Tạo workflow và bật Webhook

1. Trong n8n: **Workflows** → **Add workflow**.  
2. Kéo node **Webhook** (Trigger).  
3. Cấu hình node **Webhook**:  
   - **HTTP Method:** `POST`  
   - **Path:** đặt path khớp URL bạn dùng (ví dụ nếu Production URL là `.../webhook/cursor-to-zalo` thì path là `cursor-to-zalo`).  
   - **Authentication:** nên bật (Header Auth hoặc Basic) nếu URL public — tránh người lạ POST file vào.  
4. **Lưu** workflow và bật **Active** (góc phải). n8n sẽ hiển thị **Production URL** và (khi mở editor) **Test URL**.  
   - URL dạng **`/webhook-test/...`** thường chỉ nhận request khi bạn **Listen for test event** trong editor — phù hợp thử nghiệm.  
   - Khi chạy thật từ Cursor/script, nên dùng **Production URL** (`/webhook/...`) và workflow **Active**.

### 2. Kiểm tra dữ liệu vào

1. Trong node Webhook, chạy **Listen for test event**, rồi chạy một lần `python scripts\run_tra_thuong_pipeline.py` (hoặc gửi POST thủ công).  
2. Trong output của Webhook bạn sẽ thấy:  
   - **`json` / body:** thường có các field form; phần **`metadata`** có thể nằm trong `body` tùy phiên bản n8n.  
   - **Binary:** file Excel thường ở property tên **`file`** (đúng tên field form script gửi).  
3. Nếu không thấy binary: mở **Options** của Webhook, thử bật tùy chọn liên quan **binary / raw** (tên tuỳ bản n8n) hoặc thêm node **Move Binary Data** để đổi tên property cho node sau dễ dùng.

### 2b — Tên file trên Zalo: tránh `data1_20260329….xlsx`

Trên Zalo, file đính kèm đôi khi hiện tên kiểu **`data1_YYYYMMDDHHmmss.xlsx`** vì node gửi lấy **tên property binary** (`data0`, `data1`…) + timestamp, **không** dùng tên gốc từ multipart.

**Cách xử lý:** chèn một node **Code** (hoặc **Function**) **giữa Webhook và Send Message**, gán lại **`fileName`** cho đúng object binary mà bạn đang đính kèm (ví dụ `data1` hoặc `file` — mở tab **Binary** của Webhook để xem đúng tên key).

Ví dụ **Code** (JavaScript), chạy **một lần cho mỗi item** — ưu tiên tên từ field **`metadata`** mà script Python gửi (JSON có `filename`), nếu không có thì dùng **ngày hệ thống** theo format giống file pipeline (`dd.MM.yyyy`):

```javascript
const item = $input.first();
const bin = item.binary;
if (!bin) return [item];

// Đổi 'data1' thành đúng key bạn thấy trên Webhook (file / data0 / data1 …)
const key = bin.file ? 'file' : Object.keys(bin).find((k) => /^data\d+$/.test(k)) || Object.keys(bin)[0];
if (!key || !bin[key]) return [item];

let fileName = null;
try {
  const raw = item.json?.metadata ?? item.json?.body?.metadata;
  if (typeof raw === 'string') fileName = JSON.parse(raw).filename;
  else if (raw && raw.filename) fileName = raw.filename;
} catch (_) {}

if (!fileName) {
  const { DateTime } = require('luxon');
  fileName = `UPDATE TRA THUONG ${DateTime.now().setZone('Asia/Ho_Chi_Minh').toFormat('dd.MM.yyyy')}.xlsx`;
}

bin[key] = { ...bin[key], fileName };

return [{ json: item.json, binary: { [key]: bin[key] } }];
```

Sau đó ở node **Send Message**, phần đính kèm vẫn trỏ đúng **binary property** đó (`data1` hoặc `file`). Nhiều phiên bản Zalo node sẽ lấy **`fileName`** để đặt tên file người nhận thấy.

**Tuỳ chọn:** nếu node Zalo có ô **File Name** / **Attachment name** (expression), có thể gõ trực tiếp:  
`UPDATE TRA THUONG {{ $now.format('dd.MM.yyyy') }}.xlsx`  
(hoặc `{{ JSON.parse($json.metadata).filename }}` nếu `metadata` là chuỗi JSON trên `json`).

### 3. Nối node xử lý (ví dụ)

- **Lưu file:** node **Write Binary File** (self-host) hoặc **Google Drive** / **Dropbox** upload — map binary `file` vào input upload.  
- **Gửi Zalo:** tùy kênh bạn dùng (Zalo Official Account, Zalo Bot API, v.v.). Trong n8n có community node hoặc **HTTP Request** gọi API Zalo; thường cần **access token** OA và endpoint gửi file/tin nhắn theo tài liệu Zalo. Map nội dung file từ **`$binary.file`** (hoặc tên binary sau khi Move).  
- **Thông báo nhẹ:** node **Telegram** / **Slack** gửi kèm caption lấy từ `metadata.filename` (parse JSON nếu `metadata` nằm trong body dạng chuỗi).

### 4. Phản hồi cho client (tuỳ chọn)

- Trong **Webhook**, phần **Respond**: có thể chọn **When Last Node Finishes** và node cuối trả JSON `{ "ok": true }` để script/Python nhận HTTP 200 rõ ràng.  
- Script hiện tại chỉ cần **HTTP 2xx** là coi như thành công.

### 5. Bảo mật và vận hành

- URL webhook lộ ra trong repo/máy local có thể bị lạm dụng — **đổi path**, bật **auth** trên Webhook, hoặc chỉ dùng URL production có secret trong query/header.  
- Có thể ghi đè URL bằng **`TRA_THUONG_WEBHOOK_URL`** trên máy chạy script (không cần sửa code).

---

## Cách chạy tự động (khuyến nghị)

**Quy ước:** copy file ZIP vào **`c:\LINH\minimax\trathuong`**. Giữ **`CodeRep.xlsx`** ở **`c:\LINH\minimax\CodeRep.xlsx`** (mặc định script) hoặc truyền `--code-rep`.

Chỉ cần (ZIP = file `.zip` **mới sửa gần nhất** trong `trathuong`):

```powershell
cd c:\LINH\minimax
pip install pandas openpyxl lxml
python scripts\run_tra_thuong_pipeline.py
```

Hoặc chỉ rõ ZIP (vẫn nên nằm trong hoặc trỏ tới file trong `trathuong`):

```powershell
python scripts\run_tra_thuong_pipeline.py --zip "c:\LINH\minimax\trathuong\Zip_2026-Mar-28-154731.zip"
```

- **`--clean`:** xóa sạch thư mục giải nén trùng tên trước khi giải nén — **đóng** mọi file Excel/IDE đang mở trong thư mục đó.
- Nếu file kết quả **`UPDATE TRA THUONG dd.mm.yyyy.xlsx` đang mở**, script có thể ghi **`UPDATE TRA THUONG dd.mm.yyyy - pipeline.xlsx`**; đóng file rồi chạy lại.

Tham số:

| Tham số | Ý nghĩa |
|---------|---------|
| `--work-root` | Thư mục **trathuong** (mặc định: `c:\LINH\minimax\trathuong`): chứa ZIP, thư mục giải nén, file kết quả có ngày. |
| `--zip` | Đường dẫn ZIP (mặc định: **newest** `*.zip` trong `--work-root`). |
| `--code-rep` | `CodeRep.xlsx` (mặc định: `c:\LINH\minimax\CodeRep.xlsx`). |
| `--clean` | Xóa sạch thư mục giải nén trùng tên trước khi giải nén. |
| `--saletotal-dir` | Thư mục bản sao kết quả (mặc định: `c:\LINH\minimax\saletotal`). |
| `--no-saletotal-copy` | Không chép bản sao vào `saletotal`. |
| `--webhook` | Opt-in: POST file lên webhook n8n (mặc định **không** gửi). |
| `--webhook-url` | URL Webhook (khi truyền sẽ gửi). |
| `--webhook-timeout` | Timeout giây khi gọi webhook (mặc định 300). |

Script: giải nén vào **`{work-root}\{tên_zip}\`** → xử lý → lưu **`UPDATE TRA THUONG dd.mm.yyyy.xlsx`** vào **`work-root`** → **chép cùng tên** vào **`saletotal`** (mặc định) → **không POST webhook** (mặc định; opt-in `--webhook`) → **xóa ZIP + thư mục giải nén** (chỉ giữ file xlsx kết quả trong `work-root`).

---

## Prompt gọi Agent (Cursor)

Khi cần Agent chạy lại **trọn gói** (không dùng script), bạn copy và chỉnh đường dẫn ZIP / `CodeRep`:

```text
Chạy workflow Tra thưởng Bonus theo WORKFLOW_TRA_THUONG_BONUS.md:
ZIP trong c:\LINH\minimax\trathuong [hoặc đường dẫn ZIP cụ thể]. Thực hiện đủ bước trong file workflow: lưu xlsx, chép saletotal, **không** gửi webhook n8n (mặc định tắt), xóa ZIP và thư mục giải nén, chỉ giữ file chuyển đổi trong trathuong.
Remark: CALCIUM → LOCAL; ENTEROGERMINA → IMPORT (cùng ô có cả hai → ALL). RemainAmount = 0 thì thay bằng RemainFOC; sau đó xóa thêm cột TotalQtyFOC, PaidFOC, RemainFOC (cùng Area, Regional). Tạo Sheet2: CustCode, IMPORT, LOCAL, ALL, Grand Total (tổng RemainAmount theo Remark; 0 để trống).
Lưu kết quả vào c:\LINH\minimax\trathuong và chép bản sao vào c:\LINH\minimax\saletotal (cùng tên UPDATE TRA THUONG + ngày dd.mm.yyyy).
CodeRep.xlsx: c:\LINH\minimax\CodeRep.xlsx (mặc định) hoặc đường dẫn tôi chỉ định.
```

---

## Tóm tắt một dòng

**ZIP trong `trathuong` → xử lý → lưu `UPDATE TRA THUONG dd.mm.yyyy.xlsx` + bản sao `saletotal` → mặc định không POST webhook n8n (opt-in `--webhook`) → xóa ZIP và thư mục giải nén (chỉ giữ file chuyển đổi).**
