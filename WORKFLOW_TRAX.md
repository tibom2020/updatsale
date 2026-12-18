# Workflow: Trax export → `UPDATE TRAX dd.mm.yyyy.xlsx` (thư mục `trax`)

**Thư mục làm việc:** `c:\LINH\minimax\trax` — đặt file **export Trax** (`data - …xlsx`) và workbook mẫu **`UPDATE TRAX*.xlsx`** vào đây; sau khi chạy script, trong `trax` **chỉ giữ một file** **`UPDATE TRAX dd.mm.yyyy.xlsx`**. **Không** chép kết quả vào `saletotal` (khác pipeline Tra thưởng / SALE_TOTAL).

## Mạch công việc đã làm (theo thời gian)

1. **Nguồn:** file export Trax dạng `data - yyyy-mm-ddTHHmmss.xlsx` (hoặc tên tương tự), sheet **`Export`** — có các cột gồm **`Store Number`**, **`RPC Actual`**, **`MSL Actual`**, **`MSL Target`**, **`Primary Actual`**, **`Primary Target`**, …  
2. **(Tuỳ chọn — trên bản export):** tạo thêm **`Sheet1`** với 4 cột:  
   - **`Store Number`**: giữ nguyên (tham chiếu hoặc copy từ `Export`).  
   - **`RPC Actual`**: giữ nguyên.  
   - **`Perfect Store Actual`** = **`MSL Actual` + `Primary Actual`**.  
   - **`Perfect Store Target`** = **`MSL Target` + `Primary Target`**.  
   Có thể dùng **công thức** trên sheet `Export` (ví dụ `='Export'!J2+'Export'!N2`) **chỉ khi** file vẫn giữ sheet `Export` trong cùng workbook; nếu sau đó chỉ cần gộp vào `UPDATE TRAX`, nên ghi **giá trị số** để tránh phụ thuộc sheet khác.  
3. **File đích cố định:** workbook **`UPDATE TRAX`** (bản mẫu đã có sẵn các sheet **`Sheet2`**, **`DANH SACH`**, **`RPC`**, **`Sheet1`** — nội dung sheet khác **không đổi**).  
4. **Ghi đè `Sheet1`:** **xóa toàn bộ nội dung** đang có trên **`Sheet1`** của `UPDATE TRAX`, rồi **copy nguyên bảng** từ `Sheet1` của bản export (hoặc tính lại từ `Export` với đúng 4 cột trên) sang **`Sheet1`** — đảm bảo cột:  
   `Store Number` | `RPC Actual` | `Perfect Store Actual` | `Perfect Store Target`.  
5. **Lưu & đặt tên:** lưu thành **`UPDATE TRAX dd.mm.yyyy.xlsx`** (ví dụ chạy ngày 30/03/2026 → `UPDATE TRAX 30.03.2026.xlsx`).  
6. **Dọn `trax`:** **xóa mọi file và thư mục con khác** trong `c:\LINH\minimax\trax` (file `data - …`, bản `UPDATE TRAX` ngày cũ, thư mục tạm …) — **chỉ còn** file **`UPDATE TRAX dd.mm.yyyy.xlsx`**.  
7. **Webhook n8n (script):** POST file **`UPDATE TRAX dd.mm.yyyy.xlsx`** lên Webhook (multipart: **`flow`** = text **`trax`** + `metadata` JSON + `file`) — dùng **IF** trên n8n tách khỏi `tra_thuong` / `sale_update`. **Không** có bước chép `saletotal`.  
8. **Lỗi Excel “Repair / External formula reference”:** script mặc định **gỡ** part **`xl/externalLinks`** và rels / `[Content_Types]` tương ứng sau khi lưu; **`Sheet1`** chỉ ghi **giá trị** (không công thức workbook ngoài).

---

Tài liệu này mô tả **toàn bộ quy trình** để bạn **lặp lại** hoặc gọi Agent. Bạn có thể:

- **Gọi nhanh trong chat (Cursor):** *“update TRAX”*, *“chạy workflow Trax”*, *“làm UPDATE TRAX”* — Agent có rule `.cursor/rules/trax-workflow.mdc` và được hướng dẫn **tự chạy** `scripts\run_trax_pipeline.py` khi gặp các cụm đó (hoặc `@trax-workflow` nếu rule không auto-apply).  
- **Dán prompt** ở mục *“Prompt gọi Agent”* cuối file khi cần chỉ rõ `--data` / `--template`.

---

## Điều kiện cần

| Thành phần | Ghi chú |
|------------|---------|
| File export Trax | Đặt trong **`c:\LINH\minimax\trax`**, định dạng **`.xlsx`**, có sheet **`Export`** với đủ cột: `Store Number`, `RPC Actual`, `MSL Actual`, `MSL Target`, `Primary Actual`, `Primary Target`. |
| File mẫu `UPDATE TRAX` | Workbook đã có sẵn **`Sheet2`**, **`DANH SACH`**, **`RPC`**, **`Sheet1`** — chỉ **thay nội dung `Sheet1`**, các sheet khác **giữ nguyên**. |
| Python 3 (khi chạy script/Agent) | `pandas`, `openpyxl` — đọc `Export`, tính cột, ghi đè `Sheet1`, lưu tên theo ngày. |
| Đóng file trước khi ghi | Nếu Excel/Cursor đang mở file trong `trax`, có thể **Permission denied** hoặc không xóa được file cũ — nên **đóng** rồi chạy lại. |
| Mạng + n8n | Để **gửi file qua webhook:** workflow n8n **Active**, máy có internet. Lỗi webhook chỉ in **cảnh báo** — file local vẫn lưu. |

---

## Luồng xử lý (theo thứ tự)

### Bước 1 — Chuẩn bị file export

- Copy file export Trax vào **`c:\LINH\minimax\trax`** (ví dụ `data - 2026-03-30T051524.977.xlsx`).  
- Kiểm tra sheet **`Export`**: hàng đầu là tiêu đề, từ hàng 2 là dữ liệu cửa hàng.

### Bước 2 — Tạo bảng 4 cột (trên export hoặc suy ra khi ghi `UPDATE TRAX`)

Cột kết quả (mỗi dòng tương ứng một dòng `Export` sau header):

| Cột | Quy tắc |
|-----|---------|
| **Store Number** | Giá trị cột **`Store Number`** trên `Export`. |
| **RPC Actual** | Giá trị cột **`RPC Actual`** trên `Export`. |
| **Perfect Store Actual** | **`MSL Actual` + `Primary Actual`** (ô trống / không phải số → coi **0** khi cộng, nếu cần). |
| **Perfect Store Target** | **`MSL Target` + `Primary Target`** (cùng quy tắc số). |

*(Mapping cột chuẩn trên `Export` trong ví dụ đã dùng: `Store Number` = E, `RPC Actual` = G, `MSL Actual` = J, `MSL Target` = K, `Primary Actual` = N, `Primary Target` = O — nếu export đổi thứ tự cột, Agent phải map theo **tên cột**, không cứng vị trí.)*

### Bước 3 — Mở `UPDATE TRAX`, xóa sạch `Sheet1`

- Mở workbook **`UPDATE TRAX …xlsx`** (bản mẫu hoặc bản ngày trước — sẽ được lưu thành tên mới ở bước 5).  
- Chọn **`Sheet1`**: **xóa toàn bộ** nội dung ô đang dùng (hoặc xóa hết giá trị từ hàng 1 đến hết vùng dữ liệu cũ) để không còn dữ liệu / công thức cũ.

### Bước 4 — Ghi bảng 4 cột vào `Sheet1`

- Dòng 1: tiêu đề **`Store Number`**, **`RPC Actual`**, **`Perfect Store Actual`**, **`Perfect Store Target`**.  
- Từ dòng 2: điền **toàn bộ dòng** đã tính ở bước 2 (khuyến nghị **giá trị số/chữ**, không để công thức tham chiếu workbook ngoài).  
- **Không** chỉnh sửa **`Sheet2`**, **`DANH SACH`**, **`RPC`** trừ khi có yêu cầu khác.

### Bước 5 — Lưu với tên theo ngày hôm nay

- Lưu file vào **`c:\LINH\minimax\trax`** với tên:  
  **`UPDATE TRAX dd.mm.yyyy.xlsx`**  
  (`dd.mm.yyyy` = ngày chạy trên máy, ví dụ `30.03.2026`).

### Bước 6 — Dọn thư mục `trax`

- **Xóa** mọi **file** và **thư mục con** khác trong `c:\LINH\minimax\trax` (file `data - …`, `UPDATE TRAX` ngày cũ, thư mục tạm …).  
- **Chỉ giữ lại** **`UPDATE TRAX dd.mm.yyyy.xlsx`** vừa tạo.  
- Nếu Windows báo file đang dùng: đóng Excel/Cursor đang mở file đó, rồi xóa tay phần còn lại hoặc chạy lại script.

### Bước 7 — Gửi file qua Webhook n8n (script tự động)

Sau khi lưu file xlsx (và gỡ `externalLinks` mặc định), script gửi **POST** `multipart/form-data` tới Webhook n8n (cùng kiểu với Tra thưởng):

| Phần form | Nội dung |
|-----------|----------|
| **`flow`** | Text **`trax`**. |
| **`metadata`** | JSON UTF-8, gồm: `workflow`, `flow`, `filename`, và **`sheet2_preview`**: `{ "text": "<chuỗi preview nhiều dòng>", "reps": [ { "rep", "achive_rpc", "achive_ps" } ] }` — số **achive_*** là giá trị ô Sheet2 (float hoặc `null`). |
| **`file`** | Một part nhị phân duy nhất: **`UPDATE TRAX dd.mm.yyyy.xlsx`**. |

**HTTP headers** (tuỳ chọn, phân nhánh): `X-MM-Flow`, `X-MM-Workflow`, `X-MM-Filename`.

**Lưu ý n8n:** Có thể xuất hiện thêm binary phụ từ field text/json tùy phiên bản — phần **file Excel** luôn là field tên **`file`**; JSON đọc từ **`metadata`** (parse chuỗi nếu cần).

**Console:** script vẫn **in preview** (cùng nội dung với `sheet2_preview.text`) khi chạy.

- **URL mặc định (Test):** `https://3a5f4vjop.tino.page/webhook-test/cursor-to-zalo` — dùng khi **Listen for test event** trên n8n.  
- **Production:** **`--webhook-production`** (URL `…/webhook/cursor-to-zalo`) hoặc **`TRAX_WEBHOOK_URL`** / **`--webhook-url`**.  
- **Ghi đè URL:** biến môi trường **`TRAX_WEBHOOK_URL`** hoặc **`--webhook-url "..."`** (ưu tiên hơn `--webhook-production`).  
- **Tắt webhook:** **`--no-webhook`**.  
- **Timeout:** **`--webhook-timeout`** (giây, mặc định 300).  
- Webhook lỗi: script in cảnh báo, **không** fail toàn pipeline.

**Lưu ý Sheet2:** Nếu Sheet2 là pivot, giá trị trong file có thể là **cache lần mở Excel trước** — nếu cần đúng số sau khi đổi `Sheet1`, mở file trong Excel → **Refresh All** → lưu, rồi gửi webhook (hoặc chạy lại pipeline sau khi đã refresh tay).

**Lưu ý:** Pipeline Trax **không** chép file vào **`saletotal`**.

### Bước 8 — Làm sạch external link (mặc định trong script)

- Script gỡ **`xl/externalLinks`**, cập nhật **`workbook.xml.rels`** và **`[Content_Types].xml`**. Tắt bằng **`--no-strip-external-links`** nếu cần debug.

---

## Cách chạy tự động (khuyến nghị)

Đặt vào **`c:\LINH\minimax\trax`**:

1. File export **`data - …xlsx`** (có sheet **`Export`** đủ cột).  
2. Ít nhất một file mẫu **`UPDATE TRAX*.xlsx`** (có **`Sheet2`**, **`DANH SACH`**, **`RPC`**, **`Sheet1`**).

Đóng Excel/IDE đang mở file trong `trax`, rồi:

```powershell
cd c:\LINH\minimax
pip install pandas openpyxl
python scripts\run_trax_pipeline.py
```

Tuỳ chọn:

```powershell
python scripts\run_trax_pipeline.py --data "c:\LINH\minimax\trax\data - 2026-03-30T051524.977.xlsx" --template "c:\LINH\minimax\trax\UPDATE TRAX 27.3.2026.xlsx"
```

| Tham số | Ý nghĩa |
|---------|---------|
| `--work-root` | Thư mục `trax` (mặc định `c:\LINH\minimax\trax`). |
| `--data` | File `data - *.xlsx` (mặc định: **mới nhất** trong `work-root`). |
| `--template` | File `UPDATE TRAX*.xlsx` mẫu (mặc định: **mới nhất** trong `work-root`; nếu chỉ còn bản cùng ngày vẫn dùng làm mẫu). |
| `--no-webhook` | Không POST n8n. |
| `--webhook-url` | URL webhook (mặc định: `TRAX_WEBHOOK_URL`, không set thì **webhook-test** trong script). |
| `--webhook-production` | Dùng URL Production (`…/webhook/cursor-to-zalo`) thay vì **webhook-test** mặc định. |
| `--webhook-timeout` | Timeout giây (mặc định 300). |
| `--no-strip-external-links` | Không gỡ `externalLinks` sau khi lưu. |

**Tóm tắt script:** đọc **`Export`** → tính 4 cột → mở mẫu → xóa sạch **`Sheet1`** → ghi giá trị → lưu **`UPDATE TRAX dd.mm.yyyy.xlsx`** → **gỡ external links** → **POST webhook**: **`flow`** + **`metadata`** (JSON có **`sheet2_preview`**) + **`file`** (mặc định **test URL**) → **xóa mọi file/thư mục khác** trong `trax` (**không** chép `saletotal`).

---

## Prompt gọi Agent (Cursor)

```text
Chạy workflow Trax theo WORKFLOW_TRAX.md:
- Thư mục: c:\LINH\minimax\trax
- File export: [đường dẫn file data - …xlsx trong trax, hoặc “file mới nhất”]
- Bản UPDATE TRAX mẫu: [đường dẫn nếu không phải bản UPDATE TRAX*.xlsx hiện có trong trax]

Thực hiện:
1) Từ sheet Export: Store Number, RPC Actual giữ nguyên; Perfect Store Actual = MSL Actual + Primary Actual; Perfect Store Target = MSL Target + Primary Target (NaN/ô trống xử lý an toàn khi cộng).
2) Mở workbook UPDATE TRAX, xóa hết nội dung Sheet1 cũ, ghi đủ bảng 4 cột lên Sheet1 (ưu tiên giá trị, không để công thức workbook ngoài). Giữ nguyên Sheet2, DANH SACH, RPC.
3) Lưu thành UPDATE TRAX dd.mm.yyyy.xlsx (ngày hôm nay).
4) Xóa mọi file và thư mục con khác trong trax, chỉ giữ UPDATE TRAX dd.mm.yyyy.xlsx.
5) Gỡ externalLinks trong xlsx; POST webhook `flow` + `metadata` (JSON `sheet2_preview`) + `file`; preview in console. URL mặc định webhook-test. Không chép saletotal.
```

---

## Tóm tắt một dòng

**`data - *.xlsx` (`Export`) + mẫu `UPDATE TRAX*.xlsx` → ghi `Sheet1` → lưu `UPDATE TRAX dd.mm.yyyy.xlsx` → gỡ external links → POST webhook-test (`flow`, `metadata` + Sheet2 preview, `file`) → dọn `trax` (không `saletotal`).**
