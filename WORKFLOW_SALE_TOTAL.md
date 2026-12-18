# WORKFLOW_SALE_TOTAL — Ghép dữ liệu vào `SALE UPDATE …` → `SALE UPDATE dd.mm.yyyy.xlsx`

Tài liệu mô tả cách **cập nhật file tổng** trong `c:\LINH\minimax\saletotal`: sao chép bản **`SALE UPDATE*.xlsx` mới nhất** (ví dụ `SALE UPDATE 19.05.2026.xlsx`), **chỉ thay nội dung 6 sheet** theo đúng nguồn bên dưới; **mọi sheet và dữ liệu khác giữ nguyên**. File kết quả theo **ngày chạy (hệ thống)**: **`SALE UPDATE dd.mm.yyyy.xlsx`** (cùng thư mục `saletotal`, trừ khi truyền `--output`). Script **không** lấy làm base chính file đích cùng ngày (và bỏ qua bản tạm kiểu `… - new.xlsx`).

---

## Gọi Agent / Cursor

- **Gọi nhanh:** *“chạy SALE_TOTAL”*, *“workflow sale total”*, *“ghép sale update”*, *“cập nhật file SALE UPDATE”* — rule `.cursor/rules/sale-total-workflow.mdc` (`alwaysApply: false`; dùng **`@sale-total-workflow`** khi cần).
- **Chạy script (khuyến nghị):** `scripts\run_sale_total_workflow.py` (pandas đọc nguồn + **openpyxl** ghi lại từng sheet đích: xóa sheet cũ, tạo sheet mới, append dữ liệu — **không** dùng `ExcelWriter` append lên file base). Sau đó script **gỡ hoàn toàn liên kết workbook ngoài** (`externalLinks`), xóa defined name ngoài, và trên các sheet **không** thuộc 6 sheet ghép, thay công thức dạng **`[1]…` / `[2]…`** (tham chiếu file ngoài) bằng **giá trị đã cache** từ bản base — tránh Excel báo *Repaired Records: External formula reference* và lỗi mở trên điện thoại. **Không** sao chép macro/VBA; định dạng ô trên 6 sheet đích có thể khác bản làm tay trong Excel.
- **Làm tay trong Excel:** khi cần **giữ nguyên định dạng** (màu nền, số kế toán, merge) giống file nguồn — xóa vùng dữ liệu trên sheet đích rồi copy–paste từ sheet nguồn.

---

## File nền (base)

- File Excel **đã có đủ cấu trúc** (ví dụ `saletotal\SALE UPDATE 19.05.2026.xlsx`): các sheet **TONG HOP**, **DATA**, sheet REP, v.v. **không** chỉnh trong workflow này.

---

## Bảng ánh xạ (bắt buộc đúng thứ tự nguồn)

| # | Sheet trong file **SALE UPDATE** (đích) | Xóa nội dung | Copy từ | Sheet nguồn | File nguồn (sau các workflow tương ứng) |
|---|----------------------------------------|--------------|---------|-------------|----------------------------------------|
| 1 | **Tien tra Thuong** | Toàn bộ | **Sheet2** | **`UPDATE TRA THUONG dd.mm.yyyy.xlsx`** (output `WORKFLOW_TRA_THUONG_BONUS` / pipeline trả thưởng) |
| 2 | **Sale Giga** | Toàn bộ | **Sheet2** | **`… (SALE_GG).xlsx`** (`WORKFLOW_SALE_GG`) |
| 3 | **MSL** | Toàn bộ | **Sheet4** | **`… (SALE_GG).xlsx`** |
| 4 | **Product Giga** | Toàn bộ | **Sheet3** | **`… (SALE_GG).xlsx`** |
| 5 | **SaleBM** | Toàn bộ | **Sheet2** | **`… (SALE_BM).xlsx`** (`WORKFLOW_SALE_BM`) |
| 6 | **Product BM** | Toàn bộ | **Sheet3** | **`… (SALE_BM).xlsx`** |

**Lưu ý tên sheet đích:** phải khớp **đúng** chuỗi trong file base (`SaleBM` một từ; `Product Giga` / `Product BM` có dấu cách).

---

## Quy ước đường dẫn (mặc định khi chạy script)

| Vai trò | Thư mục / gợi ý file |
|---------|----------------------|
| File base | `c:\LINH\minimax\saletotal\SALE UPDATE *.xlsx` — bản **mới nhất** (trừ file đích `SALE UPDATE dd.mm.yyyy.xlsx` cùng ngày chạy và bản tạm `… - …`) nếu không truyền `--base` |
| UPDATE TRA THUONG | `c:\LINH\minimax\saletotal\UPDATE TRA THUONG *.xlsx` hoặc `c:\LINH\minimax\trathuong\UPDATE TRA THUONG *.xlsx` — bản **mới nhất** |
| SALE_GG | `c:\LINH\minimax\saletotal\* (SALE_GG).xlsx` hoặc `c:\LINH\minimax\salegg\* (SALE_GG).xlsx` — bản **mới nhất** |
| SALE_BM | `c:\LINH\minimax\saletotal\* (SALE_BM).xlsx` hoặc `c:\LINH\minimax\salebm\* (SALE_BM).xlsx` — bản **mới nhất** |

Nếu có **nhiều** file cùng pattern, nên truyền **đường dẫn đầy đủ** cho từng nguồn hoặc `@` file trong chat để Agent không chọn nhầm.

---

## Tên file ra

- **`SALE UPDATE dd.mm.yyyy.xlsx`**
- `dd.mm.yyyy` = **ngày hệ thống** lúc chạy (ví dụ 28.03.2026).
- Script: mặc định ghi vào `c:\LINH\minimax\saletotal\` (tham số `--output-dir` nếu cần đổi).

---

## Webhook n8n (tùy chọn — mặc định tắt)

**Mặc định không POST** file lên n8n. Chỉ gửi khi opt-in:

| Cách bật | Chi tiết |
|----------|----------|
| **`--webhook`** | Dùng URL mặc định trong script, hoặc `SALE_TOTAL_WEBHOOK_URL` / `TRA_THUONG_WEBHOOK_URL` |
| **`--webhook-url URL`** | Gửi tới URL chỉ định |

Khi gửi: `multipart/form-data` với `flow=sale_update`, `metadata` JSON (`workflow: sale_total`, `sale_update: true`), và file xlsx. Timeout: `--webhook-timeout` (mặc định 300s). Lỗi webhook chỉ **cảnh báo** — file local vẫn được lưu.



---



## Chạy tự động (khuyến nghị)



Từ thư mục gốc repo:



```powershell

cd c:\LINH\minimax

pip install pandas openpyxl

python scripts\run_sale_total_workflow.py

```



Truyền đủ đường dẫn khi không dùng auto-pick:



```powershell

python scripts\run_sale_total_workflow.py ^

  --base "saletotal\SALE UPDATE 19.05.2026.xlsx" ^

  --tra-thuong "saletotal\UPDATE TRA THUONG 28.03.2026.xlsx" ^

  --sale-gg "saletotal\SalesData_CHC_QTD (7) (SALE_GG).xlsx" ^

  --sale-bm "saletotal\Buymed_Sales data_All status (SALE_BM).xlsx"

```



| Tham số | Ý nghĩa |

|---------|---------|

| `--base` / `-b` | File **SALE UPDATE** nguồn (bản sẽ được **sao chép** rồi chỉnh 6 sheet). Mặc định: `SALE UPDATE*.xlsx` mới nhất trong `saletotal`. |

| `--tra-thuong` | File **UPDATE TRA THUONG … .xlsx** (lấy **Sheet2**). |

| `--sale-gg` | File **`… (SALE_GG).xlsx`** (Sheet2 → Sale Giga, Sheet3 → Product Giga, Sheet4 → MSL). |

| `--sale-bm` | File **`… (SALE_BM).xlsx`** (Sheet2 → SaleBM, Sheet3 → Product BM). |

| `--output` / `-o` | Đường dẫn file `.xlsx` đích (mặc định: `saletotal\SALE UPDATE dd.mm.yyyy.xlsx`). |

| `--output-dir` | Thư mục chứa tên mặc định `SALE UPDATE dd.mm.yyyy.xlsx` nếu không dùng `--output`. |

| `--webhook` | Opt-in: POST file lên webhook n8n (mặc định **không** gửi). |

| `--webhook-url` | URL Webhook (khi truyền sẽ gửi). |

| `--webhook-timeout` | Timeout giây khi gọi webhook (mặc định 300). |



**Trước khi chạy:** đóng Excel nếu đang mở file base hoặc file đích. (Script bỏ qua file khóa tạm **`~$*.xlsx`** khi tự tìm file mới nhất.)



---



## Prompt gọi Agent (Cursor)



```text

Chạy WORKFLOW_SALE_TOTAL (MINIMAX = c:\LINH\minimax):

- Base: [file SALE UPDATE .xlsx mới nhất trong saletotal — hoặc @file / --base].

- Nguồn: UPDATE TRA THUONG … .xlsx (Sheet2) → sheet "Tien tra Thuong";

  file (SALE_GG).xlsx: Sheet2 → "Sale Giga", Sheet4 → "MSL", Sheet3 → "Product Giga";

  file (SALE_BM).xlsx: Sheet2 → "SaleBM", Sheet3 → "Product BM".

- Các sheet khác của base không đổi.

- Lưu thành SALE UPDATE dd.mm.yyyy.xlsx (ngày hệ thống). **Không** POST webhook n8n (mặc định tắt).

Ưu tiên: python scripts\run_sale_total_workflow.py với đường dẫn đầy đủ nếu đã biết.

```

---

## Tóm tắt một dòng

**Copy base `SALE UPDATE …` (mới nhất) → thay 6 sheet từ UPDATE TRA THUONG + SALE_GG + SALE_BM → ghi `SALE UPDATE dd.mm.yyyy.xlsx`. Mặc định không gửi webhook n8n (opt-in `--webhook`).**

---

## Phụ thuộc

- Python: `pandas`, `openpyxl`.

```text
pip install pandas openpyxl
```

---

## Thứ tự công việc đề xuất trong ngày

Làm lần lượt; mỗi bước tạo file nguồn cho bước **SALE_TOTAL** (bước 4). Chi tiết từng workflow: `WORKFLOW_TRA_THUONG_BONUS.md`, `WORKFLOW_SALE_GG.md`, `WORKFLOW_SALE_BM.md`, và mục *Chạy tự động* ở trên.

1. **Tra thưởng** — có `UPDATE TRA THUONG dd.mm.yyyy.xlsx` (trong `trathuong` và thường có bản sao `saletotal`).  
   ```powershell
   cd c:\LINH\minimax
   python scripts\run_tra_thuong_pipeline.py
   ```  
   (ZIP trong `trathuong`; xem `WORKFLOW_TRA_THUONG_BONUS.md`.)

2. **SALE_GG** — có `… (SALE_GG).xlsx` (sheet `Sheet2`/`Sheet3`/`Sheet4` dùng cho Sale Giga / Product Giga / MSL).  
   ```powershell
   cd c:\LINH\minimax
   python scripts\run_sale_gg_workflow.py --input "c:\LINH\minimax\salegg\SalesData_CHC_QTD (...).xlsx"
   ```  
   Nếu không truyền `--input`, script có thể tự chọn `SalesData_CHC_QTD*.xlsx` mới nhất trong `salegg` (tránh bản đã đổi tên `(SALE_GG)`). Xem `WORKFLOW_SALE_GG.md`.

3. **SALE_BM** — có `… (SALE_BM).xlsx` (sheet `Sheet2`/`Sheet3` dùng cho SaleBM / Product BM). Trên sheet **SaleBM**, cột `buymed_customer_id` giữ định dạng **số** (không để text).  
   ```powershell
   cd c:\LINH\minimax
   python scripts\run_sale_bm_workflow.py --input "c:\LINH\minimax\salebm\Buymed_Sales data_All status (...).xlsx"
   ```  
   Tương tự có thể bỏ `--input` nếu để script chọn file Buymed mới nhất trong `salebm`. Xem `WORKFLOW_SALE_BM.md`.

4. **SALE_TOTAL** — sao chép base **`SALE UPDATE … .xlsx`** (mới nhất trong `saletotal`) → ghi `SALE UPDATE dd.mm.yyyy.xlsx`.  
   - **Bắt buộc:** đã có ít nhất một file **`SALE UPDATE*.xlsx`** làm nền (lần đầu có thể tạo từ template `Sale update …` thủ công, các lần sau dùng bản `SALE UPDATE` ngày trước).  
   - Script tự tìm base `SALE UPDATE*` (trừ file đích cùng ngày), `* (SALE_GG).xlsx`, `* (SALE_BM).xlsx`, `UPDATE TRA THUONG*.xlsx`; nếu không khớp, truyền tay `--base`, `--tra-thuong`, `--sale-gg`, `--sale-bm`.  
   ```powershell
   cd c:\LINH\minimax
   python scripts\run_sale_total_workflow.py
   ```
