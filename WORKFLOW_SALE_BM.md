# WORKFLOW_SALE_BM — Buymed sales (9 tỉnh + Bình Chánh) → Sheet1 … Sheet6



Tài liệu tổng hợp các bước xử lý dữ liệu `Buymed_Sales data_All status (...).xlsx`. Kết quả cuối là **một file Excel** gồm **Sheet1** (chi tiết đã lọc và chuẩn hóa, tháng **Q4: `2026-10` + `2026-11` + `2026-12`**), **Sheet2** (tổng theo khách × Import/Local × T10–T12 + cột tổng **`T10` / `T11` / `T12`** + **`Grand Total`** Q4), **Sheet3** (tổng theo `CODE`: Value **`2026-10`/`11`/`12`** + **Grand Total**; khối **Qty** theo tháng + **`Qty Grand Total`**), **Sheet4** (chi tiết copy từ file gốc sau bước 1–4), **Sheet5** (giống Sheet2 — Q4), **Sheet6** (giống Sheet3 — Q4). Tháng chưa có số liệu (**T11/T12** hoặc cột tháng tương ứng) **để 0**. Cột **`invoiced_qty`** **bắt buộc** ở nguồn (Sheet3, Sheet6, Sheet4). **Mặc định không gộp** `SALE Q1 2026 BM.xlsx` (opt-in `--q1-merge`). Script mặc định **chép thêm bản sao** vào **`saletotal`**.



---



## Gọi Agent / Cursor (tương tự `WORKFLOW_TRA_THUONG_BONUS`)



- **Gọi nhanh trong chat (Cursor):** *“chạy SALE_BM”*, *“workflow sale bm”*, *“pipeline Buymed 9 tỉnh”*, *“xuất file SALE_BM”* — rule `.cursor/rules/sale-bm-workflow.mdc` (`alwaysApply: false`; dùng **`@sale-bm-workflow`** khi cần).

- **Chạy script** `scripts/run_sale_bm_workflow.py` trực tiếp trong PowerShell.



---



## Đầu vào



- File nguồn Buymed xuất tháng hiện tại: thường có sheet dữ liệu tên **`Sheet1`** hoặc **`data`** (`buymed_customer_id`, `buymed_province_name`, `buymed_district_name`, `buymed_order_status`, `buymed_invoice_month`, `Import/Local`, `opella_brand`, `opella_gross_sales`, số lượng: **`invoiced_qty`** hoặc alias `invoice_qty`, …). Script **gộp coalesce** thành một cột **`invoiced_qty`**.

- **Gộp Q1 (không mặc định):** chỉ khi truyền **`--q1-merge`** — gộp **`salebm/SALE Q1 2026 BM.xlsx`**. File Q1 **không bị xóa**.



Sau khi script **chạy xong thành công**, file **nguồn** (`--input`) được **xóa**; chỉ còn file **`... (SALE_BM).xlsx`** và bản sao trong **`saletotal`** (mặc định).



---



## Các bước (theo thứ tự)



### Bước 1 — Lọc theo tỉnh (`buymed_province_name`)



Chỉ giữ các dòng thuộc:



- Tỉnh An Giang  

- Tỉnh Bến Tre  

- Tỉnh Long An  

- Tỉnh Tây Ninh  

- Tỉnh Tiền Giang  

- Tỉnh Trà Vinh  

- Thành phố Hồ Chí Minh  

- **Tỉnh Bình Dương**  

- **Tỉnh Đồng Nai**  

- **Tỉnh Lâm Đồng**  



---



### Bước 2 — TP.HCM: chỉ giữ Huyện Bình Chánh (`buymed_district_name`)



- Với `buymed_province_name` = **Thành phố Hồ Chí Minh**: chỉ giữ dòng có `buymed_district_name` = **Huyện Bình Chánh**.  

- Các tỉnh khác: giữ nguyên.



---



### Bước 3 — Phạm vi tháng hóa đơn Q4 năm 2026 (`buymed_invoice_month`)



- **Cột:** `buymed_invoice_month` (dạng **`YYYY-MM`**).  

- **Quy tắc:** **giữ** dòng có tháng **`2026-10` / `2026-11` / `2026-12`**. **Xóa** các dòng tháng khác.

- Sheet2–6 tạo cột tháng Q4 (+ cột tổng **T10/T11/T12** ở Sheet2/5; Grand Total / Qty Grand Total = tổng Q4). Tháng chưa có số liệu → **0**.



---



### Bước 4 — Loại đơn hủy (`buymed_order_status`)



- **Bỏ** mọi dòng có giá trị **`CANCEL`** (không phân biệt hoa thường, sau `trim`).



---



### Bước 5 — Chuẩn hóa `opella_brand`



| Giá trị cũ | → Giá trị mới |

|------------|----------------|

| `BISOLVON KID`, `BISOLVON TAB` | `BISOLVON` |

| `CAL CORBIERE PLUS`, `CAL CORBIERE EXTRA 10ML`, `CAL CORBIERE EXTRA 5ML` | `CAL CORBIERE` |

| `ENTEROGERMINA 2B`, `ENTEROGERMINA 4B` | `ENTEROGERMINA` |

| `PHARMATON VITALITY`, `PHARMATON ESSENT`, `PHARMATON FIZZI` | `PHARMATON` |



---



### Bước 6 — Cột `CODE`



- `CODE` = **`buymed_customer_id`** + **`opella_brand`** (không ký tự phân cách).



---



### Bước 7 — Sheet2 (tổng hợp theo khách hàng)



- **Dòng:** `buymed_customer_id` (định dạng số).  

- **Cột theo thứ tự:**
  1. **Import** × **`2026-10` / `2026-11` / `2026-12`**
  2. **Local** × **`2026-10` / `2026-11` / `2026-12`**
  3. Cột tổng tháng riêng: **`T10` / `T11` / `T12`** (= Import + Local của tháng tương ứng; chưa có số liệu → **0**)
  4. **`Grand Total`** = tổng Q4 (= T10 + T11 + T12)



---



### Bước 8 — Sheet3 (tổng hợp theo `CODE`, Q4)



- **Dòng:** mỗi `CODE` một dòng.  

- **Value:** cột **`2026-10`**, **`2026-11`**, **`2026-12`** + **`Grand Total`** (Q4; tháng trống → **0**).  

- **Qty:** cột **`Qty 2026-10`**, **`Qty 2026-11`**, **`Qty 2026-12`** + **`Qty Grand Total`**.



---



### Bước 9 — Sheet4 (chi tiết copy từ file gốc)



- Phạm vi dòng: bước 1–4 (không chuẩn hóa brand).  

- Cột: `buymed_customer_id`, `opella_product_name`, `invoiced_qty`, `opella_gross_sales`, `buymed_invoice_date` (dd/mm/yyyy), `Import/Local`.



---



### Bước 10 — Sheet5 (giống Sheet2, Q4)



- Cùng cấu trúc Sheet2: Import/Local × **`2026-10`/`11`/`12`** + **T10/T11/T12** + **Grand Total** Q4 (tháng trống → **0**).



---



### Bước 11 — Sheet6 (giống Sheet3, Q4)



- Cùng cấu trúc Sheet3: Value **`2026-10`/`11`/`12`** + Grand Total; Qty theo tháng + Qty Grand Total (tháng trống → **0**).



---



## Chạy tự động (khuyến nghị)



```powershell

cd c:\LINH\minimax

pip install pandas openpyxl

python scripts\run_sale_bm_workflow.py --input "salebm\Buymed_Sales data_All status (2026.07.10).xlsx"

```



**Mặc định không gộp Q1.** Opt-in: thêm `--q1-merge`.



| Tham số | Ý nghĩa |

|---------|---------|

| `--input` / `-i` | File `.xlsx` nguồn (bắt buộc). |

| `--output` / `-o` | File kết quả (mặc định `... (SALE_BM).xlsx`). |

| `--source-sheet` | Sheet nguồn (mặc định `Sheet1`). |

| `--q1-merge` | Opt-in: gộp `SALE Q1 2026 BM.xlsx` (mặc định **không** gộp). |

| `--q1-merge-path` | Đường dẫn file Q1 khi dùng `--q1-merge`. |

| `--saletotal-dir` | Thư mục bản sao (mặc định `saletotal`). |

| `--no-saletotal-copy` | Không chép bản sao vào `saletotal`. |



File ra: **Sheet1–Sheet6**. Bản sao vào **`saletotal`**. Sau đó **xóa** `--input`.



---



## Prompt gọi Agent (Cursor)



```text

Chạy workflow SALE_BM theo WORKFLOW_SALE_BM.md:
File nguồn Buymed: [...].
Không gộp Q1 (mặc định). Lọc 9 tỉnh (An Giang, Bến Tre, Long An, Tây Ninh, Tiền Giang, Trà Vinh, Bình Dương, Đồng Nai, Lâm Đồng) + TP.HCM chỉ Huyện Bình Chánh; giữ buymed_invoice_month ∈ 2026-10/11/12 (Q4); bỏ CANCEL; chuẩn hóa brand; CODE; Sheet2/5: Import/Local × 2026-10/11/12 + T10/T11/T12 + Grand Total Q4 (tháng trống → 0); Sheet3/6: Value/Qty 2026-10/11/12 + Grand Total; Sheet4 chi tiết.
Chạy: python scripts\run_sale_bm_workflow.py --input "..."

```



---



## Tóm tắt một dòng



**Export Buymed → lọc tỉnh/Bình Chánh → tháng Q4 (`2026-10`..`12`) → bỏ `CANCEL` → `... (SALE_BM).xlsx` (Sheet2/5: Import/Local × tháng + T10/T11/T12 + Grand Total Q4; Sheet3/6: cột tháng Q4 + Grand Total; tháng trống → 0) + bản sao `saletotal` → xóa `--input`. Không gộp Q1 mặc định.**



---



## Phụ thuộc



```text

pip install pandas openpyxl

```
