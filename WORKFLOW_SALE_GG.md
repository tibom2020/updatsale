# WORKFLOW_SALE_GG — CHC sales (`SalesData_CHC_QTD`) → Sheet1 / Sheet2 / Sheet3 / Sheet4 / Sheet5



Tài liệu mô tả pipeline tương tự **WORKFLOW_SALE_BM**, áp dụng cho:

- Form hiện tại: **`data….xlsx`** / **`data (n).xlsx`**, sheet **`Export`** (mặc định script tự chọn file `data*` mới nhất trong `salegg`).
- Form cũ: **`SALE DATA ….xlsx`**, sheet **`Export`** (cột thêm TerritoryID / REP / DM / RSM / Batch — **giữ** trong Sheet1 nếu có).
- Legacy: **`SalesData_CHC_QTD (...).xlsx`**, sheet **`qryExportCHC_MTD`** hoặc tên theo ngày.

**Mặc định không gộp** `SALE Q1 2026.xlsx` (opt-in `--q1-merge` nếu cần). Kết quả là **một file Excel** gồm **Sheet1** (chi tiết đã lọc, tháng **`2026-10` + `2026-11` + `2026-12`** — Q4), **Sheet2** (pivot khách × Import/Local × T10–T12 + cột tổng **`T10` / `T11` / `T12`** + **`Grand Total`** Q4), **Sheet3** (tổng theo `CODE`: Value **`2026-10`/`2026-11`/`2026-12`** + **Grand Total**, sau đó **Qty** theo tháng + **Qty Grand Total**), **Sheet4** (tổng theo `CODE_1`), **Sheet5** (chi tiết copy từ file gốc sau lọc — **giữ mọi ProductGroup**). Tháng chưa có số liệu (**T11/T12** hoặc cột tháng tương ứng) **để 0**. Script mặc định **chép bản sao** vào **`saletotal`**. Sau khi chạy thành công: **xóa** nguồn legacy `SalesData_CHC_QTD*`; **giữ** form **`data…`** / **`SALE DATA …`**.



---



## Ánh xạ cột (tương đương Buymed)



| Khái niệm (như SALE_BM) | Cột trong file GG |

|-------------------------|-------------------|

| `buymed_customer_id` | **CustomerID** |

| `buymed_province_name` | **ProvinceName** |

| `buymed_district_name` | **DistrictName** |

| `buymed_invoice_month` | Tạo từ **Year** + **Month** (dạng `YYYY-MM`, ví dụ `2026-10`) |

| `Import/Local` | **Team** |

| `opella_brand` | **ProductGroup** |

| `opella_gross_sales` | **Value** |



Tên tỉnh trong file GG dùng **tiếng Anh không có** prefix “Tỉnh” (ví dụ `Ho Chi Minh`, `An Giang`). Huyện Bình Chánh trong dữ liệu xuất hiện dạng **`Huyen Binh Chanh`**.



---



## Gọi Agent / Cursor (tương tự `WORKFLOW_SALE_BM`)



- **Gọi nhanh:** *“chạy SALE_GG”*, *“workflow sale gg”*, *“pipeline CHC QTD”* — rule `.cursor/rules/sale-gg-workflow.mdc` (`alwaysApply: false`; dùng **`@sale-gg-workflow`** khi cần).

- **Prompt đầy đủ:** mục *Prompt gọi Agent* ở cuối file.

- **Script:** `scripts/run_sale_gg_workflow.py`.



---



## Đầu vào



- Form hiện tại: **`data….xlsx`** / **`data (n).xlsx`**, sheet **`Export`**. Không truyền `--input` → script lấy **file `data*` mới nhất** trong `salegg`. **Không xóa** sau khi chạy.
- Form cũ: **`SALE DATA ….xlsx`**, sheet **`Export`** (truyền `--input` nếu cần). **Không xóa** sau khi chạy.
- Legacy: **`SalesData_CHC_QTD (...).xlsx`**, sheet **`qryExportCHC_MTD`** hoặc tên theo ngày — script tự nhận sheet. Sheet `check` (nếu có) bỏ qua. File legacy bị **xóa** sau pipeline thành công.
- **Gộp Q1 (không mặc định):** chỉ khi truyền **`--q1-merge`** — gộp **`salegg/SALE Q1 2026.xlsx`** (sheet **`Sheet1`**). File Q1 **không bị xóa**.



---



## Các bước (theo thứ tự)



### ~~Trước bước 1 — Gộp `SALE Q1 2026.xlsx`~~ *(không mặc định)*

- Mặc định: **không** gộp Q1 — chỉ xử lý `--input`.
- Opt-in: **`--q1-merge`** (tùy chọn `--q1-merge-path`, `--q1-merge-sheet`).

---

### Bước 1 — Lọc theo tỉnh (`ProvinceName`)



Chỉ giữ các dòng có `ProvinceName` thuộc:



- An Giang, Ben Tre, Long An, Tay Ninh, Tien Giang, Tra Vinh, Ho Chi Minh, **Binh Duong, Dong Nai, Lam Dong**  



(tương ứng 9 tỉnh + TP.HCM = 10 địa bàn trong file GG; thêm Bình Dương, Đồng Nai, Lâm Đồng).



---



### Bước 2 — TP.HCM: chỉ giữ Huyện Bình Chánh (`DistrictName`)



- Với `ProvinceName` = **Ho Chi Minh**: chỉ giữ dòng có `DistrictName` = **`Huyen Binh Chanh`**.  

- Các tỉnh khác: không lọc thêm theo quận/huyện.



---



### Bước 3 — Lọc `Team` và `Final_Team` (sau bước 2)



- **`Team`:** loại các dòng có giá trị **`New channel`** hoặc **`New Channel`**.  

- **`Final_Team`:** loại các dòng có giá trị **`CHC Hospital`** hoặc **`CHC Key Account`**.
- Chưa lọc `ProductGroup` ở bước này (và **không** loại MAGNE B6 / PHOSPHALUGEL ở các bước sau).



---



### ~~Bước 3 — Chuẩn hóa nhãn thương hiệu~~ *(không áp dụng)*



Không gom nhóm `ProductGroup` (không thực hiện bước tương đương SALE_BM bước 3).



---



### Bước 4 — Tháng giao dịch (`buymed_invoice_month`) + lọc Q4



- Tạo cột **`buymed_invoice_month`** = `Year` + `Month` → chuỗi **`YYYY-MM`**.
- **Giữ** chỉ dòng có **`buymed_invoice_month`** ∈ **`2026-10` / `2026-11` / `2026-12`** (Q4). Các tháng khác bị loại khỏi Sheet1–Sheet5. Tháng chưa có số liệu trong pivot → **0**.



---



### Bước 5 — Cột `CODE` (giữ `ProductGroup`)



- **Giữ cột `ProductGroup`** trong Sheet1 (không bỏ cột này ở file output).
- **`CODE`** = nối chuỗi **`CustomerID`** + **`ProductGroup`** (sau khi đổi tên nội bộ: `buymed_customer_id` + `opella_brand`), không ký tự phân cách.  

- ID số nguyên hiển thị dạng số (ví dụ không thêm `.0`).



---



### Bước 6 — Cột `CODE_1`



- **`CODE_1`** = nối chuỗi **`CustomerID`** + **`Product`** (không ký tự phân cách).  

- `Product` là tên sản phẩm đầy đủ trong file nguồn.



---



### Bước 7 — Sheet2 (tổng hợp theo khách hàng)



**Dòng** = `buymed_customer_id`; **cột** theo thứ tự:

1. Nhóm **Import** × tháng **`2026-10` / `2026-11` / `2026-12`**
2. Nhóm **Local** × tháng **`2026-10` / `2026-11` / `2026-12`**
3. Cột tổng tháng riêng: **`T10`** / **`T11`** / **`T12`** (= Import + Local của tháng tương ứng; chưa có số liệu → **0**)
4. **`Grand Total`** = tổng Q4 (= T10 + T11 + T12)

**Giá trị** = tổng **`opella_gross_sales`** (`Value`). Sheet2 tính trên tập dữ liệu **sau Bước 3 + lọc tháng Q4** — **giữ mọi `ProductGroup`** (kể cả **MAGNE B6**, **PHOSPHALUGEL (B.I)**, **ACEMUC**).



---



### Bước 8 — Sheet3 (tổng hợp theo `CODE`, Q4)



- **Dòng:** mỗi giá trị **`CODE`** một dòng; sắp xếp `CODE` tăng dần.  

- **Cột (giá trị):** **`2026-10`**, **`2026-11`**, **`2026-12`**; **`Grand Total`** (tổng Q4; tháng trống → **0**).
- Sheet3 chỉ tính trên tập dữ liệu **sau Bước 3 + tháng Q4** (chỉ lọc `Team`/`Final_Team`), **vẫn giữ** các dòng có `ProductGroup` thuộc **MAGNE B6**, **ACEMUC**, **PHOSPHALUGEL (B.I)**.

- **Sau đó:** cột **`Qty 2026-10`**, **`Qty 2026-11`**, **`Qty 2026-12`**; **`Qty Grand Total`**.



---



### Bước 9 — Sheet4 (tổng hợp theo `CODE_1`, Q4)



- **Dòng:** mỗi **`CODE_1`** một dòng; sắp xếp `CODE_1` tăng dần.  

- **Cột:** **`2026-10`**, **`2026-11`**, **`2026-12`** + **`Grand Total`** (chỉ khối Value, không có Qty; tháng trống → **0**).  

- Giá trị = tổng **`Value`** theo `CODE_1` trong Q4.
- Sheet4 chỉ tính trên tập dữ liệu **sau Bước 3 + tháng Q4**, **vẫn giữ** mọi `ProductGroup` sau bước 1–3.



---



### Bước 10 — Sheet5 (chi tiết copy từ file gốc, cùng phạm vi lọc với Sheet1)



- **Phạm vi dòng:** giống **bước 1** (9 tỉnh + Ho Chi Minh), **bước 2** (Ho Chi Minh chỉ **`Huyen Binh Chanh`**), **bước 3** (loại `Team` New channel / New Channel; loại `Final_Team` CHC Hospital / CHC Key Account), **bước 4** (tháng **Q4**) — **không** loại theo `ProductGroup`. Chỉ **copy** giá trị cột gốc, không thêm bước xử lý khác.  

- **Cột theo thứ tự:**



| Thứ tự | Tên cột | Ghi chú |

|--------|---------|---------|

| 1 | `CustomerID` | |

| 2 | `Product` | |

| 3 | `Qty` | Alias có thể: `QTY`, `Quantity`. |

| 4 | `Value` | |

| 5 | `InvoiceDate` | Hiển thị **dd/mm/yyyy**. Nếu file có cột ngày (`InvoiceDate`, `Date`, …) thì parse và format; nếu **không** có nhưng có **`Year`** + **`Month`**, dùng ngày **01/mm/yyyy** trong tháng đó. |

| 6 | `Team` | |



- **Sheet5** không đổi tên cột sang Buymed; không tạo `CODE` / `CODE_1`.



---



## Chạy tự động (khuyến nghị)



```powershell

cd c:\LINH\minimax

pip install pandas openpyxl

python scripts\run_sale_gg_workflow.py

# hoặc chỉ định file:
# python scripts\run_sale_gg_workflow.py --input "salegg\data (11).xlsx"

```



| Tham số | Ý nghĩa |

|---------|---------|

| `--input` / `-i` | File `.xlsx` nguồn (mặc định: **`data*.xlsx` mới nhất** trong `salegg`). |

| `--salegg-dir` | Thư mục tìm `data*.xlsx` khi không truyền `--input` (mặc định `salegg`). |

| `--output` / `-o` | File kết quả (mặc định: cùng thư mục, `... (SALE_GG).xlsx`). |

| `--source-sheet` | Sheet nguồn (mặc định tự nhận: `Export` / …). |

| `--saletotal-dir` | Thư mục bản sao kết quả (mặc định: `saletotal`). |

| `--no-saletotal-copy` | Không chép bản sao vào `saletotal`. |
| `--q1-merge` | Opt-in: gộp với `SALE Q1 2026.xlsx` trước bước 1 (mặc định **không** gộp). |
| `--q1-merge-path` | Đường dẫn file Q1 khi dùng `--q1-merge` (mặc định `salegg/SALE Q1 2026.xlsx`). |
| `--q1-merge-sheet` | Tên sheet trong file Q1 (mặc định `Sheet1`). |



File ra: **Sheet1–Sheet5** (không gồm sheet `check`). **Bản sao** cùng tên được chép vào **`saletotal`** (mặc định). Sau đó **chỉ xóa file export CHC** (`--input`). Trừ khi input và output cùng đường dẫn. Không xóa được input (file đang mở): cảnh báo, pipeline vẫn thành công.



---



## Prompt gọi Agent (Cursor)



```text

Chạy workflow SALE_GG theo WORKFLOW_SALE_GG.md:

File nguồn mặc định: data*.xlsx mới nhất trong salegg (sheet Export). Có thể truyền --input nếu cần.

Không gộp Q1 (mặc định). Lọc 9 tỉnh (An Giang, Ben Tre, Long An, Tay Ninh, Tien Giang, Tra Vinh, Binh Duong, Dong Nai, Lam Dong) + Ho Chi Minh; Ho Chi Minh chỉ DistrictName = Huyen Binh Chanh; loại Team New channel/New Channel; loại Final_Team CHC Hospital và CHC Key Account; giữ buymed_invoice_month ∈ 2026-10/11/12 (Q4); giữ cột ProductGroup.

Tạo buymed_invoice_month = YYYY-MM; CODE = CustomerID+ProductGroup; CODE_1 = CustomerID+Product.

Sheet2: pivot khách × Import/Local × 2026-10/11/12 + cột tổng T10/T11/T12 + Grand Total Q4 (tháng trống → 0; giữ mọi ProductGroup, gồm MAGNE B6 / PHOSPHALUGEL); Sheet3: theo CODE, Value 2026-10/11/12 + Grand Total, Qty theo tháng + Qty Grand Total; Sheet4: theo CODE_1, Value 2026-10/11/12 + Grand Total; Sheet5: CustomerID, Product, Qty, Value, InvoiceDate (dd/mm/yyyy), Team — cùng phạm vi dòng như Sheet1 (không loại ProductGroup).

Chạy: python scripts\run_sale_gg_workflow.py — bản sao vào saletotal (mặc định); giữ nguồn data* / SALE DATA; chỉ xóa legacy SalesData_CHC_QTD*.

```



---



## Tóm tắt một dòng



**Export Gigamed/CHC (`data*.xlsx` mặc định) → lọc tỉnh/HCM/Team → tháng Q4 (`2026-10`..`12`) → `... (SALE_GG).xlsx` (Sheet1–5; Sheet2: Import/Local × tháng + T10/T11/T12 + Grand Total Q4; Sheet3/4: cột tháng Q4 + Grand Total; tháng trống → 0; Sheet5 chi tiết) + bản sao `saletotal`. Không gộp Q1 mặc định.**



---



## Phụ thuộc



`pandas`, `openpyxl`.



```text

pip install pandas openpyxl

```

