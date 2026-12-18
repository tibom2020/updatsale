"""
WORKFLOW_SALE_GG — export Gigamed/CHC → lọc/chuẩn hóa → Sheet1…Sheet5.

Hỗ trợ:
- Form hiện tại: `data….xlsx` / `data (n).xlsx` (sheet `Export`) — mặc định tự chọn file mới nhất trong `salegg`
- Form cũ: `SALE DATA ….xlsx` (sheet `Export`; thêm TerritoryID/REP/DM/RSM/Batch)
- Legacy: `SalesData_CHC_QTD_….xlsx` (sheet `qryExportCHC_MTD` hoặc tên theo ngày)

Mặc định không gộp SALE Q1; opt-in `--q1-merge`. Xem WORKFLOW_SALE_GG.md.
"""
from __future__ import annotations

import argparse
import re
import shutil
import sys
from pathlib import Path

import numpy as np
import pandas as pd

REPO_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_SALEGG_DIR = REPO_ROOT / "salegg"
DEFAULT_SALETOTAL_DIR = REPO_ROOT / "saletotal"
# Opt-in: gộp Q1 (schema Sheet1 đã đổi tên cột) → chuẩn hóa về cột export CHC.
DEFAULT_Q1_MERGE_PATH = REPO_ROOT / "salegg" / "SALE Q1 2026.xlsx"
DEFAULT_Q1_MERGE_SHEET = "Sheet1"

# Phạm vi tháng hóa đơn Q4 (Sheet1–5 và cột pivot Sheet2/3/4). Tháng chưa có số liệu → 0.
PIVOT_MONTHS: list[str] = ["2026-10", "2026-11", "2026-12"]
KEEP_INVOICE_MONTHS = frozenset(PIVOT_MONTHS)
# Sheet2: cột tổng theo tháng (Import + Local) — T10 / T11 / T12.
MONTH_TOTAL_LABELS: dict[str, str] = {
    "2026-10": "T10",
    "2026-11": "T11",
    "2026-12": "T12",
}

# Cột lõi dùng khi gộp Q1 (thiếu → NaN). Form mới có thể không có Region_Ship_to_KA.
CHC_RAW_COLUMNS: tuple[str, ...] = (
    "Region",
    "ProvinceName",
    "CustomerID",
    "CustomerName",
    "CustShipTo",
    "Address",
    "WardName",
    "DistrictName",
    "Channel 1",
    "Channel 2",
    "ProductID",
    "Product",
    "ProductGroup",
    "Qty",
    "Value",
    "Year",
    "Month",
    "InvoiceDate",
    "InvoiceNumber",
    "Team",
    "Final_Team",
    "Distributor",
    "LocationID",
    "Region_Ship_to_KA",
)

# `SALE Q1 2026.xlsx` Sheet1 → tên cột tương đương CHC (sau đổi tên nội bộ).
SALE_Q1_TO_CHC: dict[str, str] = {
    "buymed_province_name": "ProvinceName",
    "buymed_customer_id": "CustomerID",
    "buymed_district_name": "DistrictName",
    "opella_brand": "ProductGroup",
    "opella_gross_sales": "Value",
    "Import/Local": "Team",
}

# Tên tỉnh trong file GG (tiếng Anh, không prefix "Tỉnh")
PROVINCES_KEEP = frozenset(
    {
        "An Giang",
        "Ben Tre",
        "Long An",
        "Tay Ninh",
        "Tien Giang",
        "Tra Vinh",
        "Ho Chi Minh",
        "Binh Duong",
        "Dong Nai",
        "Lam Dong",
    }
)

HCMC = "Ho Chi Minh"
HUYEN_BINH_CHANH = "Huyen Binh Chanh"

DROP_TEAM = frozenset({"New channel", "New Channel"})
DROP_FINAL_TEAM = frozenset({"CHC Hospital", "CHC Key Account"})

RENAME_MAP = {
    "CustomerID": "buymed_customer_id",
    "ProvinceName": "buymed_province_name",
    "DistrictName": "buymed_district_name",
    "Team": "Import/Local",
    "ProductGroup": "opella_brand",
    "Value": "opella_gross_sales",
}


def _cell_str(x) -> str:
    if pd.isna(x):
        return ""
    if isinstance(x, float) and np.isfinite(x) and float(x) == int(x):
        return str(int(x))
    return str(x).strip()


def list_data_sheets(path: Path) -> list[str]:
    """Sheet dữ liệu (bỏ sheet `check` nếu có)."""
    names = list(pd.ExcelFile(path).sheet_names)
    return [s for s in names if str(s).strip().lower() != "check"]


def _is_data_named_source(path: Path) -> bool:
    """True nếu tên file là form `data….xlsx` (vd. data.xlsx, data (11).xlsx)."""
    if path.suffix.lower() != ".xlsx":
        return False
    name = path.name
    if name.startswith("~$") or "(SALE_GG)" in name:
        return False
    stem = path.stem.lower()
    if stem.startswith("salesdata"):
        return False
    return stem == "data" or stem.startswith("data ") or stem.startswith("data(") or stem.startswith("data_")


def resolve_default_input(work_root: Path | None = None) -> Path:
    """File nguồn mặc định: `data*.xlsx` mới nhất trong salegg (không lấy lock / output SALE_GG)."""
    root = (work_root or DEFAULT_SALEGG_DIR).resolve()
    if not root.is_dir():
        raise FileNotFoundError(f"Không tìm thấy thư mục salegg: {root}")
    candidates = [p for p in root.glob("*.xlsx") if _is_data_named_source(p)]
    if not candidates:
        raise FileNotFoundError(
            f"Không tìm thấy file nguồn dạng data*.xlsx trong {root}. "
            "Đặt file (vd. data (11).xlsx) hoặc truyền --input."
        )
    return max(candidates, key=lambda p: p.stat().st_mtime)


def resolve_source_sheet(path: Path, requested: str | None) -> str:
    """
    Chọn sheet nguồn:
    - Nếu `requested` tồn tại trong file → dùng.
    - Không thì ưu tiên: Export → qryExportCHC_MTD → SalesData_CHC_QTD* → sheet dữ liệu đầu tiên.
    """
    xf = pd.ExcelFile(path)
    names = list(xf.sheet_names)
    if requested and requested in names:
        return requested

    data_sheets = [s for s in names if str(s).strip().lower() != "check"]
    for pref in ("Export", "qryExportCHC_MTD"):
        if pref in data_sheets:
            return pref
    for s in data_sheets:
        if str(s).startswith("SalesData_CHC_QTD"):
            return s
    if data_sheets:
        return data_sheets[0]
    if names:
        return names[0]
    raise ValueError(f"Không có sheet trong file: {path}")


def load_source(path: Path, sheet: str) -> pd.DataFrame:
    return pd.read_excel(path, sheet_name=sheet)


def load_sale_q1_as_chc_raw(path: Path, sheet: str) -> pd.DataFrame:
    """Đọc `SALE Q1 2026.xlsx` (Sheet1), đổi tên cột về đúng schema export CHC."""
    df = pd.read_excel(path, sheet_name=sheet)
    df = df.rename(columns={k: v for k, v in SALE_Q1_TO_CHC.items() if k in df.columns})
    for c in CHC_RAW_COLUMNS:
        if c not in df.columns:
            df[c] = np.nan
    return df[list(CHC_RAW_COLUMNS)].copy()


def merge_q1_and_daily(
    q1_path: Path,
    q1_sheet: str,
    daily_path: Path,
    daily_sheet: str,
) -> tuple[pd.DataFrame, int, int]:
    """Gộp: dòng từ Q1 trước, sau đó dòng từ file export CHC. Trả về (df, n_q1, n_daily)."""
    df_q1 = load_sale_q1_as_chc_raw(q1_path, q1_sheet)
    df_daily = pd.read_excel(daily_path, sheet_name=daily_sheet)
    for c in CHC_RAW_COLUMNS:
        if c not in df_daily.columns:
            df_daily[c] = np.nan
    df_daily = df_daily[list(CHC_RAW_COLUMNS)].copy()
    merged = pd.concat([df_q1, df_daily], ignore_index=True)
    # Tránh trộn int/str trên CustomerID (Q1 vs export) gây lỗi sort pivot.
    merged["CustomerID"] = merged["CustomerID"].map(
        lambda x: _cell_str(x) if pd.notna(x) else np.nan
    )
    return merged, len(df_q1), len(df_daily)


def add_invoice_month(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    if "Year" not in out.columns or "Month" not in out.columns:
        raise KeyError("Cần cột Year và Month để tạo buymed_invoice_month")
    y = pd.to_numeric(out["Year"], errors="coerce")
    m = pd.to_numeric(out["Month"], errors="coerce")
    valid = y.notna() & m.notna()
    ser = pd.Series(pd.NA, index=out.index, dtype="string")
    yi = y[valid].astype(int)
    mi = m[valid].astype(int)
    ser.loc[valid] = yi.astype(str) + "-" + mi.map(lambda x: f"{int(x):02d}")
    out["buymed_invoice_month"] = ser
    return out


def filter_invoice_months(
    df: pd.DataFrame,
    months: frozenset[str] = KEEP_INVOICE_MONTHS,
) -> pd.DataFrame:
    """Giữ dòng có buymed_invoice_month thuộc phạm vi (mặc định Q4: 2026-10..12)."""
    if "buymed_invoice_month" not in df.columns:
        raise KeyError("Thiếu cột buymed_invoice_month để lọc tháng")
    return df.loc[df["buymed_invoice_month"].astype(str).isin(months)].copy()


def apply_province_filter(df: pd.DataFrame, col: str = "ProvinceName") -> pd.DataFrame:
    if col not in df.columns:
        raise KeyError(f"Thiếu cột {col!r}")
    return df.loc[df[col].astype(str).isin(PROVINCES_KEEP)].copy()


def apply_hcm_binh_chanh_only(
    df: pd.DataFrame,
    pcol: str = "ProvinceName",
    dcol: str = "DistrictName",
) -> pd.DataFrame:
    p = df[pcol].astype(str)
    is_hcm = p == HCMC
    keep_hcm = is_hcm & (df[dcol].astype(str) == HUYEN_BINH_CHANH)
    keep_other = ~is_hcm
    return df.loc[keep_other | keep_hcm].copy()


def apply_team_and_final_team_filters(df: pd.DataFrame) -> pd.DataFrame:
    if "Team" not in df.columns or "Final_Team" not in df.columns:
        raise KeyError("Cần cột Team và Final_Team")
    out = df.loc[~df["Team"].astype(str).isin(DROP_TEAM)].copy()
    out = out.loc[~out["Final_Team"].astype(str).isin(DROP_FINAL_TEAM)].copy()
    return out


def rename_columns(df: pd.DataFrame) -> pd.DataFrame:
    missing = [c for c in RENAME_MAP if c not in df.columns]
    if missing:
        raise KeyError(f"Thiếu cột nguồn: {missing}")
    return df.rename(columns=RENAME_MAP)


def add_code_columns(df: pd.DataFrame) -> pd.DataFrame:
    if "Product" not in df.columns:
        raise KeyError("Thiếu cột Product (để tạo CODE_1)")
    out = df.copy()
    cid = out["buymed_customer_id"].map(_cell_str)
    out["CODE"] = cid + out["opella_brand"].map(_cell_str)
    out["CODE_1"] = cid + out["Product"].map(_cell_str)
    return out


def build_sheet2_pivot(df: pd.DataFrame) -> pd.DataFrame:
    """
    Sheet2: khách × Import/Local × tháng (PIVOT_MONTHS)
    + cột tổng tháng T10/T11/T12 (Import+Local từng tháng)
    + Grand Total (tổng Q4 = T10+T11+T12).
    Tháng chưa có số liệu → 0.
    """
    need = ["buymed_customer_id", "Import/Local", "buymed_invoice_month", "opella_gross_sales"]
    for c in need:
        if c not in df.columns:
            raise KeyError(f"Thiếu cột {c!r} cho Sheet2")
    pt = df.pivot_table(
        index="buymed_customer_id",
        columns=["Import/Local", "buymed_invoice_month"],
        values="opella_gross_sales",
        aggfunc="sum",
    )
    months = list(PIVOT_MONTHS)
    team_tuples = [("Import", mo) for mo in months] + [("Local", mo) for mo in months]
    for t in team_tuples:
        if t not in pt.columns:
            pt[t] = np.nan
    pt = pt.reindex(columns=pd.MultiIndex.from_tuples(team_tuples)).fillna(0)
    pt = pt.sort_index()

    month_total_tuples: list[tuple[str, str]] = []
    for mo in months:
        label = MONTH_TOTAL_LABELS[mo]
        col = (label, "")
        pt[col] = pt[("Import", mo)] + pt[("Local", mo)]
        month_total_tuples.append(col)

    gt_col = ("Grand Total", "")
    pt[gt_col] = pt[month_total_tuples].sum(axis=1)

    final_cols = team_tuples + month_total_tuples + [gt_col]
    pt = pt.reindex(columns=pd.MultiIndex.from_tuples(final_cols))
    pt.index.name = "buymed_customer_id"
    return pt


def build_sheet_by_code_and_month(df: pd.DataFrame, code_col: str) -> pd.DataFrame:
    """Mỗi dòng một CODE (hoặc CODE_1); cột = PIVOT_MONTHS (Q4) + Grand Total (Q4). Tháng trống → 0."""
    need = [code_col, "buymed_invoice_month", "opella_gross_sales"]
    for c in need:
        if c not in df.columns:
            raise KeyError(f"Thiếu cột {c!r} cho pivot theo tháng")
    pt = df.pivot_table(
        index=code_col,
        columns="buymed_invoice_month",
        values="opella_gross_sales",
        aggfunc="sum",
    )
    months = list(PIVOT_MONTHS)
    for mo in months:
        if mo not in pt.columns:
            pt[mo] = np.nan
    pt = pt.reindex(columns=months).fillna(0)
    pt = pt.sort_index()
    pt["Grand Total"] = pt.sum(axis=1)
    pt.index.name = code_col
    return pt


def build_sheet3_by_code_value_and_qty(df: pd.DataFrame) -> pd.DataFrame:
    """
    Sheet3: theo CODE — Value theo tháng Q4 (PIVOT_MONTHS) + Grand Total;
    sau đó Qty theo tháng + Qty Grand Total. Tháng trống → 0.
    """
    code_col = "CODE"
    for c in (code_col, "buymed_invoice_month", "opella_gross_sales"):
        if c not in df.columns:
            raise KeyError(f"Thiếu cột {c!r} cho Sheet3")
    if "Qty" not in df.columns:
        raise KeyError("Thiếu cột 'Qty' cho Sheet3 (thống kê số lượng theo tháng)")

    months = list(PIVOT_MONTHS)

    pt_v = df.pivot_table(
        index=code_col,
        columns="buymed_invoice_month",
        values="opella_gross_sales",
        aggfunc="sum",
    )
    for mo in months:
        if mo not in pt_v.columns:
            pt_v[mo] = np.nan
    pt_v = pt_v.reindex(columns=months).fillna(0)
    pt_v = pt_v.sort_index()
    pt_v["Grand Total"] = pt_v.sum(axis=1)

    df_q = df.assign(_qty_num=pd.to_numeric(df["Qty"], errors="coerce"))
    pt_q = df_q.pivot_table(
        index=code_col,
        columns="buymed_invoice_month",
        values="_qty_num",
        aggfunc="sum",
    )
    for mo in months:
        if mo not in pt_q.columns:
            pt_q[mo] = np.nan
    pt_q = pt_q.reindex(columns=months).fillna(0)
    pt_q = pt_q.reindex(index=pt_v.index).fillna(0)
    pt_q.columns = [f"Qty {m}" for m in months]
    pt_q["Qty Grand Total"] = pt_q.sum(axis=1)

    out = pd.concat([pt_v, pt_q], axis=1)
    out.index.name = code_col
    return out

def default_output_path(input_path: Path) -> Path:
    return input_path.with_name(f"{input_path.stem} (SALE_GG).xlsx")


def _pick_source_column(df: pd.DataFrame, candidates: list[str]) -> str | None:
    lower_map = {str(c).strip().lower(): c for c in df.columns}
    for cand in candidates:
        if cand in df.columns:
            return cand
        lc = cand.strip().lower()
        if lc in lower_map:
            return lower_map[lc]
    return None


def _series_to_ddmmyyyy(s: pd.Series) -> pd.Series:
    dt = pd.to_datetime(s, errors="coerce", dayfirst=True)
    out: list[str] = []
    for i in range(len(s)):
        if pd.notna(dt.iloc[i]):
            out.append(dt.iloc[i].strftime("%d/%m/%Y"))
            continue
        raw = s.iloc[i]
        if pd.isna(raw):
            out.append("")
            continue
        st = str(raw).strip()
        m = re.match(r"^(\d{4})-(\d{2})$", st)
        if m:
            y, mo = int(m.group(1)), int(m.group(2))
            out.append(f"01/{mo:02d}/{y}")
        else:
            out.append(st)
    return pd.Series(out, index=s.index)


def build_sheet5_raw(df_after_step3: pd.DataFrame) -> pd.DataFrame:
    """Sau bước 1–3 (tỉnh + Bình Chánh + Team/Final_Team); cột copy từ file gốc, không đổi tên Buymed."""
    spec: list[tuple[str, list[str]]] = [
        ("CustomerID", ["CustomerID"]),
        ("Product", ["Product"]),
        ("Qty", ["Qty", "QTY", "Quantity"]),
        ("Value", ["Value"]),
        ("Team", ["Team"]),
    ]
    cols: dict[str, pd.Series] = {}
    for out_name, cands in spec:
        src = _pick_source_column(df_after_step3, cands)
        if src is None:
            raise KeyError(
                f"Sheet5: thiếu cột nguồn cho '{out_name}'. Thử: {cands}. "
                f"Cột trong file: {list(df_after_step3.columns)}"
            )
        cols[out_name] = df_after_step3[src]

    inv_src = _pick_source_column(
        df_after_step3,
        ["InvoiceDate", "Invoice Date", "invoice_date", "Date", "Invoice_Date"],
    )
    if inv_src is not None:
        cols["InvoiceDate"] = _series_to_ddmmyyyy(df_after_step3[inv_src])
    elif "Year" in df_after_step3.columns and "Month" in df_after_step3.columns:
        y = pd.to_numeric(df_after_step3["Year"], errors="coerce")
        mo = pd.to_numeric(df_after_step3["Month"], errors="coerce")
        inv_list: list[str] = []
        for i in range(len(df_after_step3)):
            if pd.notna(y.iloc[i]) and pd.notna(mo.iloc[i]):
                inv_list.append(f"01/{int(mo.iloc[i]):02d}/{int(y.iloc[i])}")
            else:
                inv_list.append("")
        cols["InvoiceDate"] = pd.Series(inv_list, index=df_after_step3.index)
    else:
        raise KeyError(
            "Sheet5: cần cột InvoiceDate (hoặc tương đương) hoặc cặp Year + Month. "
            f"Cột trong file: {list(df_after_step3.columns)}"
        )

    return pd.DataFrame(
        {
            "CustomerID": cols["CustomerID"],
            "Product": cols["Product"],
            "Qty": cols["Qty"],
            "Value": cols["Value"],
            "InvoiceDate": cols["InvoiceDate"],
            "Team": cols["Team"],
        }
    )


def run(
    input_path: Path,
    output_path: Path,
    source_sheet: str,
    *,
    q1_merge_path: Path | None,
    q1_merge_sheet: str,
) -> Path:
    if q1_merge_path is not None and q1_merge_path.is_file():
        df0, n_q1, n_in = merge_q1_and_daily(
            q1_merge_path, q1_merge_sheet, input_path, source_sheet
        )
        print(
            "Merge Q1:",
            q1_merge_path,
            f"({n_q1} rows) + daily ({n_in} rows) ->",
            len(df0),
            "rows",
        )
    else:
        df0 = load_source(input_path, source_sheet)
    df_step2 = apply_hcm_binh_chanh_only(apply_province_filter(df0, "ProvinceName"), "ProvinceName", "DistrictName")
    df_step3 = apply_team_and_final_team_filters(df_step2)

    # Lọc tháng hóa đơn Q4 (2026-10..12) trước khi xuất Sheet1–5.
    df_step3 = filter_invoice_months(add_invoice_month(df_step3))

    # Sheet5: cùng phạm vi dòng như Sheet1 (không loại MAGNE B6 / PHOSPHALUGEL).
    sheet5 = build_sheet5_raw(df_step3)

    # Sheet1/2/3/4 dùng dữ liệu sau bước 1-3 + tháng Q4 (giữ mọi ProductGroup).
    df = rename_columns(df_step3)
    # Giữ thêm cột ProductGroup (copy từ opella_brand) để output có đúng tên cột yêu cầu.
    # Sau rename_columns: ProductGroup đã bị đổi tên thành opella_brand.
    df["ProductGroup"] = df["opella_brand"]
    df = add_code_columns(df)

    sheet2 = build_sheet2_pivot(df)
    sheet3 = build_sheet3_by_code_value_and_qty(df)
    sheet4 = build_sheet_by_code_and_month(df, "CODE_1")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as w:
        df.to_excel(w, sheet_name="Sheet1", index=False)
        sheet2.to_excel(w, sheet_name="Sheet2", index=True)
        sheet3.to_excel(w, sheet_name="Sheet3", index=True)
        sheet4.to_excel(w, sheet_name="Sheet4", index=True)
        sheet5.to_excel(w, sheet_name="Sheet5", index=False)

    return output_path


def main() -> int:
    ap = argparse.ArgumentParser(description="WORKFLOW_SALE_GG — xuất Sheet1–Sheet5 (Q4: 2026-10..12).")
    ap.add_argument(
        "-i",
        "--input",
        type=Path,
        default=None,
        help="File export CHC .xlsx (mặc định: data*.xlsx mới nhất trong salegg)",
    )
    ap.add_argument(
        "--salegg-dir",
        type=Path,
        default=DEFAULT_SALEGG_DIR,
        help=f"Thư mục tìm data*.xlsx khi không truyền --input (mặc định: {DEFAULT_SALEGG_DIR})",
    )
    ap.add_argument(
        "--q1-merge",
        action="store_true",
        help="Opt-in: gộp với salegg/SALE Q1 2026.xlsx trước bước 1 (mặc định: không gộp).",
    )
    ap.add_argument(
        "--q1-merge-path",
        type=Path,
        default=None,
        help=f"File Q1 để gộp khi dùng --q1-merge (mặc định: {DEFAULT_Q1_MERGE_PATH})",
    )
    ap.add_argument(
        "--q1-merge-sheet",
        default=DEFAULT_Q1_MERGE_SHEET,
        help=f"Sheet trong file Q1 (mặc định {DEFAULT_Q1_MERGE_SHEET!r})",
    )
    ap.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="File .xlsx kết quả (mặc định: cùng thư mục, tên ... (SALE_GG).xlsx)",
    )
    ap.add_argument(
        "--source-sheet",
        default=None,
        help=(
            "Sheet nguồn. Mặc định tự nhận: Export (form data / SALE DATA), "
            "qryExportCHC_MTD, hoặc SalesData_CHC_QTD*."
        ),
    )
    ap.add_argument(
        "--saletotal-dir",
        type=Path,
        default=DEFAULT_SALETOTAL_DIR,
        help="Thư mục lưu bản sao file kết quả (mặc định saletotal)",
    )
    ap.add_argument(
        "--no-saletotal-copy",
        action="store_true",
        help="Không chép bản sao vào saletotal",
    )
    args = ap.parse_args()
    try:
        inp = (args.input.resolve() if args.input else resolve_default_input(args.salegg_dir))
    except FileNotFoundError as e:
        print(e, file=sys.stderr)
        return 1
    if not inp.is_file():
        print("File not found:", inp, file=sys.stderr)
        return 1
    print("Input:", inp)
    out = (args.output or default_output_path(inp)).resolve()
    try:
        source_sheet = resolve_source_sheet(inp, args.source_sheet)
    except ValueError as e:
        print(e, file=sys.stderr)
        return 1
    print("Source sheet:", source_sheet)
    q1_path: Path | None = None
    if args.q1_merge:
        q1_path = (args.q1_merge_path or DEFAULT_Q1_MERGE_PATH).resolve()
        if not q1_path.is_file():
            print(
                "Warning: Q1 merge file not found, continuing with --input only:",
                q1_path,
                file=sys.stderr,
            )
            q1_path = None
    run(
        inp,
        out,
        source_sheet,
        q1_merge_path=q1_path,
        q1_merge_sheet=args.q1_merge_sheet,
    )
    print("Wrote:", out)
    print("Sheet: Sheet1, Sheet2, Sheet3, Sheet4, Sheet5")
    if not args.no_saletotal_copy:
        sale_dir = args.saletotal_dir.resolve()
        sale_dir.mkdir(parents=True, exist_ok=True)
        copy_dest = sale_dir / out.name
        shutil.copy2(out, copy_dest)
        print("Copy saletotal:", copy_dest)

    # Chỉ xóa export legacy CHC (SalesData_CHC_QTD*). Giữ form `data…` / `SALE DATA …`.
    if inp.name.startswith("SalesData_CHC_QTD") and inp.resolve() != out.resolve():
        try:
            if inp.is_file():
                inp.unlink()
                print("Removed source:", inp)
        except OSError as e:
            print("Warning: could not remove source:", inp, e, file=sys.stderr)
    elif inp.resolve() != out.resolve():
        kind = "data" if _is_data_named_source(inp) else "SALE DATA / other"
        print(f"Kept source ({kind} form):", inp)
    if q1_path is not None and q1_path.is_file():
        print("Kept Q1 merge file (not removed):", q1_path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
