"""
WORKFLOW_SALE_BM — Buymed → lọc tỉnh/TP.HCM → tháng Q4 (2026-10..12) → bỏ CANCEL → chuẩn hóa brand → Sheet1–6.

Mặc định không gộp SALE Q1 BM; opt-in `--q1-merge`. Xem WORKFLOW_SALE_BM.md.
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
DEFAULT_SALETOTAL_DIR = Path("saletotal")
# Opt-in: gộp Q1 BM (Sheet1, cùng schema với export Buymed).
DEFAULT_Q1_MERGE_PATH = REPO_ROOT / "salebm" / "SALE Q1 2026 BM.xlsx"
DEFAULT_Q1_MERGE_SHEET = "Sheet1"

PROVINCES_KEEP = frozenset(
    {
        "Tỉnh An Giang",
        "Tỉnh Bến Tre",
        "Tỉnh Long An",
        "Tỉnh Tây Ninh",
        "Tỉnh Tiền Giang",
        "Tỉnh Trà Vinh",
        "Thành phố Hồ Chí Minh",
        "Tỉnh Bình Dương",
        "Tỉnh Đồng Nai",
        "Tỉnh Lâm Đồng",
    }
)

HCMC = "Thành phố Hồ Chí Minh"
HUYEN_BINH_CHANH = "Huyện Bình Chánh"

# Bước 3 + pivot Sheet2–6: Q4 (2026-10..12). Tháng chưa có số liệu → 0.
PIVOT_MONTHS: list[str] = ["2026-10", "2026-11", "2026-12"]
INVOICE_MONTHS_KEEP = frozenset(PIVOT_MONTHS)
# Sheet5 / Sheet6: cùng phạm vi tháng Q4.
SHEET56_MONTHS_ORDER: list[str] = list(PIVOT_MONTHS)
# Sheet2/Sheet5: cột tổng theo tháng (Import + Local) — T10 / T11 / T12.
MONTH_TOTAL_LABELS: dict[str, str] = {
    "2026-10": "T10",
    "2026-11": "T11",
    "2026-12": "T12",
}

BRAND_REPLACE = {
    "BISOLVON KID": "BISOLVON",
    "BISOLVON TAB": "BISOLVON",
    "CAL CORBIERE PLUS": "CAL CORBIERE",
    "CAL CORBIERE EXTRA 10ML": "CAL CORBIERE",
    "CAL CORBIERE EXTRA 5ML": "CAL CORBIERE",
    "ENTEROGERMINA 2B": "ENTEROGERMINA",
    "ENTEROGERMINA 4B": "ENTEROGERMINA",
    "PHARMATON VITALITY": "PHARMATON",
    "PHARMATON ESSENT": "PHARMATON",
    "PHARMATON FIZZI": "PHARMATON",
}


def _cell_str(x) -> str:
    if pd.isna(x):
        return ""
    if isinstance(x, float) and np.isfinite(x) and float(x) == int(x):
        return str(int(x))
    return str(x).strip()


def load_sheet1(path: Path, sheet: str) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name=sheet)
    return df


def _resolve_daily_sheet(path: Path, preferred: str) -> str:
    """Chọn sheet nguồn cho file export Buymed: ưu tiên `preferred`, sau đó Sheet1/data, cuối cùng sheet đầu tiên."""
    xls = pd.ExcelFile(path)
    for name in (preferred, "Sheet1", "data"):
        if name in xls.sheet_names:
            return name
    return xls.sheet_names[0]


def merge_q1_and_daily(
    q1_path: Path,
    q1_sheet: str,
    daily_path: Path,
    daily_sheet: str,
) -> tuple[pd.DataFrame, int, int]:
    """Gộp Q1 (Sheet1) + export Buymed: dòng Q1 trước, export sau. Schema giống nhau (xem normalize_invoiced_qty)."""
    df_q1 = pd.read_excel(q1_path, sheet_name=q1_sheet)
    df_daily = pd.read_excel(daily_path, sheet_name=daily_sheet)
    merged = pd.concat([df_q1, df_daily], ignore_index=True)
    return merged, len(df_q1), len(df_daily)


# Thứ tự coalesce: export Buymed thường là `invoiced_qty`; file Q1 BM trong repo dùng `invoice_qty`.
INVOICED_QTY_SOURCE_COLUMNS: tuple[str, ...] = (
    "invoiced_qty",
    "invoice_qty",
    "Invoiced Qty",
    "Qty",
)


def normalize_invoiced_qty(df: pd.DataFrame) -> pd.DataFrame:
    """Một cột `invoiced_qty` duy nhất: ưu tiên giá trị khớp theo thứ tự cột nguồn (gộp Q1 + export sau concat)."""
    out = df.copy()
    merged: pd.Series | None = None
    for c in INVOICED_QTY_SOURCE_COLUMNS:
        if c not in out.columns:
            continue
        s = pd.to_numeric(out[c], errors="coerce")
        merged = s if merged is None else merged.fillna(s)
    if merged is None:
        raise KeyError(
            "Thiếu cột số lượng (tương đương invoiced_qty). Thử: "
            f"{INVOICED_QTY_SOURCE_COLUMNS}. Cột trong file: {list(out.columns)}"
        )
    out["invoiced_qty"] = merged
    return out


def apply_province_filter(df: pd.DataFrame) -> pd.DataFrame:
    col = "buymed_province_name"
    if col not in df.columns:
        raise KeyError(f"Thiếu cột {col!r}")
    mask = df[col].astype(str).isin(PROVINCES_KEEP)
    return df.loc[mask].copy()


def apply_hcm_binh_chanh_only(df: pd.DataFrame) -> pd.DataFrame:
    pcol, dcol = "buymed_province_name", "buymed_district_name"
    for c in (pcol, dcol):
        if c not in df.columns:
            raise KeyError(f"Thiếu cột {c!r}")
    p = df[pcol].astype(str)
    is_hcm = p == HCMC
    keep_hcm = is_hcm & (df[dcol].astype(str) == HUYEN_BINH_CHANH)
    keep_other = ~is_hcm
    return df.loc[keep_other | keep_hcm].copy()


def _cell_to_yyyy_mm(x) -> str:
    """Chuẩn hóa giá trị cột tháng về 'YYYY-MM' hoặc '' nếu không suy ra được."""
    if pd.isna(x):
        return ""
    if isinstance(x, str):
        st = x.strip()
        if re.match(r"^\d{4}-\d{2}$", st):
            return st
    dt = pd.to_datetime(x, errors="coerce")
    if pd.notna(dt):
        return pd.Timestamp(dt).strftime("%Y-%m")
    st = str(x).strip()
    return st if re.match(r"^\d{4}-\d{2}$", st) else ""


def apply_invoice_month_filter(df: pd.DataFrame) -> pd.DataFrame:
    """Chỉ giữ dòng có buymed_invoice_month thuộc INVOICE_MONTHS_KEEP (mặc định Q4: 2026-10..12)."""
    col = "buymed_invoice_month"
    if col not in df.columns:
        raise KeyError(f"Thiếu cột {col!r}")
    keys = df[col].map(_cell_to_yyyy_mm)
    mask = keys.isin(INVOICE_MONTHS_KEEP)
    out = df.loc[mask].copy()
    out[col] = keys.loc[out.index]
    return out


def apply_order_status_filter(df: pd.DataFrame) -> pd.DataFrame:
    """Bỏ các dòng có buymed_order_status = CANCEL (không phân biệt hoa thường, sau trim)."""
    col = "buymed_order_status"
    if col not in df.columns:
        raise KeyError(f"Thiếu cột {col!r}")
    s = df[col]

    def _is_cancel(x) -> bool:
        if pd.isna(x):
            return False
        return str(x).strip().upper() == "CANCEL"

    mask = ~s.map(_is_cancel)
    return df.loc[mask].copy()


def apply_brand_replace(df: pd.DataFrame) -> pd.DataFrame:
    col = "opella_brand"
    if col not in df.columns:
        raise KeyError(f"Thiếu cột {col!r}")
    out = df.copy()
    out[col] = out[col].replace(BRAND_REPLACE)
    return out


def normalize_buymed_customer_id(df: pd.DataFrame) -> pd.DataFrame:
    """Chuẩn hóa buymed_customer_id về số nguyên (Int64) để Sheet2/Sheet5 hiển thị dạng số."""
    col = "buymed_customer_id"
    if col not in df.columns:
        return df
    out = df.copy()
    # Ưu tiên kiểu số để Excel không hiển thị ID khách hàng dạng text.
    out[col] = pd.to_numeric(out[col], errors="coerce").astype("Int64")
    return out


def add_code_column(df: pd.DataFrame) -> pd.DataFrame:
    for c in ("buymed_customer_id", "opella_brand"):
        if c not in df.columns:
            raise KeyError(f"Thiếu cột {c!r}")
    out = df.copy()
    out["CODE"] = out["buymed_customer_id"].map(_cell_str) + out["opella_brand"].map(_cell_str)
    return out


# Sheet4: copy từ gốc — tên cột đích → danh sách tên cột nguồn Buymed có thể có (ưu tiên trái → phải)
SHEET4_COLUMN_SOURCES: list[tuple[str, list[str]]] = [
    ("buymed_customer_id", ["buymed_customer_id"]),
    ("opella_product_name", ["opella_product_name", "Product", "product_name", "opella_product"]),
    ("invoiced_qty", ["invoiced_qty", "invoice_qty", "Invoiced Qty", "Qty"]),
    ("opella_gross_sales", ["opella_gross_sales"]),
    ("buymed_invoice_date", ["buymed_invoice_date", "invoice_date", "Invoice Date", "buymed_invoice_month"]),
    ("Import/Local", ["Import/Local", "Import / Local"]),
]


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
    """Hiển thị ngày dạng dd/mm/yyyy; chuỗi YYYY-MM (tháng) → 01/mm/yyyy."""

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


def build_sheet4_line_list(df_after_row_filters: pd.DataFrame) -> pd.DataFrame:
    """Chỉ dòng đã lọc bước 1–4 (tỉnh, Bình Chánh, tháng Q4, không CANCEL); copy gốc, không chuẩn hóa brand."""
    cols: dict[str, pd.Series] = {}
    for out_name, cands in SHEET4_COLUMN_SOURCES:
        src = _pick_source_column(df_after_row_filters, cands)
        if src is None:
            raise KeyError(
                f"Sheet4: thiếu cột nguồn cho '{out_name}'. Thử: {cands}. "
                f"Cột trong file: {list(df_after_row_filters.columns)}"
            )
        cols[out_name] = df_after_row_filters[src]
    out = pd.DataFrame(cols)
    out["buymed_invoice_date"] = _series_to_ddmmyyyy(out["buymed_invoice_date"])
    return out


def build_sheet2_pivot(
    df: pd.DataFrame,
    *,
    months_order: list[str] | None = None,
) -> pd.DataFrame:
    """
    Sheet2/Sheet5: khách × Import/Local × tháng
    + cột tổng tháng T10/T11/T12 (Import+Local từng tháng)
    + Grand Total (tổng Q4 = T10+T11+T12).
    Tháng chưa có số liệu → 0.
    """
    need = ["buymed_customer_id", "Import/Local", "buymed_invoice_month", "opella_gross_sales"]
    for c in need:
        if c not in df.columns:
            raise KeyError(f"Thiếu cột {c!r} cho Sheet2")
    months = list(months_order) if months_order is not None else list(PIVOT_MONTHS)
    team_tuples = [("Import", m) for m in months] + [("Local", m) for m in months]
    month_total_tuples = [
        (MONTH_TOTAL_LABELS[m], "") for m in months if m in MONTH_TOTAL_LABELS
    ]
    gt_col = ("Grand Total", "")
    final_cols = team_tuples + month_total_tuples + [gt_col]

    if df.empty:
        idx = pd.Index([], name="buymed_customer_id")
        if not team_tuples:
            out = pd.DataFrame(index=idx)
            out["Grand Total"] = 0.0
            return out
        empty = pd.DataFrame(0.0, index=idx, columns=pd.MultiIndex.from_tuples(final_cols))
        return empty

    pt = df.pivot_table(
        index="buymed_customer_id",
        columns=["Import/Local", "buymed_invoice_month"],
        values="opella_gross_sales",
        aggfunc="sum",
    )
    for t in team_tuples:
        if t not in pt.columns:
            pt[t] = np.nan
    pt = pt.reindex(columns=pd.MultiIndex.from_tuples(team_tuples))
    pt = pt.fillna(0)
    pt = pt.sort_index()

    for mo in months:
        label = MONTH_TOTAL_LABELS.get(mo)
        if not label:
            continue
        pt[(label, "")] = pt[("Import", mo)] + pt[("Local", mo)]

    if month_total_tuples:
        pt[gt_col] = pt[month_total_tuples].sum(axis=1)
    else:
        pt[gt_col] = pt[team_tuples].sum(axis=1)

    pt = pt.reindex(columns=pd.MultiIndex.from_tuples(final_cols))
    pt.index.name = "buymed_customer_id"
    return pt


def build_sheet3_by_code_value_and_qty(
    df: pd.DataFrame,
    *,
    months_order: list[str] | None = None,
    include_qty: bool = True,
) -> pd.DataFrame:
    """
    Mỗi dòng một CODE. Value: PIVOT_MONTHS + Grand Total.
    Nếu include_qty: thêm Qty theo tháng + Qty Grand Total.
    """
    if "CODE" not in df.columns:
        raise KeyError("Thiếu cột 'CODE' (chạy add_code_column trước).")
    for c in ("buymed_invoice_month", "opella_gross_sales"):
        if c not in df.columns:
            raise KeyError(f"Thiếu cột {c!r} cho Sheet3/Sheet6")
    if include_qty and "invoiced_qty" not in df.columns:
        raise KeyError(
            "Thiếu cột 'invoiced_qty' cho Sheet3/Sheet6 (thống kê số lượng theo tháng)"
        )

    months = list(months_order) if months_order is not None else list(PIVOT_MONTHS)

    idx = pd.Index([], name="CODE")
    if df.empty:
        if not months:
            out = pd.DataFrame(index=idx)
            out["Grand Total"] = 0.0
            return out
        empty_v = pd.DataFrame(0.0, index=idx, columns=months)
        empty_v["Grand Total"] = 0.0
        if not include_qty:
            return empty_v
        empty_q = pd.DataFrame(0.0, index=idx, columns=[f"Qty {m}" for m in months])
        empty_q["Qty Grand Total"] = 0.0
        return pd.concat([empty_v, empty_q], axis=1)

    pt_v = df.pivot_table(
        index="CODE",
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

    if not include_qty:
        pt_v.index.name = "CODE"
        return pt_v

    df_q = df.assign(_qty_num=pd.to_numeric(df["invoiced_qty"], errors="coerce"))
    pt_q = df_q.pivot_table(
        index="CODE",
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
    out.index.name = "CODE"
    return out


def default_output_path(input_path: Path) -> Path:
    stem = input_path.stem
    m = re.match(r"^(.*)\s*\(\d{4}\.\d{2}\.\d{2}\)\s*$", stem)
    base = m.group(1).strip() if m else stem
    return input_path.with_name(f"{base} (SALE_BM).xlsx")


def run(
    input_path: Path,
    output_path: Path,
    source_sheet: str,
    *,
    q1_merge_path: Path | None = None,
    q1_merge_sheet: str = DEFAULT_Q1_MERGE_SHEET,
) -> Path:
    if q1_merge_path is not None and q1_merge_path.is_file():
        daily_sheet = _resolve_daily_sheet(input_path, source_sheet)
        df0, n_q1, n_in = merge_q1_and_daily(
            q1_merge_path, q1_merge_sheet, input_path, daily_sheet
        )
        print(
            "Merge Q1:",
            q1_merge_path,
            f"({n_q1} rows) + daily ({n_in} rows) ->",
            len(df0),
            "rows",
        )
    else:
        df0 = load_sheet1(input_path, source_sheet)
    df0 = normalize_invoiced_qty(df0)
    df_step2 = apply_hcm_binh_chanh_only(apply_province_filter(df0))
    df_after_month = apply_invoice_month_filter(df_step2)
    df_filtered = apply_order_status_filter(df_after_month)
    df_filtered = normalize_buymed_customer_id(df_filtered)
    sheet4 = build_sheet4_line_list(df_filtered)

    df = df_filtered.copy()
    df = apply_brand_replace(df)
    df = add_code_column(df)

    sheet2 = build_sheet2_pivot(df)
    sheet3 = build_sheet3_by_code_value_and_qty(df, include_qty=True)

    df_apr_may = df[df["buymed_invoice_month"].astype(str).isin(SHEET56_MONTHS_ORDER)].copy()
    sheet5 = build_sheet2_pivot(df_apr_may, months_order=SHEET56_MONTHS_ORDER)
    sheet6 = build_sheet3_by_code_value_and_qty(df_apr_may, months_order=SHEET56_MONTHS_ORDER, include_qty=True)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as w:
        df.to_excel(w, sheet_name="Sheet1", index=False)
        sheet2.to_excel(w, sheet_name="Sheet2", index=True)
        sheet3.to_excel(w, sheet_name="Sheet3", index=True)
        sheet4.to_excel(w, sheet_name="Sheet4", index=False)
        sheet5.to_excel(w, sheet_name="Sheet5", index=True)
        sheet6.to_excel(w, sheet_name="Sheet6", index=True)

    return output_path


def main() -> int:
    ap = argparse.ArgumentParser(description="WORKFLOW_SALE_BM — xuất Sheet1–Sheet6 (Q4: 2026-10..12).")
    ap.add_argument(
        "--input",
        "-i",
        type=Path,
        required=True,
        help="File Buymed .xlsx (sheet dữ liệu gốc, mặc định Sheet1).",
    )
    ap.add_argument(
        "--output",
        "-o",
        type=Path,
        default=None,
        help="File .xlsx kết quả (mặc định: tên gần giống input + (SALE_BM)).",
    )
    ap.add_argument("--source-sheet", default="Sheet1", help="Tên sheet nguồn (mặc định Sheet1).")
    ap.add_argument(
        "--q1-merge",
        action="store_true",
        help="Opt-in: gộp với salebm/SALE Q1 2026 BM.xlsx trước bước 1 (mặc định: không gộp).",
    )
    ap.add_argument(
        "--q1-merge-path",
        type=Path,
        default=None,
        help=f"File Q1 BM để gộp khi dùng --q1-merge (mặc định: {DEFAULT_Q1_MERGE_PATH})",
    )
    ap.add_argument(
        "--q1-merge-sheet",
        default=DEFAULT_Q1_MERGE_SHEET,
        help=f"Sheet trong file Q1 BM (mặc định {DEFAULT_Q1_MERGE_SHEET!r})",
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
    inp = args.input.resolve()
    if not inp.is_file():
        print("File not found:", inp, file=sys.stderr)
        return 1
    out = (args.output or default_output_path(inp)).resolve()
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
        args.source_sheet,
        q1_merge_path=q1_path,
        q1_merge_sheet=args.q1_merge_sheet,
    )
    print("Wrote:", out)
    print("Sheet: Sheet1, Sheet2, Sheet3, Sheet4, Sheet5, Sheet6")
    if not args.no_saletotal_copy:
        sale_dir = args.saletotal_dir.resolve()
        sale_dir.mkdir(parents=True, exist_ok=True)
        copy_dest = sale_dir / out.name
        shutil.copy2(out, copy_dest)
        print("Copy saletotal:", copy_dest)

    # Chỉ giữ file chuyển đổi: xóa file nguồn export (khác đường dẫn với output).
    if inp.resolve() != out.resolve():
        try:
            if inp.is_file():
                inp.unlink()
                print("Removed source:", inp)
        except OSError as e:
            print("Warning: could not remove source:", inp, e, file=sys.stderr)
    if q1_path is not None and q1_path.is_file():
        print("Kept Q1 merge file (not removed):", q1_path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
