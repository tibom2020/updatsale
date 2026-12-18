"""
Pipeline: ZIP hoặc .xlsx nguồn -> UPDATE TRA THUONG DD.MM.YYYY.xlsx in work-root
(mặc định trathuong; see WORKFLOW_TRA_THUONG_BONUS.md).

Requires: pandas, openpyxl, lxml (HTML “.xls” from some exports).
Optional: python-calamine (binary .xlsx), xlrd (legacy binary .xls), Excel COM on Windows.
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import uuid
import zipfile
from datetime import datetime
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen
from io import StringIO
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

TARGET_XLS_NAME = "UPDATE TRA THUONG 27.3.xls"
# Bản xlsx tạm trong thư mục giải nén (trước khi ghi file kết quả có ngày vào MINIMAX)
WORK_XLSX_NAME = "_pipeline_work.xlsx"
# Bản sao file kết quả (cùng tên) vào thư mục này sau khi ghi xong ở work-root
DEFAULT_SALETOTAL_DIR = Path("saletotal")
# Opt-in webhook n8n (mặc định tắt). URL dự phòng khi dùng --webhook.
DEFAULT_N8N_WEBHOOK = "https://3a5f4vjop.tino.page/webhook/cursor-to-zalo"


def post_result_xlsx_to_n8n(webhook_url: str, xlsx_path: Path, *, timeout: float = 300.0) -> None:
    """POST multipart/form-data: field `flow` (text), `metadata` (JSON), `file` (binary .xlsx).

    `flow` = `tra_thuong` để nút IF trên n8n tách khỏi sale tổng (`sale_update`).
    """
    file_bytes = xlsx_path.read_bytes()
    fname = xlsx_path.name
    meta = json.dumps(
        {"workflow": "tra_thuong_bonus", "flow": "tra_thuong", "filename": fname},
        ensure_ascii=False,
    )
    bnd = uuid.uuid4().hex
    crlf = b"\r\n"
    safe_fn = fname.replace("\\", "\\\\").replace('"', '\\"')
    parts: list[bytes] = [
        f"--{bnd}".encode() + crlf,
        b'Content-Disposition: form-data; name="flow"\r\n\r\n',
        b"tra_thuong" + crlf,
        f"--{bnd}".encode() + crlf,
        b'Content-Disposition: form-data; name="metadata"\r\n',
        b"Content-Type: application/json; charset=utf-8\r\n\r\n",
        meta.encode("utf-8") + crlf,
        f"--{bnd}".encode() + crlf,
        (
            f'Content-Disposition: form-data; name="file"; filename="{safe_fn}"\r\n'
            "Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n"
        ).encode("utf-8"),
        file_bytes + crlf,
        f"--{bnd}--".encode() + crlf,
    ]
    body = b"".join(parts)
    req = Request(
        webhook_url,
        data=body,
        method="POST",
        headers={"Content-Type": f"multipart/form-data; boundary={bnd}"},
    )
    try:
        with urlopen(req, timeout=timeout) as resp:
            resp.read()
    except HTTPError as e:
        raise RuntimeError(f"HTTP {e.code}: {e.reason}") from e
    except URLError as e:
        raise RuntimeError(str(e.reason)) from e


def resolve_webhook_url(args: argparse.Namespace) -> str | None:
    """Mặc định không gửi webhook. Opt-in: --webhook hoặc --webhook-url / env."""
    if getattr(args, "no_webhook", False):
        return None
    explicit_url = getattr(args, "webhook_url", None)
    if explicit_url:
        u = str(explicit_url).strip()
        return u or None
    if not getattr(args, "webhook", False):
        return None
    env = os.environ.get("TRA_THUONG_WEBHOOK_URL", "").strip()
    if env:
        return env
    return DEFAULT_N8N_WEBHOOK


def dated_output_filename(when: datetime | None = None) -> str:
    """Tên file: UPDATE TRA THUONG 27.03.2026.xlsx (ngày hệ thống, định dạng dd.mm.yyyy)."""
    d = (when or datetime.now()).strftime("%d.%m.%Y")
    return f"UPDATE TRA THUONG {d}.xlsx"


def newest_zip_in(folder: Path) -> Path | None:
    zips = [p for p in folder.iterdir() if p.is_file() and p.suffix.lower() == ".zip"]
    if not zips:
        return None
    return max(zips, key=lambda p: p.stat().st_mtime)
REMAIN_FMT = r'_(* #,##0_);_(* (#,##0);_(* "-"??_);_(@_)'
FILL_LOCAL = PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid")
FILL_IMPORT = PatternFill(start_color="F4CCCC", end_color="F4CCCC", fill_type="solid")
FILL_ALL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")


def extract_zip(zip_path: Path, dest_dir: Path) -> None:
    dest_dir.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(zip_path, "r") as zf:
        zf.extractall(dest_dir)


def find_xls(root: Path) -> Path | None:
    xs = list(root.rglob("*.xls"))
    if not xs:
        return None
    xs.sort(key=lambda p: len(str(p)))
    return xs[0]


def _write_xlsx_atomic(df: pd.DataFrame, xlsx_path: Path) -> Path:
    """Write xlsx. If target is locked (Excel open), write “*- pipeline.xlsx” next to it."""
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    tmp = xlsx_path.with_name(xlsx_path.stem + "._tmp_.xlsx")
    df.to_excel(tmp, index=False, engine="openpyxl")
    try:
        tmp.replace(xlsx_path)
        return xlsx_path
    except OSError:
        alt = xlsx_path.with_name(xlsx_path.stem + " - pipeline.xlsx")
        try:
            tmp.replace(alt)
        except OSError:
            shutil.copyfile(tmp, alt)
            tmp.unlink(missing_ok=True)
        else:
            tmp.unlink(missing_ok=True)
        print("Warning: could not overwrite (file open?). Saved to:", alt, file=sys.stderr)
        return alt


def xls_to_xlsx(xls_path: Path, xlsx_path: Path) -> Path:
    xls_path = xls_path.resolve()
    xlsx_path = xlsx_path.resolve()
    head = xls_path.read_bytes()[:512]
    st = head.lstrip()
    if st.startswith(b"\xef\xbb\xbf"):
        st = st[3:]
    # Many exports use “.xls” but content is HTML (<table>…)
    if st.startswith(b"<"):
        text = xls_path.read_text(encoding="utf-8", errors="replace")
        df = pd.read_html(StringIO(text))[0]
        return _write_xlsx_atomic(df, xlsx_path)
    # Binary .xlsx (ZIP)
    if st.startswith(b"PK\x03\x04"):
        try:
            shutil.copyfile(xls_path, xlsx_path)
        except OSError:
            alt = xlsx_path.with_name(xlsx_path.stem + " - pipeline.xlsx")
            shutil.copyfile(xls_path, alt)
            print("Warning: could not copy to target (locked?). Saved to:", alt, file=sys.stderr)
            return alt
        return xlsx_path
    # 1) calamine — some binary spreadsheets
    try:
        df = pd.read_excel(xls_path, engine="calamine")
        return _write_xlsx_atomic(df, xlsx_path)
    except Exception:
        pass
    try:
        df = pd.read_excel(xls_path, engine="xlrd")
        return _write_xlsx_atomic(df, xlsx_path)
    except Exception:
        pass
    try:
        import xlrd

        book = xlrd.open_workbook(str(xls_path))
        sh = book.sheet_by_index(0)
        rows = [sh.row_values(rx) for rx in range(sh.nrows)]
        df = pd.DataFrame(rows[1:], columns=rows[0])
        return _write_xlsx_atomic(df, xlsx_path)
    except Exception:
        pass
    # Excel COM — Windows paths; save to temp then replace (avoids “cannot access” if target open)
    src = str(xls_path).replace("'", "''")
    tmp_dst = str(xlsx_path.with_name(xlsx_path.stem + "._excel_.xlsx")).replace("'", "''")
    final_dst = str(xlsx_path).replace("'", "''")
    ps = f"""
$src = '{src}'
$tmp = '{tmp_dst}'
$final = '{final_dst}'
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {{
  $wb = $xl.Workbooks.Open($src)
  $wb.SaveAs($tmp, 51)
  $wb.Close($false)
}} finally {{
  $xl.Quit()
  [System.Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null
}}
Move-Item -Force -Path $tmp -Destination $final
"""
    r = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps],
        capture_output=True,
        text=True,
    )
    if r.returncode != 0 or not xlsx_path.is_file():
        raise RuntimeError(
            "Cannot convert .xls to .xlsx. For HTML exports: pip install lxml. "
            "For binary .xls: pip install python-calamine or xlrd, or use Excel.\n"
            + (r.stderr or r.stdout or "")
        )
    return xlsx_path


def transform_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()

    # Export Opella .xlsx: cột Program nằm trong 3 cột đầu — đổi tên rồi mới bỏ Supplier*.
    if "Program" in df.columns and "PromotionID#program" not in df.columns:
        df = df.rename(columns={"Program": "PromotionID#program"})

    drop_front = [c for c in ("OrderID", "SupplierCode", "SupplierName") if c in df.columns]
    if drop_front:
        df = df.drop(columns=drop_front)
    else:
        # Legacy ZIP/.xls: cắt 3 cột đầu (OrderID, SupplierCode, SupplierName).
        df = df.iloc[:, 3:].copy()

    # Export mới (Bonus Payment - Opella …): remark nằm ở RemarkOriginal; cột Remark
    # thường trống và đứng *sau* Status — phải đưa Remark lên trước khi cắt từ Status.
    if "RemarkOriginal" in df.columns:
        remark_vals = df["RemarkOriginal"].copy()
        drop_cols = [c for c in ("RemarkOriginal", "Remark") if c in df.columns]
        df = df.drop(columns=drop_cols)
        if "Status" in df.columns:
            status_i = int(df.columns.get_loc("Status"))
            cols = list(df.columns)
            cols.insert(status_i, "Remark")
            df["Remark"] = remark_vals
            df = df.loc[:, cols]
        else:
            df["Remark"] = remark_vals
    elif "Remark" not in df.columns:
        raise ValueError("Missing column 'Remark' (hoặc 'RemarkOriginal')")

    def fix_remark(x):
        if pd.isna(x):
            return x
        u = str(x).upper()
        has_entero = "ENTEROGERMINA" in u
        has_calcium = "CALCIUM" in u
        # Cùng ô có cả ENTEROGERMINA + CALCIUM → ALL
        if has_entero and has_calcium:
            return "ALL"
        if has_entero:
            return "IMPORT"
        if has_calcium:
            return "LOCAL"
        return x

    df["Remark"] = df["Remark"].apply(fix_remark)
    if "Status" not in df.columns:
        raise ValueError("Missing column 'Status'")
    idx = df.columns.get_loc("Status")
    if isinstance(idx, slice):
        idx = idx.start
    df = df.iloc[:, :idx]
    # RemainAmount = 0 → thay bằng RemainFOC (trước khi bỏ cột RemainFOC).
    if "RemainAmount" in df.columns and "RemainFOC" in df.columns:
        amt = pd.to_numeric(df["RemainAmount"], errors="coerce").fillna(0)
        foc = pd.to_numeric(df["RemainFOC"], errors="coerce").fillna(0)
        df["RemainAmount"] = amt.where(amt != 0, foc)
    for col in (
        "Area",
        "Regional",
        "TotalQtyFOC",
        "PaidFOC",
        "RemainFOC",
    ):
        if col in df.columns:
            df = df.drop(columns=[col])
    return df


def build_sheet2_cust_summary(merged: pd.DataFrame) -> pd.DataFrame:
    """
    Sheet2: CustCode | IMPORT | LOCAL | ALL | Grand Total
    IMPORT / LOCAL / ALL = tổng RemainAmount theo Remark
    (ENTEROGERMINA→IMPORT, CALCIUM→LOCAL, cả hai→ALL).
    Ô = 0 để trống như bảng mẫu.
    """
    m = merged.copy()
    m["RemainAmount"] = pd.to_numeric(m["RemainAmount"], errors="coerce").fillna(0)
    g = m.groupby(["CustCode", "Remark"], as_index=False)["RemainAmount"].sum()
    if g.empty:
        return pd.DataFrame(columns=["CustCode", "IMPORT", "LOCAL", "ALL", "Grand Total"])
    pivot = g.pivot(index="CustCode", columns="Remark", values="RemainAmount").fillna(0)
    pivot.columns = [str(c).strip().upper() for c in pivot.columns]
    idx = pivot.index
    imp = pivot["IMPORT"] if "IMPORT" in pivot.columns else pd.Series(0.0, index=idx)
    loc = pivot["LOCAL"] if "LOCAL" in pivot.columns else pd.Series(0.0, index=idx)
    all_ = pivot["ALL"] if "ALL" in pivot.columns else pd.Series(0.0, index=idx)
    out = pd.DataFrame({"CustCode": idx.astype("Int64")})
    out["IMPORT"] = imp.values
    out["LOCAL"] = loc.values
    out["ALL"] = all_.values
    out["Grand Total"] = out["IMPORT"] + out["LOCAL"] + out["ALL"]
    out = out.sort_values("CustCode", ignore_index=True)
    for col in ("IMPORT", "LOCAL", "ALL", "Grand Total"):
        out[col] = out[col].replace(0, pd.NA)
    return out


def merge_rep_and_format(
    df: pd.DataFrame,
    code_rep_path: Path,
    xlsx_out: Path,
) -> Path:
    code = pd.read_excel(code_rep_path)
    code["CustCode"] = pd.to_numeric(code["CustCode"], errors="coerce").astype("Int64")
    df["CustCode"] = df["CustCode"].astype("Int64")
    merged = df.merge(code[["CustCode", "REP"]], on="CustCode", how="inner")
    out = merged.drop(columns=["REP"])
    sheet2 = build_sheet2_cust_summary(merged)
    mid = xlsx_out.with_name(xlsx_out.stem + "._mid_.xlsx")
    with pd.ExcelWriter(mid, engine="openpyxl") as writer:
        out.to_excel(writer, sheet_name="Sheet1", index=False)
        sheet2.to_excel(writer, sheet_name="Sheet2", index=False)

    reps = merged["REP"].reset_index(drop=True)

    def _header_col(worksheet, name: str) -> int:
        for c in range(1, worksheet.max_column + 1):
            if worksheet.cell(1, c).value == name:
                return c
        raise KeyError(f"Column {name!r} not found in sheet header row")

    wb = load_workbook(mid)
    ws = wb["Sheet1"]
    col_remain = _header_col(ws, "RemainAmount")
    col_remark = _header_col(ws, "Remark")
    col_rep = ws.max_column + 1
    ws.cell(1, col_rep).value = "REP"
    for r in range(2, ws.max_row + 1):
        ws.cell(row=r, column=col_remain).number_format = REMAIN_FMT
        cell_rmk = ws.cell(row=r, column=col_remark)
        v = cell_rmk.value
        s = str(v).strip().upper() if v is not None else ""
        if s == "LOCAL":
            cell_rmk.fill = FILL_LOCAL
        elif s == "IMPORT":
            cell_rmk.fill = FILL_IMPORT
        elif s == "ALL":
            cell_rmk.fill = FILL_ALL
        val = reps.iloc[r - 2]
        if pd.notna(val):
            ws.cell(row=r, column=col_rep).value = str(val).strip()
        else:
            ws.cell(row=r, column=col_rep).value = None

    ws2 = wb["Sheet2"]
    for c in range(2, ws2.max_column + 1):
        for r in range(2, ws2.max_row + 1):
            cell = ws2.cell(row=r, column=c)
            if cell.value is not None and cell.value != "":
                cell.number_format = REMAIN_FMT

    try:
        wb.save(xlsx_out)
        mid.unlink(missing_ok=True)
        return xlsx_out.resolve()
    except OSError:
        alt = xlsx_out.with_name(xlsx_out.stem + " - pipeline.xlsx")
        wb.save(alt)
        mid.unlink(missing_ok=True)
        print("Warning: could not save to (file open?):", xlsx_out, file=sys.stderr)
        print("Wrote:", alt, file=sys.stderr)
        return alt.resolve()


def newest_xlsx_source_in(folder: Path) -> Path | None:
    """File .xlsx nguồn trong work-root (bỏ qua UPDATE TRA THUONG* và file khóa ~$)."""
    xs = [
        p
        for p in folder.iterdir()
        if p.is_file()
        and p.suffix.lower() == ".xlsx"
        and not p.name.startswith("~$")
        and not p.name.upper().startswith("UPDATE TRA THUONG")
        and p.name != WORK_XLSX_NAME
        and "._mid_" not in p.name
        and " - pipeline" not in p.name
    ]
    if not xs:
        return None
    return max(xs, key=lambda p: p.stat().st_mtime)


def main() -> int:
    ap = argparse.ArgumentParser(
        description="Tra thuong bonus pipeline (ZIP hoặc .xlsx -> dated xlsx in work-root, default trathuong)"
    )
    ap.add_argument(
        "--zip",
        type=Path,
        default=None,
        help="Path to input .zip (default: newest *.zip in --work-root nếu không có --xlsx)",
    )
    ap.add_argument(
        "--xlsx",
        type=Path,
        default=None,
        help="Path to input .xlsx nguồn (vd. Bonus Payment - Opella …). Bỏ qua bước giải nén ZIP.",
    )
    ap.add_argument(
        "--code-rep",
        type=Path,
        default=Path("CodeRep.xlsx"),
        help="Path to CodeRep.xlsx",
    )
    ap.add_argument(
        "--work-root",
        type=Path,
        default=Path("trathuong"),
        help="Thư mục làm việc: chứa ZIP/xlsx nguồn, file kết quả UPDATE TRA THUONG dd.mm.yyyy.xlsx (mặc định trathuong)",
    )
    ap.add_argument(
        "--clean",
        action="store_true",
        help="Delete existing extract folder before unzip (close Excel/IDE if files are open)",
    )
    ap.add_argument(
        "--saletotal-dir",
        type=Path,
        default=DEFAULT_SALETOTAL_DIR,
        help="Thư mục lưu bản sao file kết quả (mặc định c:\\LINH\\minimax\\saletotal)",
    )
    ap.add_argument(
        "--no-saletotal-copy",
        action="store_true",
        help="Không chép bản sao vào saletotal",
    )
    ap.add_argument(
        "--webhook",
        action="store_true",
        help="Opt-in: POST file kết quả lên webhook n8n (mặc định: không gửi)",
    )
    ap.add_argument(
        "--no-webhook",
        action="store_true",
        help="Giữ tương thích; mặc định đã không gửi webhook",
    )
    ap.add_argument(
        "--webhook-url",
        type=str,
        default=None,
        help="URL Webhook n8n (khi dùng sẽ gửi; hoặc kèm --webhook + TRA_THUONG_WEBHOOK_URL)",
    )
    ap.add_argument(
        "--webhook-timeout",
        type=float,
        default=300.0,
        help="Timeout giây khi gọi webhook (mặc định 300; chỉ khi bật gửi)",
    )
    args = ap.parse_args()

    work_root = args.work_root.resolve()
    work_root.mkdir(parents=True, exist_ok=True)
    code_rep = args.code_rep.resolve()

    if not code_rep.is_file():
        print("CodeRep.xlsx not found:", code_rep, file=sys.stderr)
        return 1

    extract_dir: Path | None = None
    zip_path: Path | None = None
    source_xlsx: Path | None = None

    if args.xlsx is not None:
        source_xlsx = args.xlsx.resolve()
        if not source_xlsx.is_file():
            print("XLSX not found:", source_xlsx, file=sys.stderr)
            return 1
        work_xlsx = source_xlsx
        print("Input xlsx:", work_xlsx)
    else:
        if args.zip is not None:
            zip_path = args.zip.resolve()
        else:
            z = newest_zip_in(work_root)
            if z is None:
                # Fallback: file .xlsx nguồn trong work-root (khi hôm nay không có ZIP)
                x = newest_xlsx_source_in(work_root)
                if x is not None:
                    source_xlsx = x.resolve()
                    work_xlsx = source_xlsx
                    print("No ZIP — dùng xlsx nguồn:", work_xlsx)
                else:
                    print(
                        "No .zip / .xlsx nguồn in",
                        work_root,
                        "— copy ZIP hoặc truyền --zip / --xlsx",
                        file=sys.stderr,
                    )
                    return 1
            else:
                zip_path = z.resolve()

        if zip_path is not None:
            if not zip_path.is_file():
                print("ZIP not found:", zip_path, file=sys.stderr)
                return 1

            stem = zip_path.stem
            extract_dir = work_root / stem
            if args.clean and extract_dir.exists():
                shutil.rmtree(extract_dir)
            extract_dir.mkdir(parents=True, exist_ok=True)
            extract_zip(zip_path, extract_dir)

            xls_path = find_xls(extract_dir)
            if xls_path is None:
                print("No .xls file inside zip.", file=sys.stderr)
                return 1
            target_xls = extract_dir / TARGET_XLS_NAME
            if xls_path.resolve() != target_xls.resolve():
                if target_xls.exists():
                    target_xls.unlink()
                xls_path.rename(target_xls)

            work_xlsx = extract_dir / WORK_XLSX_NAME
            if target_xls.exists():
                work_xlsx = xls_to_xlsx(target_xls, work_xlsx)

    df = pd.read_excel(work_xlsx)
    df = transform_dataframe(df)
    final_xlsx = work_root / dated_output_filename()
    out_path = merge_rep_and_format(df, code_rep, final_xlsx)

    print("OK:", out_path)
    print("Rows:", len(pd.read_excel(out_path)))

    if not args.no_saletotal_copy:
        sale_dir = args.saletotal_dir.resolve()
        sale_dir.mkdir(parents=True, exist_ok=True)
        copy_dest = sale_dir / out_path.name
        shutil.copy2(out_path, copy_dest)
        print("Copy saletotal:", copy_dest)

    hook = resolve_webhook_url(args)
    if hook:
        try:
            post_result_xlsx_to_n8n(hook, out_path, timeout=args.webhook_timeout)
            print("Webhook OK:", hook)
        except Exception as e:
            print("Warning: n8n webhook failed:", e, file=sys.stderr)
    else:
        print("Webhook: skipped (default off; enable with --webhook or --webhook-url)")

    # ZIP mode: xóa ZIP + thư mục giải nén. XLSX nguồn: giữ lại (không xóa).
    if zip_path is not None:
        try:
            if zip_path.is_file():
                zip_path.unlink()
                print("Removed ZIP:", zip_path)
        except OSError as e:
            print("Warning: could not remove ZIP:", zip_path, e, file=sys.stderr)
    if extract_dir is not None:
        try:
            if extract_dir.is_dir():
                shutil.rmtree(extract_dir)
                print("Removed extract folder:", extract_dir)
        except OSError as e:
            print("Warning: could not remove extract folder:", extract_dir, e, file=sys.stderr)
    if source_xlsx is not None and source_xlsx.is_file():
        print("Kept source xlsx (not removed):", source_xlsx)

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
