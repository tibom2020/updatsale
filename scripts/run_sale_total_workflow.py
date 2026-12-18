"""
WORKFLOW_SALE_TOTAL — Sao chép base SALE UPDATE, thay 6 sheet từ nguồn → SALE UPDATE dd.mm.yyyy.xlsx.

Xem WORKFLOW_SALE_TOTAL.md.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
import uuid
from datetime import datetime
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows

REPO = Path(__file__).resolve().parents[1]
# Opt-in webhook n8n (mặc định tắt). URL dự phòng khi dùng --webhook.
DEFAULT_N8N_WEBHOOK = "https://3a5f4vjop.tino.page/webhook/cursor-to-zalo"
DEFAULT_SALETOTAL = REPO / "saletotal"
DEFAULT_SALEGG = REPO / "salegg"
DEFAULT_SALEBM = REPO / "salebm"
DEFAULT_TRATHUONG = REPO / "trathuong"

# (dest_sheet_name, source_key) — source_key maps to read_excel sheet_name
SHEET_JOBS: list[tuple[str, str, str]] = [
    ("Tien tra Thuong", "tra", "Sheet2"),
    ("Sale Giga", "gg", "Sheet2"),
    ("MSL", "gg", "Sheet4"),
    ("Product Giga", "gg", "Sheet3"),
    ("SaleBM", "bm", "Sheet2"),
    ("Product BM", "bm", "Sheet3"),
]

SHEET_JOB_TITLES = frozenset(s[0] for s in SHEET_JOBS)

# Công thức tham chiếu file ngoài qua externalLink ( [1], [2], … ) — Excel repair + mobile lỗi
_EXT_WORKBOOK_REF = re.compile(r"\[\d+\]")

# Ký tự điều khiển XML — gây file “lỗi nội dung” trên Excel mobile
_ILLEGAL_XML_CHARS = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F]")


def _sanitize_df(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()

    def clean_cell(v):
        if isinstance(v, str):
            return _ILLEGAL_XML_CHARS.sub("", v)
        return v

    for col in out.columns:
        if out[col].dtype == object:
            out[col] = out[col].map(clean_cell)
    return out


def _normalize_sbm_customer_id(df: pd.DataFrame) -> pd.DataFrame:
    """Giữ buymed_customer_id dạng số cho sheet SaleBM."""
    col = "buymed_customer_id"
    if col not in df.columns:
        return df
    out = df.copy()
    out[col] = pd.to_numeric(out[col], errors="coerce").astype("Int64")
    return out


def _strip_external_workbook_deps(
    wb,
    wb_values_only,
    *,
    rebuilt_sheet_titles: frozenset[str],
) -> None:
    """Gỡ externalLink + công thức [1]… trên sheet giữ từ base (không đụng sheet vừa ghép).

    File base SALE UPDATE thường có liên kết workbook ngoài; openpyxl lưu lại part
    `xl/externalLinks/` — Excel desktop “Repair”, mobile hay hỏng. Ta xóa link,
    defined name ngoài, và thay công thức có `[n]` bằng **giá trị** từ bản đọc
    data_only (chụp ngay sau copy base, trước khi thay 6 sheet).
    """
    wb._external_links.clear()

    for key in list(wb.defined_names.keys()):
        dn = wb.defined_names[key]
        try:
            if dn.attr_text and dn.is_external:
                del wb.defined_names[key]
        except Exception:
            continue

    for ws in wb.worksheets:
        for key in list(ws.defined_names.keys()):
            dn = ws.defined_names[key]
            try:
                if dn.attr_text and dn.is_external:
                    del ws.defined_names[key]
            except Exception:
                continue

    for ws in wb.worksheets:
        if ws.title in rebuilt_sheet_titles:
            continue
        try:
            ws_v = wb_values_only[ws.title]
        except KeyError:
            continue
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue
                if getattr(cell, "data_type", None) != "f":
                    continue
                ftext = str(cell.value)
                if not _EXT_WORKBOOK_REF.search(ftext):
                    continue
                try:
                    cell.value = ws_v[cell.coordinate].value
                except Exception:
                    cell.value = None


def _newest_xlsx(root: Path, pattern: str, *, exclude_name_prefix: str | None = None) -> Path | None:
    if not root.is_dir():
        return None
    best: Path | None = None
    best_t = -1.0
    for p in root.glob(pattern):
        if not p.is_file() or p.suffix.lower() != ".xlsx":
            continue
        if p.name.startswith("~$"):
            continue
        if exclude_name_prefix and p.name.startswith(exclude_name_prefix):
            continue
        t = p.stat().st_mtime
        if t > best_t:
            best_t = t
            best = p
    return best


def _pick_tra_thuong() -> Path | None:
    for root in (DEFAULT_SALETOTAL, DEFAULT_TRATHUONG):
        hit = _newest_xlsx(root, "UPDATE TRA THUONG*.xlsx")
        if hit:
            return hit
    return None


def _pick_sale_gg() -> Path | None:
    for root in (DEFAULT_SALETOTAL, DEFAULT_SALEGG):
        hit = _newest_xlsx(root, "* (SALE_GG).xlsx")
        if hit:
            return hit
    return None


def _pick_sale_bm() -> Path | None:
    for root in (DEFAULT_SALETOTAL, DEFAULT_SALEBM):
        hit = _newest_xlsx(root, "* (SALE_BM).xlsx")
        if hit:
            return hit
    return None


def _pick_base(*, exclude_output: Path | None = None) -> Path | None:
    """Bản SALE UPDATE mới nhất trong saletotal (không lấy file đích, không lấy bản tạm " - …")."""
    if not DEFAULT_SALETOTAL.is_dir():
        return None
    exclude_res = exclude_output.resolve() if exclude_output else None
    best: Path | None = None
    best_t = -1.0
    for p in DEFAULT_SALETOTAL.glob("SALE UPDATE*.xlsx"):
        if not p.is_file() or p.suffix.lower() != ".xlsx" or p.name.startswith("~$"):
            continue
        if exclude_res and p.resolve() == exclude_res:
            continue
        if " - " in p.stem:
            continue
        t = p.stat().st_mtime
        if t > best_t:
            best_t = t
            best = p
    return best


def default_output_path(output_dir: Path) -> Path:
    d = datetime.now()
    name = f"SALE UPDATE {d.day:02d}.{d.month:02d}.{d.year}.xlsx"
    return output_dir / name


def post_xlsx_to_n8n_webhook(
    webhook_url: str,
    xlsx_path: Path,
    metadata: dict,
    *,
    timeout: float = 300.0,
) -> None:
    """POST multipart/form-data: field `flow` (text), `metadata` (JSON), `file` (binary .xlsx).

    `flow` = `sale_update` để nút IF trên n8n tách khỏi trả thưởng (`tra_thuong`).
    """
    file_bytes = xlsx_path.read_bytes()
    fname = xlsx_path.name
    meta = json.dumps(metadata, ensure_ascii=False)
    bnd = uuid.uuid4().hex
    crlf = b"\r\n"
    safe_fn = fname.replace("\\", "\\\\").replace('"', '\\"')
    parts: list[bytes] = [
        f"--{bnd}".encode() + crlf,
        b'Content-Disposition: form-data; name="flow"\r\n\r\n',
        b"sale_update" + crlf,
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


def resolve_sale_total_webhook_url(args: argparse.Namespace) -> str | None:
    """Mặc định không gửi webhook. Opt-in: --webhook hoặc --webhook-url / env."""
    if getattr(args, "no_webhook", False):
        return None
    explicit_url = getattr(args, "webhook_url", None)
    if explicit_url:
        u = str(explicit_url).strip()
        return u or None
    if not getattr(args, "webhook", False):
        return None
    for key in ("SALE_TOTAL_WEBHOOK_URL", "TRA_THUONG_WEBHOOK_URL"):
        env = os.environ.get(key, "").strip()
        if env:
            return env
    return DEFAULT_N8N_WEBHOOK


def run(
    base: Path,
    tra: Path,
    gg: Path,
    bm: Path,
    output: Path,
) -> None:
    """Copy base rồi thay từng sheet đích bằng openpyxl (remove + create_sheet + append).

    Tránh pandas.ExcelWriter(mode='a', if_sheet_exists='replace') — dễ làm hỏng quan hệ
    OOXML (Excel desktop “Recover”, Excel điện thoại không mở được).
    """
    output.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(base, output)

    # Giá trị đã tính (cached) trên bản base — dùng khi bỏ công thức [1],[2],…
    wb_vals = load_workbook(output, data_only=True, keep_vba=False)

    sources = {"tra": tra, "gg": gg, "bm": bm}
    cache: dict[tuple[Path, str], pd.DataFrame] = {}

    def load_df(src: Path, sheet: str) -> pd.DataFrame:
        key = (src.resolve(), sheet)
        if key not in cache:
            cache[key] = pd.read_excel(src, sheet_name=sheet, engine="openpyxl")
        return cache[key].copy()

    wb = load_workbook(output, keep_vba=False)

    for dest_sheet, src_key, src_sheet in SHEET_JOBS:
        df = _sanitize_df(load_df(sources[src_key], src_sheet))
        if dest_sheet == "SaleBM":
            df = _normalize_sbm_customer_id(df)
        if dest_sheet in wb.sheetnames:
            idx = wb.sheetnames.index(dest_sheet)
            wb.remove(wb[dest_sheet])
            ws = wb.create_sheet(dest_sheet, idx)
        else:
            ws = wb.create_sheet(dest_sheet)
        for row in dataframe_to_rows(df, index=False, header=True):
            ws.append(list(row))

    _strip_external_workbook_deps(wb, wb_vals, rebuilt_sheet_titles=SHEET_JOB_TITLES)
    wb.save(output)


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, OSError, ValueError):
            pass

    ap = argparse.ArgumentParser(description="WORKFLOW_SALE_TOTAL — ghép 6 sheet vào SALE UPDATE.")
    ap.add_argument(
        "--base",
        "-b",
        type=Path,
        help="File SALE UPDATE … .xlsx làm nền (mặc định: bản SALE UPDATE* mới nhất trong saletotal, trừ file đích)",
    )
    ap.add_argument(
        "--tra-thuong",
        type=Path,
        help="UPDATE TRA THUONG … .xlsx (mặc định: mới nhất saletotal hoặc trathuong)",
    )
    ap.add_argument(
        "--sale-gg",
        type=Path,
        help="… (SALE_GG).xlsx (mặc định: mới nhất saletotal hoặc salegg)",
    )
    ap.add_argument(
        "--sale-bm",
        type=Path,
        help="… (SALE_BM).xlsx (mặc định: mới nhất saletotal hoặc salebm)",
    )
    ap.add_argument(
        "--output",
        "-o",
        type=Path,
        help="File .xlsx đích (mặc định: saletotal/SALE UPDATE dd.mm.yyyy.xlsx theo ngày hệ thống)",
    )
    ap.add_argument(
        "--output-dir",
        type=Path,
        default=DEFAULT_SALETOTAL,
        help="Thư mục cho tên mặc định SALE UPDATE … (mặc định: saletotal)",
    )
    ap.add_argument(
        "--webhook",
        action="store_true",
        help="Opt-in: POST file SALE UPDATE lên webhook n8n (mặc định: không gửi)",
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
        help="URL Webhook n8n (khi dùng sẽ gửi; hoặc kèm --webhook + SALE_TOTAL_WEBHOOK_URL)",
    )
    ap.add_argument(
        "--webhook-timeout",
        type=float,
        default=300.0,
        help="Timeout giây khi gọi webhook (mặc định 300; chỉ khi bật gửi)",
    )
    args = ap.parse_args()

    output = args.output or default_output_path(args.output_dir)
    base = args.base or _pick_base(exclude_output=output)
    if not base or not base.is_file():
        print(
            "Không tìm thấy file base (SALE UPDATE*.xlsx trong saletotal, trừ file đích). Dùng --base.",
            file=sys.stderr,
        )
        return 1

    tra = args.tra_thuong or _pick_tra_thuong()
    if not tra or not tra.is_file():
        print("Không tìm thấy UPDATE TRA THUONG*.xlsx. Dùng --tra-thuong.", file=sys.stderr)
        return 1

    gg = args.sale_gg or _pick_sale_gg()
    if not gg or not gg.is_file():
        print("Không tìm thấy * (SALE_GG).xlsx. Dùng --sale-gg.", file=sys.stderr)
        return 1

    bm = args.sale_bm or _pick_sale_bm()
    if not bm or not bm.is_file():
        print("Không tìm thấy * (SALE_BM).xlsx. Dùng --sale-bm.", file=sys.stderr)
        return 1

    print("Base:", base)
    print("Tra thưởng:", tra)
    print("SALE_GG:", gg)
    print("SALE_BM:", bm)
    print("Output:", output)

    run(base, tra, gg, bm, output)
    print("OK — đã ghi 6 sheet:", ", ".join(j[0] for j in SHEET_JOBS))

    hook = resolve_sale_total_webhook_url(args)
    if hook:
        meta = {
            "workflow": "sale_total",
            "flow": "sale_update",
            "sale_update": True,
            "filename": output.name,
        }
        try:
            post_xlsx_to_n8n_webhook(hook, output.resolve(), meta, timeout=args.webhook_timeout)
            print("Webhook OK:", hook)
        except Exception as e:
            print("Warning: n8n webhook failed:", e, file=sys.stderr)
    else:
        print("Webhook: skipped (default off; enable with --webhook or --webhook-url)")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
