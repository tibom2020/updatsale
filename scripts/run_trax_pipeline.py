"""
Pipeline: Trax export (data - *.xlsx, sheet Export) + template UPDATE TRAX*.xlsx
→ UPDATE TRAX dd.mm.yyyy.xlsx trong work-root (mặc định trax), POST webhook n8n,
xóa mọi file khác trong thư mục. Không chép saletotal.

Xem WORKFLOW_TRAX.md.
"""
from __future__ import annotations

import argparse
import io
import json
import os
import re
import shutil
import sys
import uuid
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen
from xml.etree import ElementTree as ET

import pandas as pd
from openpyxl import load_workbook

DEFAULT_WORK_ROOT = Path(r"c:\LINH\minimax\trax")
# Mặc định webhook **Test** (Listen for test event trên n8n). Production: --webhook-production hoặc TRAX_WEBHOOK_URL.
DEFAULT_N8N_WEBHOOK_TEST = "https://3a5f4vjop.tino.page/webhook-test/cursor-to-zalo"
DEFAULT_N8N_WEBHOOK_PRODUCTION = "https://3a5f4vjop.tino.page/webhook/cursor-to-zalo"
DEFAULT_N8N_WEBHOOK = DEFAULT_N8N_WEBHOOK_TEST

SHEET2_NAME = "Sheet2"

EXPORT_SHEET = "Export"
SHEET1_NAME = "Sheet1"
HEADERS = (
    "Store Number",
    "RPC Actual",
    "Perfect Store Actual",
    "Perfect Store Target",
)

REQUIRED_EXPORT_COLS = (
    "Store Number",
    "RPC Actual",
    "MSL Actual",
    "MSL Target",
    "Primary Actual",
    "Primary Target",
)

EXT_LINK_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink"
)


def _fmt_achive_value(v) -> str:
    if pd.isna(v):
        return "—"
    try:
        x = float(v)
        if -0.01 <= x <= 2.0:
            return f"{x * 100:.2f}%"
        return f"{x:.4f}"
    except (TypeError, ValueError):
        return str(v).strip()


def _sheet2_achive_rpc_ps_columns(df: pd.DataFrame) -> tuple[str | None, str | None]:
    """Cột %Achive (RPC) và %Achive.1 / PS trên Sheet2 — tìm theo tên chứa achive/achieve."""
    hits: list[str] = []
    for c in df.columns:
        s = str(c).strip().lower().replace(" ", "")
        if "achive" in s or "achieve" in s:
            hits.append(str(c))
    if len(hits) >= 2:
        return hits[0], hits[1]
    if len(hits) == 1:
        return hits[0], None
    return None, None


def _sheet2_cell_float(v) -> float | None:
    if pd.isna(v):
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def build_sheet2_preview_bundle(xlsx_path: Path) -> dict[str, Any]:
    """Preview Sheet2: text + danh sách Rep với %Achive-RPC / %Achive-PS (số thô cho JSON)."""
    reps_json: list[dict[str, Any]] = []
    try:
        df = pd.read_excel(xlsx_path, sheet_name=SHEET2_NAME, engine="openpyxl")
    except Exception as e:
        return {
            "preview_text": f"[Trax] Không đọc được Sheet2: {e}",
            "reps": [],
        }
    if df.empty or len(df.columns) < 2:
        return {"preview_text": "[Trax] Sheet2 trống hoặc không đủ cột.", "reps": []}
    rep_col = df.columns[0]
    col_rpc, col_ps = _sheet2_achive_rpc_ps_columns(df)
    if col_rpc is None:
        return {
            "preview_text": (
                "[Trax] Sheet2 không tìm thấy cột %Achive/%Achieve (RPC/PS). "
                f"Các cột: {list(df.columns)}"
            ),
            "reps": [],
        }
    lines: list[str] = [
        "[Trax] Thông báo %Achive-RPC và %Achive-PS theo Rep (Sheet2, file kết quả):",
        "",
    ]
    for _, row in df.iterrows():
        rep = row[rep_col]
        if pd.isna(rep) or str(rep).strip() == "":
            continue
        r = str(rep).strip()
        if r.lower() == "grand total":
            continue
        rpc_raw = _sheet2_cell_float(row[col_rpc])
        ps_raw = _sheet2_cell_float(row[col_ps]) if col_ps is not None else None
        item: dict[str, Any] = {"rep": r, "achive_rpc": rpc_raw}
        if col_ps is not None:
            item["achive_ps"] = ps_raw
        reps_json.append(item)
        rpc_s = _fmt_achive_value(row[col_rpc])
        if col_ps is not None:
            ps_s = _fmt_achive_value(row[col_ps])
            lines.append(f"• {r} — %Achive-RPC: {rpc_s}; %Achive-PS: {ps_s}")
        else:
            lines.append(f"• {r} — %Achive-RPC: {rpc_s}")
    if len(lines) <= 2:
        return {
            "preview_text": (
                "[Trax] Sheet2 không có dòng Rep (hoặc pivot chưa cập nhật). "
                "Mở file trong Excel, Refresh pivot nếu cần, rồi chạy lại."
            ),
            "reps": [],
        }
    return {"preview_text": "\n".join(lines), "reps": reps_json}


def build_trax_n8n_message_from_sheet2(xlsx_path: Path) -> str:
    """Text preview (console) — cùng nội dung với `sheet2_preview.text` trong metadata JSON."""
    return build_sheet2_preview_bundle(xlsx_path)["preview_text"]


def dated_output_filename(when: datetime | None = None) -> str:
    d = (when or datetime.now()).strftime("%d.%m.%Y")
    return f"UPDATE TRAX {d}.xlsx"


def post_result_xlsx_to_n8n(
    webhook_url: str,
    xlsx_path: Path,
    *,
    metadata: dict[str, Any],
    timeout: float = 300.0,
) -> None:
    """POST multipart: `flow` (text), `metadata` (JSON — có Sheet2 preview), `file` (.xlsx).

    Chỉ **một** part nhị phân là file Excel; `flow` + `metadata` là text/json (giống pipeline Tra thưởng).
    """
    file_bytes = xlsx_path.read_bytes()
    fname = xlsx_path.name
    meta_str = json.dumps(metadata, ensure_ascii=False)
    bnd = uuid.uuid4().hex
    crlf = b"\r\n"
    safe_fn = fname.replace("\\", "\\\\").replace('"', '\\"')
    parts: list[bytes] = [
        f"--{bnd}".encode() + crlf,
        b'Content-Disposition: form-data; name="flow"\r\n\r\n',
        b"trax" + crlf,
        f"--{bnd}".encode() + crlf,
        b'Content-Disposition: form-data; name="metadata"\r\n',
        b"Content-Type: application/json; charset=utf-8\r\n\r\n",
        meta_str.encode("utf-8") + crlf,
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
        headers={
            "Content-Type": f"multipart/form-data; boundary={bnd}",
            "X-MM-Flow": "trax",
            "X-MM-Workflow": "trax",
            "X-MM-Filename": fname,
        },
    )
    with urlopen(req, timeout=timeout) as resp:
        resp.read()


def resolve_webhook_url(args: argparse.Namespace) -> str | None:
    if getattr(args, "no_webhook", False):
        return None
    if getattr(args, "webhook_url", None):
        u = str(args.webhook_url).strip()
        return u or None
    env = os.environ.get("TRAX_WEBHOOK_URL", "").strip()
    if env:
        return env
    if getattr(args, "webhook_production", False):
        return DEFAULT_N8N_WEBHOOK_PRODUCTION
    return DEFAULT_N8N_WEBHOOK


def newest_data_xlsx(folder: Path) -> Path | None:
    xs = [p for p in folder.iterdir() if p.is_file() and p.suffix.lower() == ".xlsx"]
    data = [p for p in xs if p.name.lower().startswith("data - ")]
    if not data:
        return None
    return max(data, key=lambda p: p.stat().st_mtime)


def resolve_template(work_root: Path, out_name: str) -> Path | None:
    """Newest UPDATE TRAX*.xlsx excluding today's output if another candidate exists."""
    xs = [
        p
        for p in work_root.iterdir()
        if p.is_file()
        and p.suffix.lower() == ".xlsx"
        and p.name.upper().startswith("UPDATE TRAX")
    ]
    if not xs:
        return None
    out_lower = out_name.lower()
    others = [p for p in xs if p.name.lower() != out_lower]
    pool = others if others else xs
    return max(pool, key=lambda p: p.stat().st_mtime)


def build_four_column_frame(df_export: pd.DataFrame) -> pd.DataFrame:
    missing = [c for c in REQUIRED_EXPORT_COLS if c not in df_export.columns]
    if missing:
        raise ValueError(f"Sheet Export thiếu cột: {missing}. Có: {list(df_export.columns)}")
    pa = pd.to_numeric(df_export["Primary Actual"], errors="coerce").fillna(0)
    ma = pd.to_numeric(df_export["MSL Actual"], errors="coerce").fillna(0)
    pt = pd.to_numeric(df_export["Primary Target"], errors="coerce").fillna(0)
    mt = pd.to_numeric(df_export["MSL Target"], errors="coerce").fillna(0)
    rpc = pd.to_numeric(df_export["RPC Actual"], errors="coerce")
    out = pd.DataFrame(
        {
            "Store Number": df_export["Store Number"],
            "RPC Actual": rpc,
            "Perfect Store Actual": ma + pa,
            "Perfect Store Target": mt + pt,
        }
    )
    return out


def clear_sheet_used(ws) -> None:
    mr = ws.max_row or 1
    mc = ws.max_column or 1
    for r in range(1, mr + 1):
        for c in range(1, mc + 1):
            ws.cell(r, c).value = None


def write_sheet1_values(wb, frame: pd.DataFrame) -> None:
    if SHEET1_NAME not in wb.sheetnames:
        raise ValueError(f"Workbook thiếu sheet '{SHEET1_NAME}'. Có: {wb.sheetnames}")
    ws = wb[SHEET1_NAME]
    clear_sheet_used(ws)
    for j, h in enumerate(HEADERS, start=1):
        ws.cell(1, j, value=h)
    for i in range(len(frame)):
        row = i + 2
        ws.cell(row, 1, value=frame["Store Number"].iloc[i])
        v = frame["RPC Actual"].iloc[i]
        ws.cell(row, 2, value=None if pd.isna(v) else v)
        ws.cell(row, 3, value=float(frame["Perfect Store Actual"].iloc[i]))
        ws.cell(row, 4, value=float(frame["Perfect Store Target"].iloc[i]))


def strip_external_links(xlsx_path: Path) -> None:
    """Remove xl/externalLinks and workbook rels / [Content_Types] overrides."""
    raw_in = xlsx_path.read_bytes()
    in_buf = io.BytesIO(raw_in)
    out_buf = io.BytesIO()
    with zipfile.ZipFile(in_buf, "r") as zin, zipfile.ZipFile(
        out_buf, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        for info in zin.infolist():
            name = info.filename
            if name.startswith("xl/externalLinks/"):
                continue
            data = zin.read(name)
            if name == "xl/_rels/workbook.xml.rels":
                root = ET.fromstring(data)
                kill = [
                    el
                    for el in root
                    if el.tag.endswith("Relationship")
                    and el.get("Type") == EXT_LINK_REL_TYPE
                ]
                for el in kill:
                    root.remove(el)
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            elif name == "[Content_Types].xml":
                text = data.decode("utf-8")
                text = re.sub(
                    r"\s*<Override[^>]*PartName=\"/xl/externalLinks/[^\"]+\"[^>]*/>",
                    "",
                    text,
                )
                data = text.encode("utf-8")
            zout.writestr(info, data)
    xlsx_path.write_bytes(out_buf.getvalue())


def save_workbook_safe(wb, dest: Path) -> Path:
    dest.parent.mkdir(parents=True, exist_ok=True)
    tmp = dest.with_name(dest.stem + "._pipeline_.xlsx")
    try:
        wb.save(tmp)
        tmp.replace(dest)
        return dest
    except OSError:
        alt = dest.with_name(dest.stem + " - pipeline.xlsx")
        wb.save(alt)
        tmp.unlink(missing_ok=True)
        print("Warning: could not overwrite (file open?). Saved to:", alt, file=sys.stderr)
        return alt


def cleanup_work_root(work_root: Path, keep: Path) -> None:
    keep_res = keep.resolve()
    for p in list(work_root.iterdir()):
        if p.resolve() == keep_res:
            continue
        try:
            if p.is_file():
                p.unlink()
                print("Removed:", p)
            elif p.is_dir():
                shutil.rmtree(p)
                print("Removed dir:", p)
        except OSError as e:
            print("Warning: could not remove:", p, e, file=sys.stderr)


def _ensure_utf8_stdio() -> None:
    """Tránh UnicodeEncodeError khi in tiếng Việt trên Windows (cp1252)."""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")
        except Exception:
            pass


def main() -> int:
    _ensure_utf8_stdio()
    ap = argparse.ArgumentParser(description="Trax → UPDATE TRAX dd.mm.yyyy.xlsx + webhook (no saletotal).")
    ap.add_argument(
        "--work-root",
        type=Path,
        default=DEFAULT_WORK_ROOT,
        help="Thư mục trax (mặc định c:\\LINH\\minimax\\trax)",
    )
    ap.add_argument(
        "--data",
        type=Path,
        default=None,
        help="File export data - *.xlsx (mặc định: mới nhất trong work-root)",
    )
    ap.add_argument(
        "--template",
        type=Path,
        default=None,
        help="File UPDATE TRAX*.xlsx mẫu (mặc định: mới nhất trong work-root, trùng output thì vẫn dùng được)",
    )
    ap.add_argument(
        "--no-webhook",
        action="store_true",
        help="Không POST lên n8n",
    )
    ap.add_argument(
        "--webhook-url",
        type=str,
        default=None,
        help="URL webhook (mặc định: TRAX_WEBHOOK_URL, hoặc webhook-test trong script)",
    )
    ap.add_argument(
        "--webhook-production",
        action="store_true",
        help="Dùng webhook Production (…/webhook/cursor-to-zalo) thay vì webhook-test mặc định",
    )
    ap.add_argument(
        "--webhook-timeout",
        type=float,
        default=300.0,
        help="Timeout giây webhook (mặc định 300)",
    )
    ap.add_argument(
        "--no-strip-external-links",
        action="store_true",
        help="Không gỡ externalLinks trong file xlsx (mặc định: gỡ)",
    )
    args = ap.parse_args()

    work_root = args.work_root.resolve()
    work_root.mkdir(parents=True, exist_ok=True)
    out_name = dated_output_filename()
    out_path = work_root / out_name

    if args.data is not None:
        data_path = args.data.resolve()
    else:
        d = newest_data_xlsx(work_root)
        if d is None:
            print("No 'data - *.xlsx' in", work_root, file=sys.stderr)
            return 1
        data_path = d

    if not data_path.is_file():
        print("Data file not found:", data_path, file=sys.stderr)
        return 1

    if args.template is not None:
        tmpl_path = args.template.resolve()
    else:
        t = resolve_template(work_root, out_name)
        if t is None:
            print(
                "No UPDATE TRAX*.xlsx template in",
                work_root,
                "— đặt workbook mẫu (Sheet2, DANH SACH, RPC, Sheet1) vào đây hoặc --template",
                file=sys.stderr,
            )
            return 1
        tmpl_path = t

    if not tmpl_path.is_file():
        print("Template not found:", tmpl_path, file=sys.stderr)
        return 1

    df_exp = pd.read_excel(data_path, sheet_name=EXPORT_SHEET, engine="openpyxl")
    frame = build_four_column_frame(df_exp)

    wb = load_workbook(tmpl_path, data_only=False, keep_vba=False)
    write_sheet1_values(wb, frame)
    saved = save_workbook_safe(wb, out_path)
    wb.close()

    if not args.no_strip_external_links:
        try:
            strip_external_links(saved)
        except Exception as e:
            print("Warning: strip_external_links failed:", e, file=sys.stderr)

    print("OK:", saved)
    print("Rows:", len(frame))

    sheet2_bundle = build_sheet2_preview_bundle(saved)
    n8n_message = sheet2_bundle["preview_text"]
    if n8n_message:
        preview = n8n_message.split("\n")[:5]
        tail = "..." if len(n8n_message) > 500 else ""
        print("Message (preview):", " | ".join(preview)[:500] + tail)

    hook = resolve_webhook_url(args)
    if hook:
        meta = {
            "workflow": "trax",
            "flow": "trax",
            "filename": saved.name,
            "sheet2_preview": {
                "text": sheet2_bundle["preview_text"],
                "reps": sheet2_bundle["reps"],
            },
        }
        try:
            post_result_xlsx_to_n8n(
                hook, saved, metadata=meta, timeout=args.webhook_timeout
            )
            print("Webhook OK:", hook)
        except Exception as e:
            print("Warning: n8n webhook failed:", e, file=sys.stderr)

    cleanup_work_root(work_root, saved)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
