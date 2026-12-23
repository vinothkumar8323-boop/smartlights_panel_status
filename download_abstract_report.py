"""Automatically download and filter the Abstract Report from smartlights.in.

Uses only Python stdlib + openpyxl (already installed). No Chrome/browser required.

Behavior when run with no arguments:
    python download_abstract_report.py

1. Logs in automatically to https://smartlights.in using configured credentials.
2. Downloads Abstract_Report.xls from /slm/home/report/abstractreport/.
3. Filters rows for:
     - Today's date (or --date YYYY-MM-DD)
     - Report time after 5:00 PM (>= 17:00:00), keeping the latest entry per project
     - Only the 20 requested projects (in the specified order)
4. Writes a formatted Excel workbook (Abstract_Report_Filtered.xlsx) with headers:
     Region, Total Installed, Communicated, Not Communicated, Bypass,
     High Current, Meter Comm Fail, Contactor Failure, MCB Trip, Working %
"""

from __future__ import annotations

import argparse
import datetime
import html
import http.cookiejar
import os
import smtplib
import ssl
import struct
import sys
import urllib.error
import urllib.parse
import urllib.request
from email.message import EmailMessage
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_URL = "https://smartlights.in"
LOGIN_URL = f"{BASE_URL}/slm/home/"
LOGOUT_URL = f"{BASE_URL}/slm/home/logout/"
LIVEVIEW_URL = f"{BASE_URL}/slm/home/liveview/"
ABSTRACT_REPORT_URL = f"{BASE_URL}/slm/home/report/abstractreport/"

def _load_dotenv(env_path: Path) -> None:
    """Load simple KEY=VALUE pairs from a local .env file without overriding os.environ."""
    if not env_path.exists():
        return
    for raw_line in env_path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = value


_load_dotenv(Path(__file__).resolve().parent / ".env")

DEFAULT_USER = os.environ.get("SMARTLIGHTS_USER", "")
DEFAULT_PASSWORD = os.environ.get("SMARTLIGHTS_PASSWORD", "")

TARGET_PROJECTS = [
    "erode",
    "tiruppur",
    "vellore",
    "tiruppurregion",
    "goanorth",
    "goasouth",
    "jodhpur",
    "chittoor",
    "kadapa",
    "jharkhand",
    "jaipur",
    "anantapur",
    "punjab",
    "lucknow",
    "west-bengal",
    "nashik",
    "jaipur-eipl",
    "spectrum",
    "kadapa-kmc",
    "varanasi",
]

ZERO_CAL_PROJECTS = {
    "erode",
    "tiruppur",
    "vellore",
    "tiruppurregion",
}

OUTPUT_HEADERS = [
    "Region",
    "Total Installed",
    "Communicated",
    "Not Communicated",
    "Bypass",
    "High Current",
    "Meter Comm Fail",
    "Contactor Failure",
    "MCB Trip",
    "Working %",
]

# Maps output header -> source header name (case-insensitive) in Abstract_Report.xls
HEADER_MAPPING = {
    "Region": "project name",
    "Total Installed": "total installed",
    "Communicated": "communicated",
    "Not Communicated": "not communicated",
    "Bypass": "cal",
    "High Current": "high current",
    "Meter Comm Fail": "meter comm fail",
    "Contactor Failure": "contactor failure",
    "MCB Trip": "mcb trip",
    "Working %": "working %",
}

EXCEL_EPOCH = datetime.date(1899, 12, 30)
CUTOFF_TIME = datetime.time(17, 0, 0)  # 5:00 PM


def download_abstract_xls(username: str, password: str, raw_dest: Path | None, timeout: int = 120) -> bytes:
    cookie_jar = http.cookiejar.CookieJar()
    opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cookie_jar))
    opener.addheaders = [
        ("User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"),
        ("Referer", f"{BASE_URL}/"),
    ]

    # 1. Establish initial session
    opener.open(f"{BASE_URL}/", timeout=30).read()

    # 2. Authenticate via POST /slm/home/
    form_data = urllib.parse.urlencode(
        {"Username": username, "password": password}
    ).encode("utf-8")
    login_req = urllib.request.Request(LOGIN_URL, data=form_data, method="POST")
    opener.open(login_req, timeout=30).read()

    if not any(c.name == "sessionid" for c in cookie_jar):
        raise RuntimeError(
            "Login failed: server did not issue a sessionid cookie. Check username/password."
        )

    try:
        # 3. Download Abstract_Report.xls
        req = urllib.request.Request(ABSTRACT_REPORT_URL, headers={"Referer": LIVEVIEW_URL})
        with opener.open(req, timeout=timeout) as resp:
            content_type = resp.headers.get("Content-Type", "")
            data = resp.read()

        if "text/html" in content_type.lower() or not data.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
            raise RuntimeError(
                f"Expected an Excel .xls file from {ABSTRACT_REPORT_URL}, "
                f"got Content-Type={content_type!r} ({len(data)} bytes)."
            )

        if raw_dest is not None:
            try:
                raw_dest.parent.mkdir(parents=True, exist_ok=True)
                raw_dest.write_bytes(data)
            except PermissionError:
                print(
                    f"Warning: could not overwrite {raw_dest} (file may be open in Excel). "
                    "Continuing from downloaded data in memory.",
                    file=sys.stderr,
                )
        return data
    finally:
        # 4. Close server session cleanly
        try:
            opener.open(LOGOUT_URL, timeout=15).read()
        except Exception:
            pass


# ---- Minimal pure-Python BIFF8 (.xls) reader ----

def _read_ole_workbook_stream(data: bytes) -> bytes:
    if data[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise ValueError("File is not a valid OLE2/BIFF8 .xls workbook.")

    sec_size = 1 << struct.unpack_from("<H", data, 30)[0]
    dir_start = struct.unpack_from("<I", data, 48)[0]
    mini_cutoff = struct.unpack_from("<I", data, 56)[0]
    difat_start = struct.unpack_from("<I", data, 68)[0]
    difat_count = struct.unpack_from("<I", data, 72)[0]

    difat = list(struct.unpack_from("<109I", data, 76))
    cur = difat_start
    for _ in range(difat_count):
        if cur >= 0xFFFFFFFC:
            break
        off = (cur + 1) * sec_size
        vals = struct.unpack_from(f"<{sec_size // 4}I", data, off)
        difat.extend(vals[:-1])
        cur = vals[-1]

    fat: list[int] = []
    for sec in difat:
        if sec >= 0xFFFFFFFC:
            continue
        off = (sec + 1) * sec_size
        fat.extend(struct.unpack_from(f"<{sec_size // 4}I", data, off))

    def read_chain(start_sec: int, size: int | None = None) -> bytes:
        out = bytearray()
        sec = start_sec
        while sec < 0xFFFFFFFC:
            off = (sec + 1) * sec_size
            out.extend(data[off : off + sec_size])
            sec = fat[sec]
        return bytes(out[:size]) if size is not None else bytes(out)

    dir_bytes = read_chain(dir_start)
    for i in range(0, len(dir_bytes), 128):
        entry = dir_bytes[i : i + 128]
        name_len = struct.unpack_from("<H", entry, 64)[0]
        if name_len == 0:
            continue
        name = entry[: name_len - 2].decode("utf-16le", errors="ignore")
        start = struct.unpack_from("<I", entry, 116)[0]
        size = struct.unpack_from("<I", entry, 120)[0]
        if name.lower() in ("workbook", "book"):
            if size < mini_cutoff:
                raise ValueError("Workbook stream uses OLE MiniStream (unexpectedly small file).")
            return read_chain(start, size)

    raise ValueError("Workbook stream not found inside .xls file.")


def _decode_rk(rk: int) -> int | float:
    mul = rk & 1
    is_int = rk & 2
    if is_int:
        val: int | float = struct.unpack("<i", struct.pack("<I", rk))[0] >> 2
    else:
        val = struct.unpack("<d", struct.pack("<Q", (rk & 0xFFFFFFFC) << 32))[0]
    return val / 100.0 if mul else val


def read_xls_rows(raw_bytes: bytes) -> list[list[object]]:
    stream = _read_ole_workbook_stream(raw_bytes)

    records: list[tuple[int, bytes]] = []
    pos = 0
    while pos + 4 <= len(stream):
        rec_id, rec_len = struct.unpack_from("<HH", stream, pos)
        records.append((rec_id, stream[pos + 4 : pos + 4 + rec_len]))
        pos += 4 + rec_len

    sst: list[str] = []
    cells: dict[tuple[int, int], object] = {}

    idx = 0
    while idx < len(records):
        rid, pl = records[idx]
        if rid == 0x00FC:  # SST
            chunks = [pl]
            j = idx + 1
            while j < len(records) and records[j][0] == 0x003C:  # CONTINUE
                chunks.append(records[j][1])
                j += 1

            ci, cp = 0, 0

            def need(n: int) -> bytes:
                nonlocal ci, cp
                out = bytearray()
                while len(out) < n and ci < len(chunks):
                    avail = len(chunks[ci]) - cp
                    take = min(avail, n - len(out))
                    out.extend(chunks[ci][cp : cp + take])
                    cp += take
                    if cp == len(chunks[ci]):
                        ci += 1
                        cp = 0
                return bytes(out)

            def read_sst_str() -> str:
                nonlocal ci, cp
                hdr = need(3)
                cch = struct.unpack_from("<H", hdr, 0)[0]
                flags = hdr[2]
                is_uni = flags & 0x01
                has_ext = flags & 0x04
                has_rich = flags & 0x08
                rt = struct.unpack("<H", need(2))[0] if has_rich else 0
                ext = struct.unpack("<I", need(4))[0] if has_ext else 0

                parts: list[str] = []
                rem = cch
                while rem > 0:
                    if cp == len(chunks[ci]):
                        ci += 1
                        cp = 0
                        flags = chunks[ci][cp]
                        cp += 1
                        is_uni = flags & 0x01
                    avail = len(chunks[ci]) - cp
                    bpc = 2 if is_uni else 1
                    take_chars = min(rem, avail // bpc)
                    if take_chars == 0:
                        break
                    chunk_b = chunks[ci][cp : cp + take_chars * bpc]
                    cp += take_chars * bpc
                    rem -= take_chars
                    parts.append(chunk_b.decode("utf-16le" if is_uni else "latin1"))

                if rt:
                    need(rt * 4)
                if ext:
                    need(ext)
                return "".join(parts)

            _, unique_count = struct.unpack("<II", need(8))
            for _ in range(unique_count):
                sst.append(read_sst_str())
            idx = j
            continue

        elif rid == 0x00FD:  # LABELSST
            r, c, _, sidx = struct.unpack_from("<HHHI", pl, 0)
            cells[(r, c)] = sst[sidx] if sidx < len(sst) else ""
        elif rid == 0x0203:  # NUMBER
            r, c, _, val = struct.unpack_from("<HHHd", pl, 0)
            cells[(r, c)] = val
        elif rid == 0x027E:  # RK
            r, c, _, rk = struct.unpack_from("<HHHI", pl, 0)
            cells[(r, c)] = _decode_rk(rk)
        elif rid == 0x00BD:  # MULRK
            r, c_first = struct.unpack_from("<HH", pl, 0)
            c_last = struct.unpack_from("<H", pl, len(pl) - 2)[0]
            off = 4
            for c in range(c_first, c_last + 1):
                _, rk = struct.unpack_from("<HI", pl, off)
                cells[(r, c)] = _decode_rk(rk)
                off += 6
        elif rid == 0x0204:  # LABEL
            r, c, _, slen = struct.unpack_from("<HHHH", pl, 0)
            cells[(r, c)] = pl[8 : 8 + slen].decode("latin1", errors="ignore")
        idx += 1

    if not cells:
        return []
    max_r = max(r for r, _ in cells)
    max_c = max(c for _, c in cells)
    return [[cells.get((r, c), "") for c in range(max_c + 1)] for r in range(max_r + 1)]


def parse_excel_date(value: object) -> datetime.date | None:
    if isinstance(value, (int, float)):
        return EXCEL_EPOCH + datetime.timedelta(days=int(value))
    text = str(value).strip()
    if not text:
        return None
    for fmt in ("%Y-%m-%d", "%d/%m/%y", "%d/%m/%Y", "%d-%m-%Y", "%d-%m-%y"):
        try:
            return datetime.datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


def parse_excel_time(value: object) -> datetime.time | None:
    if isinstance(value, float) and 0 <= value < 1:
        total_seconds = round(value * 86400)
        h, rem = divmod(total_seconds, 3600)
        m, s = divmod(rem, 60)
        return datetime.time(h % 24, m, s)
    text = str(value).strip()
    if not text:
        return None
    for fmt in ("%H:%M:%S", "%H:%M"):
        try:
            return datetime.datetime.strptime(text, fmt).time()
        except ValueError:
            pass
    return None


def filter_rows(
    rows: list[list[object]],
    target_date: datetime.date,
    cutoff_time: datetime.time = CUTOFF_TIME,
) -> tuple[list[dict[str, object]], dict[str, datetime.time]]:
    if not rows:
        raise ValueError("Downloaded Abstract_Report.xls contains no rows.")

    header_row = [str(cell).strip().lower() for cell in rows[0]]
    col_index: dict[str, int] = {}
    for out_header, src_header in HEADER_MAPPING.items():
        if src_header not in header_row:
            raise ValueError(
                f"Expected column {src_header!r} not found in Abstract_Report.xls headers: {rows[0]}"
            )
        col_index[out_header] = header_row.index(src_header)

    date_idx = header_row.index("date")
    time_idx = header_row.index("time")
    proj_idx = col_index["Region"]

    target_set = set(TARGET_PROJECTS)
    latest_by_project: dict[str, tuple[datetime.time, list[object]]] = {}

    for row in rows[1:]:
        if len(row) <= max(col_index.values()):
            continue
        proj = str(row[proj_idx]).strip().lower()
        if proj not in target_set:
            continue

        row_date = parse_excel_date(row[date_idx])
        if row_date != target_date:
            continue

        row_time = parse_excel_time(row[time_idx])
        if row_time is None or row_time < cutoff_time:
            continue

        prev = latest_by_project.get(proj)
        if prev is None or row_time >= prev[0]:
            latest_by_project[proj] = (row_time, row)

    filtered: list[dict[str, object]] = []
    report_times: dict[str, datetime.time] = {}

    for proj in TARGET_PROJECTS:
        if proj not in latest_by_project:
            continue
        rep_time, row = latest_by_project[proj]
        report_times[proj] = rep_time
        entry: dict[str, object] = {}
        for out_header in OUTPUT_HEADERS:
            val = row[col_index[out_header]]
            if out_header == "Region":
                entry[out_header] = proj
            elif out_header == "Bypass" and proj in ZERO_CAL_PROJECTS:
                entry[out_header] = 0
            elif out_header == "Working %":
                entry[out_header] = float(val) if val != "" else ""
            else:
                if val == "":
                    entry[out_header] = ""
                elif isinstance(val, float) and val.is_integer():
                    entry[out_header] = int(val)
                else:
                    entry[out_header] = val
        filtered.append(entry)

    return filtered, report_times


def write_filtered_xlsx(
    records: list[dict[str, object]],
    output_path: Path,
    target_date: datetime.date,
) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = f"Abstract_{target_date.strftime('%Y-%m-%d')}"

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=11)
    thin = Side(border_style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Header row
    ws.append(OUTPUT_HEADERS)
    for col_i in range(1, len(OUTPUT_HEADERS) + 1):
        cell = ws.cell(row=1, column=col_i)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 24

    # Data rows
    for row_i, rec in enumerate(records, start=2):
        ws.append([rec[h] for h in OUTPUT_HEADERS])
        for col_i, h in enumerate(OUTPUT_HEADERS, start=1):
            cell = ws.cell(row=row_i, column=col_i)
            cell.font = body_font
            cell.border = border
            if h == "Region":
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif h == "Working %":
                cell.alignment = Alignment(horizontal="right", vertical="center")
                if isinstance(cell.value, (int, float)):
                    cell.number_format = "0.00"
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if isinstance(cell.value, (int, float)):
                    cell.number_format = "#,##0"

    # Auto-size columns
    for col_i, h in enumerate(OUTPUT_HEADERS, start=1):
        max_len = len(h)
        for row_i in range(2, len(records) + 2):
            val = ws.cell(row=row_i, column=col_i).value
            if val is not None:
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[get_column_letter(col_i)].width = max(max_len + 4, 12)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(OUTPUT_HEADERS))}{max(len(records) + 1, 1)}"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(output_path)
        return output_path
    except PermissionError:
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        fallback = output_path.with_name(f"{output_path.stem}_{stamp}{output_path.suffix}")
        wb.save(fallback)
        print(
            f"Warning: {output_path} is locked (maybe open in Excel). Saved to {fallback} instead.",
            file=sys.stderr,
        )
        return fallback


def _to_num(value: object) -> float:
    if isinstance(value, (int, float)):
        return float(value)
    try:
        return float(str(value).replace(",", "").strip())
    except ValueError:
        return 0.0


def build_email_dashboard_html(
    records: list[dict[str, object]],
    target_date: datetime.date,
    report_time: str,
) -> tuple[str, str]:
    """Return (html_body, plain_text_body) for an email-safe executive dashboard."""
    total_installed = sum(int(_to_num(r["Total Installed"])) for r in records)
    total_comm = sum(int(_to_num(r["Communicated"])) for r in records)
    total_nc = sum(int(_to_num(r["Not Communicated"])) for r in records)
    total_cal = sum(int(_to_num(r["Bypass"])) for r in records)
    total_hc = sum(int(_to_num(r["High Current"])) for r in records)
    total_mcf = sum(int(_to_num(r["Meter Comm Fail"])) for r in records)
    total_cf = sum(int(_to_num(r["Contactor Failure"])) for r in records)
    total_mcb = sum(int(_to_num(r["MCB Trip"])) for r in records)
    total_alerts = total_hc + total_mcf + total_cf + total_mcb
    overall_work_pct = (total_comm / total_installed * 100.0) if total_installed else 0.0
    offline_pct = (total_nc / total_installed * 100.0) if total_installed else 0.0

    best_region = max(records, key=lambda r: _to_num(r["Working %"]))
    worst_region = min(records, key=lambda r: _to_num(r["Working %"]))
    max_nc_region = max(records, key=lambda r: _to_num(r["Not Communicated"]))
    max_mcf_region = max(records, key=lambda r: _to_num(r["Meter Comm Fail"]))

    def status_palette(pct: float) -> tuple[str, str, str]:
        if pct >= 90:
            return ("#0F6E56", "#E6F4EE", "#1D9E75")  # text, bg, bar
        if pct >= 75:
            return ("#9A6700", "#FFF8E1", "#D99B00")
        return ("#B42318", "#FDECEC", "#D92D20")

    overall_txt, overall_bg, _ = status_palette(overall_work_pct)
    date_label = target_date.strftime("%d %b %Y")
    generated_at = datetime.datetime.now().strftime("%d %b %Y %H:%M")

    # Build table rows
    row_html_parts: list[str] = []
    for idx, rec in enumerate(records):
        bg = "#FFFFFF" if idx % 2 == 0 else "#F7F9FC"
        region = html.escape(str(rec["Region"]))
        installed = int(_to_num(rec["Total Installed"]))
        comm = int(_to_num(rec["Communicated"]))
        nc = int(_to_num(rec["Not Communicated"]))
        cal = int(_to_num(rec["Bypass"]))
        hc = int(_to_num(rec["High Current"]))
        mcf = int(_to_num(rec["Meter Comm Fail"]))
        cf = int(_to_num(rec["Contactor Failure"]))
        mcb = int(_to_num(rec["MCB Trip"]))
        work_pct = _to_num(rec["Working %"])

        w_txt, w_bg, w_bar = status_palette(work_pct)
        bar_width = max(0, min(100, round(work_pct)))

        def alert_style(val: int, high: int) -> str:
            if val >= high:
                return "color:#B42318;font-weight:700;background-color:#FDECEC;"
            if val > 0:
                return "color:#344054;"
            return "color:#98A2B3;"

        cal_style = "color:#98A2B3;" if cal == 0 else "color:#1D2939;"
        td_base = "padding:8px 9px;border-bottom:1px solid #EAECF0;font-size:12px;"

        row_html_parts.append(
            f"""<tr style="background-color:{bg};">
              <td style="{td_base}text-align:left;font-weight:600;color:#1D2939;white-space:nowrap;">{region}</td>
              <td style="{td_base}text-align:right;color:#344054;">{installed:,}</td>
              <td style="{td_base}text-align:right;color:#0F6E56;font-weight:600;">{comm:,}</td>
              <td style="{td_base}text-align:right;{alert_style(nc, 200)}">{nc:,}</td>
              <td style="{td_base}text-align:right;{cal_style}">{cal:,}</td>
              <td style="{td_base}text-align:right;{alert_style(hc, 8)}">{hc:,}</td>
              <td style="{td_base}text-align:right;{alert_style(mcf, 100)}">{mcf:,}</td>
              <td style="{td_base}text-align:right;{alert_style(cf, 20)}">{cf:,}</td>
              <td style="{td_base}text-align:right;{alert_style(mcb, 40)}">{mcb:,}</td>
              <td style="{td_base}text-align:right;background-color:{w_bg};white-space:nowrap;min-width:96px;">
                <span style="color:{w_txt};font-weight:700;">{work_pct:.2f}%</span>
                <table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="margin-top:3px;background-color:#E4E7EC;border-radius:3px;height:4px;">
                  <tr>
                    <td width="{bar_width}%" style="height:4px;background-color:{w_bar};border-radius:3px;font-size:0;line-height:0;">&nbsp;</td>
                    <td width="{100 - bar_width}%" style="height:4px;font-size:0;line-height:0;">&nbsp;</td>
                  </tr>
                </table>
              </td>
            </tr>"""
        )

    rows_html = "\n".join(row_html_parts)
    zero_cal_note = ", ".join(sorted(ZERO_CAL_PROJECTS))
    th_style = (
        "padding:10px 8px;background-color:#1F4E78;color:#FFFFFF;"
        "font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:0.3px;"
        "border-bottom:2px solid #163A59;text-align:right;white-space:nowrap;"
    )
    th_left = th_style.replace("text-align:right;", "text-align:left;")
    tot_td = (
        "padding:9px 9px;background-color:#EEF3F8;color:#101828;font-size:12px;"
        "font-weight:700;border-top:2px solid #1F4E78;text-align:right;"
    )

    html_doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>SmartLight Panel Status - {html.escape(date_label)}</title>
</head>
<body style="margin:0;padding:0;background-color:#F2F4F7;font-family:Segoe UI,Arial,Helvetica,sans-serif;color:#1D2939;">
  <table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="background-color:#F2F4F7;padding:20px 10px;">
    <tr>
      <td align="center">
        <table role="presentation" width="960" cellspacing="0" cellpadding="0" border="0" style="max-width:960px;width:100%;background-color:#FFFFFF;border:1px solid #D0D5DD;border-radius:8px;overflow:hidden;">

          <!-- Header Banner -->
          <tr>
            <td style="background-color:#1F4E78;padding:20px 24px;">
              <table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0">
                <tr>
                  <td style="vertical-align:middle;">
                    <div style="font-size:20px;font-weight:700;color:#FFFFFF;letter-spacing:0.2px;">SmartLight Panel Status Dashboard</div>
                    <div style="font-size:12px;color:#D0E1F0;margin-top:4px;">Daily Abstract Report &bull; {len(records)} Regions &bull; Post 5:00 PM Snapshot</div>
                  </td>
                  <td align="right" style="vertical-align:middle;">
                    <div style="display:inline-block;background-color:#2D6699;border:1px solid #4E86B8;border-radius:6px;padding:7px 14px;text-align:right;">
                      <div style="font-size:13px;font-weight:700;color:#FFFFFF;">{html.escape(date_label)}</div>
                      <div style="font-size:11px;color:#D0E1F0;">Report Time: {html.escape(report_time)}</div>
                    </div>
                  </td>
                </tr>
              </table>
            </td>
          </tr>

          <!-- KPI Cards -->
          <tr>
            <td style="padding:18px 24px 8px 24px;">
              <table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0">
                <tr>
                  <td width="25%" style="padding-right:8px;vertical-align:top;">
                    <table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="border:1px solid #E4E7EC;border-top:3px solid #1F4E78;border-radius:6px;background-color:#F8FAFC;">
                      <tr><td style="padding:12px 14px;">
                        <div style="font-size:11px;font-weight:600;color:#667085;text-transform:uppercase;">Total Installed</div>
                        <div style="font-size:24px;font-weight:700;color:#101828;margin-top:4px;">{total_installed:,}</div>
                        <div style="font-size:11px;color:#667085;margin-top:2px;">Across {len(records)} regions</div>
                      </td></tr>
                    </table>
                  </td>
                  <td width="25%" style="padding:0 4px;vertical-align:top;">
                    <table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="border:1px solid #E4E7EC;border-top:3px solid #1D9E75;border-radius:6px;background-color:{overall_bg};">
                      <tr><td style="padding:12px 14px;">
                        <div style="font-size:11px;font-weight:600;color:#0F6E56;text-transform:uppercase;">Communicated</div>
                        <div style="font-size:24px;font-weight:700;color:{overall_txt};margin-top:4px;">{total_comm:,}</div>
                        <div style="font-size:11px;font-weight:700;color:{overall_txt};margin-top:2px;">{overall_work_pct:.2f}% Overall Working</div>
                      </td></tr>
                    </table>
                  </td>
                  <td width="25%" style="padding:0 4px;vertical-align:top;">
                    <table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="border:1px solid #E4E7EC;border-top:3px solid #D92D20;border-radius:6px;background-color:#FEF6F6;">
                      <tr><td style="padding:12px 14px;">
                        <div style="font-size:11px;font-weight:600;color:#B42318;text-transform:uppercase;">Not Communicated</div>
                        <div style="font-size:24px;font-weight:700;color:#B42318;margin-top:4px;">{total_nc:,}</div>
                        <div style="font-size:11px;color:#B42318;margin-top:2px;">{offline_pct:.2f}% of installed</div>
                      </td></tr>
                    </table>
                  </td>
                  <td width="25%" style="padding-left:8px;vertical-align:top;">
                    <table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="border:1px solid #E4E7EC;border-top:3px solid #D99B00;border-radius:6px;background-color:#FFFBF0;">
                      <tr><td style="padding:12px 14px;">
                        <div style="font-size:11px;font-weight:600;color:#9A6700;text-transform:uppercase;">Total Fault Alerts</div>
                        <div style="font-size:24px;font-weight:700;color:#9A6700;margin-top:4px;">{total_alerts:,}</div>
                        <div style="font-size:11px;color:#667085;margin-top:2px;">HC:{total_hc} &bull; MCF:{total_mcf:,} &bull; CF:{total_cf} &bull; MCB:{total_mcb}</div>
                      </td></tr>
                    </table>
                  </td>
                </tr>
              </table>
            </td>
          </tr>

          <!-- Key Highlights -->
          <tr>
            <td style="padding:8px 24px 12px 24px;">
              <table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="background-color:#F8FAFC;border:1px solid #E4E7EC;border-radius:6px;">
                <tr>
                  <td width="25%" style="padding:9px 12px;border-right:1px solid #E4E7EC;font-size:11px;">
                    <div style="color:#667085;">Top Working %</div>
                    <div style="color:#0F6E56;font-weight:700;font-size:12px;margin-top:2px;">{html.escape(str(best_region["Region"]))} ({_to_num(best_region["Working %"]):.2f}%)</div>
                  </td>
                  <td width="25%" style="padding:9px 12px;border-right:1px solid #E4E7EC;font-size:11px;">
                    <div style="color:#667085;">Lowest Working %</div>
                    <div style="color:#B42318;font-weight:700;font-size:12px;margin-top:2px;">{html.escape(str(worst_region["Region"]))} ({_to_num(worst_region["Working %"]):.2f}%)</div>
                  </td>
                  <td width="25%" style="padding:9px 12px;border-right:1px solid #E4E7EC;font-size:11px;">
                    <div style="color:#667085;">Highest Not Comm.</div>
                    <div style="color:#B42318;font-weight:700;font-size:12px;margin-top:2px;">{html.escape(str(max_nc_region["Region"]))} ({int(_to_num(max_nc_region["Not Communicated"])):,})</div>
                  </td>
                  <td width="25%" style="padding:9px 12px;font-size:11px;">
                    <div style="color:#667085;">Highest Meter Comm Fail</div>
                    <div style="color:#9A6700;font-weight:700;font-size:12px;margin-top:2px;">{html.escape(str(max_mcf_region["Region"]))} ({int(_to_num(max_mcf_region["Meter Comm Fail"])):,})</div>
                  </td>
                </tr>
              </table>
            </td>
          </tr>

          <!-- Status Legend -->
          <tr>
            <td style="padding:0 24px 8px 24px;font-size:11px;color:#667085;">
              <strong style="color:#344054;">Region-wise Summary</strong>
              &nbsp;&nbsp;&bull;&nbsp;&nbsp;
              <span style="color:#0F6E56;font-weight:600;">&#9679; &ge;90% Good</span>
              &nbsp;&nbsp;
              <span style="color:#9A6700;font-weight:600;">&#9679; 75%&ndash;89.9% Warning</span>
              &nbsp;&nbsp;
              <span style="color:#B42318;font-weight:600;">&#9679; &lt;75% Critical</span>
            </td>
          </tr>

          <!-- Main Data Table -->
          <tr>
            <td style="padding:0 24px 18px 24px;">
              <table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="border:1px solid #D0D5DD;border-collapse:collapse;">
                <thead>
                  <tr>
                    <th style="{th_left}">Region</th>
                    <th style="{th_style}">Total<br/>Installed</th>
                    <th style="{th_style}">Communi-<br/>cated</th>
                    <th style="{th_style}">Not<br/>Comm.</th>
                    <th style="{th_style}">Bypass</th>
                    <th style="{th_style}">High<br/>Current</th>
                    <th style="{th_style}">Meter Comm<br/>Fail</th>
                    <th style="{th_style}">Contactor<br/>Failure</th>
                    <th style="{th_style}">MCB<br/>Trip</th>
                    <th style="{th_style}">Working %</th>
                  </tr>
                </thead>
                <tbody>
                  {rows_html}
                  <tr>
                    <td style="{tot_td}text-align:left;">TOTAL ({len(records)})</td>
                    <td style="{tot_td}">{total_installed:,}</td>
                    <td style="{tot_td}color:#0F6E56;">{total_comm:,}</td>
                    <td style="{tot_td}color:#B42318;">{total_nc:,}</td>
                    <td style="{tot_td}">{total_cal:,}</td>
                    <td style="{tot_td}">{total_hc:,}</td>
                    <td style="{tot_td}">{total_mcf:,}</td>
                    <td style="{tot_td}">{total_cf:,}</td>
                    <td style="{tot_td}">{total_mcb:,}</td>
                    <td style="{tot_td}color:{overall_txt};background-color:{overall_bg};">{overall_work_pct:.2f}%</td>
                  </tr>
                </tbody>
              </table>
            </td>
          </tr>

          <!-- Footer -->
          <tr>
            <td style="background-color:#F8FAFC;border-top:1px solid #E4E7EC;padding:12px 24px;font-size:11px;color:#667085;">
              Source: smartlights.in Abstract Report ({html.escape(date_label)} at {html.escape(report_time)}).
              &nbsp;|&nbsp; Bypass set to 0 for: {html.escape(zero_cal_note)}.
              &nbsp;|&nbsp; Generated: {html.escape(generated_at)}.
            </td>
          </tr>

        </table>
      </td>
    </tr>
  </table>
</body>
</html>
"""

    plain_lines = [
        f"SmartLight Panel Status Dashboard - {date_label} (Report Time: {report_time})",
        f"Total Installed: {total_installed:,} | Communicated: {total_comm:,} ({overall_work_pct:.2f}%) | "
        f"Not Communicated: {total_nc:,} | Total Fault Alerts: {total_alerts:,}",
        "",
        f"Top Working %: {best_region['Region']} ({_to_num(best_region['Working %']):.2f}%)",
        f"Lowest Working %: {worst_region['Region']} ({_to_num(worst_region['Working %']):.2f}%)",
        "",
        " | ".join(OUTPUT_HEADERS),
        "-" * 110,
    ]
    for rec in records:
        plain_lines.append(" | ".join(str(rec[h]) for h in OUTPUT_HEADERS))
    plain_lines.append(
        f"TOTAL | {total_installed} | {total_comm} | {total_nc} | {total_cal} | "
        f"{total_hc} | {total_mcf} | {total_cf} | {total_mcb} | {overall_work_pct:.2f}"
    )

    return html_doc, "\n".join(plain_lines)


def write_html_dashboard(html_content: str, output_path: Path) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(html_content, encoding="utf-8")
    return output_path


def send_email_dashboard(
    html_body: str,
    plain_body: str,
    subject: str,
    smtp_host: str,
    smtp_port: int,
    smtp_user: str,
    smtp_password: str,
    email_from: str,
    email_to: str,
    email_cc: str = "",
    attachment_path: Path | None = None,
) -> None:
    recipients = [addr.strip() for addr in email_to.split(",") if addr.strip()]
    cc_recipients = [addr.strip() for addr in email_cc.split(",") if addr.strip()]
    if not recipients:
        raise ValueError("No valid email recipients provided in --email-to / EMAIL_TO.")

    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = email_from
    msg["To"] = ", ".join(recipients)
    if cc_recipients:
        msg["Cc"] = ", ".join(cc_recipients)
    msg.set_content(plain_body)
    msg.add_alternative(html_body, subtype="html")

    if attachment_path and attachment_path.exists():
        msg.add_attachment(
            attachment_path.read_bytes(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=attachment_path.name,
        )

    context = ssl.create_default_context()
    if smtp_port == 465:
        with smtplib.SMTP_SSL(smtp_host, smtp_port, context=context, timeout=30) as server:
            server.login(smtp_user, smtp_password)
            server.send_message(msg)
    else:
        with smtplib.SMTP(smtp_host, smtp_port, timeout=30) as server:
            server.ehlo()
            server.starttls(context=context)
            server.ehlo()
            server.login(smtp_user, smtp_password)
            server.send_message(msg)


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Download and filter the smartlights.in Abstract Report (after 5:00 PM)."
    )
    parser.add_argument("--user", default=DEFAULT_USER, help="Username (defaults to configured user).")
    parser.add_argument("--password", default=DEFAULT_PASSWORD, help="Password (defaults to configured password).")
    parser.add_argument(
        "--date",
        default=None,
        help="Target date in YYYY-MM-DD format (default: today's date).",
    )
    parser.add_argument(
        "--after",
        default="17:00:00",
        help="Include reports at or after this time HH:MM[:SS] (default: 17:00:00).",
    )
    parser.add_argument(
        "--raw-output",
        type=Path,
        default=Path(__file__).resolve().parent / "Abstract_Report.xls",
        help="Path to save the raw downloaded Abstract_Report.xls.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path(__file__).resolve().parent / "Abstract_Report_Filtered.xlsx",
        help="Path to save the filtered Excel report (.xlsx).",
    )
    parser.add_argument(
        "--skip-download",
        action="store_true",
        help="Reuse existing --raw-output file instead of downloading again.",
    )
    parser.add_argument(
        "--html-output",
        type=Path,
        default=Path(__file__).resolve().parent / "email_dashboard.html",
        help="Path to save the email-ready HTML dashboard.",
    )
    parser.add_argument(
        "--send-email",
        action="store_true",
        help="Send the HTML dashboard + filtered Excel via SMTP.",
    )
    parser.add_argument("--smtp-host", default=os.environ.get("SMTP_HOST", "smtp.gmail.com"))
    parser.add_argument("--smtp-port", type=int, default=int(os.environ.get("SMTP_PORT", "587")))
    parser.add_argument("--smtp-user", default=os.environ.get("SMTP_USER", ""))
    parser.add_argument("--smtp-password", default=os.environ.get("SMTP_PASSWORD", ""))
    parser.add_argument("--email-from", default=os.environ.get("EMAIL_FROM", ""))
    parser.add_argument("--email-to", default=os.environ.get("EMAIL_TO", ""))
    parser.add_argument("--email-cc", default=os.environ.get("EMAIL_CC", ""))
    parser.add_argument("--timeout", type=int, default=120, help="HTTP timeout in seconds.")
    args = parser.parse_args()

    target_date = (
        datetime.datetime.strptime(args.date, "%Y-%m-%d").date()
        if args.date
        else datetime.date.today()
    )
    cutoff_time = parse_excel_time(args.after)
    if cutoff_time is None:
        print(f"Error: invalid --after time {args.after!r}. Use HH:MM or HH:MM:SS.", file=sys.stderr)
        return 1

    try:
        if not args.skip_download:
            if not args.user or not args.password:
                print(
                    "Error: missing credentials. Set SMARTLIGHTS_USER and SMARTLIGHTS_PASSWORD "
                    "in .env (see .env.example) or pass --user / --password.",
                    file=sys.stderr,
                )
                return 1
            raw_bytes = download_abstract_xls(args.user, args.password, args.raw_output, timeout=args.timeout)
            print(f"Downloaded raw report: {len(raw_bytes):,} bytes")
        else:
            print(f"Using existing raw report: {args.raw_output}")
            raw_bytes = args.raw_output.read_bytes()

        rows = read_xls_rows(raw_bytes)
        records, report_times = filter_rows(rows, target_date, cutoff_time=cutoff_time)
    except urllib.error.HTTPError as exc:
        print(f"HTTP error {exc.code}: {exc.reason}", file=sys.stderr)
        return 1
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    if not records:
        print(
            f"No report rows found for {target_date.isoformat()} at/after {cutoff_time.strftime('%H:%M:%S')} "
            f"matching the {len(TARGET_PROJECTS)} requested projects.",
            file=sys.stderr,
        )
        return 1

    out_path = write_filtered_xlsx(records, args.output, target_date)
    missing = [p for p in TARGET_PROJECTS if p not in report_times]
    sample_time = next(iter(report_times.values())).strftime("%H:%M:%S")

    print(f"Filtered {len(records)}/{len(TARGET_PROJECTS)} projects for {target_date.isoformat()} (after {cutoff_time.strftime('%H:%M:%S')}, report time: {sample_time})")
    if missing:
        print(f"Missing projects: {', '.join(missing)}")
    print(f"Saved filtered Excel: {out_path}")

    html_body, plain_body = build_email_dashboard_html(records, target_date, sample_time)
    html_path = write_html_dashboard(html_body, args.html_output)
    print(f"Saved email dashboard: {html_path}")

    if args.send_email:
        email_from = args.email_from or args.smtp_user
        missing_smtp = [
            name
            for name, val in [
                ("SMTP_USER/--smtp-user", args.smtp_user),
                ("SMTP_PASSWORD/--smtp-password", args.smtp_password),
                ("EMAIL_TO/--email-to", args.email_to),
            ]
            if not val
        ]
        if missing_smtp:
            print(
                f"Error: missing email settings: {', '.join(missing_smtp)}",
                file=sys.stderr,
            )
            return 1
        subject = (
            f"SmartLight Panel Status Dashboard - {target_date.strftime('%d %b %Y')} "
            f"({sample_time})"
        )
        try:
            send_email_dashboard(
                html_body=html_body,
                plain_body=plain_body,
                subject=subject,
                smtp_host=args.smtp_host,
                smtp_port=args.smtp_port,
                smtp_user=args.smtp_user,
                smtp_password=args.smtp_password,
                email_from=email_from,
                email_to=args.email_to,
                email_cc=args.email_cc,
                attachment_path=out_path,
            )
            cc_msg = f" (CC: {args.email_cc})" if args.email_cc.strip() else ""
            print(f"Email dashboard sent to: {args.email_to}{cc_msg}")
        except Exception as exc:
            print(f"Error sending email: {exc}", file=sys.stderr)
            return 1

    # Console preview
    widths = [15, 10, 8, 8, 6, 6, 8, 8, 8, 9]
    short = ["Region", "Installed", "Comm", "NotComm", "Bypass", "HighC", "MtrFail", "ContFl", "MCBTrip", "Work%"]
    print("\n" + " | ".join(s.ljust(w) for s, w in zip(short, widths)))
    print("-+-".join("-" * w for w in widths))
    for rec in records:
        vals = [str(rec[h]) for h in OUTPUT_HEADERS]
        print(" | ".join(v.ljust(w) for v, w in zip(vals, widths)))

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
