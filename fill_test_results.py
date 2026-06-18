#!/usr/bin/env python3
"""
Auto-fill WL GitHub test Excel from pytest log and generate a test report.

Usage (Windows / macOS / Linux):
  python fill_test_results.py --log WPS_3rd.txt --excel WLGitHubTests_drop44_0614.xlsx
  python fill_test_results.py -l run.log -e template.xlsx -o filled.xlsx -r report.docx --run-name 3rd

Windows shortcut:
  fill_test_results.bat -l WPS_3rd.txt -e WLGitHubTests_drop44_0614.xlsx

Requirements:
  pip install openpyxl python-docx
"""

from __future__ import annotations

import argparse
import re
import shutil
import sys
from collections import Counter
from datetime import datetime
from pathlib import Path

try:
    import openpyxl
    from openpyxl.styles import Alignment
    from openpyxl.utils import get_column_letter
except ImportError:
    print("Missing dependency: openpyxl\nInstall with: pip install openpyxl", file=sys.stderr)
    sys.exit(1)

try:
    from docx import Document
    from docx.shared import Pt
except ImportError:
    Document = None  # type: ignore[misc, assignment]


# ---------------------------------------------------------------------------
# Log parsing
# ---------------------------------------------------------------------------

def parse_pytest_log(log_path: Path) -> tuple[dict[tuple[str, str], str], dict[str, list[str]], list[dict], dict[tuple[str, str], int]]:
    """Parse pytest log; return results, failure_blocks, session_summaries, test_fail_line."""
    lines = log_path.read_text(encoding="utf-8", errors="replace").splitlines()

    results: dict[tuple[str, str], str] = {}
    for line in lines:
        m = re.match(
            r"^tests/network/wifi/(?:[\w/]+/)?(\S+\.py)::(\S+)\s+(PASSED|FAILED|SKIPPED|ERROR)\s*$",
            line.strip(),
        )
        if m:
            results[(m.group(1), m.group(2))] = m.group(3)
            continue
        if line.strip().startswith("FAILED "):
            m = re.match(r"FAILED tests/network/wifi/(?:[\w/]+/)?(\S+\.py)::(\S+)", line.strip())
            if m:
                results[(m.group(1), m.group(2).split(" - ")[0].strip())] = "FAILED"

    current = None
    for line in lines:
        m = re.match(r"^tests/network/wifi/(?:[\w/]+/)?(\S+\.py)::(\S+)\s", line)
        if m and not re.search(r"\s(PASSED|FAILED|SKIPPED|ERROR)\s*$", line.strip()):
            current = (m.group(1), m.group(2))
            continue
        if current and line.strip() in ("PASSED", "FAILED", "SKIPPED", "ERROR"):
            results[current] = line.strip()
            current = None

    test_fail_line: dict[tuple[str, str], int] = {}
    for i, line in enumerate(lines):
        m = re.match(r"^tests/network/wifi/(?:[\w/]+/)?(\S+\.py)::(\S+)\s", line)
        if not m:
            continue
        tname = m.group(2).split(" ")[0]
        fname = m.group(1)
        for j in range(i, min(i + 800, len(lines))):
            if lines[j].strip() == "FAILED":
                test_fail_line[(fname, tname)] = j
                break
            if re.match(r"^tests/network/wifi/", lines[j]) and j > i:
                break

    failure_blocks = _parse_failure_blocks(lines)

    summaries: list[dict] = []
    for line in lines:
        m = re.search(
            r"=+\s*(\d+)\s+failed.*?(\d+)\s+passed(?:.*?(\d+)\s+skipped)?.*?in\s+([\d.]+s.*?)\s*=+",
            line,
            re.I,
        )
        if m:
            summaries.append(
                {
                    "failed": int(m.group(1)),
                    "passed": int(m.group(2)),
                    "skipped": int(m.group(3) or 0),
                    "duration": m.group(4).strip(),
                }
            )

    return results, failure_blocks, summaries, test_fail_line


def _parse_failure_blocks(lines: list[str]) -> dict[str, list[str]]:
    blocks: dict[str, list[str]] = {}
    in_failures = False
    cur_name: str | None = None
    buf: list[str] = []

    def save(name: str | None, b: list[str]) -> None:
        if name and b:
            blocks[name.strip()] = b

    for line in lines:
        if re.match(r"^=+\s*FAILURES\s*=+", line):
            in_failures = True
            continue
        if in_failures and re.match(r"^=+\s*short test summary", line, re.I):
            save(cur_name, buf)
            in_failures = False
            continue
        if in_failures:
            m = re.match(r"^_{5,}\s*(.+?)\s*_{5,}\s*$", line)
            if m:
                save(cur_name, buf)
                cur_name = m.group(1).strip()
                buf = []
                continue
            buf.append(line.rstrip("\n"))

    save(cur_name, buf)

    for i, line in enumerate(lines):
        m = re.match(r"^_{5,}\s*(.+?)\s*_{5,}\s*$", line)
        if not m:
            continue
        tname = m.group(1).strip()
        if not tname.startswith("test_") or tname in blocks:
            continue
        block: list[str] = []
        for j in range(i + 1, min(i + 200, len(lines))):
            if re.match(r"^_{5,}\s*.+\s*_{5,}\s*$", lines[j]) or re.match(
                r"^=+\s*short test summary", lines[j], re.I
            ):
                break
            block.append(lines[j].rstrip("\n"))
        blocks[tname] = block

    return blocks


def _extract_failure_info(tname: str, block: list[str], lines: list[str], fail_line_idx: int | None) -> dict:
    text = "\n".join(block)
    info = {
        "test": tname,
        "assertion": "",
        "test_location": "",
        "lib_location": "",
        "failed_call": "",
        "docstring": "",
        "ap_config": "",
        "sta_config": "",
        "frequency": "",
        "assoc_state": "",
        "connection_state": "",
        "ipv4": "",
        "error_type": "",
        "http_error": "",
    }

    m = re.search(r'"""(.*?)"""', text, re.S)
    if m:
        info["docstring"] = " ".join(m.group(1).strip().split())

    m = re.search(r"ap\.create_profile\(([^)]+(?:\([^)]*\)[^)]*)*)\)", text)
    if m:
        info["ap_config"] = m.group(1).replace("\n", " ").strip()
    elif re.search(r"ap_wps\.", text):
        info["ap_config"] = "WPS router (OpenWRT WPS AP)"

    m = re.search(
        r'wireless_configure_printer_status\(\s*\n?\s*[^,]+,\s*[^,]+,\s*[^,]+,\s*([^,\n]+),\s*([^,\n]+),\s*"([^"]+)",\s*"([^"]+)",\s*"([^"]+)"',
        text,
        re.S,
    )
    if m:
        info["sta_config"] = (
            f"SSID={m.group(1).strip()}, auth={m.group(3)}, cipher={m.group(4)}, mode={m.group(5)}"
        )

    m = re.search(r'post_wireless_profile\(\s*([^,\n]+),\s*([^,\n]+),\s*"([^"]+)"\s*,?"([^"]+)"?,?\s*"([^"]*)"', text)
    if m and not info["sta_config"]:
        info["sta_config"] = (
            f"SSID={m.group(1).strip()}, auth={m.group(3)}, cipher={m.group(4)}, mode={m.group(5)}"
        )

    m = re.search(r'set_frequency\(\s*"?([^")]+)"?\s*\)', text)
    if m:
        info["frequency"] = m.group(1).strip()

    for line in block:
        s = line.strip()
        if s.startswith("E       AssertionError"):
            info["assertion"] = re.sub(r"^E\s+", "", s)
        elif "HTTPError" in s and "Server Error" in s:
            info["http_error"] = s.replace("E           ", "")
        elif "AssertionError" in s and not info["assertion"]:
            info["assertion"] = re.sub(r"^E\s+", "", s)

    for line in block:
        if re.match(r"^tests/network/wifi/\S+\.py:\d+:", line.strip()):
            info["test_location"] = line.strip()
        if re.match(r"^/dunetuf/.+\.py:\d+:", line.strip()):
            info["lib_location"] = line.strip()
        if line.strip().startswith(">") and "cdm." in line:
            info["failed_call"] = line.strip().lstrip("> ")

    if info["http_error"]:
        info["error_type"] = "HTTP/CDM API error"
    elif "noCompatibleNetwork" in info["assertion"]:
        info["error_type"] = "No compatible network"
    elif "timeout" in info["assertion"] and "success" in info["assertion"]:
        info["error_type"] = "WPS connection timeout"
    elif "associating" in info["assertion"]:
        info["error_type"] = "WiFi association incomplete"
    elif info["assertion"]:
        info["error_type"] = "Assertion failure"
    else:
        info["error_type"] = "Unknown error"

    if fail_line_idx is not None:
        ctx = "".join(lines[max(0, fail_line_idx - 80) : fail_line_idx + 1])
        m = re.search(r"'connectionState':\s*'(\w+)'", ctx)
        if m:
            info["connection_state"] = m.group(1)
        m = re.search(r"'ip':\s*'([^']+)'", ctx)
        if m:
            info["ipv4"] = m.group(1)
        m = re.search(r'"associationState":\s*"(\w+)"', ctx)
        if m:
            info["assoc_state"] = m.group(1)

    return info


def build_detailed_reason(
    tname: str,
    block: list[str],
    lines: list[str],
    fail_line_idx: int | None = None,
) -> str:
    info = _extract_failure_info(tname, block, lines, fail_line_idx)
    block_text = "\n".join(block)
    parts: list[str] = [f"[Failure type] {info['error_type']}"]

    if info["docstring"]:
        parts.append(f"[Test purpose] {info['docstring']}")
    if info["ap_config"]:
        parts.append(f"[AP config] create_profile({info['ap_config']})")
    if info["sta_config"]:
        parts.append(f"[Station config] {info['sta_config']}")
    if info["frequency"]:
        parts.append(f"[Frequency] set_frequency({info['frequency']})")

    if info["failed_call"]:
        parts.append(f"[Failed call] {info['failed_call']}")
    elif "get_wireless_ip" in block_text:
        parts.append(
            "[Failed call] cdm.wireless_station.get_wireless_ip() — "
            "check connection state before retrieving wireless IP"
        )
    elif "check_wps_connection_complete" in block_text:
        parts.append(
            "[Failed call] cdm.wifi_protected_setup.check_wps_connection_complete() — "
            "WPS connection completion check"
        )
    elif "setTlsConfiguration" in block_text:
        parts.append(
            "[Failed call] setTlsConfiguration(cdm, device, fips_mode=True) — enable FIPS mode"
        )

    if info["assertion"]:
        parts.append(f"[Assertion failure] {info['assertion']}")
    if info["http_error"]:
        parts.append(f"[HTTP error] {info['http_error']}")

    status_parts = []
    if info["connection_state"]:
        status_parts.append(f"connectionState={info['connection_state']}")
    if info["assoc_state"]:
        status_parts.append(f"associationState={info['assoc_state']}")
    if info["ipv4"]:
        status_parts.append(f"IPv4={info['ipv4']}")
    if status_parts:
        parts.append(f"[Device state] {', '.join(status_parts)}")

    if info["test_location"]:
        parts.append(f"[Code location] {info['test_location']}")
    if info["lib_location"]:
        parts.append(f"[Library location] {info['lib_location']}")

    if info["error_type"] == "WiFi association incomplete":
        parts.append(
            "[Root cause] WiFi Station remained in associating state for an extended period after "
            "configuration, did not obtain a valid IP (0.0.0.0), and CDM connection verification failed"
        )
    elif info["error_type"] == "No compatible network":
        parts.append(
            "[Root cause] associationState remained noCompatibleNetwork after 60s polling; "
            "printer did not find a network compatible with AP security/cipher settings"
        )
    elif info["error_type"] == "WPS connection timeout":
        parts.append(
            "[Root cause] WPS Push/PIN lastResult returned timeout instead of success after 120s+ polling; "
            "WPS pairing failed"
        )
    elif "router_reboot" in tname:
        parts.append(
            "[Root cause] After router reboot with new SSID/password, WPS Push reconnect failed; "
            "connectionState was still associating when get_wireless_ip() was called"
        )
    elif info["error_type"] == "HTTP/CDM API error":
        parts.append(
            "[Root cause] CDM TLS configuration API returned 500 Internal Server Error; "
            "FIPS mode was not enabled and the test did not reach the WiFi connection phase"
        )
    elif "WEP" in tname or "wep" in tname.lower():
        parts.append(
            "[Root cause] WEP security mode connection failed; possible WEP key format/length mismatch "
            "or device does not support the configured WEP settings"
        )
    elif "profile_after_reboot" in tname:
        parts.append(
            "[Root cause] WiFi profile did not auto-reconnect after device reboot; "
            "wireless_configure_printer_status() association failed"
        )
    elif "special_character" in tname:
        parts.append(
            "[Root cause] Station could not associate to AP after creating a profile with special-character SSID"
        )
    elif "Fips" in tname or "fips" in tname.lower():
        parts.append(
            "[Root cause] WiFi/TLS configuration failed under FIPS mode"
        )

    if len(parts) <= 2 and info["assertion"]:
        parts.append(
            f"[Details] Test {tname} failed; see FAILURES section in log for full traceback"
        )

    return "\n".join(parts)


def build_reason_map(
    results: dict[tuple[str, str], str],
    failure_blocks: dict[str, list[str]],
    test_fail_line: dict[tuple[str, str], int],
    lines: list[str],
) -> dict[tuple[str, str], str]:
    reasons: dict[tuple[str, str], str] = {}
    for (fname, tname), status in results.items():
        if status != "FAILED":
            continue
        block = failure_blocks.get(tname, [])
        fail_idx = test_fail_line.get((fname, tname))
        reasons[(fname, tname)] = build_detailed_reason(tname, block, lines, fail_idx)
    return reasons


# ---------------------------------------------------------------------------
# Excel update
# ---------------------------------------------------------------------------

NOT_RUN_REASON = "Not executed in this log (may belong to another test module or run)"

STAGE3_PRESET_SLOTS = [(5, 6), (7, 8), (9, 10)]
NON_STAGE_PRESET_SLOTS = [(5, 7), (9, 10), (11, 12)]
STAGE3_SUMMARY_COL_DEFAULT = 11
SUMMARY_HEADER_NAMES = {"summary", "numbers", "rate(%)", "rate"}
TEST_STATUS_VALUES = {"PASSED", "FAILED", "NOT RUN", "SKIPPED", "ERROR"}


def _is_summary_column(ws, col: int, header_row: int = 2) -> bool:
    val = ws.cell(header_row, col).value
    if not val:
        return False
    return str(val).strip().lower() in SUMMARY_HEADER_NAMES or str(val).strip().lower().startswith("rate")


def _is_reason_column(ws, col: int, header_row: int = 2) -> bool:
    val = ws.cell(header_row, col).value
    if not val:
        return False
    h = str(val).strip().lower()
    return h in {"reason", "reson"} or h.endswith(" reason")


def _slot_has_data(
    ws,
    result_col: int,
    data_start_row: int,
    fname_col: int = 3,
    tname_col: int = 4,
    header_row: int = 2,
) -> bool:
    if _is_summary_column(ws, result_col, header_row) or _is_reason_column(ws, result_col, header_row):
        return False
    for row in range(data_start_row, ws.max_row + 1):
        if not ws.cell(row, fname_col).value or not ws.cell(row, tname_col).value:
            continue
        val = ws.cell(row, result_col).value
        if val in TEST_STATUS_VALUES:
            return True
    return False


def _find_summary_col(ws, header_row: int = 2, default: int = STAGE3_SUMMARY_COL_DEFAULT) -> int:
    for col in range(1, ws.max_column + 1):
        val = ws.cell(header_row, col).value
        if val and str(val).strip().lower() == "summary":
            return col
    return default


def _count_existing_runs(
    ws,
    data_start_row: int,
    preset_slots: list[tuple[int, int]],
    summary_col: int | None,
) -> int:
    count = 0
    for result_col, _ in preset_slots:
        if _slot_has_data(ws, result_col, data_start_row):
            count += 1
    if summary_col is not None:
        col = preset_slots[-1][0] + 2 if preset_slots else 5
        while col < summary_col:
            if _slot_has_data(ws, col, data_start_row):
                count += 1
            col += 2
    return count


def _make_run_header(
    ws,
    run_name: str | None,
    header_row: int,
    data_start_row: int,
    preset_slots: list[tuple[int, int]],
    summary_col: int | None,
) -> str:
    if run_name:
        return f"{run_name} Time run"
    run_num = _count_existing_runs(ws, data_start_row, preset_slots, summary_col) + 1
    return f"Run {run_num}"


def _build_slot_list(
    preset_slots: list[tuple[int, int]],
    summary_col: int | None,
) -> list[tuple[int, int]]:
    slots = [pair for pair in preset_slots if summary_col is None or pair[0] < summary_col]
    if summary_col is not None and slots:
        col = slots[0][0]
        existing = {pair[0] for pair in slots}
        while col < summary_col:
            if col not in existing and col + 1 < summary_col:
                slots.append((col, col + 1))
                existing.add(col)
            col += 2
        slots.sort(key=lambda pair: pair[0])
    return slots


def _allocate_run_columns(
    ws,
    run_name: str | None,
    *,
    header_row: int = 2,
    data_start_row: int = 3,
    preset_slots: list[tuple[int, int]],
    summary_col: int | None = None,
) -> tuple[int, int, str]:
    """Append to the next result/reason column pair after existing runs."""
    slots = _build_slot_list(preset_slots, summary_col)
    last_used_idx = -1
    for idx, (result_col, _) in enumerate(slots):
        if _slot_has_data(ws, result_col, data_start_row, header_row=header_row):
            last_used_idx = idx

    next_idx = last_used_idx + 1
    if next_idx < len(slots):
        result_col, reason_col = slots[next_idx]
        header = _make_run_header(ws, run_name, header_row, data_start_row, preset_slots, summary_col)
        ws.cell(header_row, result_col).value = header
        ws.cell(header_row, reason_col).value = "Reason"
        return result_col, reason_col, header

    if summary_col is not None:
        ws.insert_cols(summary_col, 2)
        result_col, reason_col = summary_col, summary_col + 1
    else:
        last_col = max((col for pair in slots for col in pair), default=4)
        for col in range(1, ws.max_column + 1):
            if _slot_has_data(ws, col, data_start_row):
                last_col = max(last_col, col)
        result_col, reason_col = last_col + 1, last_col + 2

    header = _make_run_header(ws, run_name, header_row, data_start_row, preset_slots, summary_col)
    ws.cell(header_row, result_col).value = header
    ws.cell(header_row, reason_col).value = "Reason"
    return result_col, reason_col, header


def _read_result_reason_at(row: tuple, result_col: int, reason_col: int) -> tuple[object, object]:
    result_idx, reason_idx = result_col - 1, reason_col - 1
    result = row[result_idx] if len(row) > result_idx else None
    reason = row[reason_idx] if len(row) > reason_idx else None
    return result, reason


def _fill_result_rows(
    ws,
    start_row: int,
    fname_col: int,
    tname_col: int,
    result_col: int,
    reason_col: int,
    results: dict[tuple[str, str], str],
    reasons: dict[tuple[str, str], str],
    sheet_stats: Counter,
    wrap: Alignment,
) -> None:
    for row in range(start_row, ws.max_row + 1):
        fname = ws.cell(row, fname_col).value
        tname_raw = ws.cell(row, tname_col).value
        if not fname or not tname_raw:
            continue

        fname_s = str(fname).strip()
        tname = str(tname_raw).strip()
        key = (fname_s, tname)

        if key in results:
            status = results[key]
            reason = reasons.get(key, "") if status == "FAILED" else ""
        else:
            status = "NOT RUN"
            reason = NOT_RUN_REASON

        sheet_stats[status] += 1
        ws.cell(row, result_col).value = status
        reason_cell = ws.cell(row, reason_col)
        reason_cell.value = reason or None
        reason_cell.alignment = wrap


def update_excel(
    excel_path: Path,
    output_path: Path,
    results: dict[tuple[str, str], str],
    reasons: dict[tuple[str, str], str],
    run_name: str | None,
    backup: bool,
) -> tuple[Counter, Counter, dict[str, tuple[int, int, str]]]:
    if backup and output_path == excel_path:
        shutil.copy2(excel_path, excel_path.with_suffix(excel_path.suffix + ".bak"))

    wb = openpyxl.load_workbook(excel_path)
    wrap = Alignment(wrap_text=True, vertical="top")
    stage3_stats: Counter = Counter()
    non_stage_stats: Counter = Counter()
    run_columns: dict[str, tuple[int, int, str]] = {}

    if "Stage3 Tests" in wb.sheetnames:
        ws = wb["Stage3 Tests"]
        summary_col = _find_summary_col(ws)
        result_col, reason_col, run_header = _allocate_run_columns(
            ws,
            run_name,
            preset_slots=STAGE3_PRESET_SLOTS,
            summary_col=summary_col,
        )
        _fill_result_rows(
            ws, 3, 3, 4, result_col, reason_col, results, reasons, stage3_stats, wrap
        )
        ws.column_dimensions[get_column_letter(reason_col)].width = 60
        run_columns["stage3"] = (result_col, reason_col, run_header)
        _update_stage3_summary(wb, stage3_stats)

    if "Non Stgae Tests" in wb.sheetnames:
        ws = wb["Non Stgae Tests"]
        result_col, reason_col, run_header = _allocate_run_columns(
            ws,
            run_name,
            data_start_row=2,
            preset_slots=NON_STAGE_PRESET_SLOTS,
            summary_col=None,
        )
        _fill_result_rows(
            ws, 2, 3, 4, result_col, reason_col, results, reasons, non_stage_stats, wrap
        )
        ws.column_dimensions[get_column_letter(reason_col)].width = 60
        run_columns["non_stage"] = (result_col, reason_col, run_header)

    wb.save(output_path)
    return stage3_stats, non_stage_stats, run_columns


def _update_stage3_summary(wb: openpyxl.Workbook, stats: Counter) -> None:
    if "Stage3 Tests" not in wb.sheetnames:
        return
    ws = wb["Stage3 Tests"]
    summary_hdr_col = _find_summary_col(ws)
    label_col = summary_hdr_col
    count_col = summary_hdr_col + 1
    pct_col = summary_hdr_col + 2
    for row in range(3, ws.max_row + 1):
        val = ws.cell(row, label_col).value
        if val == "PASSED":
            ws.cell(row, count_col).value = stats.get("PASSED", 0)
            total = stats.get("PASSED", 0) + stats.get("FAILED", 0)
            ws.cell(row, pct_col).value = round(stats.get("PASSED", 0) / total * 100, 2) if total else 0
        elif val == "FAILED":
            ws.cell(row, count_col).value = stats.get("FAILED", 0)
            total = stats.get("PASSED", 0) + stats.get("FAILED", 0)
            ws.cell(row, pct_col).value = round(stats.get("FAILED", 0) / total * 100, 2) if total else 0
        elif val == "ERROR or others":
            ws.cell(row, count_col).value = stats.get("NOT RUN", 0) + stats.get("ERROR", 0) + stats.get("SKIPPED", 0)


# ---------------------------------------------------------------------------
# Report generation
# ---------------------------------------------------------------------------

RECOMMENDATIONS = [
    "Capture WiFi debug logs for associating failures",
    "Verify AP and Station security/cipher settings match",
    "For WPS failures, confirm 2.4GHz WPS window and frequency settings",
    "Schedule NOT RUN cases for a follow-up run",
]

REPORT_LABELS = {
    "failure_summary_title": "4. Failure Type & Root Cause Summary",
    "failure_summary_log_title": "4.1 From Log Analysis",
    "failure_summary_log_intro": (
        "Aggregated from pytest log parsing — all FAILED cases detected in the log file."
    ),
    "failure_summary_excel_title": "4.2 From Excel (Stage3 Tests Sheet)",
    "failure_summary_excel_intro": (
        "Aggregated from Stage3 Tests sheet Result/Reason columns filled into the Excel template."
    ),
    "failure_summary_total": "Total failed cases",
    "failure_summary_groups": "Distinct error-type / root-cause groups",
    "failure_summary_headers": ("#", "Error Type", "Count", "Root Cause", "Affected Cases"),
    "failure_summary_none": "No failed cases to summarize.",
    "detailed_failures_title": "5. Failed Cases — Detailed Reasons (Stage3)",
    "extra_failures_title": "6. Other Failed Cases in Log (not in Stage3 sheet)",
    "recommendations_title": "7. Recommendations",
}


def extract_target_ip(lines: list[str]) -> str:
    for line in lines:
        m = re.search(r"--target\s+([\d.]+)", line)
        if m:
            return m.group(1)
        m = re.search(r"host '([\d.]+)'", line)
        if m:
            return m.group(1)
    return "N/A"


def _format_report_reason(reason: str) -> str:
    """Convert bracketed reason lines to bold markdown labels."""
    formatted_lines = []
    for line in reason.splitlines():
        m = re.match(r"^\[([^\]]+)\]\s*(.*)$", line)
        if m:
            formatted_lines.append(f"**[{m.group(1)}]** {m.group(2)}")
        else:
            formatted_lines.append(line)
    return "\n".join(formatted_lines)


def _parse_reason_fields(reason: str) -> tuple[str, str]:
    error_type = ""
    root_cause = ""
    for line in reason.splitlines():
        stripped = line.strip()
        match = re.match(r"^\[(Failure type|Root cause)\]\s*(.*)$", stripped)
        if match:
            if match.group(1) == "Failure type":
                error_type = match.group(2).strip()
            else:
                root_cause = match.group(2).strip()
            continue
        match = re.match(r"^【(失败类型|根因分析)】(.*)$", stripped)
        if match:
            if match.group(1) == "失败类型":
                error_type = match.group(2).strip()
            else:
                root_cause = match.group(2).strip()
    return error_type or "Unknown error", root_cause or "See detailed failure section"


def _build_failure_type_summary(failures: list[tuple[str, str, str]]) -> list[dict]:
    groups: dict[tuple[str, str], list[str]] = {}
    for _fname, tname, reason in failures:
        error_type, root_cause = _parse_reason_fields(reason)
        key = (error_type, root_cause)
        groups.setdefault(key, []).append(tname)

    summary: list[dict] = []
    for (error_type, root_cause), cases in groups.items():
        summary.append(
            {
                "error_type": error_type,
                "root_cause": root_cause,
                "count": len(cases),
                "cases": sorted(cases),
            }
        )
    summary.sort(key=lambda item: (-item["count"], item["error_type"], item["root_cause"]))
    return summary


def _format_case_list(cases: list[str]) -> str:
    return ", ".join(cases)


def _append_summary_markdown(labels: dict, title_key: str, intro_key: str, summary: list[dict]) -> str:
    block = f"### {labels[title_key]}\n\n{labels[intro_key]}\n\n"
    total_failed = sum(item["count"] for item in summary)
    block += (
        f"- **{labels['failure_summary_total']}:** {total_failed}\n"
        f"- **{labels['failure_summary_groups']}:** {len(summary)}\n\n"
    )
    if summary:
        headers = labels["failure_summary_headers"]
        block += "| " + " | ".join(headers) + " |\n"
        block += "|" + "|".join(["---"] * len(headers)) + "|\n"
        for i, item in enumerate(summary, 1):
            block += (
                f"| {i} | {item['error_type']} | {item['count']} | "
                f"{item['root_cause']} | {_format_case_list(item['cases'])} |\n"
            )
        block += "\n"
    else:
        block += f"{labels['failure_summary_none']}\n\n"
    return block


def _append_summary_docx(doc: Document, labels: dict, title_key: str, intro_key: str, summary: list[dict]) -> None:
    doc.add_heading(labels[title_key], level=2)
    overview = doc.add_paragraph()
    overview.add_run(f"{labels[intro_key]}\n").italic = True
    total_failed = sum(item["count"] for item in summary)
    overview.add_run(f"{labels['failure_summary_total']}: ").bold = True
    overview.add_run(f"{total_failed}\n")
    overview.add_run(f"{labels['failure_summary_groups']}: ").bold = True
    overview.add_run(str(len(summary)))

    if summary:
        headers = list(labels["failure_summary_headers"])
        rows = [
            (
                str(i),
                item["error_type"],
                str(item["count"]),
                item["root_cause"],
                _format_case_list(item["cases"]),
            )
            for i, item in enumerate(summary, 1)
        ]
        _add_docx_table(doc, headers, rows)
    else:
        doc.add_paragraph(labels["failure_summary_none"])


def _prepare_report_data(
    log_path: Path,
    excel_path: Path,
    results: dict[tuple[str, str], str],
    reasons: dict[tuple[str, str], str],
    summaries: list[dict],
    stage3_stats: Counter,
    run_name: str | None,
    stage3_result_col: int | None = None,
    stage3_reason_col: int | None = None,
) -> dict:
    lines = log_path.read_text(encoding="utf-8", errors="replace").splitlines()
    target = extract_target_ip(lines)
    total = sum(stage3_stats.values()) or 1
    exec_total = stage3_stats.get("PASSED", 0) + stage3_stats.get("FAILED", 0)
    exec_rate = round(stage3_stats.get("PASSED", 0) / exec_total * 100, 1) if exec_total else 0

    failed_stage3: list[tuple[str, str, str]] = []
    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    if "Stage3 Tests" in wb.sheetnames and stage3_result_col and stage3_reason_col:
        ws = wb["Stage3 Tests"]
        for row in ws.iter_rows(min_row=3, values_only=True):
            if not row or len(row) < stage3_reason_col:
                continue
            fname, tname = row[2], row[3]
            result, reason = _read_result_reason_at(row, stage3_result_col, stage3_reason_col)
            if result == "FAILED" and fname and tname:
                failed_stage3.append((str(fname), str(tname).strip(), str(reason or "")))
    wb.close()

    wps_extra = [(f, t, reasons[(f, t)]) for (f, t), st in results.items() if st == "FAILED"]
    stage3_test_names = {t for _, t, _ in failed_stage3}
    extra_failures = [(f, t, r) for f, t, r in wps_extra if t not in stage3_test_names]

    log_failure_summary = _build_failure_type_summary(wps_extra)
    excel_failure_summary = _build_failure_type_summary(failed_stage3)

    session_rows: list[tuple[str, str, str, str, str, str]] = []
    session_names = ["Session 1", "Session 2", "Session 3"]
    for i, s in enumerate(summaries):
        name = session_names[i] if i < len(session_names) else f"Session {i + 1}"
        total_s = s["passed"] + s["failed"] + s["skipped"]
        rate = round(s["passed"] / total_s * 100, 1) if total_s else 0
        session_rows.append(
            (name, f"{total_s} run", str(s["passed"]), str(s["failed"]), f"{rate}%", s["duration"])
        )

    return {
        "title": f"{run_name} Run Test Report" if run_name else "Test Report",
        "generated": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "log_name": log_path.name,
        "excel_name": excel_path.name,
        "target": target,
        "session_rows": session_rows,
        "total": total,
        "exec_total": exec_total,
        "exec_rate": exec_rate,
        "stage3_stats": stage3_stats,
        "failed_stage3": failed_stage3,
        "extra_failures": extra_failures,
        "log_failure_summary": log_failure_summary,
        "excel_failure_summary": excel_failure_summary,
        "labels": REPORT_LABELS,
    }


def _write_report_markdown(report_path: Path, data: dict) -> None:
    stage3_stats: Counter = data["stage3_stats"]
    total = data["total"]
    report = f"""# {data["title"]}

**Generated:** {data["generated"]}  
**Log source:** {data["log_name"]}  
**Excel file:** {data["excel_name"]}  

---

## 1. Test Environment

| Item | Value |
|------|-------|
| Target IP | {data["target"]} |
| Log file | {data["log_name"]} |

## 2. Log Execution Summary

"""
    if data["session_rows"]:
        report += (
            "| Session | Executed | Pass | Fail | Pass rate | Duration |\n"
            "|---------|----------|------|------|-----------|----------|\n"
        )
        for row in data["session_rows"]:
            report += f"| {row[0]} | {row[1]} | {row[2]} | {row[3]} | {row[4]} | {row[5]} |\n"

    report += f"""
## 3. Stage3 Tests Summary ({total} cases)

| Result | Count | Share |
|--------|-------|-------|
| PASSED | {stage3_stats.get("PASSED", 0)} | {round(stage3_stats.get("PASSED", 0) / total * 100, 1)}% |
| FAILED | {stage3_stats.get("FAILED", 0)} | {round(stage3_stats.get("FAILED", 0) / total * 100, 1)}% |
| NOT RUN | {stage3_stats.get("NOT RUN", 0)} | {round(stage3_stats.get("NOT RUN", 0) / total * 100, 1)}% |

- **Matched in this log (Stage3):** {data["exec_total"]} cases, pass rate **{data["exec_rate"]}%** ({stage3_stats.get("PASSED", 0)}/{data["exec_total"]})
- **Not executed:** {stage3_stats.get("NOT RUN", 0)} cases

## {data["labels"]["failure_summary_title"]}

"""
    labels = data["labels"]
    report += _append_summary_markdown(
        labels, "failure_summary_log_title", "failure_summary_log_intro", data["log_failure_summary"]
    )
    report += _append_summary_markdown(
        labels, "failure_summary_excel_title", "failure_summary_excel_intro", data["excel_failure_summary"]
    )

    report += f"## {labels['detailed_failures_title']}\n\n"
    for i, (fname, tname, reason) in enumerate(data["failed_stage3"], 1):
        report += f"### {i}. `{tname}`\n\n**File:** {fname}\n\n"
        report += _format_report_reason(reason).strip() + "\n\n---\n\n"

    if data["extra_failures"]:
        report += f"## {labels['extra_failures_title']}\n\n"
        for i, (fname, tname, reason) in enumerate(data["extra_failures"], 1):
            report += f"### {i}. `{tname}`\n\n**File:** {fname}\n\n{_format_report_reason(reason)}\n\n---\n\n"

    report += f"## {labels['recommendations_title']}\n\n"
    for i, item in enumerate(RECOMMENDATIONS, 1):
        report += f"{i}. {item}\n"
    report += "\n---\n*Report auto-generated by fill_test_results.py*\n"
    report_path.write_text(report, encoding="utf-8")


def _add_docx_table(doc: Document, headers: list[str], rows: list[tuple[str, ...]]) -> None:
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    for i, header in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = header
        for run in cell.paragraphs[0].runs:
            run.bold = True
    for r_idx, row in enumerate(rows):
        for c_idx, value in enumerate(row):
            table.rows[r_idx + 1].cells[c_idx].text = value


def _add_docx_reason_lines(doc: Document, reason: str) -> None:
    for line in reason.splitlines():
        if not line.strip():
            continue
        paragraph = doc.add_paragraph()
        match = re.match(r"^\[([^\]]+)\]\s*(.*)$", line) or re.match(r"^【([^】]+)】(.*)$", line)
        if match:
            label = paragraph.add_run(f"[{match.group(1)}] " if line.startswith("[") else f"【{match.group(1)}】")
            label.bold = True
            paragraph.add_run(match.group(2))
        else:
            paragraph.add_run(line)


def _write_report_docx(report_path: Path, data: dict) -> None:
    if Document is None:
        print("Missing dependency: python-docx\nInstall with: pip install python-docx", file=sys.stderr)
        sys.exit(1)

    stage3_stats: Counter = data["stage3_stats"]
    total = data["total"]
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)

    doc.add_heading(data["title"], level=0)
    meta = doc.add_paragraph()
    meta.add_run("Generated: ").bold = True
    meta.add_run(f"{data['generated']}\n")
    meta.add_run("Log source: ").bold = True
    meta.add_run(f"{data['log_name']}\n")
    meta.add_run("Excel file: ").bold = True
    meta.add_run(data["excel_name"])

    doc.add_heading("1. Test Environment", level=1)
    _add_docx_table(doc, ["Item", "Value"], [("Target IP", data["target"]), ("Log file", data["log_name"])])

    doc.add_heading("2. Log Execution Summary", level=1)
    if data["session_rows"]:
        _add_docx_table(
            doc,
            ["Session", "Executed", "Pass", "Fail", "Pass rate", "Duration"],
            data["session_rows"],
        )
    else:
        doc.add_paragraph("No session summary found in log.")

    doc.add_heading(f"3. Stage3 Tests Summary ({total} cases)", level=1)
    _add_docx_table(
        doc,
        ["Result", "Count", "Share"],
        [
            ("PASSED", str(stage3_stats.get("PASSED", 0)), f"{round(stage3_stats.get('PASSED', 0) / total * 100, 1)}%"),
            ("FAILED", str(stage3_stats.get("FAILED", 0)), f"{round(stage3_stats.get('FAILED', 0) / total * 100, 1)}%"),
            ("NOT RUN", str(stage3_stats.get("NOT RUN", 0)), f"{round(stage3_stats.get('NOT RUN', 0) / total * 100, 1)}%"),
        ],
    )
    summary = doc.add_paragraph()
    summary.add_run("Matched in this log (Stage3): ").bold = True
    summary.add_run(
        f"{data['exec_total']} cases, pass rate {data['exec_rate']}% "
        f"({stage3_stats.get('PASSED', 0)}/{data['exec_total']})\n"
    )
    summary.add_run("Not executed: ").bold = True
    summary.add_run(str(stage3_stats.get("NOT RUN", 0)))

    labels = data["labels"]
    doc.add_heading(labels["failure_summary_title"], level=1)
    _append_summary_docx(
        doc, labels, "failure_summary_log_title", "failure_summary_log_intro", data["log_failure_summary"]
    )
    _append_summary_docx(
        doc, labels, "failure_summary_excel_title", "failure_summary_excel_intro", data["excel_failure_summary"]
    )

    doc.add_heading(labels["detailed_failures_title"], level=1)
    for i, (fname, tname, reason) in enumerate(data["failed_stage3"], 1):
        doc.add_heading(f"{i}. {tname}", level=2)
        file_line = doc.add_paragraph()
        file_line.add_run("File: ").bold = True
        file_line.add_run(fname)
        _add_docx_reason_lines(doc, reason)

    if data["extra_failures"]:
        doc.add_heading(labels["extra_failures_title"], level=1)
        for i, (fname, tname, reason) in enumerate(data["extra_failures"], 1):
            doc.add_heading(f"{i}. {tname}", level=2)
            file_line = doc.add_paragraph()
            file_line.add_run("File: ").bold = True
            file_line.add_run(fname)
            _add_docx_reason_lines(doc, reason)

    doc.add_heading(labels["recommendations_title"], level=1)
    for item in RECOMMENDATIONS:
        doc.add_paragraph(item, style="List Number")

    footer = doc.add_paragraph()
    footer.add_run("Report auto-generated by fill_test_results.py").italic = True
    doc.save(report_path)


def generate_report(
    report_path: Path,
    log_path: Path,
    excel_path: Path,
    results: dict[tuple[str, str], str],
    reasons: dict[tuple[str, str], str],
    summaries: list[dict],
    stage3_stats: Counter,
    run_name: str | None,
    stage3_result_col: int | None = None,
    stage3_reason_col: int | None = None,
) -> None:
    data = _prepare_report_data(
        log_path,
        excel_path,
        results,
        reasons,
        summaries,
        stage3_stats,
        run_name,
        stage3_result_col,
        stage3_reason_col,
    )
    if report_path.suffix.lower() == ".md":
        _write_report_markdown(report_path, data)
    else:
        _write_report_docx(report_path, data)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def default_report_path(log_path: Path, run_name: str | None) -> Path:
    stem = log_path.stem
    suffix = f"_{run_name}" if run_name else ""
    return log_path.parent / f"{stem}{suffix}_Test_Report.docx"


def run_pipeline(
    log_path: Path,
    excel_path: Path,
    *,
    output_excel: Path | None = None,
    output_report: Path | None = None,
    run_name: str | None = None,
    backup: bool = True,
) -> dict:
    """Parse log, fill Excel, and generate report. Returns summary dict for CLI/GUI."""
    if not log_path.is_file():
        raise FileNotFoundError(f"Log file not found: {log_path}")
    if not excel_path.is_file():
        raise FileNotFoundError(f"Excel file not found: {excel_path}")

    out_excel = output_excel or excel_path
    out_report = output_report or default_report_path(log_path, run_name)

    results, failure_blocks, summaries, test_fail_line = parse_pytest_log(log_path)
    lines = log_path.read_text(encoding="utf-8", errors="replace").splitlines()
    reasons = build_reason_map(results, failure_blocks, test_fail_line, lines)

    stage3_stats, non_stage_stats, run_columns = update_excel(
        excel_path,
        out_excel,
        results,
        reasons,
        run_name,
        backup=backup and out_excel == excel_path,
    )

    stage3_cols = run_columns.get("stage3")
    generate_report(
        out_report,
        log_path,
        out_excel,
        results,
        reasons,
        summaries,
        stage3_stats,
        run_name,
        stage3_cols[0] if stage3_cols else None,
        stage3_cols[1] if stage3_cols else None,
    )

    return {
        "results_count": len(results),
        "failed_count": sum(1 for v in results.values() if v == "FAILED"),
        "sessions": len(summaries),
        "stage3_stats": dict(stage3_stats),
        "non_stage_stats": dict(non_stage_stats),
        "run_columns": run_columns,
        "output_excel": out_excel.resolve(),
        "output_report": out_report.resolve(),
    }


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Fill WL test Excel Result/Reason from pytest log and generate report.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python fill_test_results.py -l WPS_3rd.txt -e WLGitHubTests_drop44_0614.xlsx
  python fill_test_results.py -l run.log -e template.xlsx -o filled.xlsx -r report.docx --run-name 3rd
        """,
    )
    parser.add_argument("-l", "--log", required=True, type=Path, help="pytest log file (.txt)")
    parser.add_argument("-e", "--excel", required=True, type=Path, help="Excel template (.xlsx)")
    parser.add_argument("-o", "--output-excel", type=Path, help="Output Excel (default: overwrite --excel)")
    parser.add_argument("-r", "--output-report", type=Path, help="Output report (.docx default, or .md)")
    parser.add_argument("--run-name", type=str, help='Run label for the new result column header, e.g. "3rd"')
    parser.add_argument("--no-backup", action="store_true", help="Do not create .bak when overwriting Excel")

    args = parser.parse_args()

    if not args.log.is_file():
        print(f"Log file not found: {args.log}", file=sys.stderr)
        return 1
    if not args.excel.is_file():
        print(f"Excel file not found: {args.excel}", file=sys.stderr)
        return 1

    output_excel = args.output_excel or args.excel
    output_report = args.output_report or default_report_path(args.log, args.run_name)

    print(f"Parsing log: {args.log}")
    try:
        summary = run_pipeline(
            args.log,
            args.excel,
            output_excel=output_excel,
            output_report=output_report,
            run_name=args.run_name,
            backup=not args.no_backup and output_excel == args.excel,
        )
    except FileNotFoundError as exc:
        print(str(exc), file=sys.stderr)
        return 1

    print(f"  Tests parsed: {summary['results_count']} (Failed: {summary['failed_count']})")
    print(f"  Sessions: {summary['sessions']}")
    print(f"Updating Excel: {output_excel}")
    print(f"  Stage3 stats: {summary['stage3_stats']}")
    print(f"  Non Stage stats: {summary['non_stage_stats']}")
    run_columns = summary["run_columns"]
    if "stage3" in run_columns:
        r_col, reason_col, header = run_columns["stage3"]
        print(
            f"  Stage3 new columns: {get_column_letter(r_col)}/{get_column_letter(reason_col)} "
            f"({header})"
        )
    if "non_stage" in run_columns:
        r_col, reason_col, header = run_columns["non_stage"]
        print(
            f"  Non Stage new columns: {get_column_letter(r_col)}/{get_column_letter(reason_col)} "
            f"({header})"
        )

    print(f"Generating report: {output_report}")
    print("Done.")
    print(f"  Excel : {summary['output_excel']}")
    print(f"  Report: {summary['output_report']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
