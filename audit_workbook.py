"""
Builds the dashboard audit workbook from a run folder (runs\\<yyyy-mm-dd>): findings.json from dashboard_audit.py, plus
any review_*.json saved beside it by a person or reviewer ({"findings": [...], "updates": [{"id", "status", "severity",
"note"}]}). House style: charcoal and terracotta on cream, Aptos.

Usage: py audit_workbook.py runs\\2026-11-13
"""
from __future__ import annotations

import json
import sys
from collections import Counter, defaultdict
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

CHARCOAL, CREAM, TERRACOTTA = "2B2A28", "FAF7F2", "B5532A"
BEIGE, TAUPE, GREY, LINE = "F3EDE3", "E6DED2", "7A736A", "BFBFBF"
SEVERITIES = ["Critical", "High", "Medium", "Low", "Info"]
FONT = Font(name="Aptos", size=11, color=CHARCOAL)
BOLD = Font(name="Aptos", size=11, color=CHARCOAL, bold=True)
GREY_FONT = Font(name="Aptos", size=11, color=GREY)
HEAD_FONT = Font(name="Aptos", size=11, color=CREAM, bold=True)
HEAD_FILL = PatternFill("solid", fgColor=CHARCOAL)
TOTAL_FILL = PatternFill("solid", fgColor=BEIGE)
THIN_LINE = Side(style="thin", color=LINE)
ROW_LINE = Side(style="thin", color=TAUPE)
UNDER_HEAD = Side(style="medium", color=TERRACOTTA)


def is_closed(f) -> bool:
    """Agreed rules, findings the review judged not to be problems, and fixes checked in the service aren't open work."""
    return str(f.get("status", "")).startswith(("Agreed", "Not a problem", "Fixed"))


def _matches(f, match):
    return all(str(match.get(k, "")).lower() in str(f.get(k, "")).lower() for k in ("model", "check", "object")) \
        and str(match.get("finding_contains", "")).lower() in str(f.get("finding", "")).lower()


def load(run: Path):
    findings = json.loads((run / "findings.json").read_text(encoding="utf-8"))
    reviews = [json.loads(p.read_text(encoding="utf-8-sig")) for p in sorted(run.glob("review_*.json"))]
    # Reviewers' own findings are numbered R001... in file order first, so later updates (e.g. review_zz_fixes.json) can
    # target them by id as well as the automated A ids.
    for body in reviews:
        for extra in body.get("findings", []):
            extra = {k: extra.get(k, "") for k in ("severity", "client", "model", "report", "page", "check", "object",
                                                   "finding", "evidence", "why", "fix", "status")}
            extra["source"] = "review"
            extra["id"] = f"R{len([x for x in findings if x.get('source') == 'review']) + 1:03d}"
            extra["status"] = extra["status"] or "Open"
            findings.append(extra)
    by_id = {f["id"]: f for f in findings}
    for body in reviews:
        for upd in body.get("updates", []):
            targets = [by_id[upd["id"]]] if upd.get("id") in by_id else \
                [f for f in findings if f.get("source") == "automated" and isinstance(upd.get("match"), dict) and _matches(f, upd["match"])]
            for f in targets:
                for key in ("status", "severity", "fix", "why"):
                    if upd.get(key):
                        f[key] = upd[key]
                if upd.get("note"):
                    label = "Fix" if str(upd.get("status", "")).startswith("Fixed") else "Review"
                    f["evidence"] = (f.get("evidence", "") + f" | {label}: " + upd["note"]).strip(" |")
    order = {s: i for i, s in enumerate(SEVERITIES)}
    findings.sort(key=lambda f: (order.get(f["severity"], 9), is_closed(f), f["client"], f["model"], f["check"]))
    raws = [json.loads(p.read_text(encoding="utf-8")) for p in sorted((run / "raw").glob("*.json"))]
    return findings, raws


def style_cells(ws, first_row, last_row, ncols, font=FONT):
    for r in range(first_row, last_row + 1):
        for col in range(1, ncols + 1):
            cell = ws.cell(r, col)
            cell.font = font
            cell.border = Border(top=ROW_LINE, bottom=ROW_LINE)
            if cell.alignment is None or not cell.alignment.wrap_text:
                cell.alignment = Alignment(vertical="top", wrap_text=True)


def header(ws, row, names, widths=None):
    for col, name in enumerate(names, 1):
        cell = ws.cell(row, col, name)
        cell.font, cell.fill = HEAD_FONT, HEAD_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(left=THIN_LINE, right=THIN_LINE, top=THIN_LINE, bottom=UNDER_HEAD)
        if widths:
            ws.column_dimensions[get_column_letter(col)].width = widths[col - 1]
    ws.row_dimensions[row].height = 26


def title(ws, text):
    ws["A1"] = text
    ws["A1"].font = Font(name="Aptos", size=20, bold=True, color=CHARCOAL)
    ws.row_dimensions[1].height = 32
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90


def section(ws, row, text):
    ws.cell(row, 1, text).font = Font(name="Aptos", size=13, bold=True, color=TERRACOTTA)


def total_row(ws, row, ncols, last=False):
    for col in range(1, ncols + 1):
        cell = ws.cell(row, col)
        cell.font, cell.fill = BOLD, TOTAL_FILL
        cell.border = Border(top=ROW_LINE, bottom=Side(style="medium", color=CHARCOAL) if last else ROW_LINE)


def finish(ws, header_row, ncols, last_row, freeze_col=1, tab=None):
    ws.freeze_panes = ws.cell(header_row + 1, freeze_col)
    ws.auto_filter.ref = f"A{header_row}:{get_column_letter(ncols)}{max(last_row, header_row)}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = f"{header_row}:{header_row}"
    if tab:
        ws.sheet_properties.tabColor = tab


def table_sheet(wb, name, heading, columns, widths, rows, tab, freeze_col=1, numeric=None):
    ws = wb.create_sheet(name)
    title(ws, heading)
    header(ws, 3, columns, widths)
    for r, values in enumerate(rows, 4):
        for col, value in enumerate(values, 1):
            ws.cell(r, col, value)
    last = 3 + len(rows)
    style_cells(ws, 4, last, len(columns))
    for col, fmt in (numeric or {}).items():
        for r in range(4, last + 1):
            ws.cell(r, col).number_format = fmt
            ws.cell(r, col).alignment = Alignment(horizontal="right", vertical="top")
    finish(ws, 3, len(columns), last, freeze_col, tab)
    return ws


def build(run: Path) -> Path:
    findings, raws = load(run)
    stamp = date.fromisoformat(run.name) if len(run.name) == 10 else date.today()
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    title(summary, f"Dashboard audit, {stamp:%d %b %Y}".replace(" 0", " "))
    open_findings = [f for f in findings if not is_closed(f)]
    row = 3
    section(summary, row, "Open findings by dashboard")
    row += 1
    header(summary, row, ["Client", "Dashboard"] + SEVERITIES + ["Total"], [16, 50, 12, 12, 12, 12, 12, 12])
    grid_top = row + 1
    counts = defaultdict(Counter)
    for f in open_findings:
        counts[(f["client"], f["model"])][f["severity"]] += 1
    for raw in raws:
        counts.setdefault((raw["model"]["client"], raw["model"]["name"]), Counter())
    keys = sorted(counts)
    for key in keys:
        row += 1
        summary.cell(row, 1, key[0])
        summary.cell(row, 2, key[1])
        for j, sev in enumerate(SEVERITIES, 3):
            summary.cell(row, j, counts[key][sev])
        summary.cell(row, 8, sum(counts[key].values()))
    style_cells(summary, grid_top, row, 8)
    for r in range(grid_top, row + 1):
        for col in range(3, 9):
            summary.cell(r, col).number_format = "0"
            summary.cell(r, col).alignment = Alignment(horizontal="center", vertical="top")
        summary.cell(r, 8).font = BOLD
    row += 1
    summary.cell(row, 1, "Total")
    for j in range(3, 9):
        summary.cell(row, j, f"=SUM({get_column_letter(j)}{grid_top}:{get_column_letter(j)}{row - 1})").number_format = "0"
        summary.cell(row, j).alignment = Alignment(horizontal="center")
    total_row(summary, row, 8)
    summary.conditional_formatting.add(f"C{grid_top}:G{row - 1}", ColorScaleRule(
        start_type="min", start_color="FFFFFF", mid_type="percentile", mid_value=50, mid_color="F6DCC8",
        end_type="max", end_color="D9824F"))
    row += 2
    section(summary, row, "Open findings by check")
    row += 1
    header(summary, row, ["", "Check"] + SEVERITIES + ["Total"])
    check_top = row + 1
    by_check = defaultdict(Counter)
    for f in open_findings:
        by_check[f["check"]][f["severity"]] += 1
    for check in sorted(by_check, key=lambda c: (-by_check[c]["Critical"], -by_check[c]["High"], -sum(by_check[c].values()))):
        row += 1
        summary.cell(row, 2, check)
        for j, sev in enumerate(SEVERITIES, 3):
            summary.cell(row, j, by_check[check][sev])
        summary.cell(row, 8, sum(by_check[check].values()))
    style_cells(summary, check_top, row, 8)
    for r in range(check_top, row + 1):
        for col in range(3, 9):
            summary.cell(r, col).number_format = "0"
            summary.cell(r, col).alignment = Alignment(horizontal="center", vertical="top")
        summary.cell(r, 8).font = BOLD
    row += 2
    section(summary, row, "Read this first")
    notes = [
        "Critical: a figure or visual is wrong or broken now. High: a figure can mislead or be challenged. Medium: needs a decision or a fix before it's questioned. Low: tidy-up. Info: for awareness.",
        "Findings marked Agreed are rules recorded in a dashboard's SOP or decided by the product owner, and 'Not a problem' ones were judged noise by the review; both are listed so the reason is on file and aren't counted above.",
        "Read-only: the audit changed nothing in Power BI. Each finding has a recommended fix; nothing is fixed until agreed.",
        "Findings marked Fixed were changed after the product owner agreed the fix, then checked in the published dashboard; the status says when and how. They aren't counted above.",
    ]
    for text in notes:
        row += 1
        summary.cell(row, 1, text).font = GREY_FONT
    summary.freeze_panes = summary.cell(5, 3)
    summary.page_setup.orientation = "landscape"
    summary.sheet_properties.pageSetUpPr.fitToPage = True
    summary.page_setup.fitToWidth, summary.page_setup.fitToHeight = 1, 0
    summary.sheet_properties.tabColor = TERRACOTTA
    for r in range(3, row + 1):
        for col in range(1, 9):
            cell = summary.cell(r, col)
            if cell.font is None or cell.font.name != "Aptos":
                cell.font = FONT

    cols = ["ID", "Severity", "Client", "Dashboard", "Report", "Page", "Check", "Object", "Finding", "Evidence",
            "Why it matters", "Recommended fix", "Status", "Source"]
    widths = [8, 11, 14, 34, 32, 22, 28, 32, 70, 70, 55, 55, 34, 11]
    rows = [[f.get("id", ""), f["severity"], f["client"], f["model"], f.get("report", ""), f.get("page", ""), f["check"],
             f.get("object", ""), f["finding"], f.get("evidence", ""), f.get("why", ""), f.get("fix", ""),
             f.get("status", "Open"), f.get("source", "")] for f in findings]
    ws = table_sheet(wb, "Findings", "Findings", cols, widths, rows, CHARCOAL, freeze_col=5)
    wb.move_sheet(ws, offset=-(len(wb.sheetnames) - 2))
    for r in range(4, 4 + len(rows)):
        if is_closed({"status": ws.cell(r, 13).value}) or ws.cell(r, 2).value == "Info":
            for col in range(1, len(cols) + 1):
                ws.cell(r, col).font = GREY_FONT

    first = [f for f in open_findings if f["severity"] in ("Critical", "High")]
    fix_rows = [[f.get("id", ""), f["severity"], f["client"], f["model"], f["finding"], f.get("evidence", ""), f.get("fix", "")]
                for f in first]
    fix = table_sheet(wb, "Fix first", "Fix first: open Critical and High findings", ["ID", "Severity", "Client", "Dashboard",
                      "Finding", "Evidence", "Recommended fix"], [8, 11, 14, 34, 70, 70, 60], fix_rows, TERRACOTTA, freeze_col=5)
    wb.move_sheet(fix, offset=-(len(wb.sheetnames) - 2))

    picker_rows = []
    for raw in raws:
        for p in raw.get("pickers", []):
            vals = p.get("values")
            listed = ", ".join(f"{k} ({v:,})" if isinstance(v, int) else str(k) for k, v in sorted((vals or {}).items(), key=lambda kv: str(kv[0]))) if vals else "(too many to list)"
            picker_rows.append([raw["model"]["client"], raw["model"]["name"], p["table"], p["column"],
                                "Slicer" if p["where"] == "slicer" else "Chart, table or card", p.get("used_in", ""),
                                p.get("distinct"), ", ".join(p.get("flags", [])), listed[:3000]])
    table_sheet(wb, "Pickers", "Pickers and categories people see", ["Client", "Dashboard", "Table", "Column", "Where",
                "Used in", "Values", "Flags", "Values (rows in the column's own table)"],
                [14, 34, 22, 26, 16, 50, 10, 34, 90], picker_rows, "A89F91", freeze_col=5, numeric={7: "#,##0;-#,##0;\"-\""})

    measure_rows = []
    for raw in raws:
        for mt in raw.get("measure_totals", []):
            value = mt.get("total")
            measure_rows.append([raw["model"]["client"], raw["model"]["name"], mt["table"], mt["measure"],
                                 value if isinstance(value, (int, float)) else (str(value) if value is not None else "(blank)"),
                                 mt.get("format") or "", "; ".join(mt.get("shown_on", []))])
    table_sheet(wb, "Measures", "Measures shown on the reports, at the overall total", ["Client", "Dashboard", "Table",
                "Measure", "Overall total", "Format", "Shown on"], [14, 34, 22, 40, 18, 16, 80], measure_rows, "D9B99B",
                freeze_col=5, numeric={5: "#,##0.####;-#,##0.####;\"-\""})

    refresh_rows = []
    for raw in raws:
        rf = raw.get("refresh", {})
        runs = rf.get("runs") or []
        sched = rf.get("schedule") or {}
        last_ok = next((r.get("endTime", "")[:16].replace("T", " ") for r in runs if r.get("status") == "Completed"), "")
        refresh_rows.append([raw["model"]["client"], raw["model"]["name"],
                             ("On: " + ", ".join(sched.get("days") or []) + " " + ", ".join(sched.get("times") or [])) if sched.get("enabled") else "Off",
                             (runs[0].get("startTime", "")[:16].replace("T", " ") if runs else ""), (runs[0].get("status") if runs else ""),
                             last_ok, sum(1 for r in runs if r.get("status") == "Failed"), raw.get("newest_date") or ""])
    table_sheet(wb, "Refresh", "Refresh and data freshness", ["Client", "Dashboard", "Schedule", "Latest refresh (UTC)",
                "Status", "Last successful (UTC)", "Failed of last 10", "Newest date in the data"],
                [14, 40, 40, 20, 14, 20, 12, 18], refresh_rows, "CFC6B8", freeze_col=3, numeric={7: "0"})

    access_rows = []
    for raw in raws:
        for a in raw.get("access", []):
            if a.get("type") != "User" or a.get("right") in (None, "None"):
                continue
            access_rows.append([raw["model"]["client"], raw["model"]["name"], a["identifier"].split("#EXT#")[0].replace("_", "@", 1)
                                if "#EXT#" in a["identifier"] else a["identifier"], a["right"], "Yes" if a["external"] else "No"])
    table_sheet(wb, "Access", "Who can open each dashboard (direct access to the model)", ["Client", "Dashboard", "Person",
                "Access", "Outside AGENCY"], [14, 40, 44, 26, 12], sorted(access_rows, key=lambda r: (r[0], r[1], r[4] != "Yes", r[2])),
                "CFC6B8", freeze_col=3)

    checks = [
        ("Refresh failed / not refreshed recently / unreliable refresh", "The refresh history and schedule from the service."),
        ("Measure in error, broken or many-to-many relationship", "The model's own metadata."),
        ("Visual uses a missing field", "Every field each visual, slicer and filter refers to, checked against the model."),
        ("Blank, stray spaces, same value written differently, placeholder, variants, mixed capitals, single row, sorts alphabetically",
         "The values of every column shown in a slicer, chart, table or card, with their row counts."),
        ("Tactical or test data", "Every text column searched for 'tactical', 'test', 'dummy', 'demo' and 'training' (tactical dashboards are not searched for 'tactical')."),
        ("Percentage out of range", "Every % measure shown on a report, at the total and by each small picker."),
        ("Slicer doesn't move a headline", "Each card on a page with a slicer, by each member of that slicer."),
        ("Rows don't add up / part of a total under (Blank)", "Simple sum or count measures on cards, by each picker on the page."),
        ("Dates in the future / placeholder dates / data not moving", "The oldest and newest date in each visible date column outside date tables."),
        ("Date picker / slicer saved with a selection / figures typed into text / default page name", "The report definitions."),
        ("Client users with access", "Direct access to each model; app audiences can't be read by the API."),
        ("Pickers disagree between dashboards / same measure, different definitions", "Compares one client's dashboards with each other."),
    ]
    ws = wb.create_sheet("Notes")
    title(ws, "Notes")
    header(ws, 3, ["Check", "What it reads"], [70, 90])
    for r, (a, b) in enumerate(checks, 4):
        ws.cell(r, 1, a)
        ws.cell(r, 2, b)
    style_cells(ws, 4, 3 + len(checks), 2)
    finish(ws, 3, 2, 3 + len(checks), 1, "CFC6B8")
    for sheet in wb.worksheets:
        for row_cells in sheet.iter_rows(min_row=1, max_row=sheet.max_row, max_col=sheet.max_column):
            for cell in row_cells:
                if cell.font is None or cell.font.name != "Aptos":
                    cell.font = Font(name="Aptos", size=cell.font.size if cell.font and cell.font.size else 11,
                                     bold=cell.font.bold if cell.font else False, color=CHARCOAL)
    out = run / f"Dashboard audit - {stamp:%d %b %Y}.xlsx"
    wb.save(out)
    return out


if __name__ == "__main__":
    print(build(Path(sys.argv[1]).resolve()))
