"""A synthetic audit run and its findings workbook, so the workbook can be seen without auditing a real workspace.

    py make_demo_run.py                 # writes demo/run (findings.json, raw/) and the workbook beside it
    py make_demo_run.py <folder>

Twelve made-up findings across three placeholder clients, using the audit's real check names, and refresh histories
with no user lists. The screenshots in docs/img are this workbook's Summary and Findings sheets, exported to PDF in Excel.
"""
import json
import shutil
import sys
from pathlib import Path

repo = Path(__file__).resolve().parent
work = Path(sys.argv[1]) if len(sys.argv) > 1 else repo / "demo"
if work.exists():
    shutil.rmtree(work)
run = work / "run"
(run / "raw").mkdir(parents=True)
sys.path.insert(0, str(repo))
import audit_workbook  # noqa: E402

F = []


def add(severity, client, model, report, page, check, obj, finding, evidence, why, fix, status="Open"):
    F.append({"id": f"A{len(F) + 1:03d}", "severity": severity, "client": client, "model": model, "report": report,
              "page": page, "check": check, "object": obj, "finding": finding, "evidence": evidence, "why": why,
              "fix": fix, "status": status, "source": "automated"})


add("Critical", "Client A", "Client A Sales", "Client A Sales", "Overview", "Rows don't add up to the total",
    "Sales by Region", "The regions add up to 1,204 but the total shows 1,318", "Sum of rows 1,204; total row 1,318",
    "A reader adds the rows and stops trusting the page", "Use the same filter context for the rows and the total")
add("High", "Client A", "Client A Sales", "Client A Sales", "Trend", "Refresh failed", "Model refresh",
    "The last two scheduled refreshes failed", "Failed 29 Nov 06:00 and 30 Nov 06:00", "The figures are two days old",
    "Fix the gateway credential, then refresh once by hand")
add("High", "Client B", "Client B Field Execution", "Field Execution", "Visits", "Measure in error", "[Visits per Day]",
    "The measure returns an error for every week", "Division by a blank calendar column", "The card shows an error",
    "Divide by the count of working days with DIVIDE()")
add("Medium", "Client B", "Client B Field Execution", "Field Execution", "Visits", "Date picker", "Calendar[Date]",
    "A date-range picker where the page is read by week", "Slicer on Calendar[Date]", "Readers pick odd ranges",
    "Filter by week commencing and month instead")
add("Medium", "Client B", "Client B Field Execution", "Field Execution", "Stores", "Same value written differently",
    "Store[Town]", "One town is written three ways", "'Town 1', 'TOWN 1', 'Town 1 '", "It splits one place into three rows",
    "Trim and case the value in the query")
add("Medium", "Client C", "Client C Coverage", "Coverage", "Summary", "Slicer doesn't move a headline", "Channel slicer",
    "The headline card ignores the channel slicer", "Card value unchanged across all channels",
    "The headline disagrees with the page under a filter", "Remove ALL() from the card's measure")
add("Low", "Client C", "Client C Coverage", "Coverage", "Summary", "Default page name", "Page 2",
    "A page is still called Page 2", "Page display name 'Page 2'", "Readers can't tell what the page is",
    "Name the page after what it shows")
add("Low", "Client C", "Client C Coverage", "Coverage", "Stores", "Sorts alphabetically", "Month axis",
    "Months sort alphabetically", "Apr, Aug, Dec...", "The trend reads out of order", "Sort the month by its number")
add("Low", "Client A", "Client A Sales", "Client A Sales", "Overview", "Stray spaces", "Product[Product]",
    "Two products end in a space", "'Product B ', 'Product D '", "Two rows look identical", "Trim in the query")
add("Info", "Client B", "Client B Field Execution", "Field Execution", "Visits", "Placeholder dates", "Visit[Visit Date]",
    "Six visits are dated 1 Jan 1900", "6 rows", "They drop out of every weekly view", "Treat them as unknown dates",
    status="Agreed: kept as unknown")
add("Medium", "Client A", "Client A Sales", "Client A Sales", "Trend", "Percentage out of range", "[Share of Shelf]",
    "A share above 100% in one week", "W44: 104.2%", "An impossible figure on a client page", "Cap the numerator at the total",
    status="Fixed: checked in the service")
add("High", "Client C", "Client C Coverage", "Coverage", "Summary", "Data not moving", "Visit table",
    "No new visits for 9 days", "Latest visit 22 Nov 2026", "The page looks current but isn't", "Check the source export")
(run / "findings.json").write_text(json.dumps(F, indent=1), encoding="utf-8")
for model, last in (("Client A Sales", "Failed"), ("Client B Field Execution", "Completed"), ("Client C Coverage", "Completed")):
    raw = {"model": {"client": " ".join(model.split(" ")[:2]), "name": model}, "pickers": [], "measure_totals": [],
           "refresh": {"schedule": {"enabled": True, "days": ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"],
                                    "times": ["06:00"]},
                       "runs": [{"status": last, "startTime": "2026-11-30T06:00:00", "endTime": "2026-11-30T06:04:00"},
                                {"status": "Completed", "startTime": "2026-11-27T06:00:00", "endTime": "2026-11-27T06:03:00"}]},
           "newest_date": "2026-11-29", "access": []}
    (run / "raw" / f"{model}.json").write_text(json.dumps(raw, indent=1), encoding="utf-8")
book = audit_workbook.build(run)
print("workbook:", book)
