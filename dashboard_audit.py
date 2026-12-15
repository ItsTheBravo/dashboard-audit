"""
Dashboard audit: the same read-only checks on every Power BI model and report we built, so the figures can be stood
over. Writes raw evidence per model and a list of findings; audit_workbook.py turns them into the findings workbook.

Usage (from this folder):
  py dashboard_audit.py --list                 # what would be audited
  py dashboard_audit.py                        # audit everything in scope; output in runs\\<yyyy-mm-dd>
  py dashboard_audit.py --only "Brandx"       # only models whose name contains the text
  py audit_workbook.py runs\\<yyyy-mm-dd>       # the workbook (also merges any review_*.json in that folder)

Read-only: GET calls, executeQueries (DAX) and getDefinition. Nothing in the Power BI service changes. Signs in
silently with the cached Power BI account (~\\.pbi-auth\\msal_cache.bin); it never opens a sign-in window.
See "Dashboard Audit - SOP.md" for what each check means.
"""
from __future__ import annotations

import argparse
import base64
import difflib
import json
import os
import re
import sys
import time
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

import msal
import requests

import audit_checks as ac

HERE = Path(__file__).resolve().parent
PBI = "https://api.powerbi.com/v1.0/myorg"
FABRIC = "https://api.fabric.microsoft.com/v1"
CACHE = Path.home() / ".pbi-auth" / "msal_cache.bin"
CLIENT_ID = "1950a258-227b-4e31-a9cf-717495945fc2"
SCOPE = ["https://analysis.windows.net/powerbi/api/.default"]
MONTHS = {"jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "sept", "oct", "nov", "dec", "january", "february",
          "march", "april", "june", "july", "august", "september", "october", "november", "december"}
TODAY = date.today()


class DaxError(RuntimeError):
    pass


class Service:
    """Read-only Power BI and Fabric calls, paced under the 120 queries a minute limit."""

    def __init__(self):
        self.http = requests.Session()
        self.token_until = 0.0
        self.last_dax = 0.0
        self.calls = 0

    def _auth(self):
        if time.time() < self.token_until:
            return
        cache = msal.SerializableTokenCache()
        cache.deserialize(CACHE.read_text(encoding="utf-8"))
        app = msal.PublicClientApplication(CLIENT_ID, authority="https://login.microsoftonline.com/organizations",
                                           token_cache=cache)
        accounts = app.get_accounts()
        result = app.acquire_token_silent(SCOPE, account=accounts[0] if accounts else None)
        if not result or "access_token" not in result:
            raise SystemExit("No cached Power BI sign-in. Sign in once with another Power BI tool, then rerun.")
        if cache.has_state_changed:
            CACHE.write_text(cache.serialize(), encoding="utf-8")
        self.http.headers["Authorization"] = "Bearer " + result["access_token"]
        self.token_until = time.time() + max(60, int(result.get("expires_in", 600)) - 300)

    def _expired(self, r):
        if r.status_code == 401 or "TokenExpired" in r.text[:500] or "token has expired" in r.text[:500].lower():
            self.token_until = 0
            return True
        return False

    def get(self, url, ok404=False):
        for attempt in range(5):
            self._auth()
            r = self.http.get(url, timeout=120)
            self.calls += 1
            if self._expired(r):
                continue
            if r.status_code == 429:
                time.sleep(int(r.headers.get("Retry-After", "20")))
                continue
            if r.status_code == 404 and ok404:
                return None
            if not r.ok:
                raise RuntimeError(f"GET {url}: {r.status_code} {r.text[:300]}")
            return r.json() if r.content else {}
        raise RuntimeError(f"GET {url}: still throttled")

    def dax(self, ws, ds, query):
        wait = 0.55 - (time.time() - self.last_dax)
        if wait > 0:
            time.sleep(wait)
        for attempt in range(6):
            self._auth()
            self.last_dax = time.time()
            r = self.http.post(f"{PBI}/groups/{ws}/datasets/{ds}/executeQueries", timeout=300,
                               json={"queries": [{"query": query}], "serializerSettings": {"includeNulls": True}})
            self.calls += 1
            if self._expired(r):
                continue
            if r.status_code == 429:
                time.sleep(int(r.headers.get("Retry-After", "30")))
                continue
            try:
                body = r.json()
            except ValueError:
                raise DaxError(f"HTTP {r.status_code}: {r.text[:300]}")
            if not r.ok or "error" in body:
                detail = body.get("error", body)
                text = json.dumps(detail)
                if "TooManyRequests" in text or r.status_code in (502, 503):
                    time.sleep(20 * (attempt + 1))
                    continue
                raise DaxError(_dax_message(detail))
            result = body["results"][0]
            if "error" in result:
                raise DaxError(_dax_message(result["error"]))
            tables = result.get("tables", [])
            if tables and "error" in tables[0]:
                raise DaxError(_dax_message(tables[0]["error"]))
            return tables[0].get("rows", []) if tables else []
        raise DaxError("still throttled after retries")

    def definition(self, ws, kind, item, fmt=None):
        url = f"{FABRIC}/workspaces/{ws}/{kind}/{item}/getDefinition" + (f"?format={fmt}" if fmt else "")
        for attempt in range(3):
            self._auth()
            r = self.http.post(url, timeout=120)
            self.calls += 1
            if not self._expired(r):
                break
        if r.status_code == 202:
            op = r.headers.get("x-ms-operation-id")
            for _ in range(100):
                time.sleep(max(int(r.headers.get("Retry-After", "3")), 2))
                status = self.http.get(f"{FABRIC}/operations/{op}", timeout=60).json()
                if status.get("status") == "Succeeded":
                    body = self.http.get(f"{FABRIC}/operations/{op}/result", timeout=120).json()
                    break
                if status.get("status") in ("Failed", "Cancelled"):
                    raise RuntimeError(f"getDefinition {item}: {status}")
            else:
                raise RuntimeError(f"getDefinition {item}: timed out")
        elif r.ok:
            body = r.json()
        else:
            raise RuntimeError(f"getDefinition {item}: {r.status_code} {r.text[:300]}")
        return {p["path"]: base64.b64decode(p["payload"]) for p in body["definition"]["parts"]}


def _dax_message(detail):
    text = json.dumps(detail)
    m = re.search(r'"(?:pbi\.error|message)"\s*:\s*"([^"]{5,400})', text)
    details = re.findall(r'"Value"\s*:\s*"([^"]{5,400})"', text)
    return (details[-1] if details else m.group(1) if m else text[:400]).replace("\\n", " ")


def t(name):
    return "'" + name.replace("'", "''") + "'"


def c(table, column):
    return f"{t(table)}[{column.replace(']', ']]')}]"


def m(measure):
    return "[" + measure.replace("]", "]]") + "]"


def dax_text(value):
    return '"' + str(value).replace('"', '""') + '"'


def rows_value(row, key):
    for k, v in row.items():
        if k.strip("[]").split("[")[-1].rstrip("]") == key or k == f"[{key}]":
            return v
    return None


# ---------- inventory ----------

def inventory(svc, cfg, only=None):
    models = []
    names = [n.strip().lower() for n in (only or "").split(";") if n.strip()]
    for ws_name, ws in cfg["workspaces"].items():
        datasets = svc.get(f"{PBI}/groups/{ws}/datasets").get("value", [])
        reports = svc.get(f"{PBI}/groups/{ws}/reports").get("value", [])
        for d in datasets:
            mine = cfg["owner_match"] in str(d.get("configuredBy", "")).lower() or d["id"] in cfg.get("include_models", [])
            if not mine or d["id"] in cfg.get("exclude_models", []):
                continue
            if names and not any(n in d["name"].lower() for n in names):
                continue
            client = cfg["clients"].get(ws_name, ws_name)
            if client == "by name":
                low = " " + d["name"].lower() + " " + " ".join(r["name"].lower() for r in reports if r.get("datasetId") == d["id"])
                client = next((v for k, v in cfg["client_by_name"].items() if k in low), "Retail")
            sop = next((p for k, p in cfg["sop_by_model_name"].items()
                        if k.lower() in (d["name"] + " " + client).lower()), "")
            models.append({"id": d["id"], "name": d["name"], "workspace": ws_name, "workspace_id": ws, "client": client,
                           "tactical": ws_name in cfg.get("tactical_workspaces", []), "sop": sop,
                           "reports": [{"id": r["id"], "name": r["name"], "format": r.get("format", "")}
                                       for r in reports if r.get("datasetId") == d["id"]]})
    return models


# ---------- the checks ----------

class Audit:
    def __init__(self, svc, cfg, model):
        self.svc, self.cfg, self.model = svc, cfg, model
        self.ws, self.ds = model["workspace_id"], model["id"]
        self.findings = []
        self.raw = {"model": model, "refresh": {}, "tables": [], "columns": [], "measures": [], "relationships": [],
                    "reports": [], "pickers": [], "measure_totals": [], "scope_hits": [], "dates": [], "access": [],
                    "query_errors": []}

    def add(self, severity, check, finding, evidence="", why="", fix="", report="", page="", obj=""):
        self.findings.append({"severity": severity, "client": self.model["client"], "model": self.model["name"],
                              "model_id": self.ds, "workspace": self.model["workspace"], "report": report, "page": page,
                              "check": check, "object": obj, "finding": finding, "evidence": evidence, "why": why,
                              "fix": fix, "status": "Open", "source": "automated"})

    def q(self, query, label=""):
        try:
            return self.svc.dax(self.ws, self.ds, query)
        except DaxError as error:
            self.raw["query_errors"].append({"label": label, "query": query[:500], "error": str(error)})
            return None

    # 1. refresh health
    def refresh(self):
        info = self.svc.get(f"{PBI}/groups/{self.ws}/datasets/{self.ds}")
        self.raw["refresh"] = {"isRefreshable": info.get("isRefreshable"), "configuredBy": info.get("configuredBy")}
        try:
            runs = (self.svc.get(f"{PBI}/groups/{self.ws}/datasets/{self.ds}/refreshes?$top=10", ok404=True) or {}).get("value", [])
        except RuntimeError:
            runs = []
        try:
            schedule = self.svc.get(f"{PBI}/groups/{self.ws}/datasets/{self.ds}/refreshSchedule", ok404=True) or {}
        except RuntimeError:
            schedule = {}
        self.raw["refresh"] |= {"schedule": {k: schedule.get(k) for k in ("enabled", "days", "times", "localTimeZoneId")},
                                "runs": [{k: r.get(k) for k in ("refreshType", "startTime", "endTime", "status")} | {
                                    "error": (r.get("serviceExceptionJson") or "")[:300]} for r in runs]}
        if not runs:
            return
        latest = runs[0]
        done = [r for r in runs if r.get("status") == "Completed"]
        last_ok = datetime.fromisoformat(done[0]["endTime"].replace("Z", "+00:00")).date() if done and done[0].get("endTime") else None
        if latest.get("status") == "Failed":
            self.add("High", "Refresh failed", f"The latest refresh failed ({latest.get('startTime', '')[:16].replace('T', ' ')})",
                     evidence=(latest.get("serviceExceptionJson") or "")[:300],
                     why="The dashboard is showing the data from the last successful refresh, and nothing on it says so.",
                     fix="Fix the source or credential and refresh; check the dataflow or pull it reads.")
        days = (TODAY - last_ok).days if last_ok else None
        if days is not None and days > self.cfg["stale_refresh_days"]:
            sev = "Medium" if schedule.get("enabled") else "Low"
            self.add(sev, "Not refreshed recently",
                     f"Last successful refresh {last_ok:%d %b %Y} ({days} days ago); schedule {'on' if schedule.get('enabled') else 'off'}",
                     why="Anyone opening it sees figures that stop at that date.",
                     fix="Refresh it, or label or retire it if it is no longer kept up.")
        failed = sum(1 for r in runs if r.get("status") == "Failed")
        if failed >= 3:
            self.add("Medium", "Unreliable refresh", f"{failed} of the last {len(runs)} refreshes failed",
                     why="Some days it shows yesterday's data, some days older, without saying which.",
                     fix="Find the repeating cause in the refresh history.")

    # 2. model metadata
    def metadata(self):
        def info(fn):
            rows = self.q(f"EVALUATE {fn}", fn) or []
            return [{k.strip("[]"): v for k, v in r.items()} for r in rows]
        self.raw["tables"] = info("INFO.VIEW.TABLES()")
        self.raw["columns"] = info("INFO.VIEW.COLUMNS()")
        self.raw["measures"] = info("INFO.VIEW.MEASURES()")
        self.raw["relationships"] = info("INFO.VIEW.RELATIONSHIPS()")
        self.param_tables = set()
        self._formulas()
        names = {}
        for r in self.raw["columns"]:
            names.setdefault(r["Table"].lower(), set()).add(r["Name"].lower())
        for table, cols in names.items():
            if any(cn.endswith(" fields") for cn in cols) and any(cn.endswith(" order") for cn in cols) and len(cols) <= 5:
                self.param_tables.add(table)
        self.raw["field_parameter_tables"] = sorted(self.param_tables)
        self.tables = {r["Name"].lower(): r for r in self.raw["tables"]}
        self.columns = {(r["Table"].lower(), r["Name"].lower()): r for r in self.raw["columns"]}
        self.measures = {(r["Table"].lower(), r["Name"].lower()): r for r in self.raw["measures"]}
        self.measure_by_name = {r["Name"].lower(): r for r in self.raw["measures"]}
        for r in self.raw["measures"]:
            if r.get("State") not in (None, "Valid", "Ready"):
                self.add("Critical", "Measure in error", f"{r['Table']}[{r['Name']}] is in state {r.get('State')}",
                         why="Every visual using it shows an error or a blank.", fix="Correct the DAX and republish.",
                         obj=f"{r['Table']}[{r['Name']}]")
        for r in self.raw["relationships"]:
            if r.get("State") not in (None, "Ready"):
                self.add("High", "Broken relationship", f"{r['Relationship']} is {r.get('State')}",
                         why="Visuals across these tables stop filtering each other.", obj=r.get("Name", ""))
            if r.get("FromCardinality") == "Many" and r.get("ToCardinality") == "Many":
                self.add("Medium", "Many-to-many relationship", r["Relationship"],
                         why="Totals across a many-to-many join can count a row more than once.",
                         fix="Check a total against its source; use a bridge table or a one-side key.", obj=r.get("Name", ""))

    def _formulas(self):
        """Measure formulas aren't returned by INFO.VIEW over the API; read them from the model's own definition."""
        try:
            parts = self.svc.definition(self.ws, "semanticModels", self.ds, "TMSL")
        except Exception as error:  # noqa: BLE001
            self.raw["query_errors"].append({"label": "model definition", "error": str(error)[:300]})
            return
        bim = next((v for k, v in parts.items() if k.endswith("model.bim")), None)
        if not bim:
            return
        model = json.loads(bim.decode("utf-8-sig")).get("model", {})
        formulas = {}
        for table in model.get("tables", []):
            for col in table.get("columns", []):
                if any(p.get("name") == "ParameterMetadata" for p in col.get("extendedProperties", []) or []):
                    self.param_tables.add(table["name"].lower())
            for meas in table.get("measures", []):
                expr = meas.get("expression", "")
                formulas[(table["name"].lower(), meas["name"].lower())] = "\n".join(expr) if isinstance(expr, list) else expr
        for r in self.raw["measures"]:
            if not r.get("Expression"):
                r["Expression"] = formulas.get((r["Table"].lower(), r["Name"].lower()), "")

    def col_type(self, table, column):
        r = self.columns.get((table.lower(), column.lower()))
        return (r or {}).get("DataType", "")

    # 3. reports
    def reports(self):
        self.slicers = {}      # (table, column) -> list of (report, page, mode, saved)
        self.visual_measures = {}  # (table, measure) -> list of (report, page, visual type)
        self.headline = set()
        self.axis_columns = {}
        for rep in self.model["reports"]:
            try:
                parts = self.svc.definition(self.ws, "reports", rep["id"])
            except Exception as error:  # noqa: BLE001 - one unreadable report shouldn't stop the model
                self.raw["query_errors"].append({"label": f"definition {rep['name']}", "error": str(error)[:300]})
                continue
            parsed = ac.parse_report(parts)
            summary = {"report": rep["name"], "pages": parsed["pages"], "report_filters": parsed["report_filters"],
                       "visuals": [{k: v for k, v in vis.items() if k != "all_fields"} for vis in parsed["visuals"]]}
            self.raw["reports"].append(summary)
            broken = {}
            typed_by_page = {}
            for vis in parsed["visuals"]:
                for table, field, kind in vis["all_fields"]:
                    if self._missing(table, field, kind):
                        broken.setdefault((table, field), set()).add(vis["page"])
                vtype = vis["type"].lower()
                for table, field, kind in vis["fields"]:
                    is_measure = kind == "measure" or (table.lower(), field.lower()) in self.measures
                    if "slicer" in vtype and not is_measure:
                        self.slicers.setdefault((table, field), []).append(
                            {"report": rep["name"], "page": vis["page"], "mode": vis["mode"], "saved": vis["saved_selection"]})
                    elif is_measure:
                        self.visual_measures.setdefault((table, field), []).append((rep["name"], vis["page"], vtype))
                        if vtype in self.cfg["headline_visual_types"]:
                            self.headline.add((table, field, rep["name"], vis["page"]))
                    else:
                        self.axis_columns.setdefault((table, field), []).append((rep["name"], vis["page"], vtype))
                typed = [(txt, ac.typed_figures(txt)) for txt in vis["text"] + vis["titles"]]
                typed = [(txt, figs) for txt, figs in typed if figs]
                if typed:
                    typed_by_page.setdefault(vis["page"], []).extend(typed)
                if "slicer" in vtype:
                    for table, field, kind in vis["fields"]:
                        dtype = self.col_type(table, field)
                        if dtype in ("DateTime", "Date"):
                            self.add("Medium", "Date picker", f"Slicer on {table}[{field}] ({vis['mode'] or 'default mode'})",
                                     report=rep["name"], page=vis["page"], obj=f"{table}[{field}]",
                                     why="House rule for dashboards: filter dates with week and period dropdowns, not a date picker.",
                                     fix="Replace with week commencing / period dropdowns unless a date is really needed.")
                    if vis["saved_selection"]:
                        picked = "; ".join(f"{s['field']} {'not in' if s['not'] else 'in'} {s['values'][:5]}" for s in vis["saved_selection"])
                        timed = any(w in picked.lower() for w in ("week", "period", "month", "date", "quarter", "year", " wc", "w/c"))
                        self.add("Medium" if timed else "Info", "Slicer saved with a selection", picked,
                                 report=rep["name"], page=vis["page"],
                                 why="The page opens filtered; a saved week or period doesn't move on when new data arrives." if timed
                                 else "The page opens filtered to this choice; check that's intended.",
                                 fix="Clear the saved selection, or default to the latest period with a measure or relative filter.")
            for page, typed in sorted(typed_by_page.items()):
                texts = list(dict.fromkeys(txt.strip() for txt, _ in typed))
                figures = sorted({f for _, figs in typed for f in figs})
                rules_only = all(re.search(r"(?i)target|goal|threshold|at least|over|under|above|below|>|<|≥|≤", txt) for txt in texts)
                self.add("Low" if rules_only else "Medium", "Figures typed into text",
                         f"{len(texts)} text box or title{'s' if len(texts) > 1 else ''} with typed figures: " + ", ".join(figures[:10]),
                         evidence=" | ".join(t_[:160] for t_ in texts[:4]), report=rep["name"], page=page,
                         why="Typed figures don't change when the data refreshes or a filter is picked, so they go stale or contradict the visuals."
                         if not rules_only else "Typed thresholds or targets: fine if they're the agreed rule; they won't follow a rule change.",
                         fix="Replace with a measure-driven title or card, or remove." if not rules_only else "Check they match the agreed rule.")
            for (table, field), pages in sorted(broken.items()):
                self.add("Critical", "Visual uses a missing field", f"{table}[{field}] isn't in the model",
                         evidence="Pages: " + ", ".join(sorted(pages)), report=rep["name"], obj=f"{table}[{field}]",
                         why="Visuals using it show an error ('Something's wrong with one or more fields').",
                         fix="Rebind the visuals to the renamed field, or remove them.")
            for page in parsed["pages"]:
                if re.fullmatch(r"(page \d+|duplicate of .*|untitled.*)", page["name"].strip().lower()):
                    self.add("Low", "Default page name", f"Page named '{page['name']}'", report=rep["name"], page=page["name"],
                             why="Looks unfinished to a client.", fix="Rename or delete the page.")

    def _missing(self, table, field, kind):
        tl, fl = table.lower(), field.lower()
        if tl.startswith(("localdatetable_", "datetabletemplate_")):
            return False
        if tl not in self.tables:
            return True
        if kind == "measure":
            return (tl, fl) not in self.measures and fl not in self.measure_by_name
        return (tl, fl) not in self.columns and (tl, fl) not in self.measures

    # 4. pickers and other categories people see
    def pickers(self):
        seen = set()
        targets = [(k, "slicer") for k in self.slicers] + [(k, "visual") for k in self.axis_columns]
        for (table, column), where in targets:
            key = (table.lower(), column.lower())
            if key in seen or self._missing(table, column, "column") or table.lower() in self.param_tables:
                continue
            seen.add(key)
            dtype = self.col_type(table, column)
            if dtype not in ("Text", "String", ""):
                continue
            stats = self.q(f"EVALUATE ROW(\"d\", DISTINCTCOUNT({c(table, column)}), \"r\", COUNTROWS({t(table)}))", f"stats {table}[{column}]")
            if not stats:
                continue
            distinct = rows_value(stats[0], "d") or 0
            if distinct > (self.cfg["max_values_fetched"] if where == "slicer" else 400):
                self.raw["pickers"].append({"table": table, "column": column, "where": where, "distinct": distinct, "values": None})
                continue
            rows = self.q(f"EVALUATE SELECTCOLUMNS(ADDCOLUMNS(VALUES({c(table, column)}), \"@n\", CALCULATE(COUNTROWS({t(table)}))), "
                          f"\"v\", {c(table, column)}, \"n\", [@n])", f"values {table}[{column}]")
            if rows is None:
                continue
            values = {rows_value(r, "v"): rows_value(r, "n") or 0 for r in rows}
            used = self.slicers.get((table, column)) or []
            where_txt = "; ".join(sorted({f"{u['report']} › {u['page']}" for u in used})) if used else \
                "; ".join(sorted({f"{r} › {p}" for r, p, _ in self.axis_columns.get((table, column), [])}))[:400]
            self.raw["pickers"].append({"table": table, "column": column, "where": where, "distinct": distinct,
                                        "used_in": where_txt, "values": {("None" if k is None else str(k)): v for k, v in values.items()}})
        self.findings += picker_findings(self.raw, self.cfg)

    # 5. scope: tactical, test, dummy rows
    def scope(self):
        words = dict(self.cfg["scope_words"])
        if self.model["tactical"]:
            words.pop("tactical", None)
        if not words:
            return
        pattern = re.compile(r"\b(" + "|".join(words) + r")\b", re.I)
        text_cols = {}
        for r in self.raw["columns"]:
            if r.get("DataType") in ("Text", "String") and r.get("Type") != "RowNumber" and not str(r["Table"]).lower().startswith(("localdatetable", "datetabletemplate")) \
                    and str(r["Table"]).lower() not in self.param_tables:
                text_cols.setdefault(r["Table"], []).append(r["Name"])
        hits = []
        for table, cols in text_cols.items():
            for i in range(0, len(cols), 12):
                chunk = cols[i:i + 12]
                parts = []
                for col in chunk:
                    cond = " || ".join(f"CONTAINSSTRING({c(table, col)}, {dax_text(w)})" for w in words)
                    parts.append(f"SELECTCOLUMNS(FILTER(VALUES({c(table, col)}), {cond}), \"col\", {dax_text(col)}, \"v\", {c(table, col)})")
                query = "EVALUATE " + (parts[0] if len(parts) == 1 else "UNION(" + ", ".join(parts) + ")")
                rows = self.q(query, f"scope {table}")
                if rows is None and len(chunk) > 1:
                    rows = []
                    for col in chunk:
                        cond = " || ".join(f"CONTAINSSTRING({c(table, col)}, {dax_text(w)})" for w in words)
                        rows += self.q(f"EVALUATE SELECTCOLUMNS(FILTER(VALUES({c(table, col)}), {cond}), \"col\", {dax_text(col)}, \"v\", {c(table, col)})",
                                       f"scope {table}[{col}]") or []
                for r in rows or []:
                    value = rows_value(r, "v")
                    if value and pattern.search(str(value)):
                        hits.append((table, rows_value(r, "col"), str(value)))
        filters = self._report_filter_values()
        by_col = {}
        for table, col, value in hits:
            by_col.setdefault((table, col), []).append(value)
        for (table, col), values in by_col.items():
            words_found = {pattern.search(v).group(1).lower() for v in values}
            sev = "High" if any(words.get(w) == "High" for w in words_found) else "Medium"
            n = self.q(f"EVALUATE ROW(\"n\", CALCULATE(COUNTROWS({t(table)}), {c(table, col)} IN {{{', '.join(dax_text(v) for v in values[:40])}}}))",
                       f"scope rows {table}[{col}]")
            rows_n = rows_value(n[0], "n") if n else None
            excluded = [f for f in filters if f["table"].lower() == table.lower() and f["field"].lower() == col.lower() and f["not"]
                        and set(map(str, values)) <= set(map(str, f.get("values", [])))]
            reports_all = {rep["report"] for rep in self.raw["reports"]}
            everywhere = {f["where"].split(" (")[0] for f in excluded if f["where"].endswith("(report filter)")}
            status = "Open"
            if excluded and reports_all and reports_all <= everywhere:
                status = "Excluded by a report filter on every report: " + "; ".join(f"{f['where']}" for f in excluded[:3])
            elif excluded:
                status = "Open (excluded on some pages only: " + "; ".join(f"{f['where']}" for f in excluded[:3]) + ")"
            self.raw["scope_hits"].append({"table": table, "column": col, "values": values[:40], "rows": rows_n, "status": status})
            self.add(sev if status.startswith("Open") else "Info", "Tactical or test data", f"{table}[{col}] holds {', '.join(repr(v) for v in values[:6])}"
                     + (f" (+{len(values) - 6} more)" if len(values) > 6 else ""),
                     evidence=f"{rows_n:,} rows" if isinstance(rows_n, int) else "", obj=f"{table}[{col}]",
                     why="Rows from tactical teams, tests or dummies counted in a core dashboard change its figures.",
                     fix="Confirm whether these rows should count; exclude them in the model (not just on a page) if not.")
            self.findings[-1]["status"] = status

    def _report_filter_values(self):
        out = []
        for rep in self.raw["reports"]:
            for f in rep["report_filters"]:
                out.append(f | {"where": f"{rep['report']} (report filter)"})
            for page in rep["pages"]:
                for f in page["filters"]:
                    out.append(f | {"where": f"{rep['report']} › {page['name']} (page filter)"})
        return out

    # 6. measures shown on the reports
    def measure_checks(self):
        shown = sorted(self.visual_measures)
        totals = {}
        for i in range(0, len(shown), 12):
            batch = [mm for mm in shown[i:i + 12] if not self._missing(mm[0], mm[1], "measure")]
            if not batch:
                continue
            rows = self.q("EVALUATE ROW(" + ", ".join(f"\"m{j}\", {m(name)}" for j, (_, name) in enumerate(batch)) + ")", "totals")
            if rows is not None:
                for j, key in enumerate(batch):
                    totals[key] = rows_value(rows[0], f"m{j}")
                continue
            for key in batch:
                single = self.q(f"EVALUATE ROW(\"v\", {m(key[1])})", f"total {key[1]}")
                if single is None:
                    err = self.raw["query_errors"][-1]["error"]
                    where = "; ".join(sorted({f"{r} › {p}" for r, p, _ in self.visual_measures[key]}))[:300]
                    self.add("Critical", "Measure fails", f"[{key[1]}] returns an error at the overall total", evidence=err[:300],
                             obj=f"{key[0]}[{key[1]}]", why="Cards and totals using it show an error.",
                             fix="Correct the DAX; test it with nothing selected.", report=where)
                else:
                    totals[key] = rows_value(single[0], "v")
        for key, value in totals.items():
            meta = self.measures.get((key[0].lower(), key[1].lower())) or self.measure_by_name.get(key[1].lower(), {})
            self.raw["measure_totals"].append({"table": key[0], "measure": key[1], "total": value,
                                               "format": meta.get("FormatString"), "expression": (meta.get("Expression") or "")[:400],
                                               "shown_on": sorted({f"{r} › {p}" for r, p, _ in self.visual_measures[key]})[:6]})
            kind = ac.percent_kind(key[1], meta.get("FormatString"), self.cfg) if isinstance(value, (int, float)) else None
            if kind and (value < -0.0000001 or (kind == "share" and value > 1.0000001)):
                self.add("High", "Percentage out of range", f"[{key[1]}] shows {value:.1%} at the overall total",
                         obj=f"{key[0]}[{key[1]}]", why="A share or rate over 100% (or any percentage below 0) is wrong on its face.",
                         fix="Check the numerator and denominator use the same store base and filters.")
        self.totals = totals
        pickers = [(tc, info) for tc, info in self.slicers.items()
                   if self.col_type(*tc) in ("Text", "String") and not self._missing(tc[0], tc[1], "column")
                   and tc[0].lower() not in self.param_tables]
        small = []
        for (table, column), info in pickers:
            p = next((x for x in self.raw["pickers"] if x["table"] == table and x["column"] == column), None)
            if p and p.get("values") is not None and 2 <= len(p["values"]) <= self.cfg["category_max_values"]:
                small.append(((table, column), info))
        pct = [k for k, v in totals.items() if isinstance(v, (int, float)) and ac.is_percent_measure(
            k[1], (self.measures.get((k[0].lower(), k[1].lower())) or {}).get("FormatString"), self.cfg)]
        heads = {(tb, ms) for tb, ms, _, _ in self.headline if (tb, ms) in totals}
        for (table, column), info in small:
            pages = {(u["report"], u["page"]) for u in info}
            on_page = {(tb, ms) for tb, ms, r, p in self.headline if (r, p) in pages and (tb, ms) in totals}
            check = sorted(set(pct) | on_page)
            for i in range(0, len(check), 8):
                batch = check[i:i + 8]
                rows = self.q(f"EVALUATE SUMMARIZECOLUMNS({c(table, column)}, "
                              + ", ".join(f"\"m{j}\", {m(name)}" for j, (_, name) in enumerate(batch)) + ")",
                              f"by {table}[{column}]")
                if rows is None:
                    continue
                for j, key in enumerate(batch):
                    vals = [(rows_value(r, column) if rows_value(r, column) is not None else r.get(f"{t(table)}[{column}]", r.get(f"{table}[{column}]")),
                             rows_value(r, f"m{j}")) for r in rows]
                    vals = [(member, v) for member, v in vals]
                    if key in pct:
                        kind = ac.percent_kind(key[1], (self.measures.get((key[0].lower(), key[1].lower())) or {}).get("FormatString"), self.cfg)
                        bad = [(member, v) for member, v in vals if isinstance(v, (int, float))
                               and (v < -0.0000001 or (kind == "share" and v > 1.0000001))]
                        if bad:
                            self.add("High", "Percentage out of range", f"[{key[1]}] goes outside 0-100% by {column}",
                                     evidence="; ".join(f"{mem}: {v:.1%}" for mem, v in bad[:8]), obj=f"{key[0]}[{key[1]}]",
                                     why="A share or rate over 100% (or below 0) is wrong on its face.",
                                     fix="Check the numerator and denominator use the same store base and filters.")
                    if key in on_page:
                        nonblank = [v for _, v in vals if isinstance(v, (int, float))]
                        total = totals.get(key)
                        if len(nonblank) >= 2 and isinstance(total, (int, float)) and total != 0 and all(abs(v - total) < 1e-9 for v in nonblank):
                            self.add("Medium", "Slicer doesn't move a headline", f"Picking a {column} doesn't change [{key[1]}]; every {column} shows the overall figure",
                                     evidence=f"Total {total:,.4g}; slicer on: " + "; ".join(sorted({f'{r} › {p}' for r, p in pages}))[:300],
                                     obj=f"{key[0]}[{key[1]}]", why="People read the card as the figure for the badge or rep they picked.",
                                     fix="Make the measure respect the slicer, or turn off the slicer's interaction with that card and say so.")
                    expr = ((self.measures.get((key[0].lower(), key[1].lower())) or {}).get("Expression") or "").strip()
                    if re.match(r"(?is)^(sum|countrows|count|counta)\s*\(", expr) and key in on_page | set(heads):
                        parts_sum = sum(v for _, v in vals if isinstance(v, (int, float)))
                        total = totals.get(key)
                        if isinstance(total, (int, float)) and total and abs(parts_sum - total) > max(0.005 * abs(total), 0.5):
                            self.add("High", "Rows don't add up to the total", f"[{key[1]}] by {column} adds to {parts_sum:,.2f}, total {total:,.2f}",
                                     obj=f"{key[0]}[{key[1]}]", why="A table or chart whose rows don't sum to its total invites the question 'which is right?'.",
                                     fix="Look for rows with no match in the picker's table, or a many-to-many join.")
                        blank_part = sum(v for mem, v in vals if ac.is_blank(mem) and isinstance(v, (int, float)))
                        if blank_part and isinstance(total, (int, float)) and total:
                            self.add("Medium", "Part of a total under (Blank)", f"{blank_part / total:.1%} of [{key[1]}] sits under (Blank) {column}",
                                     obj=f"{key[0]}[{key[1]}]", why="Those rows count in the total but belong to no badge, rep or store a user can pick.",
                                     fix="Map the unmatched rows to a member, or show them as a named 'Not matched' group.")

    # 7. dates: future, placeholder and stale data
    def dates(self):
        words = self.cfg["date_table_words"]
        newest = None
        for r in self.raw["columns"]:
            if r.get("DataType") not in ("DateTime", "Date") or str(r.get("IsHidden")) == "True":
                continue
            table = r["Table"]
            if any(w in table.lower() for w in words) or table.lower().startswith(("localdatetable", "datetabletemplate")):
                continue
            meta = self.tables.get(table.lower(), {})
            if str(meta.get("IsHidden")) == "True":
                continue
            rows = self.q(f"EVALUATE ROW(\"lo\", MIN({c(table, r['Name'])}), \"hi\", MAX({c(table, r['Name'])}))", f"dates {table}[{r['Name']}]")
            if not rows:
                continue
            lo, hi = rows_value(rows[0], "lo"), rows_value(rows[0], "hi")
            self.raw["dates"].append({"table": table, "column": r["Name"], "min": lo, "max": hi})
            plan = re.search(r"plan|target|forecast|journey|schedule|due|expir|end|valid|to\b", f"{table} {r['Name']}".lower())
            if hi and hi[:10] > (TODAY + timedelta(days=7)).isoformat() and not plan:
                self.add("Medium", "Dates in the future", f"{table}[{r['Name']}] runs to {hi[:10]}", obj=f"{table}[{r['Name']}]",
                         why="Future-dated rows usually mean a typo or a placeholder date, and land in the wrong week.",
                         fix="Find and correct the rows; exclude them until corrected.")
            if lo and lo[:10] < "2015-01-01":
                self.add("Low", "Placeholder dates", f"{table}[{r['Name']}] starts at {lo[:10]}", obj=f"{table}[{r['Name']}]",
                         why="Very old dates (e.g. 1900 or 1999) are usually blanks filled in by a system.",
                         fix="Treat them as blank in the model.")
            if hi and not plan and hi[:10] <= (TODAY + timedelta(days=1)).isoformat():
                newest = max(newest or hi[:10], hi[:10])
        self.raw["newest_date"] = newest
        runs = self.raw["refresh"].get("runs") or []
        recent_ok = any(r.get("status") == "Completed" and (r.get("endTime") or "")[:10] >= (TODAY - timedelta(days=3)).isoformat() for r in runs)
        if newest and recent_ok and newest < (TODAY - timedelta(days=self.cfg["stale_data_days"])).isoformat():
            self.add("Medium", "Data not moving", f"Refreshes succeed, but the newest date in the data is {newest}",
                     why="The feed behind it has stopped; the dashboard looks current but isn't.",
                     fix="Check the dataflow, file drop or pull it reads.")

    # 8. who can see it
    def access(self):
        users = (self.svc.get(f"{PBI}/groups/{self.ws}/datasets/{self.ds}/users", ok404=True) or {}).get("value", [])
        internal = tuple(d.strip().lower() for d in os.environ.get("INTERNAL_DOMAINS", "example.com").split(",") if d.strip())
        for u in users:
            ident = str(u.get("identifier", ""))
            external = "#ext#" in ident.lower() or not any(d in ident.lower() for d in internal)
            self.raw["access"].append({"identifier": ident, "right": u.get("datasetUserAccessRight"),
                                       "type": u.get("principalType"), "external": external})
        ext = [a for a in self.raw["access"] if a["external"] and a["type"] == "User" and a["right"] not in (None, "None")]
        if ext and not self.model["tactical"]:
            self.add("Info", "Client users with access", f"{len(ext)} people outside AGENCY can open it",
                     evidence=", ".join(re.sub(r"#EXT#.*", "", a["identifier"]).replace("_", "@", 1) if "#EXT#" in a["identifier"] else a["identifier"] for a in ext)[:600],
                     why="Each should be someone the dashboard is meant for (e.g. Client's field dashboards are for the field team only).",
                     fix="Confirm the list; remove anyone who shouldn't have it (app audience and direct access).")

    def run(self):
        steps = [("refresh", self.refresh), ("metadata", self.metadata), ("reports", self.reports), ("pickers", self.pickers),
                 ("scope", self.scope), ("measures", self.measure_checks), ("dates", self.dates), ("access", self.access)]
        for name, step in steps:
            started = time.time()
            try:
                step()
            except Exception as error:  # noqa: BLE001 - record and carry on with the next check
                self.raw["query_errors"].append({"label": f"step {name}", "error": f"{type(error).__name__}: {error}"[:500]})
            print(f"   {name}: {time.time() - started:.0f}s", flush=True)
        self.raw["findings"] = self.findings
        return self.findings, self.raw


WHY = {
    "Blank in picker": "People see '(Blank)' as a choice; the rows behind it belong to nobody they can pick.",
    "Stray spaces": "Two entries can look identical but filter different rows.",
    "Same value written differently": "The same badge or person appears twice, each with only part of the figures.",
    "Placeholder or inactive value": "Choices like 'Unknown', 'Vacant' or '[INACTIVE]' look unfinished and hold rows that may not belong.",
    "Variants of one value": "One member split in two (e.g. 'Bannerk' and 'Bannerk Plus') splits its figures; decide whether they roll up.",
    "Mixed capitals": "Mixed styles look untidy and can hide duplicates.",
    "Value on a single row": "A one-off value is often a typo or a test record.",
    "Sorts alphabetically": "Months or weeks out of order look wrong at a glance.",
}
FIX = {
    "Blank in picker": "Map unmatched rows to a member or a named 'Not matched' group; or filter blanks out of the slicer if they shouldn't count.",
    "Stray spaces": "Trim the text in Power Query.",
    "Same value written differently": "Standardise the spelling at source or with a mapping in Power Query.",
    "Placeholder or inactive value": "Map to the real member, or exclude from the model if they shouldn't count.",
    "Variants of one value": "Agree the list of members; add a mapping that rolls variants up (keep the detail as a sub-level if needed).",
    "Mixed capitals": "Standardise capitals in Power Query (e.g. Text.Proper with exceptions).",
    "Value on a single row": "Check the source record.",
    "Sorts alphabetically": "Set Sort by column to a number (month number, week number).",
}


def _why(check):
    return WHY.get(check, "")


def _fix(check):
    return FIX.get(check, "")


PICKER_CHECKS = {"Blank in picker", "Stray spaces", "Same value written differently", "Placeholder or inactive value",
                 "Variants of one value", "Mixed capitals", "Value on a single row", "Sorts alphabetically"}


def _finding(model, severity, check, finding, **kw):
    return {"severity": severity, "client": model["client"], "model": model["name"], "model_id": model["id"],
            "workspace": model["workspace"], "report": kw.get("report", ""), "page": kw.get("page", ""), "check": check,
            "object": kw.get("obj", ""), "finding": finding, "evidence": kw.get("evidence", ""), "why": kw.get("why", ""),
            "fix": kw.get("fix", ""), "status": "Open", "source": "automated"}


def picker_findings(raw, cfg):
    """Findings from the values of every column people see (raw['pickers']); used live and by --tidy."""
    model = raw["model"]
    cols = {(c["Table"].lower(), c["Name"].lower()): c for c in raw.get("columns", [])}
    out = []
    for p in raw.get("pickers", []):
        stored = p.get("values")
        if stored is None:
            continue
        values = {(None if k in ("None", "null") else k): n for k, n in stored.items()}
        flags = ac.value_flags(values, p["column"], cfg)
        col = cols.get((p["table"].lower(), p["column"].lower()), {})
        names = [str(v).strip().lower() for v in values if not ac.is_blank(v)]
        if names and not col.get("SortByColumn"):
            timeish = sum(1 for v in names if v.split()[0] in MONTHS or re.match(r"^(w|wk|week|p|period)\s?\d{1,2}\b", v))
            if timeish >= max(3, 0.6 * len(names)):
                flags.append({"check": "Sorts alphabetically", "severity": "Medium",
                              "detail": "Months or weeks with no sort-by column, so they list A-Z (e.g. Apr before Jan, W10 before W2)"})
        blank_unmatched = any(ac.is_blank(v) for v in values) and sum(n or 0 for v, n in values.items() if ac.is_blank(v)) == 0
        first = (p.get("used_in") or "").split("; ")[0]
        report, _, page = first.partition(" › ")
        for flag in flags:
            sev = flag["severity"]
            if p["where"] != "slicer":
                sev = {"High": "Medium", "Medium": "Low", "Low": "Info"}.get(sev, sev)
            detail = flag["detail"]
            if flag["check"] == "Blank in picker" and blank_unmatched:
                detail = f"(Blank) appears because rows in a related table have no match in {p['table']}"
            out.append(_finding(model, sev, flag["check"], detail, evidence=f"Used in: {p.get('used_in', '')}"[:600],
                                obj=f"{p['table']}[{p['column']}]", why=_why(flag["check"]), fix=_fix(flag["check"]),
                                report=report if p["where"] == "slicer" or report else "", page=page))
        p["flags"] = [f["check"] for f in flags]
    return out


CATEGORY_PICKER = re.compile(r"(?i)badge|buying group|^group$|channel|region|fascia|banner|retailer|^rsm$|^rbm$|^rtm$|tier group|country|^team$|^role$")
PERSON_PICKER = re.compile(r"(?i)(^|[\s_])(rep|sm|rsm|rbm|rtm|manager|agent|merchandiser|owner)(\s?name)?($|[\s_])")


def _same_person(a: str, b: str) -> bool:
    """Two spellings of one name: very similar, or the same surname with the same first initial (Bob/Bobby Smith,
    Thomas/Tommy Fenwick). Two different people can share a surname and initial, so it's a finding to check."""
    if a == b:
        return False
    if difflib.SequenceMatcher(None, a, b).ratio() >= 0.86:
        return True
    ta, tb = a.split(), b.split()
    return len(ta) >= 2 and len(tb) >= 2 and ta[-1] == tb[-1] and ta[0][:1] == tb[0][:1] and ta[0] != tb[0]


def name_variants(raws_with_people):
    """[(name A, model A, name B, model B)] for people spelt differently between dashboards."""
    seen, out = set(), []
    flat = [(model, v) for model, names in raws_with_people for v in names]
    for i, (ma, a) in enumerate(flat):
        for mb, b in flat[i + 1:]:
            if ma != mb and (a, b) not in seen and _same_person(a, b) and b not in dict(raws_with_people).get(ma, set()) \
                    and a not in dict(raws_with_people).get(mb, set()):
                seen.add((a, b))
                out.append((a, ma, b, mb))
    return out


def cross_model(models_raw):
    """Same client: category pickers (badge, buying group, channel, region, fascia, RSM, RBM…) that list different
    members, and measures with the same name and different DAX. The Tactical workspace holds several brands, so it's
    not compared with itself."""
    findings = []
    by_client = {}
    for raw in models_raw:
        by_client.setdefault(raw["model"]["client"], []).append(raw)
    for client, raws in by_client.items():
        if len(raws) < 2 or client == "Tactical":
            continue
        pickers = {}
        for raw in raws:
            for p in raw["pickers"]:
                if p.get("values") is None or p["where"] != "slicer" or len(p["values"]) > 80 or not CATEGORY_PICKER.search(p["column"].strip()):
                    continue
                pickers.setdefault(p["column"].strip().lower(), []).append((raw["model"]["name"], p))
        for col, uses in pickers.items():
            models = {name for name, _ in uses}
            if len(models) < 2:
                continue
            sets = {}
            for name, p in uses:
                sets.setdefault(name, set()).update(ac.norm(v) for v in p["values"] if not ac.is_blank(v) and v != "None")
            union = set().union(*sets.values())
            diffs = {name: sorted(union - s) for name, s in sets.items() if union - s}
            if diffs:
                show = "; ".join(f"{name} lacks {', '.join(v[:6])}{'…' if len(v) > 6 else ''}" for name, v in sorted(diffs.items()))
                findings.append({"severity": "Medium", "client": client, "model": " / ".join(sorted(models)), "model_id": "",
                                 "workspace": "", "report": "", "page": "", "check": "Pickers disagree between dashboards",
                                 "object": col, "finding": f"The '{uses[0][1]['column']}' picker lists different members in {len(models)} dashboards",
                                 "evidence": show[:900], "why": "The same badge list should be the same everywhere; otherwise the same badge shows different figures.",
                                 "fix": "Agree one member list (and roll-ups) per client and use it in every model.", "status": "Open", "source": "automated"})
        people = {}
        for raw in raws:
            for p in raw["pickers"]:
                if p.get("values") and PERSON_PICKER.search(p["column"].strip()) and not re.search(r"(?i)region| and |·", p["column"]):
                    people.setdefault(raw["model"]["name"], set()).update(
                        ac.norm(v) for v in p["values"] if v not in ("None", "null") and ac.norm(v))
        if len(people) >= 2:
            pairs = name_variants(sorted(people.items()))
            if pairs:
                findings.append({"severity": "Medium", "client": client, "model": " / ".join(sorted({m for _, m, _, _ in pairs} | {m for _, _, _, m in pairs})),
                                 "model_id": "", "workspace": "", "report": "", "page": "", "check": "Same person spelt differently between dashboards",
                                 "object": "rep and manager pickers",
                                 "finding": f"{len(pairs)} {'person appears' if len(pairs) == 1 else 'people appear'} under different spellings in different dashboards",
                                 "evidence": "; ".join(f"'{a}' ({ma}) v '{b}' ({mb})" for a, ma, b, mb in pairs[:15])[:900],
                                 "why": "A rep looked up by name shows different figures, or none, depending on the dashboard.",
                                 "fix": "Use one name per person from one source (the territory file or field system) in every model.",
                                 "status": "Open", "source": "automated"})
        defs = {}
        for raw in raws:
            for meas in raw["measure_totals"]:
                expr = re.sub(r"\s+", " ", meas.get("expression") or "").strip().lower()
                if expr and isinstance(meas.get("total"), (int, float)):
                    defs.setdefault(meas["measure"].strip().lower(), {})[raw["model"]["name"]] = (meas["measure"], expr, meas.get("total"))
        for name, per_model in defs.items():
            if len(per_model) >= 2 and len({e for _, e, _ in per_model.values()}) > 1:
                findings.append({"severity": "Medium", "client": client, "model": " / ".join(sorted(per_model)), "model_id": "",
                                 "workspace": "", "report": "", "page": "", "check": "Same measure, different definitions",
                                 "object": next(iter(per_model.values()))[0],
                                 "finding": f"[{next(iter(per_model.values()))[0]}] is calculated differently in {len(per_model)} dashboards",
                                 "evidence": "; ".join(f"{mn}: total {v!r}" for mn, (_, _, v) in sorted(per_model.items()))[:600],
                                 "why": "Two dashboards can show different figures under the same name.",
                                 "fix": "Align the definitions, or rename one so the difference is visible.", "status": "Open", "source": "automated"})
    return findings


REASON_COLUMN = re.compile(r"(?i)reason|outcome|comment|answer|feedback|note|text|description|remark|summary|detail")
SIMPLE_SUM = re.compile(r"(?is)\s*(SUM|COUNTROWS)\s*\(\s*'?([^'\[\]()]+?)'?\s*(\[[^\]]+\])?\s*\)\s*")


def _relations(raw):
    """(many table, one table) pairs, and every table that takes part in a relationship."""
    pairs, related = set(), set()
    for r in raw.get("relationships", []):
        a, b = str(r.get("FromTable", "")).lower(), str(r.get("ToTable", "")).lower()
        related |= {a, b}
        if r.get("FromCardinality") == "Many" and r.get("ToCardinality") != "Many":
            pairs.add((a, b))
        elif r.get("ToCardinality") == "Many" and r.get("FromCardinality") != "Many":
            pairs.add((b, a))
    return pairs, related


def tidy(findings, raws, cfg):
    """Takes noise out of the raw findings without re-querying:
    - picker findings are rebuilt from the stored values with the current rules;
    - targets, constants and disconnected selector tables aren't expected to follow a slicer;
    - percentages: dynamic formats are skipped, and a % of target may pass 100% (but not go below 0);
    - 'rows don't add up' stands only for a plain SUM or COUNTROWS whose table joins the picker's table directly;
    - a mention in a reason or free-text column isn't tactical or test data;
    - a field switcher opening on its field isn't a stuck week; typed thresholds are rules;
    - one finding per measure for slicers, and one per report for date pickers."""
    by_model = {raw["model"]["name"]: raw for raw in raws}
    findings = [f for f in findings if not (f["check"] in PICKER_CHECKS and f.get("source") == "automated")]
    for raw in raws:
        findings += picker_findings(raw, cfg)
    formulas, formats, slicer_table, member_counts, scope_values = {}, {}, {}, {}, {}
    for raw in raws:
        name = raw["model"]["name"]
        for r in raw.get("measures", []):
            formulas[(name, r["Name"].lower())] = (r.get("Expression") or "").strip()
            formats[(name, r["Name"].lower())] = r.get("FormatString") or ""
        for p in raw.get("pickers", []):
            if p["where"] == "slicer":
                slicer_table.setdefault((name, p["column"].lower()), p["table"])
                member_counts[(name, p["column"].lower())] = len(p.get("values") or {})
        for h in raw.get("scope_hits", []):
            scope_values[(name, f"{h['table']}[{h['column']}]".lower())] = h.get("values", [])
    rule_words = re.compile(r"(?i)target|goal|threshold|at least|or more|or less|more than|less than|up to|over|under|above|below|>|<|≥|≤|max|min")
    kept, grouped, date_pickers = [], {}, {}
    for f in findings:
        model = f["model"]
        raw = by_model.get(model)
        pairs, related = _relations(raw) if raw else (set(), set())
        measure_name = f["object"].split("[", 1)[-1].rstrip("]") if "[" in f.get("object", "") else ""
        if f["check"] == "Slicer doesn't move a headline":
            expr = formulas.get((model, measure_name.lower()), "")
            if re.search(r"(?i)target|goal|threshold|benchmark|ambition", measure_name) or re.fullmatch(r"[\d.\s%/*+-]+", expr or "x"):
                continue
            column = re.search(r"Picking an? (.+?) doesn't", f["finding"])
            col = column.group(1) if column else "?"
            table = slicer_table.get((model, col.lower()))
            if table and table.lower() not in related:
                f["severity"] = "Low"
                f["why"] = ("The slicer's table isn't joined to the data, so it works through the measures (a selector or switch). "
                            "Fine if the card is meant to ignore it; if the slicer looks like a filter, people will expect the card to move.")
            key = (model, f["object"])
            if key in grouped:
                grouped[key]["cols"].append(col)
                continue
            grouped[key] = {"f": f, "cols": [col]}
            kept.append(f)
            continue
        if f["check"] == "Percentage out of range":
            kind = ac.percent_kind(measure_name, formats.get((model, measure_name.lower())), cfg)
            if kind is None:
                continue
            if kind == "attainment" and not re.search(r"(?<![\w.])[-−]\d", f["finding"] + " " + f.get("evidence", "")):
                continue
        if f["check"] == "Rows don't add up to the total":
            m = re.search(r"by (.+?) adds to ([\d,.\-]+), total ([\d,.\-]+)", f["finding"])
            simple = SIMPLE_SUM.fullmatch(formulas.get((model, measure_name.lower()), ""))
            if not m or not simple:
                continue
            col, parts, total = m.group(1), float(m.group(2).replace(",", "")), float(m.group(3).replace(",", ""))
            table = slicer_table.get((model, col.lower()))
            counted = simple.group(2).strip().lower()
            n = member_counts.get((model, col.lower()), 0)
            if total and n >= 2 and abs(parts - n * total) < 0.5:
                f["severity"] = "Medium"
                f["finding"] = f"The {col} picker doesn't filter [{measure_name}]: every {col} shows the overall {total:,.0f}"
                f["why"] = "Whatever is picked, the figure stays the same, so it reads as the badge's or rep's figure when it isn't."
                f["fix"] = "Check the relationship between the two tables, or turn the interaction off and say so."
            elif not table or (counted, table.lower()) not in pairs:
                continue
        if f["check"] == "Tactical or test data":
            column = f["object"].split("[", 1)[-1].rstrip("]")
            values = scope_values.get((model, f["object"].lower()), [])
            if REASON_COLUMN.search(column) or (values and all(len(str(v)) > 50 for v in values)) \
                    or (values and all(re.search(r"(?i)covered by relief|^\W*training\W*$", str(v)) for v in values)):
                f["severity"] = "Info"
                f["why"] = "The word appears in a reason or free-text column; these aren't tactical or test records."
                f["fix"] = ""
        if f["check"] == "Date picker":
            key = (model, f.get("report", ""))
            if key in date_pickers:
                date_pickers[key]["pages"].append(f.get("page", ""))
                date_pickers[key]["objects"].append(f.get("object", ""))
                continue
            date_pickers[key] = {"f": f, "pages": [f.get("page", "")], "objects": [f.get("object", "")]}
        if f["check"] == "Slicer saved with a selection" and "Parameter Fields" in f["finding"]:
            f["severity"] = "Info"
            f["why"] = "A field switcher opens on its chosen field; that's normal."
            f["fix"] = ""
        if f["check"] == "Figures typed into text" and f["severity"] == "Medium":
            texts = [t_ for t_ in f.get("evidence", "").split(" | ") if t_.strip()]
            if texts and all(rule_words.search(t_) for t_ in texts):
                f["severity"] = "Low"
                f["why"] = "Typed thresholds or targets: fine if they're the agreed rule; they won't follow a rule change."
                f["fix"] = "Check they match the agreed rule."
        kept.append(f)
    for item in grouped.values():
        f, cols = item["f"], item["cols"]
        measure = f["object"].split("[", 1)[-1].rstrip("]")
        f["finding"] = f"[{measure}] shows the same figure whichever {', '.join(dict.fromkeys(cols))} is picked"
    for item in date_pickers.values():
        f = item["f"]
        pages = sorted(set(p for p in item["pages"] if p))
        objects = sorted(set(o for o in item["objects"] if o))
        f["finding"] = f"Date pickers on {len(pages)} page{'s' if len(pages) != 1 else ''}: {', '.join(pages)[:200]} ({', '.join(objects)[:150]})"
        f["page"] = ""
    return kept


def apply_accepted(findings, cfg):
    for f in findings:
        for a in cfg.get("accepted", []):
            if a.get("check", "").lower() == f["check"].lower() and a.get("model", "").lower() in f["model"].lower() \
                    and a.get("object", "").lower() in (f["object"] or "").lower():
                f["status"] = f"Agreed: {a.get('reason', '')} ({a.get('decided_by', '')}, {a.get('date', '')})"
    return findings


def safe(name):
    return re.sub(r"[^\w\- ]+", "_", name).strip()[:80]


def finalize(out, raws, findings, cfg, calls=0, models=0):
    findings = tidy(findings + cross_model(raws), raws, cfg)
    apply_accepted(findings, cfg)
    order = {s: i for i, s in enumerate(ac.SEVERITIES)}
    findings.sort(key=lambda f: (order.get(f["severity"], 9), f["client"], f["model"], f["check"]))
    for i, f in enumerate(findings, 1):
        f["id"] = f"A{i:03d}"
    (out / "findings.json").write_text(json.dumps(findings, indent=1, default=str), encoding="utf-8")
    (out / "run.json").write_text(json.dumps({"run_at": datetime.now(timezone.utc).isoformat(), "models": models or len(raws),
                                              "calls": calls}, indent=1), encoding="utf-8")
    counts = {}
    for f in findings:
        counts[f["severity"]] = counts.get(f["severity"], 0) + 1
    print("DONE", out, counts)


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[1])
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--only", help="audit only models whose name contains this text; separate several with ';'")
    ap.add_argument("--out", default=str(HERE / "runs" / TODAY.isoformat()))
    ap.add_argument("--resume", action="store_true", help="reuse models already audited cleanly in this run folder")
    ap.add_argument("--tidy", action="store_true", help="rebuild findings.json from the raw files in --out, without querying")
    ap.add_argument("--same-as", help="audit only the models audited in this earlier run folder (to re-check fixes)")
    args = ap.parse_args()
    cfg = json.loads((HERE / "audit_config.json").read_text(encoding="utf-8"))
    out = Path(args.out)
    if args.tidy:
        raws = [json.loads(p.read_text(encoding="utf-8")) for p in sorted((out / "raw").glob("*.json"))]
        previous = json.loads((out / "run.json").read_text(encoding="utf-8-sig")) if (out / "run.json").exists() else {}
        finalize(out, raws, [f for raw in raws for f in raw.get("findings", [])], cfg, previous.get("calls", 0))
        return
    svc = Service()
    models = inventory(svc, cfg, args.only)
    if args.same_as:
        earlier = {json.loads(p.read_text(encoding="utf-8"))["model"]["id"] for p in (Path(args.same_as) / "raw").glob("*.json")}
        models = [mdl for mdl in models if mdl["id"] in earlier]
    if args.list:
        for mdl in models:
            print(f"{mdl['client']:12} | {mdl['workspace']:18} | {mdl['name'][:50]:50} | {len(mdl['reports'])} reports | SOP {'yes' if mdl['sop'] else 'no'}")
        return
    (out / "raw").mkdir(parents=True, exist_ok=True)
    all_findings, raws = [], []
    for n, mdl in enumerate(models, 1):
        done = out / "raw" / f"{safe(mdl['name'])}.json"
        if args.resume and done.exists():
            raw = json.loads(done.read_text(encoding="utf-8"))
            clean = "findings" in raw and not any("expired" in e.get("error", "").lower() for e in raw["query_errors"])
            if clean:
                print(f"[{n}/{len(models)}] {mdl['name']}: reused", flush=True)
                all_findings += raw["findings"]
                raws.append(raw)
                continue
        print(f"[{n}/{len(models)}] {mdl['client']} | {mdl['name']} ({len(mdl['reports'])} reports)", flush=True)
        findings, raw = Audit(svc, cfg, mdl).run()
        done.write_text(json.dumps(raw, indent=1, default=str), encoding="utf-8")
        all_findings += findings
        raws.append(raw)
        print(f"   {len(findings)} findings; {len(raw['query_errors'])} query errors; {svc.calls} calls so far", flush=True)
    finalize(out, raws, all_findings, cfg, svc.calls, len(models))


if __name__ == "__main__":
    sys.exit(main())
