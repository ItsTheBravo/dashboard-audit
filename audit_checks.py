"""The dashboard audit's checks that need no network: picker values, figures typed into text, percent measures, and
reading a report's definition (PBIR or the older report.json) into pages, visuals, fields, slicers and filters.
dashboard_audit.py feeds these from the Power BI service; test_audit_checks.py tests them."""
from __future__ import annotations

import json
import re
from collections import defaultdict

SEVERITIES = ("Critical", "High", "Medium", "Low", "Info")


INVISIBLE = re.compile("[\u200b-\u200d\ufeff\u2060]")


def norm(value) -> str:
    """A value as a person reads it: case, spacing, '&'/'and', apostrophes and punctuation don't make it different.
    '+' and '%' do (A vs A+, Sales RSP vs Sales RSP %)."""
    text = INVISIBLE.sub("", str(value)).lower().replace("&", " and ").replace("’", "").replace("'", "")
    text = text.replace("+", " plus ").replace("%", " pct ")
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def is_free_text(values) -> bool:
    """Comments, answers and feedback: long values, where spelling differences don't matter."""
    lengths = sorted(len(str(v)) for v in values if not is_blank(v))
    return bool(lengths) and lengths[len(lengths) // 2] > 40


def is_blank(value) -> bool:
    return value is None or str(value).strip() == ""


def value_flags(values: dict, column: str, cfg: dict, category_max: int | None = None) -> list[dict]:
    """Problems a person would see in a picker built on this column. values = {value: rows}."""
    flags = []
    category_max = category_max or cfg.get("category_max_values", 60)
    real = {v: n for v, n in values.items() if not is_blank(v)}
    blank_rows = sum(n or 0 for v, n in values.items() if is_blank(v))
    if any(is_blank(v) for v in values):
        flags.append({"check": "Blank in picker", "severity": "Medium",
                      "detail": f"(Blank) is one of the choices ({blank_rows:,} rows in the column's own table)"})
    spaced = sorted(str(v) for v in real if str(v) != str(v).strip() or "  " in str(v))
    if spaced:
        flags.append({"check": "Stray spaces", "severity": "Low",
                      "detail": "Leading, trailing or double spaces: " + ", ".join(repr(v) for v in spaced[:10])})
    free_text = is_free_text(real)
    groups = defaultdict(list)
    for v in real:
        groups[norm(v)].append(str(v))
    for key, written in sorted(groups.items()):
        visible = {INVISIBLE.sub("", w) for w in written}
        if len(set(written)) > 1 and len(visible) > 1 and not free_text:
            flags.append({"check": "Same value written differently", "severity": "High",
                          "detail": "Shown as separate choices: " + " / ".join(repr(w) for w in sorted(set(written)))})
    placeholders = set(cfg.get("placeholder_values", []))
    contains = [c.lower() for c in cfg.get("placeholder_contains", [])]
    found = sorted(str(v) for v in real if norm(v) in placeholders or any(c in str(v).lower() for c in contains))
    if found:
        flags.append({"check": "Placeholder or inactive value", "severity": "Medium",
                      "detail": "Choices that aren't real members: " + ", ".join(repr(v) for v in found[:15])
                                + (f" (+{len(found) - 15} more)" if len(found) > 15 else "")})
    if len(real) <= category_max and not free_text:
        keys = sorted({norm(v) for v in real if len(norm(v)) >= 3})
        pairs = []
        for a in keys:
            for b in keys:
                if a != b and b.startswith(a + " "):
                    pairs.append((a, b))
        if pairs:
            show = {norm(v): str(v) for v in real}
            flags.append({"check": "Variants of one value", "severity": "Medium",
                          "detail": "Look like one member split in two: "
                                    + "; ".join(f"{show[a]!r} and {show[b]!r}" for a, b in pairs[:12])})
        upper = [v for v in real if re.search(r"[A-Za-z]{3}", str(v)) and str(v) == str(v).upper()]
        mixed = [v for v in real if re.search(r"[a-z]", str(v))]
        if len(upper) >= 2 and len(mixed) >= 2:
            flags.append({"check": "Mixed capitals", "severity": "Low",
                          "detail": f"{len(upper)} in capitals ({', '.join(repr(str(v)) for v in upper[:4])}) and "
                                    f"{len(mixed)} not ({', '.join(repr(str(v)) for v in mixed[:4])})"})
        total = sum(n or 0 for n in real.values())
        rare = sorted(str(v) for v, n in real.items() if (n or 0) == 1)
        if total >= 1000 and rare and len(rare) <= 5:
            flags.append({"check": "Value on a single row", "severity": "Info",
                          "detail": "Possible typo or test entry: " + ", ".join(repr(v) for v in rare)})
    return flags


FIGURE = re.compile(r"(?<![\w.])(?:[€£$]\s?\d[\d,]*(?:\.\d+)?\s?[kKmMbB]?\b|[+\-−]?\d[\d,]*(?:\.\d+)?\s?%|"
                    r"\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+\.\d+)")


def typed_figures(text: str) -> list[str]:
    """Figures typed into a text box or title (percentages, money, thousands, decimals); these don't update."""
    return [m.group(0).strip() for m in FIGURE.finditer(text or "")]


def percent_kind(name: str, format_string: str | None, cfg: dict) -> str | None:
    """'share' (must sit within 0-100%), 'attainment' (% of a target: can pass 100%, never below 0) or None.
    A format string that is itself a DAX expression is dynamic, so the measure isn't always a percentage."""
    fmt = format_string or ""
    lower = f" {name.lower()} "
    if re.search(r"[A-Za-z_]+\s*\(", fmt):
        return None
    if not ("%" in fmt or "%" in name):
        return None
    if any(w in lower for w in cfg.get("growth_words", [])):
        return None
    if re.search(r"target|achiev|attain|of plan|vs plan|index|compliance to", lower):
        return "attainment"
    return "share"


def is_percent_measure(name: str, format_string: str | None, cfg: dict) -> bool:
    return percent_kind(name, format_string, cfg) is not None


# ---------- report definitions ----------

def _literal(node):
    if isinstance(node, dict) and "Literal" in node:
        value = node["Literal"].get("Value")
        if isinstance(value, str):
            value = value.strip()
            if len(value) >= 2 and value[0] == "'" and value[-1] == "'":
                return value[1:-1].replace("''", "'")
            if value.endswith("L") and value[:-1].lstrip("-").isdigit():
                return value[:-1]
            if value.endswith("D") and re.fullmatch(r"-?\d+(\.\d+)?D", value):
                return value[:-1]
            if value.startswith("datetime'"):
                return value[9:-1]
        return value
    return None


def _ref(node, aliases):
    expr = node.get("Expression") if isinstance(node, dict) else None
    if not isinstance(expr, dict):
        return None
    source = expr.get("SourceRef")
    if isinstance(source, dict):
        entity = source.get("Entity") or aliases.get(source.get("Source"))
        prop = node.get("Property")
        if entity and prop:
            return entity, prop
    variation = expr.get("PropertyVariationSource")
    if isinstance(variation, dict):
        return _ref(variation, aliases)
    return None


def field_refs(node, aliases=None, out=None) -> set:
    """Every (table, field, kind) a JSON fragment refers to; kind is column, measure or hierarchy."""
    aliases = dict(aliases or {})
    out = set() if out is None else out
    if isinstance(node, dict):
        if isinstance(node.get("From"), list):
            for f in node["From"]:
                if isinstance(f, dict) and f.get("Name") and f.get("Entity"):
                    aliases[f["Name"]] = f["Entity"]
        for key, kind in (("Column", "column"), ("Measure", "measure")):
            if isinstance(node.get(key), dict):
                ref = _ref(node[key], aliases)
                if ref:
                    out.add((ref[0], ref[1], kind))
        if isinstance(node.get("HierarchyLevel"), dict):
            hier = node["HierarchyLevel"].get("Expression", {}).get("Hierarchy", {})
            variation = hier.get("Expression", {}).get("PropertyVariationSource") if isinstance(hier, dict) else None
            if isinstance(variation, dict):
                ref = _ref(variation, aliases)
                if ref:
                    out.add((ref[0], ref[1], "column"))
        for value in node.values():
            field_refs(value, aliases, out)
    elif isinstance(node, list):
        for item in node:
            field_refs(item, aliases, out)
    elif isinstance(node, str) and node[:1] in "{[" and len(node) > 2:
        try:
            field_refs(json.loads(node), aliases, out)
        except ValueError:
            pass
    return out


def literal_strings(node, keys=("text",), out=None) -> list[str]:
    """Literal text under the given property names, e.g. a visual's title text."""
    out = [] if out is None else out
    if isinstance(node, dict):
        for key, value in node.items():
            if key in keys and isinstance(value, dict):
                lit = _literal(value.get("expr", value))
                if isinstance(lit, str) and lit:
                    out.append(lit)
            literal_strings(value, keys, out)
    elif isinstance(node, list):
        for item in node:
            literal_strings(item, keys, out)
    return out


def text_runs(node, out=None) -> list[str]:
    out = [] if out is None else out
    if isinstance(node, dict):
        if isinstance(node.get("textRuns"), list):
            out.append("".join(str(run.get("value", "")) for run in node["textRuns"] if isinstance(run, dict)))
        for value in node.values():
            text_runs(value, out)
    elif isinstance(node, list):
        for item in node:
            text_runs(item, out)
    return out


def filter_conditions(filter_json, aliases=None) -> list[dict]:
    """The values a filter keeps or drops: [{'table','field','not','values'}]."""
    found = []

    def walk(node, negated, aliases):
        if isinstance(node, dict):
            if isinstance(node.get("From"), list):
                aliases = dict(aliases)
                for f in node["From"]:
                    if isinstance(f, dict) and f.get("Name") and f.get("Entity"):
                        aliases[f["Name"]] = f["Entity"]
            if isinstance(node.get("Not"), dict):
                walk(node["Not"], not negated, aliases)
                return
            if isinstance(node.get("In"), dict):
                refs = field_refs(node["In"].get("Expressions", []), aliases)
                values = [_literal(v) for row in node["In"].get("Values", []) for v in (row if isinstance(row, list) else [row])]
                for table, field, _ in refs:
                    found.append({"table": table, "field": field, "not": negated, "values": [v for v in values if v is not None]})
                return
            if isinstance(node.get("Comparison"), dict):
                comp = node["Comparison"]
                refs = field_refs(comp.get("Left", {}), aliases)
                value = _literal(comp.get("Right", {}))
                kinds = {0: "=", 1: ">", 2: ">=", 3: "<", 4: "<="}
                for table, field, _ in refs:
                    found.append({"table": table, "field": field, "not": negated,
                                  "values": [f"{kinds.get(comp.get('ComparisonKind'), '?')} {value}"]})
                return
            for value in node.values():
                walk(value, negated, aliases)
        elif isinstance(node, list):
            for item in node:
                walk(item, negated, aliases)

    walk(filter_json, False, dict(aliases or {}))
    return found


def _loads(text):
    try:
        return json.loads(text) if isinstance(text, (str, bytes)) else text
    except ValueError:
        return {}


def _visual_record(page, vid, visual_type, query_part, whole, objects, filters_part, aliases=None):
    return {
        "page": page, "visual": vid, "type": visual_type or "",
        "fields": sorted(field_refs(query_part, aliases)),
        "all_fields": sorted(field_refs(whole, aliases)),
        "titles": literal_strings(objects, ("text", "titleText")),
        "text": text_runs(objects),
        "saved_selection": filter_conditions(_find_key(objects, "filter")) if _find_key(objects, "filter") else [],
        "mode": _slicer_mode(objects),
        "filters": filter_conditions(filters_part, aliases),
    }


def _find_key(node, key):
    if isinstance(node, dict):
        for k, v in node.items():
            if k == key and isinstance(v, dict):
                return v
            hit = _find_key(v, key)
            if hit is not None:
                return hit
    elif isinstance(node, list):
        for item in node:
            hit = _find_key(item, key)
            if hit is not None:
                return hit
    return None


def _slicer_mode(objects):
    data = (objects or {}).get("data") if isinstance(objects, dict) else None
    if isinstance(data, list) and data:
        mode = data[0].get("properties", {}).get("mode", {})
        value = _literal(mode.get("expr", mode)) if isinstance(mode, dict) else None
        return value or ""
    return ""


def parse_report(parts: dict) -> dict:
    """parts = {path: bytes} from getDefinition. Returns pages, visuals and report-level filters."""
    files = {path.replace("\\", "/"): data for path, data in parts.items()}
    pages, visuals, report_filters = [], [], []
    if "definition/report.json" in files:  # PBIR
        report = _loads(files["definition/report.json"])
        report_filters = filter_conditions(report.get("filterConfig", {}))
        for path, data in sorted(files.items()):
            m = re.match(r"definition/pages/([^/]+)/page\.json$", path)
            if m:
                page = _loads(data)
                pages.append({"id": m.group(1), "name": page.get("displayName", m.group(1)),
                              "hidden": page.get("visibility") == "HiddenInViewMode",
                              "filters": filter_conditions(page.get("filterConfig", {}))})
        names = {p["id"]: p["name"] for p in pages}
        for path, data in sorted(files.items()):
            m = re.match(r"definition/pages/([^/]+)/visuals/([^/]+)/visual\.json$", path)
            if m:
                v = _loads(data)
                body = v.get("visual", {}) if isinstance(v.get("visual"), dict) else {}
                objects = {**body.get("objects", {}), **body.get("visualContainerObjects", {})} if body else {}
                visual_type = body.get("visualType") or ("group" if "visualGroup" in v else "")
                visuals.append(_visual_record(names.get(m.group(1), m.group(1)), m.group(2), visual_type,
                                              body.get("query", {}), v, objects, v.get("filterConfig", {})))
    elif "report.json" in files:  # the older single-file layout
        report = _loads(files["report.json"])
        report_filters = filter_conditions(_loads(report.get("filters", "[]")))
        for section in report.get("sections", []):
            config = _loads(section.get("config", "{}")) or {}
            name = section.get("displayName", section.get("name", ""))
            pages.append({"id": section.get("name", name), "name": name, "hidden": config.get("visibility") == 1,
                          "filters": filter_conditions(_loads(section.get("filters", "[]")))})
            for container in section.get("visualContainers", []):
                vconfig = _loads(container.get("config", "{}")) or {}
                single = vconfig.get("singleVisual", {}) or {}
                aliases = {f["Name"]: f["Entity"] for f in single.get("prototypeQuery", {}).get("From", [])
                           if isinstance(f, dict) and f.get("Name") and f.get("Entity")}
                objects = {**single.get("objects", {}), **single.get("vcObjects", {})}
                visuals.append(_visual_record(name, vconfig.get("name", ""), single.get("visualType", ""),
                                              single.get("prototypeQuery", {}), vconfig, objects,
                                              _loads(container.get("filters", "[]")), aliases))
    return {"pages": pages, "visuals": visuals, "report_filters": report_filters}
