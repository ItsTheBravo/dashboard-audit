import json

import audit_checks as ac

CFG = json.load(open(__file__.replace("test_audit_checks.py", "audit_config.json"), encoding="utf-8"))


def checks(flags):
    return {f["check"] for f in flags}


def test_variants_of_one_badge_are_flagged():
    flags = ac.value_flags({"Bannerk": 120, "Bannerk Plus": 3, "Bannerj": 300, "Bannerm": 90}, "Badge", CFG)
    variant = [f for f in flags if f["check"] == "Variants of one value"]
    assert variant and "'Bannerk' and 'Bannerk Plus'" in variant[0]["detail"]


def test_same_value_written_two_ways_is_high():
    flags = ac.value_flags({"Bannerc": 10, "BANNERC": 4, "Bannerd": 5}, "Badge", CFG)
    hit = [f for f in flags if f["check"] == "Same value written differently"]
    assert hit and hit[0]["severity"] == "High"


def test_ampersand_and_apostrophe_count_as_the_same():
    flags = ac.value_flags({"O'Briens & Co": 1, "OBriens and Co": 1}, "Store", CFG)
    assert "Same value written differently" in checks(flags)


def test_blank_and_placeholders():
    flags = ac.value_flags({None: 5, "Unknown": 3, "Bannerj": 10, "Bootcamp": 2, "BANNERM [INACTIVE]": 1}, "Region", CFG)
    assert {"Blank in picker", "Placeholder or inactive value"} <= checks(flags)
    detail = [f for f in flags if f["check"] == "Placeholder or inactive value"][0]["detail"]
    assert "Unknown" in detail and "Bootcamp" in detail and "INACTIVE" in detail


def test_clean_picker_has_no_flags():
    assert ac.value_flags({"Bannern": 96, "Banneri": 99, "Bannerc": 199}, "Badge", CFG) == []


def test_long_name_lists_skip_the_variant_check():
    values = {f"Bannerj Store {i}": 5 for i in range(80)}
    values["Bannerj Store 1 Extra"] = 5
    assert "Variants of one value" not in checks(ac.value_flags(values, "Store", CFG))


def test_typed_figures():
    assert ac.typed_figures("Coverage up to 81.3% (1,079 of 1,327 stores); €1.2m ordered") == ["81.3%", "1,079", "1,327", "€1.2m"]
    assert ac.typed_figures("Week 45, P11 2026, Q4") == []


def test_percent_measures_skip_growth():
    assert ac.is_percent_measure("Distribution %", "0.0%", CFG)
    assert not ac.is_percent_measure("Distribution % vs LY", "0.0%", CFG)
    assert not ac.is_percent_measure("YoY Growth", "0.0%", CFG)
    assert not ac.is_percent_measure("Cases", "#,0", CFG)


def test_percent_kinds():
    assert ac.percent_kind("% Activation Target", "0.0%", CFG) == "attainment"
    assert ac.percent_kind("Own Brand %", "0.0%", CFG) == "share"
    dynamic = 'IF ( SELECTEDVALUE ( \'Selector League\'[Metric Order], 0 ) IN { 4, 5 }, "0.0%", "#,0" )'
    assert ac.percent_kind("League Value", dynamic, CFG) is None


def test_plus_and_percent_make_values_different():
    assert ac.value_flags({"A": 10, "A+": 5, "B": 3}, "Plan", CFG) == []
    assert "Same value written differently" not in checks(ac.value_flags({"Sales RSP": 1, "Sales RSP %": 1}, "Metric", CFG))


def test_invisible_padding_and_free_text_are_not_duplicates():
    padded = {"Result\u200b": 1, "Result\u200b\u200b": 1, "Earned\u200b": 1}
    assert "Same value written differently" not in checks(ac.value_flags(padded, "Header", CFG))
    comments = {"Fsu call. no fsu in store today, manager to order next week": 1,
                "Fsu call.no fsu in store today, manager to order next week": 1,
                "Display built and photographed, all stock on shelf at the time": 1}
    assert ac.value_flags(comments, "Rep Feedback", CFG) == []


def test_field_refs_resolve_aliases_and_hierarchies():
    fragment = {"From": [{"Name": "s", "Entity": "Stores", "Type": 0}],
                "Select": [{"Column": {"Expression": {"SourceRef": {"Source": "s"}}, "Property": "Badge"}},
                           {"Measure": {"Expression": {"SourceRef": {"Entity": "Measures"}}, "Property": "Coverage %"}},
                           {"HierarchyLevel": {"Expression": {"Hierarchy": {"Expression": {"PropertyVariationSource": {
                               "Expression": {"SourceRef": {"Entity": "Visits"}}, "Name": "Variation", "Property": "Visit Date"}},
                               "Hierarchy": "Date Hierarchy"}}, "Level": "Year"}}]}
    assert ac.field_refs(fragment) == {("Stores", "Badge", "column"), ("Measures", "Coverage %", "measure"),
                                       ("Visits", "Visit Date", "column")}


def test_filter_conditions_read_not_in():
    filt = {"Version": 2, "From": [{"Name": "t", "Entity": "Users", "Type": 0}],
            "Where": [{"Condition": {"Not": {"Expression": {"In": {
                "Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "t"}}, "Property": "Team"}}],
                "Values": [[{"Literal": {"Value": "'Tactical'"}}]]}}}}}]}
    assert ac.filter_conditions(filt) == [{"table": "Users", "field": "Team", "not": True, "values": ["Tactical"]}]


def test_parse_pbir_report():
    page = {"name": "p1", "displayName": "Overview"}
    slicer = {"name": "v1", "visual": {"visualType": "slicer",
              "query": {"queryState": {"Values": {"projections": [{"field": {"Column": {
                  "Expression": {"SourceRef": {"Entity": "Stores"}}, "Property": "Badge"}}}]}}},
              "objects": {"data": [{"properties": {"mode": {"expr": {"Literal": {"Value": "'Dropdown'"}}}}}],
                          "general": [{"properties": {"filter": {"filter": {"Version": 2,
                              "From": [{"Name": "s", "Entity": "Stores", "Type": 0}],
                              "Where": [{"Condition": {"In": {"Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "s"}},
                                  "Property": "Badge"}}], "Values": [[{"Literal": {"Value": "'Bannerj'"}}]]}}}]}}}}]}}}
    text = {"name": "v2", "visual": {"visualType": "textbox", "objects": {"general": [{"properties": {"paragraphs": [
        {"textRuns": [{"value": "Coverage reached 85.1% this week"}]}]}}]}}}
    parts = {"definition/report.json": b"{}", "definition/pages/p1/page.json": json.dumps(page).encode(),
             "definition/pages/p1/visuals/v1/visual.json": json.dumps(slicer).encode(),
             "definition/pages/p1/visuals/v2/visual.json": json.dumps(text).encode()}
    out = ac.parse_report(parts)
    assert out["pages"][0]["name"] == "Overview"
    s = [v for v in out["visuals"] if v["type"] == "slicer"][0]
    assert ("Stores", "Badge", "column") in s["fields"] and s["mode"] == "Dropdown"
    assert s["saved_selection"][0]["values"] == ["Bannerj"]
    t = [v for v in out["visuals"] if v["type"] == "textbox"][0]
    assert ac.typed_figures(" ".join(t["text"])) == ["85.1%"]


def test_parse_legacy_report():
    single = {"name": "x1", "singleVisual": {"visualType": "slicer", "prototypeQuery": {
        "From": [{"Name": "r", "Entity": "Reps", "Type": 0}],
        "Select": [{"Column": {"Expression": {"SourceRef": {"Source": "r"}}, "Property": "RSM"}}]}}}
    report = {"sections": [{"name": "s1", "displayName": "Reps", "config": json.dumps({"visibility": 1}),
                            "visualContainers": [{"config": json.dumps(single), "filters": "[]"}]}]}
    out = ac.parse_report({"report.json": json.dumps(report).encode()})
    assert out["pages"][0]["hidden"] is True
    assert out["visuals"][0]["fields"] == [("Reps", "RSM", "column")]


def test_same_person_spelt_differently():
    import dashboard_audit as da
    assert da._same_person("bob smith", "bobby smith")
    assert da._same_person("thomas fenwick", "tommy fenwick")
    assert da._same_person("dave arnopp", "david arnopp")
    assert not da._same_person("john smith", "mary smith")
    assert not da._same_person("sean smith", "shane ashby")
