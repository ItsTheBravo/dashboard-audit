# Power BI dashboard audit

A read-only audit tool for Power BI workspaces. It runs the same checks on every semantic model and report in scope, writes the evidence and a list of findings, and builds a findings workbook, so a BI developer can see what is wrong, what has been fixed since last run and what is a deliberately agreed exception. This is an anonymised copy of a real work project: client and workspace names are placeholders, the workspace IDs are zeros, and there are no run outputs.

![The findings workbook's Summary sheet: open findings by dashboard and by check](docs/img/audit-summary.png)

![The Findings sheet: each finding with its evidence; agreed and fixed ones greyed](docs/img/audit-findings.png)

*The findings workbook built by `audit_workbook.py` from a synthetic run: twelve made-up findings across three
placeholder clients, using the audit's real checks (`py make_demo_run.py`). No finding comes from a real workspace.*

## Approach

- **Read-only by design:** only GET calls, DAX `executeQueries` and `getDefinition`. Nothing in the service changes, and sign-in is silent from a cached token.
- **Automated checks** (`audit_checks.py`, `dashboard_audit.py`) over the service's refresh history, each model's metadata and measure formulas, and every report's pages, visuals, slicers, filters and text boxes. Examples: the same value written two ways ("Brand" and "BRAND"), variants of one value in a picker, tactical or test data in a core report, placeholder values, stale data or refreshes, growth measures with no date context, and the same person spelled two ways across models.
- **Repeatable:** the same checks run each time, so a rerun shows fixed and new findings (`compare_runs.py`).
- **Agreed exceptions:** `audit_config.json` records findings that are decisions, with the reason, who decided and when, so they show as Agreed, not as faults.
- **Findings workbook** (`audit_workbook.py`): a Summary sheet and a Findings sheet, with why each finding matters and a suggested fix.

## How to run

```powershell
py -m pip install -r requirements.txt
py -m pytest -q
py dashboard_audit.py --list        # what would be audited (needs a signed-in Power BI account and your own config)
```

Edit `audit_config.json` first: your workspaces and IDs, the clients they map to, and any agreed exceptions.

## Guardrails

- Read-only against the service; no writes of any kind.
- No credentials in code: the token comes from a per-user cache that is never committed.
- Outputs (`runs/`) hold real dashboard evidence and are excluded by `.gitignore`.

## What it proves

Automated quality control for BI delivery: a repeatable audit with tests, an exceptions register, and a review workbook.
