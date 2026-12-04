# Power BI dashboard audit

[![CI](https://github.com/ItsTheBravo/dashboard-audit/actions/workflows/ci.yml/badge.svg)](https://github.com/ItsTheBravo/dashboard-audit/actions/workflows/ci.yml) [![Runs from a clean clone](https://github.com/ItsTheBravo/dashboard-audit/actions/workflows/run-from-clone.yml/badge.svg)](https://github.com/ItsTheBravo/dashboard-audit/actions/workflows/run-from-clone.yml)

**The problem.** Dashboards across many client workspaces go wrong quietly: a refresh stops, a slicer stops moving a headline, the same value is spelled two ways. Checking them by hand is slow and never the same twice, so this tool runs the same read-only checks on every model and report and lists what it finds.

A read-only audit tool for Power BI workspaces. It runs the same checks on every semantic model and report in scope, writes the evidence and a list of findings, and builds a findings workbook, so a BI developer can see what is wrong, what has been fixed since last run and what is a deliberately agreed exception. This is an anonymised copy of a real work project: client and workspace names are placeholders, the workspace IDs are zeros, and there are no run outputs.

![From the Power BI service, through the checks, to one findings workbook](docs/architecture.svg)

![The findings workbook's Summary sheet: open findings by dashboard and by check](docs/img/audit-summary.png)

*The Summary sheet: open findings by dashboard and by check, by severity, with the reading guide underneath.*

![The Findings sheet: each finding with its evidence; agreed and fixed ones greyed](docs/img/audit-findings.png)

*The Findings sheet: one row per finding with its evidence; agreed and fixed findings are greyed out and not counted.*

Both sheets come from a synthetic run built by `audit_workbook.py`: twelve made-up findings across three placeholder
clients, using the audit's real checks (`make_demo_run.py`). No finding comes from a real workspace.

## Approach

- **Read-only by design:** only GET calls, DAX `executeQueries` and `getDefinition`. Nothing in the service changes, and sign-in is silent from a cached token.
- **Automated checks** (`audit_checks.py`, `dashboard_audit.py`) over the service's refresh history, each model's metadata and measure formulas, and every report's pages, visuals, slicers, filters and text boxes. Examples: the same value written two ways ("Brand" and "BRAND"), variants of one value in a picker, tactical or test data in a core report, placeholder values, stale data or refreshes, growth measures with no date context, and the same person spelled two ways across models.
- **Repeatable:** the same checks run each time, so a rerun shows fixed and new findings (`compare_runs.py`).
- **Agreed exceptions:** `audit_config.json` records findings that are decisions, with the reason, who decided and when, so they show as Agreed, not as faults.
- **Findings workbook** (`audit_workbook.py`): a Summary sheet and a Findings sheet, with why each finding matters and a suggested fix.

## How it was tested

- **Unit tests:** 16 tests of the checks (`test_audit_checks.py`) run in CI on every push and pull request.
- **Synthetic run:** `make_demo_run.py` drives the real workbook builder with twelve made-up findings; the screenshots above are its output.
- **On real workspaces:** the original first audited the team's workspaces in November 2026. Its run folders hold real evidence, so none are included here.

## How to run it

You need Git and Python 3.12.

**Windows (PowerShell)**
```powershell
git clone https://github.com/ItsTheBravo/dashboard-audit.git
cd dashboard-audit
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python -m pytest -q
python make_demo_run.py          # a synthetic run and its findings workbook, in demo/
```
If PowerShell blocks `Activate.ps1`, skip it and type `.venv\Scripts\python` in place of `python`.

**macOS**
```bash
git clone https://github.com/ItsTheBravo/dashboard-audit.git
cd dashboard-audit
python3.12 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python -m pytest -q
python make_demo_run.py
```

To audit your own workspaces, edit `audit_config.json` (your workspaces and IDs, the clients they map to and any agreed exceptions), then `python dashboard_audit.py --list` shows what would be audited. That needs a signed-in Power BI account. The `run-from-clone` workflow runs the steps above on Windows and macOS.

## Guardrails

- Read-only against the service; no writes of any kind.
- No credentials in code: the token comes from a per-user cache that is never committed.
- Outputs (`runs/`) hold real dashboard evidence and are excluded by `.gitignore`.

## What I would do next

- Run it on a schedule in the cloud with a service principal, rather than from one person's cached sign-in.
- Post new and fixed findings to the team's channel after each run.
- Add checks for row-level security roles and for measures no visual uses.

## What this proves

- Automated quality control for BI delivery: the same read-only checks on every model and report, every run.
- Decisions kept apart from faults: an exceptions register with who decided and why, and a comparison with the last run.
- A review a non-developer can use: one workbook with the evidence and a suggested fix for each finding.

Built with GitHub Copilot and Claude Code.
