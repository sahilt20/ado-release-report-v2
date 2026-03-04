# Azure DevOps Release Report

Generates a detailed Azure DevOps release report including:
- total releases
- release status and current stage
- stage lifecycle (queued/start/complete)
- stage trigger reason and approvals
- retry attempts per stage
- linked work items (release-level and build-linked)
- executive KPIs (success/block rate, avg lifecycle, retry hotspots)
- health classification per release (`healthy`, `attention`, `blocked`)

## Requirements
- Python 3.9+
- Azure DevOps PAT with access to Release, Build, and Work Item APIs
- Install dependencies: `pip install -r requirements.txt`

## Usage

```bash
export ADO_PAT="<your_pat>"
python3 src/ado_release_report.py \
  --organization <org> \
  --project <project> \
  --top 200 \
  --output-dir output \
  --file-prefix release_lifecycle \
  --http-retries 3 \
  --timeout 60 \
  --verbose
```

Optional filters:

```bash
python3 src/ado_release_report.py \
  --organization <org> \
  --project <project> \
  --definition-id 12 \
  --min-created-time 2026-01-01T00:00:00Z \
  --max-created-time 2026-03-04T23:59:59Z
```

Export raw API payloads inside JSON (optional):

```bash
python3 src/ado_release_report.py \
  --organization <org> \
  --project <project> \
  --include-raw
```

Generate production-like dummy report (no PAT required):

```bash
python3 src/ado_release_report.py \
  --dummy-data \
  --dummy-count 15 \
  --dummy-seed 42 \
  --file-prefix release_dummy_prod \
  --output-dir output
```

## Output Files

With `--file-prefix release_lifecycle`:
- `output/release_lifecycle_executive_summary.md` (human-readable KPI summary + issues)
- `output/release_lifecycle.xlsx` (single workbook with sheets: `Master_View`, `Overview_KPIs`, `Release_Summary`, `Stage_Details`, `Attempt_Details`, `WorkItem_Details`)
- `output/release_lifecycle.json` (full normalized report + raw release payloads)
- `output/release_lifecycle_all_data.csv` (single flat dataset for filtering)
- `output/release_lifecycle_summary.csv` (one row per release)
- `output/release_lifecycle_stages.csv` (one row per stage/environment)
- `output/release_lifecycle_attempts.csv` (one row per deployment attempt/retry)
- `output/release_lifecycle_workitems.csv` (linked work items for each release)

## Key Report Data
- release count and status distribution
- current stage + stage status
- health bucket per release and failed/in-progress stage names
- stage timings (`queued_on`, `started_on`, `completed_on`, duration)
- retries (`attempt_count`, `retry_count`, per-attempt status)
- pre/post approval snapshots
- work item metadata (ID, type, state, title, assigned owner, dates, source)
- top failed/retried stages and trigger distribution

## Excel Design
- `Master_View` is the primary filtering sheet and includes release + CI + stage + attempt + work item rollups.
- `release_definition_name` is included for human-friendly release filtering.
- Header row is frozen and auto-filter is enabled across all columns on every sheet.

## Excel-Only Mode
- Use `--excel-only` to generate only `.xlsx` and skip JSON/CSV/markdown outputs.

## Notes
- `--top 0` fetches all available releases.
- Use `--dummy-data` to generate realistic sample data for demos/UAT without Azure access.
- Work items are collected from:
  - release endpoint: `/releases/{id}/workitems` (if available)
  - build artifacts: `/build/builds/{buildId}/workitems`
- Some fields may be blank if your release definition or API response does not expose them.
