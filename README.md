# aa-compare

Compares legacy (old) vs new BankConnect AA insights outputs for the same sessions and writes
**one Excel report per session** (each account compared end to end, old vs new) that lists
**every** difference with a type and a rule-based reason, plus one small `summary.xlsx` across
all sessions.

It reads, per session:

- the insights **JSON** (compared in full: account details, transactions, top credits/debits,
  monthly analysis, predictors, EOD balances, fraud, salary transactions), and
- the **account_report .xlsx**, for what the JSON lacks: per-transaction Description /
  Merchant Category / Transaction Channel, the Overview sheet and the Salary Profile sheet.

Inputs can be local folders/files or `s3://` prefixes. Standalone; needs only `openpyxl` and `boto3`.

Preparing the input data (new run + `manifest.tsv`)? See [NOTE_FOR_NEW_RUN.md](NOTE_FOR_NEW_RUN.md).

## Install

```bash
python3 -m venv .venv && .venv/bin/pip install -e .
```

This gives an `aa-compare` command (same as `python -m aa_compare`).

## Run

### Incred 10k cases (default)

The data for this run is in S3:

| Side | S3 path |
|---|---|
| old (legacy) | `s3://fbx-data-science/individual/priyanshu/comparsion_aa/incred_10k_cases/old_legacy/` |
| new (develop) | `s3://fbx-data-science/individual/priyanshu/comparsion_aa/incred_10k_cases/new_develop/` |
| shared output (owner uploads only) | `s3://fbx-data-science/individual/priyanshu/comparsion_aa/incred_10k_cases/comparsion_output/` |

Old and new are the defaults, so `--old` / `--new` can be left out. Results are saved **only
locally** in `--out`:

```bash
aws sso login --profile ds-data
aa-compare --profile ds-data --map s3://fbx-data-science/individual/priyanshu/comparsion_aa/incred_10k_cases/manifest.tsv --out output/incred_10k
```

Nothing is uploaded unless you pass `--upload`. Only the owner of the run uploads the final results
to the shared output folder, so runs from different people don't mix:

```bash
aa-compare --profile ds-data --map s3://fbx-data-science/individual/priyanshu/comparsion_aa/incred_10k_cases/manifest.tsv --out output/incred_10k --upload s3://fbx-data-science/individual/priyanshu/comparsion_aa/incred_10k_cases/comparsion_output/
```

Needs AWS credentials with read access to `fbx-data-science` (e.g. `--profile <name>`).
The first run downloads everything into `.s3_cache/`; later runs reuse it.

### Other S3 paths

Old and new are separate prefixes (they can be in different buckets):

```bash
aa-compare --old s3://<bucket>/<old-prefix>/ --new s3://<bucket>/<new-prefix>/ --map s3://<bucket>/<path>/mapping.csv --out output/my_run --upload s3://<bucket>/<report-prefix>/
```

### Local folders

```bash
aa-compare --old /data/old --new /data/new --map mapping.csv --out output/my_run
```

### Output

```
output/<run>/
  summary.xlsx                 all sessions: one row per account, rollup, unmatched, errors
  tracker.xlsx                 review tracker: one row per compared case
  sessions/<session_id>.xlsx   full old-vs-new report for one session
```

**tracker.xlsx** columns: `s_no`, `bank_name`, `session_id` (old session id), `report_file` (click to
open that case's report), `status` (dropdown: Pending / In review / Done / Issue found),
`reviewer_name` (blank, reviewers fill it), `salary_in` (both / old only / new only / none:
which side has salary transactions; filter on it to review salary cases), `old_salary_txns`,
`new_salary_txns`, `compare_result` (one-line outcome). Rebuilding the
tracker keeps every `status` and `reviewer_name` already filled in and only adds new cases.
To rebuild it from whatever session reports exist (also while a run is still going):

```bash
aa-compare --tracker-only --out output/incred_10k
```

A session file is named `<old_session_id>__<new_session_id>.xlsx` when the two ids differ, and
`<session_id>.xlsx` when they are the same. The `report_file` column in Summary points to it.
Sessions are compared and written one at a time, so memory stays low on 10k cases; a session
that fails is listed in the `Errors` sheet and the run carries on.

| Option | Meaning |
|---|---|
| `--old`, `--new` | One or more local folders (searched recursively), local files, or `s3://` URIs. An `s3://` prefix is listed recursively; an `s3://` key ending in `.json`/`.xlsx` is a single file. Default: the Incred 10k-case S3 paths above. |
| `--map` | Optional mapping file, local or `s3://`: comma-separated `.csv` or tab-separated `.tsv` (e.g. the teammate's `manifest.tsv`). Columns used: `old_session_id`, `new_session_id` (or `old_link_id`, `new_link_id`), and `status` if present; other columns are ignored. Pairs from the map show `match = mapping` in Summary. Sessions not in the map are auto-matched on bank + account number + transaction start date (`match = auto`). Sessions with no partner are listed in Unmatched with their `status` (e.g. `no_xml`, `session_failed_422`). |
| `--out` | Local output folder (default `output/`). |
| `--upload` | Also upload the output folder, same layout, to this `s3://` prefix. Off by default (local only). |
| `--profile`, `--region` | Optional AWS profile / region. Default: boto3's normal credential chain (env vars, `~/.aws`, SSO, role). No keys are stored in this repo. |
| `--cache-dir` | Where S3 inputs are mirrored (default `.s3_cache/`). Files already there with the same size are not downloaded again; delete the folder to force a fresh download. |

### Expected S3 layout

One folder per session on each side, holding that session's insights JSON and account report Excel:

```
s3://<bucket>/<old-prefix>/<session_id>/<anything>.json
s3://<bucket>/<old-prefix>/<session_id>/<anything>.xlsx
s3://<bucket>/<new-prefix>/<session_id>/<anything>.json
s3://<bucket>/<new-prefix>/<session_id>/<anything>.xlsx
s3://<bucket>/<path>/mapping.csv            # optional
```

File names don't matter: any `.json` whose `accounts` each have a `data` block is an insights output
(so the new pipeline's `session.json` run metadata is skipped), and any
`.xlsx` with a `Transactions` sheet is an account report. Each Excel is tied to its JSON account by
bank + account number + transaction start date (Statement Details sheet), preferring the Excel in
the same session folder. The folder structure is kept in the local cache so that preference still works.

### Download one report from S3

`notebooks/download_report.ipynb`: paste the tracker's `report_file` (or just a session id) into
`REPORT`, run all cells, and the report is downloaded to `downloads/` and opened. Needs
`aws sso login --profile finbox-data-dev` first. To run it with this repo's environment:

```bash
.venv/bin/pip install notebook && .venv/bin/jupyter notebook notebooks/download_report.ipynb
```

## How it compares

- Transactions are matched on **date (day only) + amount + type + note**, not on hash. A dropped
  time or recomputed hash is listed as `minor` and doesn't make a transaction `changed`.
- Every difference gets a **type**:

  | type | meaning |
  |---|---|
  | `real` | a genuine value change |
  | `null_vs_zero` | one side is None/blank, the other 0 / 0.0 / -0.0 |
  | `rounding` | numeric gap under 1 rupee or under 0.01% |
  | `cosmetic` | same value written differently (200 vs 200.0, -0.0 vs 0, case, spaces, date format) |

- `real` differences get a **reason** from rules, e.g. UPI payee taken from the `From:` vs `To:`
  side, legacy duplicate rows inflating monthly totals, statement end date change, salary
  transaction not tagged on one side.

## Report sheets

`summary.xlsx` (all sessions): README, Summary, Rollup (across all sessions), Unmatched, Errors.

`sessions/<session_id>.xlsx` (one session): README, Summary, Field Diffs, Transaction Diffs,
Transactions All, Rollup (this session), Salary Profile.

| Sheet | What it shows |
|---|---|
| README | Legend of sheets and types (inside the workbook). |
| Summary | One row per account compared: match method, transaction counts, same/changed/only/duplicate counts, number of differences per type and per section, salary counts, `report_file`, notes. |
| Field Diffs | Every differing field in account details, monthly analysis, predictors, EOD balances, top 5 credits/debits, fraud and Excel Overview, with old, new, delta, type, reason. |
| Transaction Diffs | Only transactions that differ in a real way (changed, only in old/new, duplicates), old vs new side by side with the reason. |
| Transactions All | Every transaction pair with its status (`same`, `changed`, `only_in_old`, `only_in_new`, `duplicate_in_old`, `duplicate_in_new`). |
| Rollup | Across all sessions: which fields differ most often (months/days folded) and the most common reason. |
| Salary Profile | Two tables: every salary metric for every month old vs new (unchanged ones too), then salary transactions matched old vs new with salary month, employer, credit type, confidence, channel and reason. |
| Unmatched | Sessions found on only one side. |
| Errors | Session pairs that could not be compared, with the error. |

## Code

```
aa_compare/core.py    loading (JSON, Excel), session pairing, classification, comparison
aa_compare/report.py  Excel report writer
aa_compare/s3.py      s3:// download (with cache) and upload
aa_compare/cli.py     command line
tests/test_smoke.py   offline test with synthetic data and a fake S3
```

Tests: `.venv/bin/python -m unittest discover -s tests`

Customer data and reports contain PII: `.gitignore` excludes `*.json`, `*.xlsx`, `*.csv`,
`.s3_cache/` and `output/`. Keep it that way.
