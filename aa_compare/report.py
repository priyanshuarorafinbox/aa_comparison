"""Excel diff report writer."""
import json
import re
from collections import Counter, defaultdict

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .core import SALARY_TXN_FIELDS, account_key

# --------------------------------------------------------------------------- excel

HEAD_FILL = PatternFill("solid", fgColor="1F3864")
HEAD_FONT = Font(bold=True, color="FFFFFF")
TYPE_FILL = {
    "real": PatternFill("solid", fgColor="F8CBAD"),
    "null_vs_zero": PatternFill("solid", fgColor="FFF2CC"),
    "rounding": PatternFill("solid", fgColor="DDEBF7"),
    "cosmetic": PatternFill("solid", fgColor="E2EFDA"),
}
STATUS_FILL = {
    "changed": TYPE_FILL["real"], "same": TYPE_FILL["cosmetic"],
    "only_in_old": PatternFill("solid", fgColor="F4B084"), "only_in_new": PatternFill("solid", fgColor="F4B084"),
    "duplicate_in_old": PatternFill("solid", fgColor="FFD966"), "duplicate_in_new": PatternFill("solid", fgColor="FFD966"),
}
OLD_FILL = PatternFill("solid", fgColor="FCE4D6")
NEW_FILL = PatternFill("solid", fgColor="E2EFDA")


def add_sheet(wb, title, headers, rows, widths=None, color_cols=None, old_new=None):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for c in ws[1]:
        c.fill, c.font = HEAD_FILL, HEAD_FONT
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for r in rows:
        ws.append([cell_val(v) for v in r])
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = ws.dimensions
    for i, h in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(i)].width = (widths or {}).get(h, max(12, min(45, len(h) + 4)))
    for col_name, fills in (color_cols or {}).items():
        ci = headers.index(col_name) + 1
        for row in ws.iter_rows(min_row=2, min_col=ci, max_col=ci):
            f = fills.get(row[0].value)
            if f:
                row[0].fill = f
    for col_name, fill in (old_new or {}).items():
        ci = headers.index(col_name) + 1
        ws.cell(row=1, column=ci).fill = PatternFill("solid", fgColor="833C0B" if fill is OLD_FILL else "375623")
        for row in ws.iter_rows(min_row=2, min_col=ci, max_col=ci):
            row[0].fill = fill
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=isinstance(c.value, str) and len(c.value) > 40)
    return ws


def add_salary_sheet(wb, metrics, txns):
    from openpyxl.worksheet.table import Table, TableStyleInfo
    ws = wb.create_sheet("Salary Profile")
    ids = ["old_session_id", "new_session_id", "account_number"]
    blocks = [
        ("Salary Parameters (every metric, every month, old vs new)", "SalaryMetrics",
         ids + ["metric", "month", "old", "new", "delta", "type", "reason"], metrics,
         "(no salary metrics on either side)"),
        ("Salary Transactions (matched old vs new)", "SalaryTxns",
         ids + ["status", "date", "transaction_note", "old_amount", "new_amount"]
         + [p + f for f in SALARY_TXN_FIELDS for p in ("old_", "new_")]
         + ["changed_fields", "reason", "old_source", "new_source"], txns,
         "(no salary transactions on either side)"),
    ]
    widths = {}
    r0 = 1
    for title, tname, headers, rows, empty in blocks:
        ws.cell(row=r0, column=1, value=title).font = Font(bold=True, size=13)
        hr = r0 + 1
        for ci, h in enumerate(headers, 1):
            c = ws.cell(row=hr, column=ci, value=h)
            c.fill, c.font = HEAD_FILL, HEAD_FONT
            if h.startswith("old"):
                c.fill = PatternFill("solid", fgColor="833C0B")
            elif h.startswith("new"):
                c.fill = PatternFill("solid", fgColor="375623")
        data = rows or [dict.fromkeys(headers)]
        if not rows:
            data[0][headers[3]] = empty
        for ri, r in enumerate(data, hr + 1):
            for ci, h in enumerate(headers, 1):
                c = ws.cell(row=ri, column=ci, value=cell_val(r.get(h)))
                if h in ("type", "status"):
                    f = TYPE_FILL.get(r.get(h)) or STATUS_FILL.get(r.get(h)) or (
                        PatternFill("solid", fgColor="F4B084") if str(r.get(h)).startswith("salary_only") else None)
                    if r.get(h) == "same":
                        f = None
                    if f:
                        c.fill = f
                elif h.startswith("old_") and "session" not in h:
                    c.fill = OLD_FILL
                elif h.startswith("new_") and "session" not in h:
                    c.fill = NEW_FILL
        last = hr + len(data)
        tab = Table(displayName=tname, ref="A%d:%s%d" % (hr, get_column_letter(len(headers)), last))
        tab.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=False)
        ws.add_table(tab)
        for ci, h in enumerate(headers, 1):
            w = {"metric": 42, "transaction_note": 50, "reason": 60, "old_session_id": 22, "new_session_id": 22}.get(h, 16)
            widths[ci] = max(widths.get(ci, 0), w)
        r0 = last + 3
    for ci, w in widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = "A3"


def cell_val(v):
    if isinstance(v, (dict, list)):
        return json.dumps(v)[:30000]
    if v == "<absent>":
        return "(absent)"
    return v


TYPES = ["real", "null_vs_zero", "rounding", "cosmetic"]
SECTIONS = ["account_details", "transactions", "top_credits_debits", "monthly_analysis",
            "predictors", "eod_balances", "fraud", "excel_overview"]

SHEET_HELP = {
    "Summary": "One row per account compared (old vs new): transaction counts and number of changed fields per section (real changes first).",
    "Field Diffs": "Every differing field in account details, monthly analysis, predictors, EOD balances, top 5 lists, fraud, Excel overview.",
    "Transaction Diffs": "Only transactions that differ in a real way: old vs new side by side with the reason.",
    "Transactions All": "Every transaction pair with its status (same / changed / only_in_old / only_in_new / duplicate).",
    "Salary Profile": "Two tables: every salary metric for every month old vs new (including unchanged ones), then salary transactions matched old vs new with salary month, employer, credit type, confidence, channel and the reason.",
    "Rollup": "Which fields change most often, and the most common reasons.",
    "Unmatched": "Sessions found on only one side, with the mapping file's status (e.g. no_xml, session_failed_422) when there is one.",
    "Errors": "Session pairs that could not be compared, with the error.",
}


def add_readme(wb, title, sheets):
    ws = wb.create_sheet("README")
    lines = [(title, ""), ("", ""), ("Sheet", "What it shows")] + [(s, SHEET_HELP[s]) for s in sheets] + [
        ("", ""),
        ("Type", "Meaning"),
        ("real", "a genuine value change"),
        ("null_vs_zero", "one side is None/blank, the other is 0 (both mean nothing)"),
        ("rounding", "numeric gap under 1 rupee or under 0.01%"),
        ("cosmetic", "same value written differently: 200 vs 200.0, -0.0 vs 0, case or spaces"),
        ("", ""),
        ("Note", "Transactions are matched on date (day only) + amount + type + note, not on hash. Time dropped from date and recomputed hash are listed under 'minor' and do not make a transaction 'changed'."),
        ("Categories", "Four category levels per transaction: category (JSON), description, merchant category and channel (Excel Transactions sheet). Excel levels are compared only when both sides have an Excel."),
        ("Source", "json = JSON only, json+excel = JSON row matched to an Excel row, excel only = row present in the Excel but not in the JSON (e.g. legacy duplicate rows)."),
    ]
    for a, b in lines:
        ws.append([a, b])
    ws["A1"].font = Font(bold=True, size=14)
    type_hdr = 5 + len(sheets)
    for r in (3, type_hdr):
        for c in ws[r]:
            c.fill, c.font = HEAD_FILL, HEAD_FONT
    for i, t in enumerate(TYPES, type_hdr + 1):
        ws.cell(row=i, column=1).fill = TYPE_FILL[t]
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 110


def add_summary_sheet(wb, summary):
    sh = ["old_session_id", "new_session_id", "old_link_id", "new_link_id", "match", "bank", "account_number",
          "old_excel", "new_excel", "old_txns", "new_txns", "old_excel_rows", "new_excel_rows", "txn_same", "txn_changed", "txn_only_old", "txn_only_new", "txn_dup_old",
          "real_total", "null_vs_zero_total", "rounding_total", "cosmetic_total"]
    sh += ["%s_real" % s for s in SECTIONS if s != "transactions"]
    sh += ["salary_txn_old", "salary_txn_new", "salary_txn_same", "salary_txn_changed", "salary_only_old",
           "salary_only_new", "salary_metric_real"]
    sh += ["txn_category_changed", "txn_description_changed", "txn_merchant_category_changed", "txn_channel_changed"]
    sh += ["report_file", "notes"]
    add_sheet(wb, "Summary", sh, [[s.get(h) for h in sh] for s in summary],
              widths={"old_session_id": 40, "new_session_id": 40, "report_file": 40, "notes": 70})


def new_rollup():
    return defaultdict(lambda: {"sessions": set(), "rows": 0, **{t: 0 for t in TYPES}, "reasons": Counter()})


def add_to_rollup(roll, fields, txns):
    """Fold field and transaction diffs into the rollup (month and day numbers folded)."""
    for f in fields:
        pat = re.sub(r"[A-Z][a-z]{2}-\d{2,4}", "<month>", f["field"])
        pat = re.sub(r"(?<=/)\d+$", "<n>", pat)
        pat = re.sub(r"_\d+$", "_<n>", pat) if f["section"] == "predictors" else pat
        r = roll[(f["section"], pat)]
        r["sessions"].add(f["old_session_id"])
        r["rows"] += 1
        r[f["type"]] += 1
        r["reasons"][f["reason"]] += 1
    for t in txns:
        if t["status"] == "same" and not t["minor"]:
            continue
        r = roll[("transactions", t["status"])]
        r["sessions"].add(t["old_session_id"])
        r["rows"] += 1
        r["real" if t["status"] != "same" else "cosmetic"] += 1
        minor = t["minor"] if isinstance(t["minor"], str) else "; ".join(t["minor"])
        key = re.sub(r"\(.*?\)", "(...)", t["reason"]) if t["reason"] else minor
        r["reasons"][key] += 1
    return roll


def add_rollup_sheet(wb, roll):
    rh = ["section", "field_pattern", "sessions", "rows"] + TYPES + ["top_reason", "top_reason_count"]
    rrows = []
    for (sec, pat), r in sorted(roll.items(), key=lambda kv: (-kv[1]["real"], -kv[1]["rows"])):
        top, cnt = r["reasons"].most_common(1)[0]
        rrows.append([sec, pat, len(r["sessions"]), r["rows"]] + [r[t] for t in TYPES] + [top, cnt])
    add_sheet(wb, "Rollup", rh, rrows, widths={"field_pattern": 50, "top_reason": 80})


def write_session_report(out_path, summary, fields, txns, sal_metrics=(), sal_txns=()):
    """One workbook for one old-vs-new session pair (all its accounts)."""
    wb = Workbook()
    wb.remove(wb.active)
    add_readme(wb, "Legacy vs new insights comparison: one session",
               ["Summary", "Field Diffs", "Transaction Diffs", "Transactions All", "Rollup", "Salary Profile"])
    add_summary_sheet(wb, summary)

    order = {"real": 0, "null_vs_zero": 1, "rounding": 2, "cosmetic": 3}
    fields = sorted(fields, key=lambda f: (f["old_session_id"] or "", order[f["type"]]))
    fh = ["old_session_id", "new_session_id", "account_number", "section", "field", "old", "new", "delta", "type", "reason"]
    add_sheet(wb, "Field Diffs", fh, [[f.get(h) for h in fh] for f in fields],
              widths={"old_session_id": 22, "new_session_id": 22, "field": 50, "old": 28, "new": 28, "reason": 70},
              color_cols={"type": TYPE_FILL}, old_new={"old": OLD_FILL, "new": NEW_FILL})

    th = ["old_session_id", "new_session_id", "account_number", "status", "date", "txn_type", "transaction_note",
          "old_amount", "new_amount", "old_balance", "new_balance", "old_category", "new_category",
          "old_description", "new_description", "old_merchant_category", "new_merchant_category",
          "old_channel", "new_channel",
          "changed_fields", "reason", "minor", "old_source", "new_source", "old_excel_row", "new_excel_row"]
    trows = [[t.get(h) for h in th] for t in txns if t["status"] != "same"]
    add_sheet(wb, "Transaction Diffs", th, trows,
              widths={"old_session_id": 22, "new_session_id": 22, "transaction_note": 50, "old_category": 34,
                      "new_category": 34, "old_description": 34, "new_description": 34,
                      "old_merchant_category": 20, "new_merchant_category": 20, "reason": 60, "minor": 40},
              color_cols={"status": STATUS_FILL},
              old_new={h: (OLD_FILL if h.startswith("old_") else NEW_FILL) for h in th
                       if h.split("_", 1)[0] in ("old", "new") and "session" not in h
                       and "source" not in h and "excel_row" not in h})

    ah = ["old_session_id", "new_session_id", "account_number", "status", "old_datetime", "new_datetime", "txn_type",
          "transaction_note", "old_amount", "new_amount", "old_balance", "new_balance", "old_category", "new_category",
          "old_description", "new_description", "old_merchant_category", "new_merchant_category",
          "old_channel", "new_channel",
          "changed_fields", "reason", "minor", "old_source", "new_source", "old_excel_row", "new_excel_row"]
    add_sheet(wb, "Transactions All", ah, [[t.get(h) for h in ah] for t in txns],
              widths={"old_session_id": 22, "new_session_id": 22, "transaction_note": 50, "old_category": 34,
                      "new_category": 34, "old_description": 34, "new_description": 34,
                      "old_merchant_category": 20, "new_merchant_category": 20, "reason": 60, "minor": 40, "old_datetime": 20, "new_datetime": 20},
              color_cols={"status": STATUS_FILL})

    add_rollup_sheet(wb, add_to_rollup(new_rollup(), fields, txns))
    add_salary_sheet(wb, list(sal_metrics), list(sal_txns))
    wb.save(out_path)


def write_overview(out_path, summary, roll, unmatched, errors=(), mapping=()):
    """One small workbook across all sessions: Summary, Rollup, Unmatched, Errors."""
    wb = Workbook()
    wb.remove(wb.active)
    add_readme(wb, "Legacy vs new insights comparison: all sessions (details in sessions/<id>.xlsx)",
               ["Summary", "Rollup", "Unmatched", "Errors"])
    add_summary_sheet(wb, summary)
    add_rollup_sheet(wb, roll)
    # status from the mapping file (e.g. no_xml, session_failed_422) says why a session has no partner
    status = {}
    for m in mapping:
        for side in ("old", "new"):
            if m.get(side + "_session_id"):
                status[(side, m[side + "_session_id"])] = m.get("status")
    uh = ["side", "file", "session_id", "link_id", "accounts", "mapping_status"]
    add_sheet(wb, "Unmatched", uh, [[s, f, d.get("session_id"), d.get("link_id"),
                                     ", ".join("%s %s" % k[:2] for k in map(account_key, d.get("accounts", []))),
                                     status.get((s, d.get("session_id")), "(not in mapping)" if mapping else None)]
                                    for s, f, d in unmatched], widths={"file": 80, "session_id": 40, "mapping_status": 24})
    eh = ["old_session_id", "new_session_id", "old_file", "new_file", "error"]
    add_sheet(wb, "Errors", eh, [[e.get(h) for h in eh] for e in errors],
              widths={"old_session_id": 40, "new_session_id": 40, "old_file": 60, "new_file": 60, "error": 80})
    wb.save(out_path)


# --------------------------------------------------------------------------- review tracker

REVIEW_STATUSES = ["Pending", "In review", "Done", "Issue found"]
TRACKER_COLS = ["s_no", "bank_name", "session_id", "report_file", "status", "reviewer_name",
                "salary_in", "old_salary_txns", "new_salary_txns", "compare_result"]


def salary_in(old_n, new_n):
    """Which side has salary transactions: both / old only / new only / none."""
    return {(True, True): "both", (True, False): "old only",
            (False, True): "new only", (False, False): "none"}[(bool(old_n), bool(new_n))]


def compare_result(s):
    """One-line outcome of a case from its Summary row."""
    real, txns = s.get("real_total") or 0, s.get("txn_changed") or 0
    gone = sum(s.get(k) or 0 for k in ("txn_only_old", "txn_only_new", "txn_dup_old"))
    if not (real or txns or gone):
        return "no real differences"
    return "differences: %d fields, %d txns changed, %d txns only on one side" % (real, txns, gone)


def tracker_rows_from_sessions(out_dir):
    """Summary rows read back from out_dir/sessions/*.xlsx (works while a run is still going)."""
    import os

    from openpyxl import load_workbook

    rows = []
    sess = os.path.join(out_dir, "sessions")
    for name in sorted(os.listdir(sess)) if os.path.isdir(sess) else []:
        if not name.endswith(".xlsx") or name.startswith("~$"):
            continue
        try:
            wb = load_workbook(os.path.join(sess, name), read_only=True)
            data = list(wb["Summary"].iter_rows(values_only=True))
            wb.close()
        except Exception:  # noqa: BLE001 - a file still being written is skipped this time
            continue
        for r in data[1:]:
            rows.append(dict(zip(data[0], r), report_file="sessions/" + name))
    return rows


def write_tracker(out_path, summary):
    """Review tracker: one row per compared case. Keeps status / reviewer_name already filled in."""
    import os

    from openpyxl import load_workbook
    from openpyxl.worksheet.datavalidation import DataValidation

    kept = {}
    if os.path.isfile(out_path):
        wb = load_workbook(out_path)
        ws = wb.active
        hdr = [c.value for c in ws[1]]
        for r in ws.iter_rows(min_row=2, values_only=True):
            d = dict(zip(hdr, r))
            if d.get("session_id"):
                kept[d["session_id"]] = d
    cases = {}
    for s in summary:  # one row per case (a case with several accounts keeps its first bank)
        cases.setdefault(s.get("old_session_id"), s)
    wb = Workbook()
    ws = wb.active
    ws.title = "Tracker"
    ws.append(TRACKER_COLS)
    for c in ws[1]:
        c.fill, c.font = HEAD_FILL, HEAD_FONT
    for i, (sid, s) in enumerate(sorted(cases.items(), key=lambda kv: (str(kv[1].get("bank")), str(kv[0]))), 1):
        old = kept.get(sid, {})
        so, sn = s.get("salary_txn_old") or 0, s.get("salary_txn_new") or 0
        ws.append([i, s.get("bank"), sid, s.get("report_file"), old.get("status") or "Pending",
                   old.get("reviewer_name"), salary_in(so, sn), so, sn, compare_result(s)])
        link = ws.cell(row=i + 1, column=4)
        if link.value:
            link.hyperlink, link.style = link.value, "Hyperlink"
    dv = DataValidation(type="list", formula1='"%s"' % ",".join(REVIEW_STATUSES), allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("E2:E%d" % max(2, len(cases) + 1))
    for col, w in zip("ABCDEFGHIJ", (7, 14, 40, 60, 14, 20, 12, 10, 10, 60)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(out_path)
    return len(cases)
