"""Compare legacy (old) vs new BankConnect AA insights outputs, one Excel report per session.

Usage:
    aa-compare [--old <path|s3://...> ...] [--new <path|s3://...> ...] \\
        [--map mapping.csv|s3://...] [--out output/] [--upload s3://...]

Without --old / --new it reads the Incred 10k cases:
    old     s3://fbx-data-science/individual/priyanshu/comparsion_aa/incred_10k_cases/old_legacy/
    new     s3://fbx-data-science/individual/priyanshu/comparsion_aa/incred_10k_cases/new_develop/
Results stay local unless --upload is given (shared output for this run:
    s3://fbx-data-science/individual/priyanshu/comparsion_aa/incred_10k_cases/comparsion_output/).

--old / --new   One or more local folders (searched recursively), local files, or s3:// URIs
                (an s3:// prefix is listed recursively; an s3:// object key is one file).
                Insights JSON files and account report .xlsx files are both picked up. Each
                Excel is tied to its JSON account by bank + account number + transaction start
                date (Statement Details sheet), preferring an Excel in the same session folder.
--map           Optional CSV joining the two sides (local or s3://). Columns (any subset):
                old_session_id, new_session_id, old_link_id, new_link_id
                Pairs not in the map are auto-matched on bank + account number +
                transaction start date, and marked "auto" in the Summary sheet.
--out           Local output folder (default output/). It gets:
                  sessions/<session_id>.xlsx   one full old-vs-new report per session
                  summary.xlsx                 one row per session + rollup across all sessions
                  tracker.xlsx                 review tracker (status / reviewer_name kept on rebuild)
--upload        Also upload that folder, same layout, to this s3:// prefix. Off by default.

S3 access uses boto3's default credential chain; --profile / --region override it.
"""
import argparse
import os
import re
import sys
from collections import Counter

from . import s3 as s3io
from .core import (account_key, compare_account, excel_for, find_outputs, list_files, load_json,
                   load_map, pair_sessions, read_excel)
from .report import (add_to_rollup, new_rollup, tracker_rows_from_sessions, write_overview,
                     write_session_report, write_tracker)

# Default inputs: the Incred 10k-case comparison run. Override with --old / --new.
S3_ROOT = "s3://fbx-data-science/individual/priyanshu/comparsion_aa/incred_10k_cases/"
DEFAULT_OLD = S3_ROOT + "old_legacy/"
DEFAULT_NEW = S3_ROOT + "new_develop/"


def resolve_inputs(paths, cache_dir, get_client):
    """Replace every s3:// URI with the local mirror of it; stop on local paths that don't exist."""
    missing = [p for p in paths if not s3io.is_s3(p) and not os.path.exists(p)]
    if missing:
        raise SystemExit("path not found: %s" % ", ".join(missing))
    return [s3io.fetch(p, cache_dir, get_client()) if s3io.is_s3(p) else p for p in paths]


def report_name(od, nd, old_file):
    """File name for one session pair: <session_id>.xlsx, or <old>__<new>.xlsx if the ids differ."""
    o = od.get("session_id") or os.path.splitext(os.path.basename(old_file))[0]
    n = nd.get("session_id") or o
    name = o if o == n else "%s__%s" % (o, n)
    return re.sub(r"[^A-Za-z0-9._-]+", "_", str(name)) + ".xlsx"


def compare_pair(od, nd, of, nf, method, old_xl, new_xl):
    """Compare every account of one old/new session pair.

    Returns (summary_rows, field_rows, txn_rows, salary_metric_rows, salary_txn_rows).
    """
    summary, fields, txns, sal_metrics, sal_txns = [], [], [], [], []
    # accounts are matched on account number only: bank codes can be renamed in the new system
    # (e.g. karur -> kvbl, ausfbnk -> aubl); that rename still shows up as an account_details diff
    n_accounts = {account_key(a)[1]: a for a in nd.get("accounts", [])}
    single = len(od.get("accounts", [])) == 1 and len(nd.get("accounts", [])) == 1
    for oacc in od.get("accounts", []):
        nacc = n_accounts.get(account_key(oacc)[1]) or (nd["accounts"][0] if single else None)
        if nacc is None:
            continue
        acct = account_key(oacc)
        ids = {"old_session_id": od.get("session_id"), "new_session_id": nd.get("session_id"),
               "account_number": acct[1]}
        oxi, nxi = excel_for(of, acct, old_xl), excel_for(nf, account_key(nacc), new_xl)
        oxl = read_excel(oxi["path"]) if oxi else None
        nxl = read_excel(nxi["path"]) if nxi else None
        frows, trows, ctx, smet, stx = compare_account(oacc, nacc, oxl, nxl)
        for f in frows + smet + stx:
            f.update(ids)
        sal_metrics += smet
        sal_txns += stx
        for t in trows:
            t.update(ids)
            t["txn_type"] = t.pop("type")
            t["transaction_note"] = t.pop("note")
            t["changed_fields"] = ", ".join(t["changed"])
            t["minor"] = "; ".join(t["minor"]) if isinstance(t["minor"], list) else t["minor"]
        fields += frows
        txns += trows
        st = Counter(t["status"] for t in trows)
        st_extra = sum(1 for t in trows if "excel only" in (str(t.get("old_source")), str(t.get("new_source"))))
        s = dict(ids, old_link_id=od.get("link_id"), new_link_id=nd.get("link_id"), match=method,
                 bank=acct[0], old_txns=len(oacc["data"].get("transactions", []) or []),
                 new_txns=len(nacc["data"].get("transactions", []) or []),
                 old_excel=os.path.basename(oxl["path"]) if oxl else "(none)",
                 new_excel=os.path.basename(nxl["path"]) if nxl else "(none)",
                 old_excel_rows=len(oxl["txns"]) if oxl else None,
                 new_excel_rows=len(nxl["txns"]) if nxl else None,
                 txn_same=st["same"], txn_changed=st["changed"], txn_only_old=st["only_in_old"],
                 txn_only_new=st["only_in_new"], txn_dup_old=st["duplicate_in_old"])
        tc = Counter(f["type"] for f in frows)
        for t in ("real", "null_vs_zero", "rounding", "cosmetic"):
            s["%s_total" % t] = tc[t]
        sc = Counter(f["section"] for f in frows if f["type"] == "real")
        for sec in ("account_details", "top_credits_debits", "monthly_analysis", "predictors",
                    "eod_balances", "fraud", "excel_overview"):
            s["%s_real" % sec] = sc[sec]
        ss = Counter(t["status"] for t in stx)
        s.update(salary_txn_old=sum(1 for t in stx if t["old_source"] and t["status"] != "salary_only_in_new"),
                 salary_txn_new=sum(1 for t in stx if t["new_source"] and t["status"] != "salary_only_in_old"),
                 salary_txn_same=ss["same"], salary_txn_changed=ss["changed"],
                 salary_only_old=ss["salary_only_in_old"], salary_only_new=ss["salary_only_in_new"],
                 salary_metric_real=sum(1 for m in smet if m["type"] == "real"))
        ch = Counter(c for t in trows for c in (t["changed"] if t["status"] == "changed" else []))
        for c in ("category", "description", "merchant_category", "channel"):
            s["txn_%s_changed" % c] = ch[c]
        notes = []
        if st_extra:
            notes.append("%d Excel row(s) with no JSON transaction" % st_extra)
        if ctx.get("old_inflated"):
            notes.append("old aggregates count %d more transactions than old transaction list" % ctx["old_inflated"])
        minors = Counter(m for t in trows for m in (t["minor"].split("; ") if t["minor"] else []))
        notes += ["%s on %d txns" % kv for kv in minors.most_common(3)]
        s["notes"] = "; ".join(notes)
        summary.append(s)
    return summary, fields, txns, sal_metrics, sal_txns

def main(argv=None):
    """Entry point: run, and turn AWS errors into one readable line instead of a traceback."""
    from botocore.exceptions import BotoCoreError, ClientError

    try:
        return run(argv)
    except (BotoCoreError, ClientError) as e:
        raise SystemExit("AWS error: %s\n"
                         "Check that you're logged in (aws sso login --profile <name>) and that --profile "
                         "has access to the bucket." % e)


def run(argv=None):
    ap = argparse.ArgumentParser(prog="aa-compare", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--old", nargs="+", default=[DEFAULT_OLD], help="default: %(default)s")
    ap.add_argument("--new", nargs="+", default=[DEFAULT_NEW], help="default: %(default)s")
    ap.add_argument("--map")
    ap.add_argument("--out", default="output", help="local output folder (default: %(default)s)")
    ap.add_argument("--upload", help="also upload the output folder to this s3:// prefix (default: local only)")
    ap.add_argument("--profile", help="AWS profile name (default: boto3 default chain)")
    ap.add_argument("--region", help="AWS region (default: from profile/env)")
    ap.add_argument("--tracker-only", action="store_true",
                    help="only (re)build <out>/tracker.xlsx from the session reports already in --out, then stop")
    ap.add_argument("--cache-dir", default=".s3_cache",
                    help="where s3:// inputs are downloaded (default: %(default)s)")
    args = ap.parse_args(argv)

    _client = []

    def get_client():
        if not _client:
            _client.append(s3io.client(args.profile, args.region))
        return _client[0]

    out_s3 = None if (args.upload or "none").lower() == "none" else args.upload
    if out_s3 and not s3io.is_s3(out_s3):
        raise SystemExit("--upload must be an s3:// prefix")
    if s3io.is_s3(args.out):
        raise SystemExit("--out is a local folder; use --upload s3://... to also save to S3")
    out_dir = args.out
    if out_dir.lower().endswith(".xlsx"):
        raise SystemExit("--out is a folder now (one Excel per session goes inside it), not an .xlsx file")
    if args.tracker_only:
        n = write_tracker(os.path.join(out_dir, "tracker.xlsx"), tracker_rows_from_sessions(out_dir))
        print("wrote %s  (%d cases)" % (os.path.join(out_dir, "tracker.xlsx"), n))
        return 0
    os.makedirs(os.path.join(out_dir, "sessions"), exist_ok=True)

    old_paths = resolve_inputs(args.old, os.path.join(args.cache_dir, "old"), get_client)
    new_paths = resolve_inputs(args.new, os.path.join(args.cache_dir, "new"), get_client)
    map_path = args.map
    if map_path and s3io.is_s3(map_path):
        map_path = s3io.fetch(map_path, os.path.join(args.cache_dir, "map"), get_client())

    # light index first: full JSON / Excel are read one session at a time
    old_docs, new_docs = find_outputs(old_paths, light=True), find_outputs(new_paths, light=True)
    old_xl = [x for x in (read_excel(f, key_only=True) for f in list_files(old_paths, ".xlsx")) if x]
    new_xl = [x for x in (read_excel(f, key_only=True) for f in list_files(new_paths, ".xlsx")) if x]
    print("old outputs: %d json, %d excel   new outputs: %d json, %d excel" % (
        len(old_docs), len(old_xl), len(new_docs), len(new_xl)))
    mapping = load_map(map_path)
    if map_path:
        print("mapping: %d rows" % len(mapping))
    pairs, unmatched = pair_sessions(old_docs, new_docs, mapping)
    print("paired: %d (%d from mapping, %d auto)   unmatched: %d" % (
        len(pairs), sum(1 for p in pairs if p[4] == "mapping"), sum(1 for p in pairs if p[4] == "auto"),
        len(unmatched)))

    summary, errors, roll = [], [], new_rollup()
    for i, (of, _o, nf, _n, method) in enumerate(pairs, 1):
        od, nd = load_json(of), load_json(nf)
        name = report_name(od, nd, of)
        try:
            srows, fields, txns, sal_metrics, sal_txns = compare_pair(od, nd, of, nf, method, old_xl, new_xl)
            if not srows:
                raise ValueError("no account in old matches an account in new (account numbers differ)")
            for s in srows:
                s["report_file"] = "sessions/" + name
            write_session_report(os.path.join(out_dir, "sessions", name), srows, fields, txns, sal_metrics, sal_txns)
        except Exception as e:  # noqa: BLE001 - one bad session must not stop a 10k run
            errors.append({"old_session_id": od.get("session_id"), "new_session_id": nd.get("session_id"),
                           "old_file": of, "new_file": nf, "error": "%s: %s" % (type(e).__name__, e)})
            print("[%d/%d] %s  ERROR %s" % (i, len(pairs), name, errors[-1]["error"]))
            continue
        add_to_rollup(roll, fields, txns)
        summary += srows
        print("[%d/%d] %s  (%d field diffs, %d transactions, %d differing)" % (
            i, len(pairs), name, len(fields), len(txns), sum(1 for t in txns if t["status"] != "same")))

    write_overview(os.path.join(out_dir, "summary.xlsx"), summary, roll, unmatched, errors, mapping)
    write_tracker(os.path.join(out_dir, "tracker.xlsx"), summary)
    print("wrote %s  (%d session reports, %d errors, %d unmatched)" % (
        out_dir, len(pairs) - len(errors), len(errors), len(unmatched)))
    if out_s3:
        n = s3io.upload_dir(out_dir, out_s3, get_client())
        print("uploaded %d files to %s" % (n, out_s3))
    return 0


if __name__ == "__main__":
    sys.exit(main())
