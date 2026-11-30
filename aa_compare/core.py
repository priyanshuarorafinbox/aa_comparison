"""Loading, session pairing and comparison of legacy (old) vs new insights outputs.

Every difference gets a type and a reason:
    real          a genuine value change
    null_vs_zero  one side is None/blank, the other 0 / 0.0 / -0.0
    rounding      numeric gap under 1 rupee or under 0.01%
    cosmetic      same value written differently (200 vs 200.0, case, spaces)
"""
import csv
import json
import math
import os
import re
from collections import Counter, defaultdict
from datetime import datetime

from openpyxl import load_workbook

# --------------------------------------------------------------------------- loading


def list_files(paths, ext):
    files = []
    for path in paths:
        if os.path.isfile(path):
            files += [path] if path.lower().endswith(ext) else []
        else:
            for root, _dirs, names in os.walk(path):
                files += [os.path.join(root, n) for n in names
                          if n.lower().endswith(ext) and not n.startswith("~$")]
    return sorted(set(files))


def load_json(path):
    """Parsed insights JSON, or None if the file isn't one."""
    try:
        with open(path) as fh:
            doc = json.load(fh)
    except (OSError, ValueError):
        return None
    if not (isinstance(doc, dict) and isinstance(doc.get("accounts"), list)):
        return None
    # skip look-alikes such as the new pipeline's session.json (run metadata): its accounts have no
    # "data" block, and when it has no accounts it has no link_id either
    accs = doc["accounts"]
    if not all(isinstance(a, dict) and "data" in a for a in accs) or (not accs and "link_id" not in doc):
        return None
    return doc


def find_outputs(paths, light=False):
    """Return list of (file_path, parsed_json) for every insights JSON under paths.

    light=True keeps only session_id, link_id and account_details (enough for pairing), so
    thousands of sessions fit in memory; reload the full doc with load_json() when comparing.
    """
    out = []
    for f in list_files(paths, ".json"):
        doc = load_json(f)
        if doc is None:
            continue
        if light:
            doc = {"session_id": doc.get("session_id"), "link_id": doc.get("link_id"),
                   "accounts": [{"data": {"account_details": (a.get("data") or {}).get("account_details")}}
                                for a in doc["accounts"]]}
        out.append((f, doc))
    return out


def norm_date(v):
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    d = as_date(str(v)) if v is not None else None
    return d.strftime("%Y-%m-%d") if d else str(v or "")


def clean(v):
    if isinstance(v, str):
        v = v.strip()
        return v or None
    return v


EXCEL_COLS = {
    "date": "date", "cheque number / reference number": "chq_num", "transaction note": "transaction_note",
    "amount": "amount", "transaction channel": "channel", "balance": "balance",
    "description": "description", "merchant category": "merchant_category",
    "transaction type": "transaction_type",
}


def read_excel(path, key_only=False):
    """Return dict(key, txns, overview) for one account report, or None if unreadable.

    key_only=True reads just the Statement Details key: dict(path, key).
    """
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception:  # noqa: BLE001 - any unreadable workbook is just skipped
        return None
    try:
        return _read_excel(wb, path, key_only)
    finally:
        wb.close()


def _read_excel(wb, path, key_only):
    if "Transactions" not in wb.sheetnames:
        return None
    key = None
    if "Statement Details" in wb.sheetnames:
        rows = list(wb["Statement Details"].iter_rows(values_only=True))
        if len(rows) > 1:
            h = [str(x or "").strip().lower() for x in rows[0]]
            r = dict(zip(h, rows[1]))
            key = (str(r.get("institution") or "").lower(), str(r.get("account no") or ""),
                   norm_date(r.get("transaction start date")))
    if key_only:
        return {"path": path, "key": key}
    txns = []
    rows = list(wb["Transactions"].iter_rows(values_only=True))
    if rows:
        h = [EXCEL_COLS.get(str(x or "").strip().lower()) for x in rows[0]]
        for r in rows[1:]:
            if not any(v not in (None, "") for v in r):
                continue
            t = {k: clean(v) for k, v in zip(h, r) if k}
            if isinstance(t.get("date"), datetime):
                t["date"] = t["date"].strftime("%Y-%m-%d %H:%M:%S")
            if is_num(t.get("amount")):
                t["amount"] = abs(t["amount"])
            t["transaction_type"] = str(t.get("transaction_type") or "").lower() or None
            t["excel_row"] = r[0]
            txns.append(t)
    overview = {}
    if "Overview" in wb.sheetnames:
        section, months = "", []
        for r in wb["Overview"].iter_rows(values_only=True):
            vals = [clean(v) for v in r]
            if vals and vals[0] and not any(vals[1:]):
                section, months = str(vals[0]), []
                continue
            if len(vals) > 2 and not vals[1] and any(isinstance(v, datetime) for v in vals[2:]):
                months = [v.strftime("%b-%Y") if isinstance(v, datetime) else None for v in vals[2:]]
                continue
            if len(vals) > 1 and vals[1] and months:
                label = "%s/%s" % (section, str(vals[1]).strip())
                overview[label] = {m: v for m, v in zip(months, vals[2:]) if m}
                continue
            if len(vals) > 1 and vals[1]:
                label = "%s/%s" % (section, str(vals[1]).strip()) if section else str(vals[1]).strip()
                rest = [v for v in vals[2:]]
                while rest and rest[-1] is None:
                    rest.pop()
                overview[label] = rest[0] if len(rest) <= 1 and rest else (rest or None)
    salary = read_salary_profile(wb["Salary Profile"]) if "Salary Profile" in wb.sheetnames else None
    return {"path": path, "key": key, "txns": txns, "overview": overview, "salary": salary}


def snake(h):
    return re.sub(r"[^a-z0-9]+", "_", str(h).strip().lower()).strip("_")


SALARY_COLS = dict(EXCEL_COLS, **{"salary of month": "salary_month"})


def read_salary_profile(ws):
    """Salary Profile sheet -> {"metrics": {label: {month: value} | value}, "txns": [...]}."""
    metrics, txns = {}, []
    months, header, part = [], None, "metrics"
    for r in ws.iter_rows(values_only=True):
        vals = [clean(v) for v in r]
        if not any(v is not None for v in vals):
            continue
        if vals[0] == "Salary Transactions":
            part = "txns"
            continue
        if part == "metrics":
            if len(vals) > 2 and any(isinstance(v, datetime) for v in vals[2:]):
                months = [v.strftime("%b-%Y") if isinstance(v, datetime) else None for v in vals[2:]]
                continue
            if len(vals) > 1 and vals[1] and vals[1] != "Salary Profile":
                rest = vals[2:]
                if months:
                    metrics[str(vals[1])] = {m: v for m, v in zip(months, rest) if m}
                else:
                    metrics[str(vals[1])] = next((v for v in rest if v is not None), None)
            continue
        if header is None:
            if str(vals[0]).strip().lower().startswith("sl"):
                header = [SALARY_COLS.get(str(h).strip().lower(), snake(h)) if h else None for h in vals]
            continue
        t = {k: v for k, v in zip(header, vals) if k}
        if isinstance(t.get("date"), datetime):
            t["date"] = t["date"].strftime("%Y-%m-%d %H:%M:%S")
        if is_num(t.get("amount")):
            t["amount"] = abs(t["amount"])
        t["transaction_type"] = str(t.get("transaction_type") or "credit").lower()
        t["excel_row"] = t.pop("sl_no", None)
        txns.append(t)
    return {"metrics": metrics, "txns": txns}


def excel_for(json_file, acc_key, excels):
    """Pick the Excel matching this account, preferring one in the same folder tree."""
    cand = [x for x in excels if x["key"] == acc_key]
    if not cand:
        return None
    jdir = os.path.dirname(os.path.abspath(json_file))
    return max(cand, key=lambda x: len(os.path.commonpath([jdir, os.path.dirname(os.path.abspath(x["path"]))])))


def merge_excel(json_txns, excel):
    """JSON transactions enriched with Excel-only columns; Excel rows missing in JSON appended."""
    out = [dict(t, source="json") for t in json_txns]
    if not excel:
        return out, False
    pool = defaultdict(list)
    for i, t in enumerate(excel["txns"]):
        pool[txn_key(t)].append(i)
    used = set()
    for t in out:
        cand = [i for i in pool.get(txn_key(t), []) if i not in used]
        cand.sort(key=lambda i: 0 if excel["txns"][i].get("balance") == t.get("balance") else 1)
        if cand:
            used.add(cand[0])
            x = excel["txns"][cand[0]]
            t.update(channel=x.get("channel"), description=x.get("description"),
                     merchant_category=x.get("merchant_category"), excel_row=x.get("excel_row"),
                     source="json+excel")
    for i, x in enumerate(excel["txns"]):
        if i not in used:
            out.append(dict(x, category=None, source="excel only"))
    return out, True


def load_map(path):
    """Mapping rows from a .csv or tab-separated (.tsv) file; the separator is read from the header."""
    rows = []
    if not path:
        return rows
    with open(path, newline="") as fh:
        header = fh.readline()
        fh.seek(0)
        delim = "\t" if "\t" in header else ","
        for r in csv.DictReader(fh, delimiter=delim):
            rows.append({k.strip(): (v or "").strip() for k, v in r.items() if k})
    return rows


def account_key(acc):
    d = acc.get("data", {}).get("account_details", {}) or {}
    rng = d.get("transaction_date_range") or {}
    return (str(d.get("bank", "")).lower(), str(d.get("account_number", "")), str(rng.get("from_date", "")))


def pair_sessions(old_docs, new_docs, mapping):
    """Return (pairs, unmatched). pair = (old_file, old_doc, new_file, new_doc, method)."""
    by_sid_old = {d.get("session_id"): (f, d) for f, d in old_docs}
    by_lid_old = {d.get("link_id"): (f, d) for f, d in old_docs}
    by_sid_new = {d.get("session_id"): (f, d) for f, d in new_docs}
    by_lid_new = {d.get("link_id"): (f, d) for f, d in new_docs}
    used_old, used_new, pairs = set(), set(), []

    for m in mapping:
        o = by_sid_old.get(m.get("old_session_id")) or by_lid_old.get(m.get("old_link_id"))
        n = by_sid_new.get(m.get("new_session_id")) or by_lid_new.get(m.get("new_link_id"))
        if o and n and o[0] not in used_old and n[0] not in used_new:
            pairs.append((o[0], o[1], n[0], n[1], "mapping"))
            used_old.add(o[0])
            used_new.add(n[0])

    def keys(doc):
        return {account_key(a) for a in doc.get("accounts", [])}

    new_index = defaultdict(list)
    for f, d in new_docs:
        if f in used_new:
            continue
        for k in keys(d):
            new_index[k].append((f, d))
    for f, d in old_docs:
        if f in used_old:
            continue
        for k in keys(d):
            cand = [c for c in new_index.get(k, []) if c[0] not in used_new]
            if cand:
                pairs.append((f, d, cand[0][0], cand[0][1], "auto"))
                used_old.add(f)
                used_new.add(cand[0][0])
                break

    unmatched = [("old", f, d) for f, d in old_docs if f not in used_old]
    unmatched += [("new", f, d) for f, d in new_docs if f not in used_new]
    return pairs, unmatched


# --------------------------------------------------------------------------- value classification


def is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


BLANK_STRINGS = {"", "not_available", "na", "n/a", "null", "none"}


def is_blank(v):
    return v is None or (isinstance(v, str) and v.strip().lower() in BLANK_STRINGS) or v == [] or v == {}


DATE_FORMATS = ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%d-%b-%y", "%d-%b-%Y", "%d/%m/%Y", "%d-%m-%Y")


def as_date(v):
    if not isinstance(v, str):
        return None
    for f in DATE_FORMATS:
        try:
            return datetime.strptime(v.strip(), f)
        except ValueError:
            pass
    return None


def as_number(v):
    if is_num(v):
        return float(v)
    if isinstance(v, str):
        try:
            return float(v.strip().replace(",", ""))
        except ValueError:
            return None
    return None


def classify(old, new):
    """Return (type, reason) for two differing scalars, or None if they are the same."""
    if old == new and type(old) is type(new):
        return None
    if is_num(old) and is_num(new):
        if float(old) == float(new):
            if old == 0 and math.copysign(1, float(old)) != math.copysign(1, float(new)):
                return ("cosmetic", "negative zero (-0.0) vs 0")
            return ("cosmetic", "same number, int vs float (%s vs %s)" % (old, new))
        gap = abs(float(old) - float(new))
        if gap < 1 or gap <= 1e-4 * max(abs(float(old)), abs(float(new))):
            return ("rounding", "rounding gap of %s" % round(gap, 4))
        return ("real", "")
    zeroish = lambda v: is_num(v) and float(v) == 0
    if (is_blank(old) and zeroish(new)) or (zeroish(old) and is_blank(new)):
        return ("null_vs_zero", "old %s, new %s (both mean nothing / zero)" % (fmt(old), fmt(new)))
    if isinstance(old, str) and isinstance(new, str):
        if old.strip().lower() == new.strip().lower():
            return ("cosmetic", "case or spaces only")
        do, dn = as_date(old), as_date(new)
        if do and dn:
            if do.date() == dn.date():
                return ("cosmetic", "date format changed (%s vs %s)" % (old, new))
            return ("real", "date differs: old %s, new %s" % (do.date(), dn.date()))
    if (isinstance(old, str) != isinstance(new, str)) and not is_blank(old) and not is_blank(new):
        a, b = as_number(old), as_number(new)
        if a is not None and b is not None and a == b:
            return ("cosmetic", "number stored as text on one side (%r vs %r)" % (old, new))
    if is_blank(old) and not is_blank(new):
        return ("real", "blank in old, filled in new")
    if not is_blank(old) and is_blank(new):
        return ("real", "filled in old, blank in new")
    if old == new:  # e.g. True vs 1
        return ("cosmetic", "same value, different type")
    return ("real", "")


def fmt(v):
    if v is None:
        return "None"
    if isinstance(v, str) and v == "":
        return "''"
    return str(v)


def delta(old, new):
    if is_num(old) and is_num(new):
        return round(float(new) - float(old), 4)
    return None


# --------------------------------------------------------------------------- transactions

UPI_RE = re.compile(r"From:([^/]+)/To:([^/]+)", re.I)


def txn_key(t):
    return (
        str(t.get("date", ""))[:10],
        round(float(t.get("amount") or 0), 2),
        str(t.get("transaction_type", "")).lower(),
        str(t.get("transaction_note", "")).strip(),
    )


def category_reason(old_cat, new_cat, note, label="category"):
    if is_blank(old_cat) and not is_blank(new_cat):
        return "real", "%s blank in old, new '%s'" % (label, new_cat)
    if is_blank(new_cat) and not is_blank(old_cat):
        return "real", "%s '%s' in old, blank in new" % (label, old_cat)
    old_cat, new_cat = old_cat or "", new_cat or ""
    if old_cat.strip().lower() == new_cat.strip().lower():
        return "cosmetic", "%s differs only in case/spaces" % label
    m = UPI_RE.search(note or "")
    if m:
        frm, to = m.group(1).strip().upper(), m.group(2).strip().upper()
        oc, nc = old_cat.upper(), new_cat.upper()
        if oc.endswith(frm) and nc.endswith(to):
            return "real", "%s: old took payee from 'From:' side (%s); new takes 'To:' side (%s)" % (label, frm, to)
        if oc.endswith(to) and nc.endswith(frm):
            return "real", "%s: new took payee from 'From:' side (%s); old takes 'To:' side (%s)" % (label, frm, to)
    return "real", "%s changed: '%s' -> '%s'" % (label, old_cat, new_cat)


def compare_transactions(old_txns, new_txns, both_excel=False):
    """Return list of per-transaction records."""
    new_pool = defaultdict(list)
    for i, t in enumerate(new_txns):
        new_pool[txn_key(t)].append(i)
    used_new = set()
    seen_old = Counter()
    records = []
    for i, o in enumerate(old_txns):
        k = txn_key(o)
        seen_old[k] += 1
        cand = [j for j in new_pool.get(k, []) if j not in used_new]
        # prefer the candidate with the same balance
        cand.sort(key=lambda j: 0 if new_txns[j].get("balance") == o.get("balance") else 1)
        if cand:
            j = cand[0]
            used_new.add(j)
            records.append(diff_txn(i, o, j, new_txns[j], both_excel))
        else:
            status = "duplicate_in_old" if seen_old[k] > 1 else "only_in_old"
            reason = ("old has this transaction %d times; new has it fewer times" % seen_old[k]
                      if status == "duplicate_in_old" else "transaction missing in new")
            if o.get("source") == "excel only":
                reason += " (row only in old Excel, not in old JSON)"
            records.append(base_record(i, o, None, None, status, ["presence"], reason))
    new_seen = Counter()
    for j, n in enumerate(new_txns):
        new_seen[txn_key(n)] += 1
        if j not in used_new:
            status = "duplicate_in_new" if new_seen[txn_key(n)] > 1 else "only_in_new"
            reason = ("transaction missing in old" if status == "only_in_new"
                      else "new has this transaction more times than old")
            if n.get("source") == "excel only":
                reason += " (row only in new Excel, not in new JSON)"
            records.append(base_record(None, None, j, n, status, ["presence"], reason))
    return records


def base_record(i, o, j, n, status, changed, reason):
    o, n = o or {}, n or {}
    return {
        "old_idx": i, "new_idx": j, "status": status,
        "date": (o.get("date") or n.get("date") or "")[:10],
        "type": o.get("transaction_type") or n.get("transaction_type"),
        "note": o.get("transaction_note") or n.get("transaction_note"),
        "old_amount": o.get("amount"), "new_amount": n.get("amount"),
        "old_balance": o.get("balance"), "new_balance": n.get("balance"),
        "old_category": o.get("category"), "new_category": n.get("category"),
        "old_description": o.get("description"), "new_description": n.get("description"),
        "old_merchant_category": o.get("merchant_category"), "new_merchant_category": n.get("merchant_category"),
        "old_channel": o.get("channel"), "new_channel": n.get("channel"),
        "old_source": o.get("source"), "new_source": n.get("source"),
        "old_excel_row": o.get("excel_row"), "new_excel_row": n.get("excel_row"),
        "old_datetime": o.get("date"), "new_datetime": n.get("date"),
        "changed": changed, "reason": reason, "minor": [],
    }


def diff_txn(i, o, j, n, both_excel=False):
    changed, reasons, minor = [], [], []
    for field in ("amount", "balance", "chq_num", "transaction_type"):
        c = classify(o.get(field), n.get(field))
        if c is None:
            continue
        if c[0] == "real":
            changed.append(field)
            reasons.append("%s %s -> %s" % (field, fmt(o.get(field)), fmt(n.get(field))))
        else:
            minor.append("%s: %s" % (field, re.sub(r" \(.*\)$", "", c[1])))
    if o.get("category") != n.get("category"):
        typ, r = category_reason(o.get("category"), n.get("category"), o.get("transaction_note"))
        (changed if typ == "real" else minor).append("category" if typ == "real" else r)
        if typ == "real":
            reasons.append(r)
    if both_excel and "excel" in str(o.get("source")) and "excel" in str(n.get("source")):
        for field, label in (("description", "description"), ("merchant_category", "merchant category"),
                             ("channel", "channel")):
            a, b = o.get(field), n.get(field)
            if a == b or (is_blank(a) and is_blank(b)):
                continue
            typ, r = category_reason(a, b, o.get("transaction_note"), label)
            if typ == "real":
                changed.append(field)
                reasons.append(r)
            else:
                minor.append(r)
    od, nd = str(o.get("date", "")), str(n.get("date", ""))
    if od != nd:
        if od[:10] == nd[:10] and nd[11:] in ("00:00:00", ""):
            minor.append("time dropped from date")
        elif od[:10] == nd[:10]:
            minor.append("time changed")
    if o.get("hash") != n.get("hash"):
        minor.append("hash recomputed")
    status = "changed" if changed else "same"
    rec = base_record(i, o, j, n, status, changed, "; ".join(reasons))
    rec["minor"] = minor
    return rec


# --------------------------------------------------------------------------- sections


def walk_diff(old, new, path, out):
    """Recursive diff of two JSON values; appends (path, old, new) for leaf differences."""
    if isinstance(old, dict) and isinstance(new, dict):
        for k in list(old) + [k for k in new if k not in old]:
            walk_diff(old.get(k, "<absent>"), new.get(k, "<absent>"), path + [str(k)], out)
    elif isinstance(old, list) and isinstance(new, list) and old and new and not any(
            isinstance(x, (dict, list)) for x in old + new):
        for idx in range(max(len(old), len(new))):
            a = old[idx] if idx < len(old) else "<absent>"
            b = new[idx] if idx < len(new) else "<absent>"
            walk_diff(a, b, path + [str(idx + 1) if path and path[0] == "eod_balances" else str(idx)], out)
    else:
        if old != new or type(old) is not type(new):
            out.append((path, old, new))


def top_txn_view(section):
    """top_credits_debits -> {(type, month): [short txn strings]} so list order doesn't matter."""
    view = {}
    for block in section or []:
        for month in block.get("data", []) or []:
            view[(block.get("type"), month.get("month"))] = [
                "%s | %.2f | %s" % (t.get("date"), float(t.get("amount") or 0), t.get("category"))
                for t in month.get("data", []) or []]
    return view


def session_context(od, nd):
    """Session-level facts used to explain aggregate differences."""
    ctx = {}
    ma = od.get("monthly_analysis", {}) or {}
    cnt = ma.get("cnt_transactions") or {}
    total = sum(v for v in cnt.values() if is_num(v))
    n_old = len(od.get("transactions", []) or [])
    if total and total > n_old:
        ctx["old_inflated"] = int(total - n_old)
    nmc = (nd.get("monthly_analysis", {}) or {}).get("cnt_transactions") or {}
    ntotal = sum(v for v in nmc.values() if is_num(v))
    n_new = len(nd.get("transactions", []) or [])
    if ntotal and ntotal > n_new:
        ctx["new_inflated"] = int(ntotal - n_new)
    op, np_ = od.get("predictors", {}) or {}, nd.get("predictors", {}) or {}
    a, b = as_date(str(op.get("statement_to_date"))), as_date(str(np_.get("statement_to_date")))
    if a and b and a.date() != b.date():
        ctx["stmt_end"] = (a.date(), b.date())
    return ctx


AGG_SECTIONS = ("monthly_analysis", "predictors", "eod_balances", "excel_overview")
MONTH_RE = re.compile(r"\b([A-Z][a-z]{2})-(\d{4}|\d{2})\b")


def month_of(path):
    """'Nov-2026' / 'Nov-26' anywhere in the path -> '2026-11', else None."""
    m = MONTH_RE.search("/".join(path))
    if not m:
        return None
    try:
        return datetime.strptime("%s-%s" % (m.group(1), m.group(2)[-2:]), "%b-%y").strftime("%Y-%m")
    except ValueError:
        return None


def explain_real(section, path, old, new, ctx, txn_changes):
    if old == "<absent>":
        return "field only in new"
    if new == "<absent>":
        return "field only in old"
    if section == "eod_balances" and len(path) > 2 and not is_blank(old) and new is None:
        return "new leaves this day blank (no carry-forward after last transaction)"
    if section == "eod_balances" and len(path) > 2 and old is None and not is_blank(new):
        return "old leaves this day blank"
    if is_blank(new):
        return "not populated in new"
    if is_blank(old):
        return "not populated in old"
    if section == "account_details":
        if any("statement" in p for p in path):
            return "statement id format changed"
        return "account detail changed"
    field = "/".join(path)
    if ctx.get("stmt_end") and re.search(r"gap|days_diff|statement_to", field):
        return "follows statement end date change (old %s, new %s)" % ctx["stmt_end"]
    if not (is_num(old) and is_num(new)) and not isinstance(old, list):
        return "value changed"
    if section in AGG_SECTIONS:
        mon = month_of(path)
        if ctx.get("dup_months") is not None and mon and mon not in ctx["dup_months"]:
            return ("unexplained (no duplicate rows in %s)" % mon) if ctx.get("old_inflated") else "unexplained"
        if ctx.get("old_inflated"):
            where = " in %s" % mon if mon else ""
            return ("old totals include %d duplicate transaction row(s)%s (legacy duplicate rows)"
                    % (ctx["old_inflated"], where))
        if ctx.get("new_inflated"):
            return "new aggregates include %d extra transaction(s)" % ctx["new_inflated"]
        if txn_changes:
            return "follows transaction-level changes (%s)" % txn_changes
        return "unexplained"
    return "unexplained"


SALARY_TXN_FIELDS = ("salary_month", "employer_name", "employer_credit_type", "confidence_level",
                     "channel", "description", "merchant_category", "category")


def salary_side(data, xl):
    """JSON salary_transactions enriched with the Excel Salary Profile rows (and vice versa)."""
    rows = [dict(t, source="json") for t in data.get("salary_transactions", []) or []]
    xrows = (xl or {}).get("salary") and xl["salary"]["txns"] or []
    pool = defaultdict(list)
    for i, t in enumerate(xrows):
        pool[txn_key(t)].append(i)
    used = set()
    for t in rows:
        cand = [i for i in pool.get(txn_key(t), []) if i not in used]
        if cand:
            used.add(cand[0])
            for k, v in xrows[cand[0]].items():
                if is_blank(t.get(k)) and not is_blank(v):
                    t[k] = v
            t["source"] = "json+excel"
    rows += [dict(x, source="excel only") for i, x in enumerate(xrows) if i not in used]
    return rows


def find_in(txns, t):
    k = txn_key(t)
    return next((x for x in txns if txn_key(x) == k), None)


def compare_salary(od, nd, oxl, nxl, otx, ntx):
    """Return (metric_rows, salary_txn_rows)."""
    osal, nsal = salary_side(od, oxl), salary_side(nd, nxl)
    o_by_month, n_by_month = Counter(), Counter()
    for t in osal:
        o_by_month[str(t.get("salary_month") or str(t.get("date"))[:7])] += 1
    for t in nsal:
        n_by_month[str(t.get("salary_month") or str(t.get("date"))[:7])] += 1

    # ---- metrics: Excel Salary Profile parameters + a few JSON facts, every value shown
    om = dict(((oxl or {}).get("salary") or {}).get("metrics") or {})
    nm = dict(((nxl or {}).get("salary") or {}).get("metrics") or {})
    om["JSON: salary_confidence"] = (od.get("account_details") or {}).get("salary_confidence")
    nm["JSON: salary_confidence"] = (nd.get("account_details") or {}).get("salary_confidence")
    om["JSON: salary transaction count"] = len(od.get("salary_transactions") or [])
    nm["JSON: salary transaction count"] = len(nd.get("salary_transactions") or [])
    om["JSON: salary total amount"] = round(sum(float(t.get("amount") or 0) for t in od.get("salary_transactions") or []), 2)
    nm["JSON: salary total amount"] = round(sum(float(t.get("amount") or 0) for t in nd.get("salary_transactions") or []), 2)
    metric_rows = []
    for label in list(om) + [k for k in nm if k not in om]:
        a, b = om.get(label, "<absent>"), nm.get(label, "<absent>")
        if isinstance(a, dict) or isinstance(b, dict):
            a = a if isinstance(a, dict) else {}
            b = b if isinstance(b, dict) else {}
            months = sorted(set(a) | set(b), key=lambda m: datetime.strptime(m, "%b-%Y"))
            pairs = [(m, a.get(m, "<absent>"), b.get(m, "<absent>")) for m in months]
        else:
            pairs = [("", a, b)]
        for month, x, y in pairs:
            if "<absent>" in (x, y) and is_blank(y if x == "<absent>" else x):
                c = ("cosmetic", "row label only in %s Excel; value blank" % ("new" if x == "<absent>" else "old"))
            else:
                c = classify(x, y) if "<absent>" not in (x, y) else ("real", "row only on one side")
            typ, reason = ("same", "") if c is None else c
            if typ == "real":
                mo = datetime.strptime(month, "%b-%Y").strftime("%b-%Y") if month else None
                oc, nc = (o_by_month[mo], n_by_month[mo]) if mo else (len(osal), len(nsal))
                if "<absent>" in (x, y):
                    reason = "metric only in %s Excel" % ("new" if x == "<absent>" else "old")
                elif oc != nc:
                    reason = "salary transactions%s: old %d, new %d" % (" in " + mo if mo else "", oc, nc)
                elif is_blank(y):
                    reason = "not populated in new"
                elif is_blank(x):
                    reason = "not populated in old"
                else:
                    reason = reason or "same salary transactions, value differs (see Salary Transactions)"
            metric_rows.append({"metric": label, "month": month, "old": x, "new": y,
                                "delta": delta(x, y), "type": typ, "reason": reason})

    # ---- salary transactions: matched old vs new
    rows = []
    pool = defaultdict(list)
    for j, t in enumerate(nsal):
        pool[txn_key(t)].append(j)
    used = set()

    def row(o, n, status, reason, changed=()):
        o, n = o or {}, n or {}
        r = {"status": status, "date": (o.get("date") or n.get("date") or "")[:10],
             "transaction_note": o.get("transaction_note") or n.get("transaction_note"),
             "old_amount": o.get("amount"), "new_amount": n.get("amount"),
             "changed_fields": ", ".join(changed), "reason": reason,
             "old_source": o.get("source"), "new_source": n.get("source")}
        for f in SALARY_TXN_FIELDS:
            r["old_" + f], r["new_" + f] = o.get(f), n.get(f)
        return r

    def why_missing(t, other_all, side):
        hit = find_in(other_all, t)
        if hit is None:
            return "transaction not present in %s at all" % side
        bits = ["%s '%s'" % (k, hit.get(k)) for k in ("category", "description", "channel")
                if not is_blank(hit.get(k))]
        return "%s has the transaction but did not tag it as salary (%s)" % (side, ", ".join(bits) or "no tags")

    for o in osal:
        cand = [j for j in pool.get(txn_key(o), []) if j not in used]
        if not cand:
            rows.append(row(o, find_in(ntx, o), "salary_only_in_old", why_missing(o, ntx, "new")))
            continue
        used.add(cand[0])
        n = nsal[cand[0]]
        changed, reasons = [], []
        for f in SALARY_TXN_FIELDS:
            a, b = o.get(f), n.get(f)
            if a == b or (is_blank(a) and is_blank(b)):
                continue
            if is_blank(a) or is_blank(b):
                # columns that exist on only one side (e.g. Employer Credit Type in new only) are info, not change
                if f in ("employer_credit_type", "confidence_level", "description", "merchant_category"):
                    continue
            c = classify(a, b)
            if c and c[0] == "real":
                changed.append(f)
                reasons.append("%s '%s' -> '%s'" % (f, fmt(a), fmt(b)))
        rows.append(row(o, n, "changed" if changed else "same", "; ".join(reasons), changed))
    for j, n in enumerate(nsal):
        if j not in used:
            rows.append(row(find_in(otx, n), n, "salary_only_in_new", why_missing(n, otx, "old")))
    return metric_rows, rows


# Same bank, different code in the new system: not a real difference. Add pairs as (old, new).
BANK_CODE_RENAMES = {("karur", "kvbl"), ("ausfbnk", "aubl")}


def compare_account(oacc, nacc, oxl=None, nxl=None):
    od, nd = oacc.get("data", {}), nacc.get("data", {})
    ctx = session_context(od, nd)
    otx, ohas = merge_excel(od.get("transactions", []) or [], oxl)
    ntx, nhas = merge_excel(nd.get("transactions", []) or [], nxl)
    if ohas:
        ctx["dup_months"] = {str(t.get("date"))[:7] for t in otx if t.get("source") == "excel only"}
    txn_records = compare_transactions(otx, ntx, ohas and nhas)
    txn_changes = ", ".join("%s %d" % kv for kv in Counter(
        r["status"] for r in txn_records if r["status"] != "same").items())
    field_rows = []

    for section in ("account_details", "monthly_analysis", "predictors", "eod_balances",
                    "fraud"):
        diffs = []
        walk_diff(od.get(section), nd.get(section), [section], diffs)
        for path, a, b in diffs:
            c = classify(a, b) if "<absent>" not in (a, b) else ("real", "")
            if c is None:
                continue
            typ, reason = c
            if path[-1] in ("bank", "bank_name") and (str(a).lower(), str(b).lower()) in BANK_CODE_RENAMES:
                typ, reason = "cosmetic", "bank code renamed in new system (%s -> %s)" % (a, b)
            if typ == "real":
                why = explain_real(section, path, a, b, ctx, txn_changes)
                reason = reason if (reason.startswith("date differs") and why == "value changed") else why
            field_rows.append({"section": section, "field": "/".join(path[1:]), "old": a, "new": b,
                               "delta": delta(a, b), "type": typ, "reason": reason})

    ov, nv = top_txn_view(od.get("top_credits_debits")), top_txn_view(nd.get("top_credits_debits"))
    for key in list(ov) + [k for k in nv if k not in ov]:
        a, b = ov.get(key, []), nv.get(key, [])
        if sorted(a) != sorted(b):
            strip = lambda xs: sorted(x.rsplit(" | ", 1)[0] for x in xs)
            if strip(a) == strip(b):
                why = "same transactions, only categories differ (see Transaction Diffs)"
            else:
                why = explain_real("monthly_analysis", ["x"], 1, 2, ctx, txn_changes).replace("aggregates", "top-5 list")
            field_rows.append({"section": "top_credits_debits", "field": "%s/%s" % key,
                               "old": "\n".join(a) or "(none)", "new": "\n".join(b) or "(none)",
                               "delta": None, "type": "real", "reason": why})
    if oxl and nxl:
        diffs = []
        walk_diff(oxl["overview"], nxl["overview"], ["excel_overview"], diffs)
        for path, a, b in diffs:
            c = classify(a, b) if "<absent>" not in (a, b) else ("real", "")
            if c is None:
                continue
            typ, reason = c
            if typ == "real":
                why = explain_real("excel_overview", path, a, b, ctx, txn_changes)
                reason = reason if (why == "value changed" and reason) else why
            field_rows.append({"section": "excel_overview", "field": "/".join(path[1:]), "old": a, "new": b,
                               "delta": delta(a, b), "type": typ, "reason": reason})
    sal_metrics, sal_txns = compare_salary(od, nd, oxl, nxl, otx, ntx)
    return field_rows, txn_records, ctx, sal_metrics, sal_txns
