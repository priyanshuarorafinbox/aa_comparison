"""Offline smoke tests: synthetic data only (no customer data), S3 replaced by a fake client.

Run: python -m unittest discover -s tests
"""
import json
import os
import shutil
import tempfile
import unittest
from unittest import mock

from openpyxl import load_workbook

from aa_compare import cli
from aa_compare import s3 as s3io


def doc(session, txns):
    return {"session_id": session, "link_id": "link-" + session, "accounts": [{"data": {
        "account_details": {"bank": "TESTBANK", "account_number": "XX1234",
                            "transaction_date_range": {"from_date": "2026-01-01"}},
        "transactions": txns,
        "monthly_analysis": {"cnt_transactions": {"Jan-2026": len(txns)}},
    }}]}


def txn(amount, cat, bal):
    return {"date": "2026-01-05 00:00:00", "amount": amount, "transaction_type": "debit",
            "transaction_note": "UPI/TEST", "category": cat, "balance": bal}


class FakeS3:
    """Serves files from a local folder laid out as <root>/<bucket>/<key>."""

    def __init__(self, root):
        self.root, self.uploads, self.downloads = root, [], 0

    def get_paginator(self, _name):
        fake = self

        class P:
            def paginate(self, Bucket, Prefix):
                base = os.path.join(fake.root, Bucket)
                keys = sorted(os.path.relpath(os.path.join(r, n), base)
                              for r, _d, ns in os.walk(base) for n in ns)
                yield {"Contents": [{"Key": k, "Size": os.path.getsize(os.path.join(base, k))}
                                    for k in keys if k.startswith(Prefix)]}
        return P()

    def download_file(self, bucket, key, dest):
        self.downloads += 1
        shutil.copy(os.path.join(self.root, bucket, key), dest)

    def upload_file(self, local, bucket, key):
        self.uploads.append((bucket, key, os.path.getsize(local)))


class SmokeTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.tmp)
        b = os.path.join(self.tmp, "bucket", "bucket")
        for side, sid, txns in (("old", "s-old", [txn(100, "Food", 900), txn(50, "Fuel", 850)]),
                                ("new", "s-new", [txn(100.0, "Food", 900), txn(50, "Travel", 850)])):
            os.makedirs(os.path.join(b, side, sid))
            with open(os.path.join(b, side, sid, "insights.json"), "w") as fh:
                json.dump(doc(sid, txns), fh)
        # mapping in the teammate's manifest format: tab-separated, with a status column
        with open(os.path.join(b, "map.csv"), "w") as fh:
            fh.write("old_session_id\tnew_session_id\taccount_idx\tstatus\n"
                     "s-old\ts-new\t0\tok\ns-gone\t\t\tno_xml\n")
        # new pipeline run metadata next to the insights: must not be read as an insights output
        with open(os.path.join(b, "new", "s-new", "session.json"), "w") as fh:
            json.dump({"session_id": "s-new", "client_reference": "s-old",
                       "accounts": [{"account": {"masked_number": "XX1234"}}]}, fh)
        os.makedirs(os.path.join(b, "old", "s-gone"))
        with open(os.path.join(b, "old", "s-gone", "insights.json"), "w") as fh:
            json.dump(dict(doc("s-gone", [txn(1, "Food", 1)]), accounts=[{"data": {"account_details": {
                "bank": "OTHERBANK", "account_number": "YY9", "transaction_date_range": {}}}}]), fh)
        self.fake = FakeS3(os.path.join(self.tmp, "bucket"))

    def test_s3_end_to_end(self):
        cache = os.path.join(self.tmp, "cache")
        with mock.patch.object(s3io, "client", return_value=self.fake):
            cli.main(["--old", "s3://bucket/old/", "--new", "s3://bucket/new",
                      "--map", "s3://bucket/map.csv", "--out", os.path.join(self.tmp, "out"),
                      "--upload", "s3://bucket/reports/", "--cache-dir", cache])
        self.assertEqual(sorted(k for _b, k, _s in self.fake.uploads),
                         ["reports/sessions/s-old__s-new.xlsx", "reports/summary.xlsx", "reports/tracker.xlsx"])
        out = os.path.join(self.tmp, "out")
        wb = load_workbook(os.path.join(out, "sessions", "s-old__s-new.xlsx"), read_only=True)
        self.assertIn("Field Diffs", wb.sheetnames)
        wb = load_workbook(os.path.join(out, "summary.xlsx"), read_only=True)
        rows = list(wb["Summary"].iter_rows(values_only=True))
        s = dict(zip(rows[0], rows[1]))
        self.assertEqual((s["match"], s["txn_same"], s["txn_changed"], s["txn_category_changed"]),
                         ("mapping", 1, 1, 1))
        self.assertEqual(s["report_file"], "sessions/s-old__s-new.xlsx")
        tracker = list(load_workbook(os.path.join(out, "tracker.xlsx")).active.iter_rows(values_only=True))
        self.assertEqual(tracker[1][:3] + tracker[1][4:6], (1, "testbank", "s-old", "Pending", None))
        self.assertEqual(tracker[1][6:9], ("none", 0, 0))
        unmatched = list(wb["Unmatched"].iter_rows(values_only=True))
        self.assertEqual([(r[0], r[2], r[-1]) for r in unmatched[1:]], [("old", "s-gone", "no_xml")])

        # second fetch hits the cache: nothing downloaded again
        before = self.fake.downloads
        s3io.fetch("s3://bucket/old/", os.path.join(cache, "old"), self.fake)
        self.assertEqual(self.fake.downloads, before)

    def test_split(self):
        self.assertEqual(s3io.split("s3://b/a/c.json"), ("b", "a/c.json"))
        self.assertEqual(s3io.split("s3://b"), ("b", ""))


if __name__ == "__main__":
    unittest.main()
