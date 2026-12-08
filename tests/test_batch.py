import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from test_studio import Workbook, workbook, run_pair


class Batch(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.a, self.b = (self.root / n for n in ("a.csv","b.csv"))
        self.a.write_bytes(b"id,value\n01,1\n")
        self.b.write_bytes(b"id,value\n01,2\n")
        self.out = self.root / "result"

    def batch(self, *args):
        return subprocess.run([sys.executable,"-B","-m","tablediff_studio","diff",
                               self.a,self.b,"--out",self.out,*args], capture_output=True).returncode

    def test_change_returns_two(self):
        self.assertEqual(self.batch("--fail-on-diff"),2)
        self.assertTrue((self.out/"summary.json").exists())

    def test_identical_returns_zero(self):
        self.b.write_bytes(self.a.read_bytes())
        self.assertEqual(self.batch("--fail-on-diff"),0)

    def test_explicit_plan(self):
        self.assertEqual(self.batch("--keys","id","--metrics","value"),0)
        self.assertEqual(json.loads((self.out/"summary.json").read_bytes())["counts"]["modified"],1)

    def test_csv_output(self):
        self.assertEqual(self.batch(),0)
        self.assertIn("Modified",(self.out/"diff_detail.csv").read_text("utf-8-sig"))

    def test_printable_output(self):
        self.assertEqual(self.batch(),0)
        self.assertIn("SHA-256",(self.out/"audit_report.html").read_text("utf8"))

    def test_no_clobber(self):
        self.out.mkdir()
        self.out.joinpath("summary.json").write_bytes(b"prior")
        self.assertEqual(self.batch(),1)
        self.assertEqual(self.out.joinpath("summary.json").read_bytes(),b"prior")

    def test_bad_metric(self):
        self.assertEqual(self.batch("--metrics","absent"),1)
        self.assertFalse(self.out.exists())

    def test_key_metric_overlap(self):
        self.assertEqual(self.batch("--metrics","id","--keys","id"),1)

    def test_missing_source(self):
        self.a.unlink()
        self.assertEqual(self.batch(),1)

    def test_reject_sheet_on_csv(self):
        self.assertEqual(self.batch("--current-sheet","Plan"),1)

    @unittest.skipUnless(Workbook, "Excel extra required")
    def test_two_selected_sheets(self):
        self.a = self.a.with_suffix(".xlsx")
        self.b = self.b.with_suffix(".xlsx")
        for p in (self.a,self.b):
            p.write_bytes(workbook())
        self.assertEqual(self.batch("--baseline-sheet","Plan","--current-sheet","Plan","--fail-on-diff"),0)
        self.assertTrue((self.out/"diff_audit.xlsx").exists())

    def test_empty_metric_selection(self):
        self.assertEqual(self.batch("--keys","id","--metrics"),0)
        self.assertEqual(json.loads((self.out/"summary.json").read_bytes())["metrics"],[])

    def test_twenty_thousand_keys(self):
        raw = ("id,amount,note\n" + "".join(f"{i},1,garden\n" for i in range(20000))).encode()
        result = run_pair(raw,raw.replace(b"19999,1,",b"19999,2,"))
        self.assertEqual(result["counts"]["unchanged"],19999)
        self.assertEqual(result["detail"][0]["key"],["19999"])
