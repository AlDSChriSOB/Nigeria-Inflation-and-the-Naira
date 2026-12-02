import json
from pathlib import Path
from unittest import TestCase
from run import render,parse_fx
class Check(TestCase):
 def test_published_release(self):
  root=Path(__file__).parent
  d=json.loads((root/"report.json").read_text())
  self.assertEqual(len(d["rows"]),22)
  self.assertEqual(d["analysis"]["matched_months"],22)
  self.assertEqual(d["analysis"]["months_with_mom_changes"],21)
  self.assertAlmostEqual(d["rows"][-1]["headline_yoy_pct"],14.062538,places=6)
  self.assertIsNone(d["rows"][0]["nfem_mom_pct"])
  self.assertEqual((root/"index.html").read_text(),render(d))
 def test_incomplete_fx_month_is_missing(self):
  raw=b'[{"ratedate":"January-02-2025","weightedAvgRate":"1520.000"}]'
  self.assertEqual(parse_fx(raw),{})
