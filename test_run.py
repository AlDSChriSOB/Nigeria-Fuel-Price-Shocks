import csv,json
from pathlib import Path
from unittest import TestCase
from run import render
class Check(TestCase):
 def test_published_release(self):
  root=Path(__file__).parent
  d=json.loads((root/"report.json").read_text())
  self.assertEqual(len(d["rows"]),9)
  self.assertEqual(len(d["sources"]),16)
  r={x["month"]:x for x in d["rows"]}["2026-03"]
  self.assertAlmostEqual(r["petrol"],1288.5421,places=4)
  self.assertAlmostEqual(r["urban_bus"],1373.48859,places=4)
  self.assertGreater(r["petrol_mom_pct"],22)
  self.assertEqual((root/"index.html").read_text(),render(d))
  with (root/"observations.csv").open() as f:self.assertEqual(len(list(csv.DictReader(f))),9)
