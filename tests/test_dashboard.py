"""Audit the delivered Excel package without requiring Excel or extra dependencies."""
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pandas as pd

from scripts.build_dashboard import OUT, ROOT


class DashboardTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with ZipFile(OUT) as archive:
            cls.sheets = [ET.fromstring(archive.read(f"xl/worksheets/sheet{i}.xml"))
                          for i in range(1, 4)]
            cls.charts = [ET.fromstring(archive.read(f"xl/charts/chart{i}.xml"))
                          for i in range(1, 5)]
            cls.table = ET.fromstring(archive.read("xl/tables/table1.xml"))
        cls.df = pd.read_csv(ROOT / "data/recruitment_data.csv")

    def test_controls(self):
        dashboard, raw, _ = self.sheets
        self.assertEqual({v.get("sqref") for v in dashboard.findall(".//{*}dataValidation")},
                         {"A4", "F4", "K4", "P4"})
        self.assertEqual(self.table.get("ref"), "A1:S501")
        self.assertIsNotNone(self.table.find("{*}autoFilter"))
        self.assertEqual(raw.find(".//{*}pane").get("ySplit"), "1")
        self.assertEqual(len(raw.findall(".//{*}f")), 500)
        for chart in self.charts:
            self.assertIsNotNone(chart.find(".//{*}numCache/{*}pt"))
        for sheet in self.sheets:
            self.assertFalse(sheet.findall('.//{*}c[@t="e"]'))

    def test_card_values(self):
        d = self.df
        hired = d[d["Application Status"] == "Hired"]
        decisions = d.dropna(subset=["Offer Decision Date"])
        spend = d["Recruitment Cost (EUR)"].sum()
        expected = [len(d), len(hired), len(hired)/len(d),
                    d["Offer Date"].count()/d["Interview Date"].count(),
                    (decisions["Application Status"] != "Offer Declined").mean(),
                    hired["Time to Hire (Days)"].mean(), spend, spend/len(hired)]
        for address, target in zip("A6 F6 K6 P6 A8 F8 K8 P8".split(), expected):
            cell = self.sheets[0].find(f'.//{{*}}c[@r="{address}"]')
            self.assertIn("KPI Calculations", cell.findtext("{*}f"))
            self.assertAlmostEqual(float(cell.findtext("{*}v")), target)

    def test_portfolio_sheets_and_references(self):
        with ZipFile(OUT) as archive:
            root = ET.fromstring(archive.read("xl/workbook.xml"))
            names = [s.get("name") for s in root.findall(".//{*}sheet")]
            self.assertEqual(names, ["Dashboard", "Raw Data", "KPI Calculations",
                                     "Source Analysis", "Insights and Recommendations", "User Guide"])
            for path in archive.namelist():
                if path.endswith(".xml"):
                    self.assertNotIn(b"#REF!", archive.read(path))
            for chart in self.charts:
                for link in chart.findall(".//{*}f"):
                    self.assertIn("KPI Calculations", link.text)

    def test_selection_logic(self):
        dashboard, raw, calc = self.sheets
        lists = {v.get("sqref"): v.findtext("{*}formula1").strip('"').split(",")
                 for v in dashboard.findall(".//{*}dataValidation")}
        for c, count in zip(("A4", "F4", "K4", "P4"), (5, 5, 6, 12)):
            self.assertEqual(lists[c][0], "All")
            self.assertEqual(len(set(lists[c])), count + 1)
        self.assertFalse(set(lists["A4"]) & set(self.df.Recruiter))
        for cell, key in [("B44", "Dashboard!A4"), ("E44", "Dashboard!P4")]:
            self.assertIn(key, calc.find(f'.//{{*}}c[@r="{cell}"]').findtext("{*}f"))
        for formula in raw.findall(".//{*}f"):
            for key in ("$B$44", "$F$4", "$K$4", "$E$44", "MONTH("):
                self.assertIn(key, formula.text)

    def test_source_metrics(self):
        with ZipFile(OUT) as archive:
            sheet = ET.fromstring(archive.read("xl/worksheets/sheet4.xml"))
        groups = list(self.df.groupby("Recruitment Source")) + [("Total", self.df)]
        for row, (_, data) in enumerate(groups, 5):
            n = data["Hire Date"].count()
            decisions = data.dropna(subset=["Offer Decision Date"])
            spend = data["Recruitment Cost (EUR)"].sum()
            values = [len(data), data["Screening Date"].count(), data["Interview Date"].count(),
                      data["Offer Date"].count(), n, n/len(data),
                      decisions["Application Status"].ne("Offer Declined").mean(),
                      data["Time to Hire (Days)"].mean(), spend, spend/n]
            for col, expected in zip("BCDEFGHIJK", values):
                cell = sheet.find(f'.//{{*}}c[@r="{col}{row}"]')
                self.assertAlmostEqual(float(cell.findtext("{*}v")), expected)
                if col in "GHIK":
                    self.assertTrue(cell.findtext("{*}f").startswith("IF("))
                if col in "BCDEFJ":
                    self.assertIn("$S$2:$S$501", cell.findtext("{*}f"))
