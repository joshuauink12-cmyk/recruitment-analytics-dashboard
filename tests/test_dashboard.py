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
                         {"D4", "L4"})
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
