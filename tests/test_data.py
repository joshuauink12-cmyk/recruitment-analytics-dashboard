import unittest

import numpy as np
import pandas as pd

from scripts.generate_data import DATES, JOBS, OUTPUT, SOURCES, generate


class RecruitmentTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.df = pd.read_csv(OUTPUT)
        cls.dates = cls.df[DATES].apply(pd.to_datetime, format="%Y-%m-%d")

    def test_reproducibility(self):
        csv = generate().to_csv(index=False, float_format="%.2f", lineterminator="\n")
        self.assertEqual(OUTPUT.read_bytes(), csv.encode())

    def test_population(self):
        d = self.df
        self.assertEqual(d.shape, (500, 18))
        self.assertFalse(d.iloc[:, :8].isna().any().any())
        for field in ("Candidate ID", "Application ID"):
            self.assertTrue(d[field].is_unique)
        self.assertEqual(set(self.dates.iloc[:, 0].dt.month), set(range(1, 13)))
        self.assertEqual(set(d["Recruitment Source"]), set(SOURCES))
        roles = d[["Job ID", "Department", "Job Title", "Recruiter"]]
        self.assertEqual(set(roles.itertuples(index=False, name=None)),
                         {(f"NL-{i:02}", *job[:3]) for i, job in enumerate(JOBS, 1)})

    def test_chronology(self):
        for i, col in enumerate(DATES):
            dates = self.dates[col].dropna()
            self.assertTrue(dates.dt.year.eq(2026).all())
            if i:
                self.assertTrue((dates > self.dates.loc[dates.index, DATES[i-1]]).all())
                self.assertTrue(dates.dt.weekday.lt(5).all())

    def test_outcomes(self):
        early = {1: "Applied", 2: "Screening", 3: "Interview"}
        allowed = {"Rejected": early, "Withdrawn": early, "Offer Declined": {5: "Offer"},
                   "Active": {**early, 4: "Offer", 5: "Offer Accepted"}, "Hired": {6: "Hired"}}
        status = self.df["Application Status"]
        self.assertEqual(set(status), set(allowed))
        for s, stage, n in zip(status, self.df["Current Stage"], self.dates.count(axis=1)):
            self.assertEqual(stage, allowed[s].get(n))
        self.assertTrue(self.df["Rejection Reason"].notna().eq(status == "Rejected").all())

    def test_metrics(self):
        cost = self.df["Recruitment Cost (EUR)"]
        self.assertTrue((np.isfinite(cost) & (cost >= 0)).all())
        elapsed = (self.dates["Hire Date"] - self.dates["Application Date"]).dt.days
        pd.testing.assert_series_equal(self.df["Time to Hire (Days)"], elapsed, check_names=False)

    def test_funnel(self):
        for rate, (low, high) in zip(self.dates.count().iloc[1:] / len(self.df),
                                     [(.45, .8), (.15, .4), (.05, .16), (.03, .16), (.02, .12)]):
            self.assertTrue(low <= rate <= high)


if __name__ == "__main__":
    unittest.main()
