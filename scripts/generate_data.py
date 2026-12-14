"""Generate the fictional 2026 Dutch recruitment cohort."""
from pathlib import Path

import numpy as np
import pandas as pd

OUTPUT = Path(__file__).resolve().parents[1] / "data/recruitment_data.csv"
SEED = 20261231
CUTOFF = np.datetime64("2026-12-31")
HOLIDAYS = ["2026-01-01", "2026-04-06", "2026-04-27", "2026-05-05",
            "2026-05-14", "2026-05-25", "2026-12-25"]
# Department, position, recruiter code, relative demand
JOBS = [
    ("Engineering", "Software Engineer", "R01", 11),
    ("Engineering", "Cloud Engineer", "R01", 6),
    ("Finance", "Financial Analyst", "R02", 6),
    ("People", "Talent Acquisition Coordinator", "R02", 4),
    ("Operations", "Logistics Planner", "R03", 12),
    ("Operations", "Warehouse Associate", "R03", 16),
    ("Sales", "Account Executive DACH", "R04", 9),
    ("Sales", "Sales Representative Benelux", "R04", 10),
    ("Customer Support", "Spanish Support Specialist", "R05", 14),
    ("Customer Support", "French Support Specialist", "R05", 12),
]
# Share, relative screening success, per-application spend, hire fee (EUR)
SOURCES = {
    "LinkedIn": (.32, 1.0, 40, 0),
    "Indeed": (.23, .9, 24, 0),
    "Employee Referrals": (.12, 1.35, 0, 1200),
    "Company Website": (.25, .95, 5, 0),
    "Recruitment Agencies": (.08, 1.45, 0, 6500),
}
DATES = ["Application Date", "Screening Date", "Interview Date", "Offer Date",
         "Offer Decision Date", "Hire Date"]
STAGES = ["Applied", "Screening", "Interview", "Offer", "Offer Accepted", "Hired"]
REASONS = [
    ("Missing required experience", "Language requirement unmet"),
    ("Skills mismatch", "Availability mismatch"),
    ("Assessment below threshold", "Another candidate selected"),
]


def simulate(rng, applied, source):
    _, quality, spend, fee = SOURCES[source]
    dates = [applied]
    status, reason = "Active", ""
    # Each step requires a completed previous milestone.
    for step, (low, high) in enumerate([(1, 6), (3, 10), (2, 8), (1, 6), (1, 4)]):
        day = np.busday_offset(dates[-1], int(rng.integers(low, high + 1)),
                               roll="forward", holidays=HOLIDAYS)
        if day > CUTOFF:
            break
        if step < 3:
            if rng.random() < (.055, .11, .08)[step]:
                status = "Withdrawn"
                break
            if rng.random() >= (.64 * quality, .49, .32)[step]:
                status, reason = "Rejected", rng.choice(REASONS[step])
                break
        dates.append(day)
        spend += (22, 115, 40, 0, fee)[step]
        if step == 3 and rng.random() < .23:
            status = "Offer Declined"
            break
        if step == 4:
            status = "Hired"

    stage = "Offer" if status == "Offer Declined" else STAGES[len(dates) - 1]
    duration = int((dates[-1] - applied).astype(int)) if status == "Hired" else None
    return [*map(str, dates), *([""] * (6 - len(dates))), stage, status, reason,
            round(spend * rng.uniform(.9, 1.1), 2), duration]


def generate():
    rng = np.random.default_rng(SEED)
    days = np.arange(np.datetime64("2026-01-01"), CUTOFF + 1)
    weights = np.where(np.is_busday(days, holidays=HOLIDAYS), 1., .42)
    weights *= np.array([1.2, 1, 1.1, 1, 1, 1, .8, .75, 1.25, 1.1, 1, .8])[
        days.astype("datetime64[M]").astype(int) % 12]
    rows = []
    for i, day in enumerate(sorted(rng.choice(days, 500, p=weights / weights.sum())), 1):
        job = rng.choice(len(JOBS), p=[j[3] / 100 for j in JOBS])
        department, title, recruiter, _ = JOBS[job]
        source = rng.choice(list(SOURCES), p=[s[0] for s in SOURCES.values()])
        rows.append([f"C{i:04}", f"A{i:04}", f"NL-{job+1:02}", title, department,
                     recruiter, source, *simulate(rng, day, source)])
    frame = pd.DataFrame(rows, columns=[
        "Candidate ID", "Application ID", "Job ID", "Job Title", "Department",
        "Recruiter", "Recruitment Source", *DATES, "Current Stage", "Application Status",
        "Rejection Reason", "Recruitment Cost (EUR)", "Time to Hire (Days)"])
    return frame.astype({"Time to Hire (Days)": "Int64"})


if __name__ == "__main__":
    OUTPUT.parent.mkdir(exist_ok=True)
    generate().to_csv(OUTPUT, index=False, float_format="%.2f", lineterminator="\n")
