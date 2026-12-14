# Recruitment data dictionary

The snapshot covers 1 January through 31 December 2026 at a fictional international logistics and technology company based in the Netherlands. All records are synthetic. Each row represents one application from a distinct candidate. Job IDs represent recurring positions with multiple openings.

## Reproduce the dataset

Use Python 3.11 or 3.12 in a virtual environment. From the repository root run

```sh
python -m pip install -r requirements.txt
python scripts/generate_data.py
python -m unittest discover -s tests -v
```

NumPy seed 20261231 controls all draws. The generator replaces the UTF-8 CSV using ISO dates, decimal points and LF line endings. Blank dates indicate milestones that have not occurred by the reporting date.

| Field | Definition |
|---|---|
| Candidate ID | Unique fictional candidate code. |
| Application ID | Unique application key used for funnel counts. |
| Job ID | Dutch position code shared by applications for the same role. |
| Job Title | Position applied for. |
| Department | Business unit responsible for the position. |
| Recruiter | Fictional recruiter code assigned by position. |
| Recruitment Source | LinkedIn, Indeed, Employee Referrals, Company Website or Recruitment Agencies. |
| Application Date | Submission date, including possible weekend submissions. |
| Screening Date | Recruiter screening completed after initial CV review. |
| Interview Date | First completed formal interview. |
| Offer Date | Written offer issued. |
| Offer Decision Date | Candidate accepted or declined the offer. |
| Hire Date | Contract finalized after acceptance. This can precede the first working day. |
| Current Stage | Last milestone reached. Declined offers remain at Offer. |
| Application Status | Active, Rejected, Withdrawn, Offer Declined or Hired. |
| Rejection Reason | Employer decision category for rejected applications only. |
| Recruitment Cost (EUR) | Estimated cumulative spend per application, rounded to cents. |
| Time to Hire (Days) | Calendar days from application to contract finalization, blank for all other outcomes. |

## Assumptions for analysis

Applications vary by month and weekday. Follow-up milestones use business days excluding selected company closure dates. Role demand and source mix are weighted. Screening probability varies by source. Later conversions and withdrawals are simulated at each step. These assumptions illustrate a funnel and do not estimate market performance.

Rejection or withdrawal can occur after application, screening or interview. Active applications await the next event at year-end, potentially including contract completion after acceptance. Do not count active applications as losses. For offer acceptance, divide accepted decisions by all recorded decisions. Exclude pending offers.

Costs include channel spend, EUR 22 per screening, EUR 115 per interview and EUR 40 per offer. Hires add EUR 1,200 for referrals or EUR 6,500 for agencies. A random adjustment of up to 10% applies to each total. For cohort cost per hire, divide spend across all applications by completed hires. Late-year cohorts have less time to convert.
