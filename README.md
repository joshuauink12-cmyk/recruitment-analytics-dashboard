# Recruitment Analytics Dashboard

An interactive Excel portfolio project for a junior recruiter. It follows 500 fictional applications at a Netherlands-based international company from initial submission to signed contract during 2026.

[Download the Excel workbook](https://github.com/joshuauink12-cmyk/recruitment-analytics-dashboard/raw/refs/heads/development/Recruitment_Analytics_Dashboard.xlsx) · [Data dictionary](docs/data_dictionary.md) · [Synthetic CSV](data/recruitment_data.csv)

![Excel dashboard showing all 500 applications, 34 hires, monthly activity, hiring funnel and department results](docs/dashboard.png)

## Business questions

Which channels produce hires at a sustainable cost? Where do applicants leave the funnel? How long does hiring take, and how do results vary across departments? The workbook separates observed outcomes from recommendations that a recruiting team could test.

## Explore in Excel

1. Download the workbook above or open the XLSX file on GitHub and select **Download raw file**. Open it in Microsoft Excel. Python and macros are unnecessary for viewing.
2. On **Dashboard**, select a green cell and click the arrow. Combine recruiter, recruitment source, department and application month. Set all four to **All** to reset.
3. Try **Eva Maas**, **Company Website**, **Sales** and **January**. Three applications match and one became a hire. The monthly chart places hires in the month the contract was signed, even when the application arrived earlier.
4. Choose **All** for recruitment source to compare all five channels in **Source Analysis**. Read **Insights and Recommendations** for five full-year observations and suggested actions.
5. Inspect **KPI Calculations** for formulas and recruiter ID mappings. **Raw Data** holds the original fields and a selection flag. Sorting or filtering that table only changes the table view. **User Guide** explains each measure.

## Full-year results

| KPI | Calculation | Result |
|---|---|---:|
| Applications | Submitted records | 500 |
| Hires | Signed contracts | 34 |
| Hire rate | 34 hires / 500 applications | 6.8% |
| Interview to offer | 43 offers / 130 interviews | 33.1% |
| Offer acceptance | 34 accepted / 43 recorded decisions | 79.1% |
| Mean time to hire | 952 calendar days / 34 hires | 28.0 days |
| Recruitment spend | Sum across all outcomes | €58,405.72 |
| Cost per hire | Total spend / completed hires | €1,717.82 |

A dash means the denominator is zero. An offer awaiting a decision does not enter the acceptance rate.

## Findings and next steps

- **Volume and conversion.** LinkedIn contributed the most applications (163), while the company website generated the most hires (10). Compare similar roles before reallocating spend.
- **Funnel.** Of 321 screened applicants, 130 reached interview and 43 received offers. Interview to offer had the lowest progression rate. Review how screening criteria align with interview scorecards.
- **Cost.** Agency hires averaged €7,242.56 against €623.80 through the website. Agency fees are built into the simulation. Check role difficulty and time saved before judging value.

## Reproduce the project

Use Python 3.12. pandas and NumPy handle the data, XlsxWriter creates the workbook, and Python's unittest and XML libraries check the output. Run these commands in a terminal.

```bash
git clone --branch development --single-branch https://github.com/joshuauink12-cmyk/recruitment-analytics-dashboard.git
cd recruitment-analytics-dashboard
python -m pip install -r requirements.txt
python scripts/build_dashboard.py
python -m unittest discover -s tests -v
```

Close the workbook first. The build reads the committed CSV and replaces the XLSX in the project root. To regenerate the same CSV first, run `python scripts/generate_data.py` with the pinned packages. The generator uses seed 20261231. The preview is a rendered snapshot.

## Validation and limitations

- The automated suite checks data consistency, reproducibility, filter references, source metrics, worksheet structure, chart caches and KPI values. Additional LibreOffice Calc recalculation checks covered all records, four simultaneous filters, zero hires and zero matches.
- The Phase 3 workbook has not been tested in desktop Microsoft Excel. Dropdown arrows, chart spacing and print layout may vary by viewer. A static preview cannot apply filters.
- All applicant IDs, recruiter names, costs and outcomes are synthetic. These results do not describe the Dutch labour market. Fees and progression probabilities reflect simulation choices.
- The snapshot ends on 31 December 2026 with 11 active cases. Recent applications had less time to progress. Small samples and different role mixes limit comparisons. No retention or quality-of-hire data is available.
- The build targets the supplied 2026 cohort. The findings cover the full year and remain fixed when filters change. Rebuild after changing source data and review the assumptions before adapting the project to another dataset.
