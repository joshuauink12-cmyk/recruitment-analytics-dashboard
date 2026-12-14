"""Build the Excel portfolio from the committed cohort. Run from any directory."""
from pathlib import Path

import pandas as pd
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name as col

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "Recruitment_Analytics_Dashboard.xlsx"
NAVY, TEAL, BLUE, GREY = "#132D45", "#00796E", "#3976BA", "#536B80"
ICE, PALE, WHITE = "#EEF3F8", "#DDF5EF", "#FFFFFF"
NUM, EUR, PCT = "#,##0", '"€"#,##0.00', "0.0%"


def build():
    df = pd.read_csv(ROOT / "data/recruitment_data.csv", parse_dates=list(range(7, 13)))
    n = len(df)
    sources = sorted(df["Recruitment Source"].unique())
    names = dict(zip(sorted(df.Recruiter.unique()), [
        "Lotte Bos", "Samira Noor", "Milan Vos", "Eva Maas", "Leo Silva"]))
    months = pd.date_range("2026-01-01", periods=12, freq="MS").strftime("%B").tolist()
    departments = sorted(df.Department.unique())
    hires = df.dropna(subset=["Hire Date"])
    with xlsxwriter.Workbook(OUT) as book:
        dash, raw, calc = [book.add_worksheet(x) for x in
                           ("Dashboard", "Raw Data", "KPI Calculations")]
        source, insights, guide = [book.add_worksheet(x) for x in
                                   ("Source Analysis", "Insights and Recommendations", "User Guide")]
        for sheet, color in zip((dash, raw, calc, source, insights, guide),
                                (TEAL, GREY, BLUE, TEAL, BLUE, GREY)):
            sheet.hide_gridlines(2)
            sheet.set_tab_color(color)
            sheet.set_landscape()
            sheet.set_paper(8)
            sheet.set_margins(.25, .25, .3, .3)
            sheet.fit_to_pages(1, 0 if sheet == raw else 1)

        def fmt(bg=WHITE, fg=NAVY, size=10, bold=False, align="left", number=NUM):
            return book.add_format(dict(font_name="Calibri", font_size=size, bold=bold,
                                        font_color=fg, bg_color=bg, align=align,
                                        valign="vcenter", indent=int(align != "center"),
                                        num_format=number))

        title = fmt(NAVY, WHITE, 18, True)
        band = fmt(NAVY, WHITE, 10, True)
        label = fmt(ICE, GREY, 10, True)
        hint = fmt(WHITE, GREY)
        pick = fmt(PALE, TEAL, 11, True)
        text = fmt()
        numbers = {f: fmt(WHITE, NAVY, 10, False, "right", f)
                   for f in (NUM, EUR, PCT, "0.0")}
        raw.freeze_panes(1, 2)
        raw.repeat_rows(0)
        raw.set_zoom(85)
        raw.set_row(0, 29)
        widths = [19, 19, 14, 35, 23, 16, 26, 21, 21, 21, 18, 24, 17,
                  21, 23, 35, 27, 24, 18]
        for j, width in enumerate(widths):
            raw.set_column(j, j, width)
        date = book.add_format({"num_format": "dd mmm yyyy"})
        cash = book.add_format({"num_format": EUR})
        raw.add_table(0, 0, n, 18, {"name": "Applications", "style": "Table Style Medium 2",
                                     "columns": [{"header": h} for h in [*df, "In selection"]]})
        for i, row in enumerate(df.itertuples(index=False, name=None), 1):
            for j, value in enumerate(row):
                if pd.notna(value):
                    raw.write(i, j, value, date if 7 <= j <= 12 else cash if j == 16 else None)
            r = i + 1
            # Keep original recruiter IDs in the source table. Resolve selectors once.
            raw.write_formula(i, 18,
                f"=--AND(OR('KPI Calculations'!$B$44=0,F{r}='KPI Calculations'!$B$44),"
                f'OR(Dashboard!$F$4="All",G{r}=Dashboard!$F$4),'
                f'OR(Dashboard!$K$4="All",E{r}=Dashboard!$K$4),'
                f"OR('KPI Calculations'!$E$44=0,MONTH(H{r})='KPI Calculations'!$E$44))", None, 1)

        dash.set_zoom(80)
        dash.set_column_pixels(0, 19, 58)
        dash.set_default_row(20)
        dash.set_row(0, 36)
        dash.merge_range("A1:T1", "Recruitment Analytics Dashboard", title)
        dash.merge_range("A2:T2", "NETHERLANDS    /    2026     •     Synthetic data through 31 December     •     Click a green cell and use its arrow. Reset by selecting All in all four cells.", hint)
        dash.set_row(3, 26)
        for j, (name, values) in enumerate([("Recruiter", list(names.values())),
                                           ("Recruitment source", sources),
                                           ("Department", departments),
                                           ("Application month", months)]):
            a, b = col(j*5), col(j*5+3)
            dash.merge_range(f"{a}3:{b}3", name, band)
            dash.merge_range(f"{a}4:{b}4", "All", pick)
            dash.data_validation(a+"4", {"validate": "list", "source": ["All", *values],
                                         "ignore_blank": False, "error_message": "Select a listed value."})

        dash.freeze_panes(4, 0)

        calc.set_column("A:A", 31)
        calc.set_column("B:F", 19)
        calc.set_default_row(21)
        calc.merge_range("A1:F1", "KPI calculations     /     Selected applications", title)
        calc.set_row(0, 34)
        calc.merge_range("A2:F2", "Raw Data column S flags rows matching both Dashboard selections. A dash means the denominator is zero.", hint)
        calc.freeze_panes(3, 0)

        def rng(c):
            return f"'Raw Data'!${c}$2:${c}${n+1}"

        def count(*conditions):
            return "COUNTIFS(" + ",".join(f"{rng(c)},{v}" for c, v in
                                          [("S", 1), *conditions]) + ")"

        def total(c, *conditions):
            return count(*conditions).replace("COUNTIFS(", "SUMIFS(" + rng(c) + ",", 1)

        def put(cell, expression, value, style=NUM):
            cache[cell] = value
            calc.write_formula(cell, "=" + expression, numbers[style], value)

        def ratio(a, b):
            return f'IF({b}=0,"–",{a}/{b})'

        def header(row, names):
            calc.write_row("A" + str(row), names, band)

        header(3, ["Milestone", "Count", "Share of pool", "Metric", "Result", "Unit"])
        cache = {}
        for r, (name, c) in enumerate(zip(["Applications", "Screened", "Interviewed",
                                           "Offers", "Decisions", "Hires"], "HIJKLM"), 4):
            value = int(df.iloc[:, r+3].count())
            calc.write(f"A{r}", name, text)
            put(f"B{r}", count((c, '">0"')), value)
            put(f"C{r}", ratio(f"B{r}", "$B$4"), value / n, PCT)
            cache[f"B{r}"] = value
        accepted = int((df["Offer Decision Date"].notna() &
                        df["Application Status"].ne("Offer Declined")).sum())
        spend = round(df.iloc[:, 16].sum(), 2)
        h = len(hires)
        metrics = [
            ("Accepted", count(("L", '">0"'), ("O", '"<>Offer Declined"')), accepted, NUM, "decisions"),
            ("Hire rate", ratio("B9", "B4"), h/n, PCT, "of applicants"),
            ("Offer rate", ratio("B7", "B6"), cache["B7"]/cache["B6"], PCT, "of interviews"),
            ("Acceptance", ratio("E4", "B8"), accepted/cache["B8"], PCT, "of decisions"),
            ("Time to hire", ratio(total("R", ("M", '">0"')), "B9"), hires.iloc[:,17].mean(), "0.0", "calendar days"),
            ("Total spend", total("Q"), spend, EUR, "EUR"),
            ("Cost per hire", ratio("E9", "B9"), spend/h, EUR, "EUR")]
        for r, (name, formula, value, style, unit) in enumerate(metrics, 4):
            calc.write(f"D{r}", name, text)
            put(f"E{r}", formula, value, style)
            calc.write(f"F{r}", unit, hint)
            cache[f"E{r}"] = value
        calc.merge_range("A11:F11", "Accepted offers include decisions awaiting contract completion. Spend covers all outcomes, including rejections.", hint)
        header(13, ["Event month", "Applications", "Hires", "Month start", "Next month", ""])
        for r, start in enumerate(pd.date_range("2026-01-01", periods=12, freq="MS"), 14):
            calc.write(f"A{r}", start.strftime("%b"), text)
            calc.write_datetime(f"D{r}", start, date)
            calc.write_datetime(f"E{r}", start + pd.offsets.MonthBegin(), date)
            for dest, c, field in [("B", "H", "Application Date"), ("C", "M", "Hire Date")]:
                value = int(df[field].dt.month.eq(start.month).sum())
                put(f"{dest}{r}", count((c, f'">="&D{r}'), (c, f'"<"&E{r}')), value)

        for first, field, c, groups in [(27, "Recruitment Source", "G", sources),
                                         (34, "Department", "E", departments)]:
            header(first, [field, "Applications", "Hires", "Hire rate", "Mean days", "Cost per hire"])
            for r, group in enumerate(groups, first+1):
                subset = df[df[field] == group]
                size = int(subset["Hire Date"].count())
                match = (c, f"$A{r}")
                calc.write(f"A{r}", group, text)
                put(f"B{r}", count(match), len(subset))
                put(f"C{r}", count(match, ("M", '">0"')), size)
                put(f"D{r}", ratio(f"C{r}", f"B{r}"), size/len(subset), PCT)
                put(f"E{r}", ratio(total("R", match, ("M", '">0"')), f"C{r}"),
                    subset.iloc[:,17].mean() if size else "–", "0.0")
                put(f"F{r}", ratio(total("Q", match), f"C{r}"),
                    subset.iloc[:,16].sum()/size if size else "–", EUR)
        calc.merge_range("A42:F42", "Time to hire runs from application to signed contract. Department and source costs include all matching applications.", hint)

        calc.write("A44", "Selected recruiter ID", label)
        calc.write_formula("B44", '=IF(Dashboard!A4="All",0,VLOOKUP(Dashboard!A4,A47:B51,2,FALSE))', text, 0)
        calc.write("D44", "Month index", label)
        calc.write_formula("E44", '=IF(Dashboard!P4="All",0,MATCH(Dashboard!P4,D47:D58,0))', text, 0)
        header(46, ["Fictional recruiter", "Original ID", "", "Month", "Index", ""])
        for i, (code, name) in enumerate(names.items(), 47):
            calc.write_row(f"A{i}", [name, code], text)
        for i, month in enumerate(months, 47):
            calc.write_row(f"D{i}", [month, i-46], text)

        def link(area, ref, value, style):
            dash.merge_range(area, "", style)
            dash.write_formula(area.split(":")[0], "='KPI Calculations'!" + ref, style, value)

        cards = [("Applications", "B4", NUM), ("Completed hires", "B9", NUM),
                 ("Application to hire", "E5", PCT), ("Interview to offer", "E6", PCT),
                 ("Offers accepted", "E7", PCT), ("Mean days to hire", "E8", "0.0"),
                 ("Total spend", "E9", EUR), ("Cost per hire", "E10", EUR)]
        for i, (name, ref, style) in enumerate(cards):
            a, b = col(i%4*5), col(i%4*5+4)
            r = 5 + i//4*2
            card_label = fmt(ICE, GREY, 10, True)
            card_label.set_top(2)
            card_label.set_top_color(TEAL if i%2 else BLUE)
            card_label.set_right(2)
            card_label.set_right_color(WHITE)
            dash.merge_range(f"{a}{r}:{b}{r}", name, card_label)
            dash.set_row(r, 33)
            link(f"{a}{r+1}:{b}{r+1}", ref, cache[ref],
                 fmt(WHITE, TEAL if i%2 else NAVY, 20, True, "left", style))

        def chart(anchor, heading, kind, start, end, series):
            chart = book.add_chart({"type": kind})
            for name, j, color in series:
                opts = dict(name=name, categories=["KPI Calculations", start-1, 0, end-1, 0],
                            values=["KPI Calculations", start-1, j, end-1, j])
                if kind == "line":
                    opts.update(line={"color": color, "width": 2.5},
                                marker={"type": "circle", "size": 5, "fill": {"color": color}})
                else:
                    opts.update(fill={"color": color}, border={"none": True}, gap=60,
                                data_labels={"value": True, "position": "outside_end",
                                             "font": {"size": 9, "color": NAVY}})
                chart.add_series(opts)
            chart.set_title({"name": heading, "name_font": {"size": 13, "color": NAVY}})
            chart.set_legend({"none": True} if len(series)==1 else {"position": "bottom"})
            chart.set_size({"width": 576, "height": 235})
            chart.set_chartarea({"border": {"color": ICE}})
            axis = {"min": 0, "num_format": "General", "major_gridlines": {"visible": True,
                    "line": {"color": ICE}}, "num_font": {"size": 9}}
            cats = {"num_font": {"size": 10, "color": GREY}, "label_position": "low"}
            if kind == "bar":
                chart.set_y_axis(dict(cats, reverse=True))
                chart.set_x_axis(dict(axis, visible=False))
            else:
                chart.set_x_axis(cats)
                chart.set_y_axis(axis)
            dash.insert_chart(anchor, chart, {"x_offset": 2, "y_offset": 2})

        for i in range(8, 26):
            dash.set_row_pixels(i, 27)
        chart("A9", "Recruitment funnel  •  applications reaching each stage",
              "bar", 4, 9, [("Applications", 1, BLUE)])
        chart("K9", "Monthly applications and hires", "line", 14, 25,
              [("Applications", 1, BLUE), ("Hires", 2, TEAL)])
        chart("A18", "Hires by recruitment source", "bar", 28, 32, [("Hires", 2, TEAL)])
        chart("K18", "Hires by department", "bar", 35, 40, [("Hires", 2, BLUE)])
        dash.merge_range("A27:T27", "Hiring efficiency by department     /     All recruitment spend is included. A dash indicates no eligible denominator.", band)
        spans = ["A:E", "F:H", "I:J", "K:M", "N:P", "Q:T"]
        for j, (span, name, style) in enumerate(zip(spans,
                ["Department", "Applications", "Hires", "Hire rate", "Mean days", "Cost per hire"],
                [NUM, NUM, NUM, PCT, "0.0", EUR])):
            a, b = span.split(":")
            dash.merge_range(f"{a}28:{b}28", name, label)
            for i, group in enumerate(departments):
                r = 29+i
                value = cache[f"{col(j)}{35+i}"] if j else group
                link(f"{a}{r}:{b}{r}", f"{col(j)}{35+i}", value,
                     fmt(WHITE if i%2==0 else ICE, NAVY, 11, j==0, "left", style))
        dash.merge_range("A35:T35", "Trends count events by date within the selected application cohort. See Source Analysis for channel costs and User Guide for definitions.", hint)
        dash.print_area("A1:T35")
        source.set_column("A:A", 28)
        source.set_column("B:F", 14)
        source.set_column("G:K", 19)
        source.set_default_row(26)
        source.freeze_panes(4, 1)
        source.merge_range("A1:K1", "Source Analysis", title)
        source.set_row(0, 38)
        source.merge_range("A2:K2", "All four Dashboard filters apply. Compare hire rates alongside volumes. A dash means no eligible applications, decisions or hires.", hint)
        source.merge_range("A3:F3", "PIPELINE    /    completed milestones", band)
        source.merge_range("G3:K3", "OUTCOMES    /    conversion, speed and spend", band)
        source.write_row("A4", ["Source", "Applications", "Screenings", "Interviews", "Offers",
                                "Hires", "Hire rate", "Acceptance", "Mean days", "Spend", "Cost per hire"], label)
        for r, group in enumerate(sources + ["All selected"], 5):
            all_rows = r == 10
            subset = df if all_rows else df[df["Recruitment Source"] == group]
            match = [] if all_rows else [("G", f"$A{r}")]
            source.write(f"A{r}", group, pick if all_rows else text)
            def metric(c, formula, value, style=NUM):
                cell_format = fmt(PALE if all_rows else (ICE if r%2==0 else WHITE),
                                  NAVY, 11, all_rows, "right", style)
                source.write_formula(f"{c}{r}", "="+formula, cell_format, value)
            for dest, key in zip("BCDEF", "HIJKM"):
                metric(dest, count(*match, (key, '">0"')), int(subset.iloc[:,ord(key)-65].count()))
            nh = int(subset["Hire Date"].count())
            decisions = subset.dropna(subset=["Offer Decision Date"])
            amount = subset.iloc[:,16].sum()
            metric("G", ratio(f"F{r}", f"B{r}"), nh/len(subset), PCT)
            decided = (*match, ("L", '">0"'))
            metric("H", ratio(count(*decided, ("O", '"<>Offer Declined"')), count(*decided)),
                   decisions["Application Status"].ne("Offer Declined").mean() if len(decisions) else "–", PCT)
            metric("I", ratio(total("R", *match, ("M", '">0"')), f"F{r}"),
                   subset.iloc[:,17].mean() if nh else "–", "0.0")
            metric("J", total("Q", *match), amount, EUR)
            metric("K", ratio(f"J{r}", f"F{r}"), amount/nh if nh else "–", EUR)
        source.conditional_format("G5:G9", {"type": "data_bar", "bar_color": "#86D7C8"})
        source.merge_range("A12:K12", "Hire rate divides hires by applications. Acceptance divides accepted offers by recorded decisions. Mean days includes only completed hires.", hint)
        source.merge_range("A13:K13", "Spend includes every selected application. For an overall cost per hire, divide total spend by total hires. Do not average channel costs.", hint)
        source.merge_range("A14:K14", "Set Recruitment source to All to compare channels. A zero count means no matching event occurred.", label)
        add_notes(insights, guide, fmt, title, band, df)



def add_notes(insights, guide, fmt, title, band, df):
    """Write full-year observations separately from live dashboard measures."""
    for sheet, heading, subtitle in [
        (insights, "Insights and Recommendations",
         "Full-year synthetic cohort   /   Dashboard filters do not change these findings. These results are not labour market evidence."),
        (guide, "User Guide",
         "Start on Dashboard. Use the sheet tabs along the bottom of Excel to explore the results.")]:
        sheet.set_column("A:A", 31)
        sheet.set_column("B:C", 57)
        sheet.set_row(0, 37)
        sheet.merge_range("A1:C1", heading, title)
        sheet.merge_range("A2:C2", subtitle, fmt(ICE, GREY))
        sheet.set_row(1, 26)
        sheet.freeze_panes(3, 0)
    insights.write_row("A3", ["Focus", "Observed in the data", "Interpretation and recommended action"], band)
    insights.set_row(2, 28)
    by_source = df.groupby("Recruitment Source")
    apps = by_source.size()
    hires = by_source["Hire Date"].count()
    costs = by_source["Recruitment Cost (EUR)"].sum() / hires
    web, li, agency = "Company Website", "LinkedIn", "Recruitment Agencies"
    screened, interviewed, offers, decisions, hired = df.iloc[:,8:13].count()
    lost = decisions - hired
    findings = [
        ("01   Source volume",
         f"LinkedIn brought in {apps[li]} applications and {hires[li]} hires. The company website produced {hires[web]} hires from {apps[web]} applications.",
         "The largest channel did not produce the most hires. Compare similar vacancies across both channels before moving budget."),
        ("02   Sourcing efficiency",
         f"Referrals converted {hires['Employee Referrals']} of {apps['Employee Referrals']} applications ({hires['Employee Referrals']/apps['Employee Referrals']:.1%}). LinkedIn converted {hires[li]/apps[li]:.1%}.",
         "Only five referral hires underpin this rate. Pilot referral outreach for one role and track conversion and bonus costs together."),
        ("03   Funnel bottleneck",
         f"Of {screened} screened applications, {interviewed} reached interview. Only {offers} of those interviews led to offers ({offers/interviewed:.1%}).",
         "Interview to offer had the lowest progression rate among the main hiring steps. Review screening criteria and interview scorecards with hiring managers."),
        ("04   Cost efficiency",
         f"Agencies cost €{costs[agency]:,.2f} per hire across {hires[agency]} hires. Website hires averaged €{costs[web]:,.2f} each.",
         "The model assigns a fee to agency hires. Review role difficulty and time saved before deciding whether that fee is worthwhile."),
        ("05   Offer decisions",
         f"Candidates declined {lost} of {decisions} decided offers. Indeed accounted for {int(((df['Recruitment Source']=='Indeed') & (df['Application Status']=='Offer Declined')).sum())} declines.",
         "The data cannot explain why candidates declined. Confirm expectations early and record voluntary feedback after each decision.")
    ]
    for r, row in enumerate(findings, 3):
        insights.set_row(r, 76)
        for j, value in enumerate(row):
            style = fmt((PALE if j==0 else ICE) if r%2 else WHITE,
                        TEAL if j==0 else NAVY, 11, j==0)
            style.set_text_wrap()
            insights.write(r, j, value, style)
    insights.merge_range("A10:C10", "Limits on interpretation", band)
    insights.set_row(9, 24)
    for r, line in enumerate([
        "The generator sets stage probabilities and fees. Small groups, job mix and recruiter assignments can distort comparisons.",
        "Late applications had less time to progress. Active cases are unresolved. The dataset contains no quality-of-hire or retention outcomes."], 11):
        insights.merge_range(f"A{r}:C{r}", line, fmt(ICE, GREY))
        insights.set_row(r-1, 26)
    guide.merge_range("A3:C3", "Using the workbook", band)
    guide.set_row(2, 24)
    rows = [
        ("01   Select a filter", "Click the green value under Recruiter, Recruitment source, Department or Application month. Click the arrow that appears on the right and choose an option."),
        ("02   Combine and reset", "All four conditions must match. Select All in each green cell to reset. If applications show zero, remove one filter at a time. A dash means a rate or average cannot be calculated."),
        ("03   Read the trend", "Application month selects when people applied. The chart plots applications and hires on their actual dates. A January applicant may appear as a February hire."),
        ("04   Read the funnel", "Each bar counts applications reaching a milestone. The same application can appear in several bars. A drop can reflect rejection, withdrawal or a case still in progress."),
        ("Applications and hires", "Applications count submitted records. Completed hires count signed contracts. Application to hire divides completed hires by all selected applications."),
        ("Offers and acceptance", "Interview to offer divides offers by interviews. Offers accepted divides accepted offers by recorded decisions, excluding offers still awaiting a response."),
        ("Mean days to hire", "Average calendar days between application and signed contract for completed hires only. It does not measure the time between opening a vacancy and filling it."),
        ("Spend and cost per hire", "Total spend adds costs for all selected applications, including unsuccessful ones. Cost per hire divides that total by completed hires."),
        ("Explore the sheets", "Source Analysis compares channels. KPI Calculations shows counts, formulas and fictional recruiter names matched to IDs. Insights and Recommendations covers the full year."),
        ("Inspect individual records", "Raw Data contains one application per candidate. Its table filters affect only that sheet. In selection equals 1 for rows matching the Dashboard filters."),
        ("Rebuild from the CSV", "From the project folder with Python 3.12, run python -m pip install -r requirements.txt and then python scripts/build_dashboard.py. Close Excel first. The script replaces the workbook."),
        ("Scope and limits", "This fictional Dutch company has 500 applications through 31 December 2026. Costs and outcomes are simulated. Recent applications may be incomplete. Compare similar roles before drawing conclusions.")
    ]
    for r, (key, value) in enumerate(rows, 4):
        guide.set_row(r-1, 43)
        bg = ICE if r%2==0 else WHITE
        guide.write(f"A{r}", key, fmt(bg, TEAL, 10, True))
        style = fmt(bg, NAVY, 11)
        style.set_text_wrap()
        guide.merge_range(f"B{r}:C{r}", value, style)


if __name__ == "__main__":
    build()
