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
    recruiters = sorted(df.Recruiter.unique())
    departments = sorted(df.Department.unique())
    hires = df.dropna(subset=["Hire Date"])
    with xlsxwriter.Workbook(OUT) as book:
        dash, raw, calc = [book.add_worksheet(x) for x in
                           ("Dashboard", "Raw Data", "KPI Calculations")]
        for sheet, color in zip((dash, raw, calc), (TEAL, GREY, BLUE)):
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
            raw.write_formula(i, 18, f'=--AND(OR(Dashboard!$D$4="All",F{r}=Dashboard!$D$4),'
                              f'OR(Dashboard!$L$4="All",G{r}=Dashboard!$L$4))', None, 1)

        dash.set_zoom(80)
        dash.set_column_pixels(0, 19, 58)
        dash.set_default_row(20)
        dash.set_row(0, 36)
        dash.merge_range("A1:T1", "Recruitment performance     /     Netherlands     •     2026", title)
        dash.merge_range("A2:T2", "Synthetic applications received in 2026   •   Outcomes through 31 December   •   Monthly counts use the date of each event.", hint)
        dash.merge_range("A3:T3", "Choose a recruiter and source in the green cells. Select All in both to reset. Raw Data filters only change the table view.", label)
        dash.merge_range("A4:C4", "RECRUITER", band)
        dash.merge_range("I4:K4", "SOURCE", band)
        dash.set_row(3, 26)
        for area, values in [("D4:H4", recruiters), ("L4:T4", sources)]:
            dash.merge_range(area, "All", pick)
            dash.data_validation(area.split(":")[0], {"validate": "list",
                                 "source": ["All", *values], "ignore_blank": False})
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
            dash.merge_range(f"{a}{r}:{b}{r}", name, label)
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
        dash.merge_range("A35:T35", "See KPI Calculations for source conversion, event dates and formulas. Raw Data contains each application and its selection flag.", hint)
        dash.print_area("A1:T35")


if __name__ == "__main__":
    build()
