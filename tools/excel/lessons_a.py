"""Excel lessons 1 to 4: basics, functions, dates, charts."""
import os
import numpy as np
import pandas as pd
from openpyxl.chart import LineChart, BarChart, ScatterChart, Reference, Series
from openpyxl.chart.trendline import Trendline
from openpyxl.formatting.rule import ColorScaleRule
from common import *


# ------------------------------------------------------------------------------------------------
def lesson01():
    wb = new_workbook()
    readme(wb, "Lesson 1: Excel basics with hydraulic and hydrological formulas",
           ["Typing values and formulas, and reading a formula in the formula bar",
            "Relative references (B5), absolute references ($B$5) and mixed references (B$5, $B5)",
            "Copying a formula down a column and across a row",
            "Unit conversion, the Rational Method, the SCS Curve Number method and Manning's equation",
            "Making a simple chart (a rating curve)"],
           ["Open the Lesson sheet. Click on any black number and look at the formula bar at the top to see the formula.",
            "Change a blue input (for example the discharge in C5). Every formula that uses it updates at once.",
            "Read the grey notes next to each formula. They explain it in words.",
            "Section C is the most important: see how one formula, with $ in the right places, fills a whole table.",
            "Open the Practice sheet. Type a formula in each yellow cell (always start with =). The green word tells you if you are right.",
            "Keyboard tips: F2 edits a cell, F4 adds or changes the $ signs, Ctrl + D copies the cell above, Ctrl + Z undoes."],
           "No data file needed: this lesson uses textbook formulas with typical values.",
           extra=[("Formulas used", [
               "Runoff depth (mm/day) = Q (m³/s) × 86.4 / A (km²)",
               "Rational Method: Q = C × i × A / 360, with Q in m³/s, i in mm/h, A in hectares",
               "SCS Curve Number: S = 25400 / CN − 254; Q = (P − 0.2S)² / (P + 0.8S) when P > 0.2S, otherwise 0 (all in mm)",
               "Manning: Q = (1/n) × A × R^(2/3) × S^(1/2), with A = (b + z·y)·y, P = b + 2y·√(1 + z²), R = A/P"])])
    ws = wb.create_sheet("Lesson")
    widths(ws, {"A": 3, "B": 34, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 14, "I": 60})
    title(ws, "Lesson 1: Excel basics with hydraulic and hydrological formulas", "B1")

    section(ws, "B3", "A. Unit conversion: changing discharge into runoff depth")
    put(ws, "B4", "Quantity", bold=True); put(ws, "C4", "Value", bold=True); put(ws, "I4", "How the formula works", bold=True)
    put(ws, "B5", "Discharge, Q (m³/s)"); inp(ws, "C5", 150)
    put(ws, "B6", "Catchment area, A (km²)"); inp(ws, "C6", 2985)
    put(ws, "B7", "Runoff depth (mm/day)"); calc(ws, "C7", "=C5*86.4/C6", "0.00")
    note(ws, "I7", "=C5*86.4/C6   (86 400 seconds per day; 1 km² = 10⁶ m²; 1 m = 1000 mm)")
    put(ws, "B8", "Volume in one day (million m³)"); calc(ws, "C8", "=C5*86400/10^6", "0.00")
    note(ws, "I8", "=C5*86400/10^6   (^ means 'to the power of')")
    put(ws, "B9", "Discharge (ft³/s, cusecs)"); calc(ws, "C9", "=C5/0.0283168", "#,##0")
    note(ws, "I9", "1 cubic foot = 0.0283168 m³. Older Indian reports often use cusecs.")
    put(ws, "B10", "Discharge (litres per second)"); calc(ws, "C10", "=C5*1000", "#,##0")

    section(ws, "B12", "B. Rational Method for peak runoff (absolute references with $)")
    put(ws, "B13", "Rainfall intensity, i (mm/h)"); inp(ws, "C13", 60)
    put(ws, "B14", "Catchment area, A (hectares)"); inp(ws, "C14", 25)
    header_row(ws, 16, 2, ["Land use", "Runoff coefficient, C (-)", "Peak flow, Q (m³/s)"])
    for k, (lu, cval) in enumerate([("Forest", 0.2), ("Grassland", 0.35), ("Agricultural land", 0.45),
                                    ("Residential area", 0.5), ("Paved roads and roofs", 0.9)]):
        r = 17 + k
        put(ws, f"B{r}", lu, border=True); inp(ws, f"C{r}", cval, "0.00")
        calc(ws, f"D{r}", f"=C{r}*$C$13*$C$14/360", "0.00")
    note(ws, "I17", "=C17*$C$13*$C$14/360")
    note(ws, "I18", "The $ signs lock C13 and C14. When the formula is copied down,")
    note(ws, "I19", "C17 changes to C18, C19... but $C$13 and $C$14 stay the same.")
    note(ws, "I20", "Press F4 while typing a cell address to add the $ signs.")

    section(ws, "B24", "C. SCS Curve Number runoff table (mixed references: one formula fills the whole table)")
    put(ws, "B25", "Q = (P − 0.2S)² / (P + 0.8S) when P > 0.2S, where S = 25400/CN − 254", italic=True)
    put(ws, "B27", "Curve number, CN →", bold=True)
    for k, cn in enumerate([60, 70, 80, 90]):
        col = "CDEF"[k]
        inp(ws, f"{col}27", cn)
        calc(ws, f"{col}28", f"=25400/{col}27-254", "0.0")
    put(ws, "B28", "Potential retention, S (mm)", bold=True)
    put(ws, "B29", "Rainfall, P (mm) ↓   Runoff, Q (mm) →", bold=True, fill=SUB)
    for k in range(21):
        r = 30 + k
        inp(ws, f"B{r}", 10 * k)
        for col in "CDEF":
            calc(ws, f"{col}{r}", f"=IF($B{r}>0.2*{col}$28,($B{r}-0.2*{col}$28)^2/($B{r}+0.8*{col}$28),0)", "0.0")
    note(ws, "I30", "=IF($B30>0.2*C$28,($B30-0.2*C$28)^2/($B30+0.8*C$28),0)")
    note(ws, "I31", "$B30: the column is locked, so it always reads rainfall from column B.")
    note(ws, "I32", "C$28: the row is locked, so it always reads S from row 28.")
    note(ws, "I33", "Type it once in C30, then copy it to the whole table C30:F50.")
    note(ws, "I34", "IF(test, value if true, value if false): no runoff until P is larger than 0.2S.")
    ch = ScatterChart(); tidy_chart(ch, "SCS Curve Number runoff", "Rainfall, P (mm)", "Runoff, Q (mm)", 16, 8)
    xs = Reference(ws, min_col=2, min_row=30, max_row=50)
    for k, col in enumerate("CDEF"):
        s = Series(Reference(ws, min_col=3 + k, min_row=30, max_row=50), xs, title=f"CN = {[60,70,80,90][k]}")
        s.marker.symbol = "none"; s.smooth = False
        ch.series.append(s)
    ch.style = 2
    ws.add_chart(ch, "H36")

    section(ws, "B53", "D. Manning's equation: a rating curve for a channel")
    for k, (lab, val, fmt) in enumerate([("Bed width, b (m)", 20, "0.0"), ("Manning's roughness, n (-)", 0.035, "0.000"),
                                         ("Bed slope, S (m/m)", 0.0008, "0.0000"), ("Side slope, z (horizontal : 1 vertical)", 0, "0.0")]):
        put(ws, f"B{54+k}", lab); inp(ws, f"C{54+k}", val, fmt)
    note(ws, "D57", "z = 0 is a rectangular channel. Try z = 2 for a trapezoidal channel.")
    header_row(ws, 59, 2, ["Depth, y (m)", "Area, A (m²)", "Wetted perimeter, P (m)", "Hydraulic radius, R (m)", "Velocity, V (m/s)", "Discharge, Q (m³/s)"])
    for k in range(20):
        r = 60 + k
        inp(ws, f"B{r}", round(0.25 * (k + 1), 2), "0.00")
        calc(ws, f"C{r}", f"=($C$54+$C$57*B{r})*B{r}", "0.0")
        calc(ws, f"D{r}", f"=$C$54+2*B{r}*SQRT(1+$C$57^2)", "0.0")
        calc(ws, f"E{r}", f"=C{r}/D{r}", "0.000")
        calc(ws, f"F{r}", f"=(1/$C$55)*E{r}^(2/3)*SQRT($C$56)", "0.00")
        calc(ws, f"G{r}", f"=C{r}*F{r}", "0.0")
    note(ws, "I60", "Area: =($C$54+$C$57*B60)*B60")
    note(ws, "I61", "Velocity: =(1/$C$55)*E60^(2/3)*SQRT($C$56)")
    note(ws, "I62", "Discharge: =C60*F60  (Q = A × V)")
    ch = ScatterChart(); tidy_chart(ch, "Rating curve from Manning's equation", "Discharge, Q (m³/s)", "Depth, y (m)", 14, 8)
    s = Series(Reference(ws, min_col=2, min_row=60, max_row=79), Reference(ws, min_col=7, min_row=60, max_row=79), title="Rating curve")
    s.marker.symbol = "none"; ch.series.append(s); ch.legend = None
    ws.add_chart(ch, "I64")
    ws.freeze_panes = "C3"

    # Practice
    ws = wb.create_sheet("Practice")
    widths(ws, {"A": 3, "B": 70, "C": 12, "D": 12, "E": 12, "F": 14, "G": 14})
    title(ws, "Practice: type a formula in each yellow cell", "B1",
          "Use the blue numbers by clicking on them (do not type the numbers again). Start every formula with =")
    header_row(ws, 4, 2, ["Task", "Input 1", "Input 2", "Input 3", "Your answer", "Check"])
    tasks = [
        ("1. Change a runoff depth of 4.34 mm/day over 2985 km² into discharge (m³/s). Q = depth × area / 86.4",
         (4.34, 2985, None), "=C5*D5/86.4"),
        ("2. Rational Method peak flow (m³/s): C = 0.5, i = 80 mm/h, A = 40 ha", (0.5, 80, 40), "=C6*D6*E6/360"),
        ("3. SCS runoff (mm) for P = 120 mm and CN = 75. First S = 25400/CN − 254", (120, 75, None),
         "=(C7-0.2*(25400/D7-254))^2/(C7+0.8*(25400/D7-254))"),
        ("4. Manning discharge (m³/s) in a rectangular channel: b = 10 m, y = 2 m, n = 0.03, S = 0.001 (b and y in inputs 1 and 2, n in input 3)",
         (10, 2, 0.03), "=(1/E8)*(C8*D8)*((C8*D8)/(C8+2*D8))^(2/3)*SQRT(0.001)"),
        ("5. Volume (million m³) that flows past a gauge in one day at 25 m³/s", (25, None, None), "=C9*86400/10^6"),
        ("6. Velocity (m/s) when 48 m³/s flows through a cross-section of 32 m²", (48, 32, None), "=C10/D10"),
    ]
    for k, (text, vals, ans) in enumerate(tasks):
        r = 5 + k
        put(ws, f"B{r}", text, wrap=True, border=True)
        for j, v in enumerate(vals):
            if v is not None:
                inp(ws, f"{'CDE'[j]}{r}", v)
        todo(ws, f"F{r}", "0.00")
        check(ws, f"G{r}", f"F{r}", ans[1:])
        ws.row_dimensions[r].height = 30
    note(ws, "B13", "Stuck? Look at the same kind of formula on the Lesson sheet.")
    os.makedirs(OUT, exist_ok=True)
    wb.save(os.path.join(OUT, "01-excel-basics-and-hydraulic-formulas.xlsx"))


# ------------------------------------------------------------------------------------------------
def lesson02():
    wb = new_workbook()
    k = pd.read_csv(os.path.join(DATA, "knmi-debilt", "debilt-rain-evaporation-1980-2020.csv"), parse_dates=["Date"])
    k = k[(k.Date >= "1981-01-01") & (k.Date <= "2019-12-31")]
    m = k.groupby([k.Date.dt.year, k.Date.dt.month])["Rain"].sum().unstack().round(1)
    months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    readme(wb, "Lesson 2: Functions for rainfall statistics",
           ["SUM, AVERAGE, MAX, MIN, MEDIAN, STDEV and PERCENTILE",
            "COUNTIF, SUMIF and AVERAGEIF: counting and adding values that meet a condition",
            "IF and nested IF: putting each day into an IMD rainfall category",
            "RANK, and INDEX with MATCH to find the name of the wettest month",
            "Conditional formatting: a colour heat map of monthly rainfall"],
           ["Open the Monthly rainfall sheet: 39 years of real monthly totals. Columns N to R and rows 42 to 50 are formulas. Click them.",
            "See how the heat map colours (conditional formatting) show wet and dry months. Home → Conditional Formatting → Color Scales.",
            "Open the Daily categories sheet. Column C puts each day into an IMD category with one nested IF formula.",
            "Read the summary table: COUNTIF counts the days in each category, SUMIF adds their rain.",
            "Do the Practice sheet. Each yellow cell needs one function."],
           KNMI_NOTE + " The Daily categories sheet uses daily catchment rainfall of the Falling River, Virginia (CAMELS), 2000 to 2002.",
           extra=[("IMD rainfall categories for one day (India Meteorological Department)", [
               "No rain: 0 mm · Very light: 0.1 to 2.4 mm · Light: 2.5 to 15.5 mm · Moderate: 15.6 to 64.4 mm",
               "Heavy: 64.5 to 115.5 mm · Very heavy: 115.6 to 204.4 mm · Extremely heavy: 204.5 mm or more",
               "A 'rainy day' in IMD practice is a day with 2.5 mm or more."])])

    ws = wb.create_sheet("Monthly rainfall")
    widths(ws, {"A": 8, **{c: 7 for c in "BCDEFGHIJKLM"}, "N": 11, "O": 11, "P": 11, "Q": 8, "R": 11, "T": 3, "U": 60})
    header_row(ws, 1, 1, ["Year"] + months + ["Annual total (mm)", "Wettest month (mm)", "Wettest month", "Rank", "Year type"])
    n = len(m)
    last = n + 1
    for i, (yr, row) in enumerate(m.iterrows(), start=2):
        ws.cell(row=i, column=1, value=int(yr)).font = font(True)
        for j, v in enumerate(row.values, start=2):
            c = ws.cell(row=i, column=j, value=float(v)); c.font = font(color=BLUE); c.number_format = "0"
        ws[f"N{i}"] = f"=SUM(B{i}:M{i})"; ws[f"N{i}"].number_format = "0"
        ws[f"O{i}"] = f"=MAX(B{i}:M{i})"; ws[f"O{i}"].number_format = "0"
        ws[f"P{i}"] = f"=INDEX($B$1:$M$1,MATCH(O{i},B{i}:M{i},0))"
        ws[f"Q{i}"] = f"=RANK(N{i},$N$2:$N${last})"
        ws[f"R{i}"] = f'=IF(N{i}>$N$43+$N$44,"Wet",IF(N{i}<$N$43-$N$44,"Dry","Normal"))'
    stats = [("Mean", "AVERAGE({c}2:{c}%d)"), ("Std dev", "STDEV({c}2:{c}%d)"), ("Maximum", "MAX({c}2:{c}%d)"),
             ("Minimum", "MIN({c}2:{c}%d)"), ("Median", "MEDIAN({c}2:{c}%d)"), ("10th percentile", "PERCENTILE({c}2:{c}%d,0.1)"),
             ("Months > 100 mm", "COUNTIF({c}2:{c}%d,\">100\")"), ("Share of year (%)", None)]
    for k2, (lab, f) in enumerate(stats):
        r = 43 + k2
        put(ws, f"A{r}", lab, bold=True, fill=SUB)
        for col in "BCDEFGHIJKLMN":
            if f:
                calc(ws, f"{col}{r}", "=" + (f % last).format(c=col), "0")
            elif col != "N":
                calc(ws, f"{col}{r}", f"={col}43/$N$43*100", "0.0")
    ws["A43"].value = "Mean"
    put(ws, "A42", "Statistics of each column", bold=True)
    ws.column_dimensions["A"].width = 16
    note(ws, "U2", "Click N2: =SUM(B2:M2) adds the 12 months.")
    note(ws, "U3", "P2: =INDEX($B$1:$M$1,MATCH(O2,B2:M2,0))")
    note(ws, "U4", "MATCH finds the position of the maximum in the row;")
    note(ws, "U5", "INDEX returns the month name at that position.")
    note(ws, "U6", "Q2: =RANK(N2,$N$2:$N$40) gives 1 for the wettest year.")
    note(ws, "U7", "R2: Wet if more than mean + 1 standard deviation,")
    note(ws, "U8", "Dry if less than mean − 1 standard deviation.")
    note(ws, "U43", "Row 43 onwards: each formula works down one column.")
    note(ws, "U49", "COUNTIF(B2:B40,\">100\") counts months with more than 100 mm.")
    note(ws, "U50", "Share: mean month ÷ mean annual total × 100.")
    ws.conditional_formatting.add(f"B2:M{last}", ColorScaleRule(start_type="min", start_color="FFFFFF", mid_type="percentile",
                                                                  mid_value=50, mid_color="9ECAE1", end_type="max", end_color="08519C"))
    ws.freeze_panes = "B2"
    ch = BarChart(); tidy_chart(ch, "Mean monthly rainfall at De Bilt, 1981 to 2019", "Month", "Rainfall (mm)", 16, 8)
    ch.add_data(Reference(ws, min_col=2, max_col=13, min_row=43), from_rows=True, titles_from_data=False)
    ch.set_categories(Reference(ws, min_col=2, max_col=13, min_row=1)); ch.legend = None
    ws.add_chart(ch, "U12")

    ws = wb.create_sheet("Daily categories")
    d = load_basin("02064000")
    widths(ws, {"A": 12, "B": 12, "C": 18, "D": 10, "E": 3, "F": 22, "G": 12, "H": 14, "I": 14, "J": 3, "K": 70})
    header_row(ws, 1, 1, ["Date", "Rain (mm)", "IMD category", "Rainy day"])
    for i, rec in enumerate(d.itertuples(), start=2):
        ws.cell(row=i, column=1, value=rec.Date.to_pydatetime()).number_format = "dd-mmm-yyyy"
        c = ws.cell(row=i, column=2, value=float(rec.Rain)); c.font = font(color=BLUE); c.number_format = "0.0"
        ws[f"C{i}"] = (f'=IF(B{i}=0,"No rain",IF(B{i}<2.5,"Very light",IF(B{i}<15.6,"Light",IF(B{i}<64.5,"Moderate",'
                       f'IF(B{i}<115.6,"Heavy",IF(B{i}<204.5,"Very heavy","Extremely heavy"))))))')
        ws[f"D{i}"] = f"=IF(B{i}>=2.5,1,0)"
    last = len(d) + 1
    header_row(ws, 1, 6, ["IMD category", "Number of days", "Share of days (%)", "Rain in category (mm)"])
    cats = ["No rain", "Very light", "Light", "Moderate", "Heavy", "Very heavy", "Extremely heavy"]
    for k2, cat in enumerate(cats):
        r = 2 + k2
        put(ws, f"F{r}", cat, border=True)
        calc(ws, f"G{r}", f'=COUNTIF($C$2:$C${last},F{r})')
        calc(ws, f"H{r}", f"=G{r}/COUNT($B$2:$B${last})*100", "0.0")
        calc(ws, f"I{r}", f'=SUMIF($C$2:$C${last},F{r},$B$2:$B${last})', "0")
    put(ws, "F9", "Total", bold=True, border=True)
    calc(ws, "G9", "=SUM(G2:G8)", bold=True); calc(ws, "H9", "=SUM(H2:H8)", "0.0", True); calc(ws, "I9", "=SUM(I2:I8)", "0", True)
    put(ws, "F11", "Rainy days per year", border=True); calc(ws, "G11", f"=SUM(D2:D{last})/3", "0")
    put(ws, "F12", "Mean rain on rainy days (mm)", border=True); calc(ws, "G12", f'=AVERAGEIF(B2:B{last},">=2.5")', "0.0")
    put(ws, "F13", "Wettest day (mm)", border=True); calc(ws, "G13", f"=MAX(B2:B{last})", "0.0")
    put(ws, "F14", "Date of wettest day", border=True); calc(ws, "G14", f"=INDEX(A2:A{last},MATCH(G13,B2:B{last},0))", "dd-mmm-yyyy")
    note(ws, "K2", "C2 is one formula with 6 IFs inside each other (a 'nested IF').")
    note(ws, "K3", "Excel checks the tests in order and stops at the first one that is true.")
    note(ws, "K4", "G2: =COUNTIF($C$2:$C$1097,F2) counts the days whose category equals F2.")
    note(ws, "K5", "I2: =SUMIF(range to test, condition, range to add).")
    note(ws, "K6", "G12: =AVERAGEIF(B2:B1097,\">=2.5\") is the mean of rainy days only.")
    note(ws, "K7", "Newer Excel also has IFS, which is easier to read than nested IFs.")
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("Practice")
    widths(ws, {"A": 3, "B": 80, "C": 14, "D": 14})
    title(ws, "Practice: one function in each yellow cell", "B1", "Use the data on the Monthly rainfall and Daily categories sheets, for example =AVERAGE('Monthly rainfall'!H2:H40)")
    header_row(ws, 4, 2, ["Task", "Your answer", "Check"])
    MR = "'Monthly rainfall'"; DC = "'Daily categories'"
    tasks = [("1. Mean July rainfall at De Bilt, 1981 to 2019 (mm)", f"AVERAGE({MR}!H2:H40)"),
             ("2. Highest monthly total in the whole table (mm)", f"MAX({MR}!B2:M40)"),
             ("3. Number of years with an annual total above 900 mm", f"COUNTIF({MR}!N2:N40,\">900\")"),
             ("4. Mean August rainfall for 2000 to 2009 only (mm). Hint: rows 21 to 30", f"AVERAGE({MR}!I21:I30)"),
             ("5. Total rain on Moderate days at Falling River, 2000 to 2002 (mm)", f"SUMIF({DC}!C2:C1097,\"Moderate\",{DC}!B2:B1097)"),
             ("6. Number of days with 25 mm or more", f"COUNTIF({DC}!B2:B1097,\">=25\")"),
             ("7. Coefficient of variation of annual totals (std dev ÷ mean, as a fraction)", f"STDEV({MR}!N2:N40)/AVERAGE({MR}!N2:N40)")]
    for k2, (text, ans) in enumerate(tasks):
        r = 5 + k2
        put(ws, f"B{r}", text, border=True, wrap=True); todo(ws, f"C{r}", "0.00"); check(ws, f"D{r}", f"C{r}", ans)
    wb.save(os.path.join(OUT, "02-functions-for-rainfall-statistics.xlsx"))


# ------------------------------------------------------------------------------------------------
def lesson03():
    wb = new_workbook()
    att = attributes().set_index("gauge_id")
    d = load_basin("02064000")
    area = float(att.loc["02064000", "area_gages2"])
    readme(wb, "Lesson 3: Dates and daily hydrological time series",
           ["How Excel stores dates (as day numbers), and date formats",
            "YEAR, MONTH, DATE and the day of the year",
            "The Indian water year (June to May)",
            "SUMIFS, AVERAGEIFS, COUNTIFS and MAXIFS: monthly and annual tables from daily data",
            "Rolling (moving) totals, and finding the date of the highest flow"],
           ["Open the Daily sheet. Columns A to E are data. Columns F to L are formulas: click them to see how they work.",
            "Try this: type 1 in an empty cell and format it as a date. Excel shows 01-01-1900. Dates are just day numbers!",
            "Open the Monthly sheet. Every number is a SUMIFS or AVERAGEIFS formula that reads the Daily sheet.",
            "Open the Annual sheet. It gives the calendar-year and water-year water balance.",
            "Do the Practice sheet."],
           CAMELS_NOTE + f" Catchment: Falling River near Naruna, Virginia, USA (area {area:.1f} km²), 2000 to 2002.")
    ws = wb.create_sheet("Daily")
    widths(ws, {"A": 12, "B": 9, "C": 9, "D": 9, "E": 13, "F": 12, "G": 7, "H": 7, "I": 9, "J": 11, "K": 10, "L": 12, "M": 3, "N": 26, "O": 12, "P": 60})
    header_row(ws, 1, 1, ["Date", "Rain (mm)", "Tmax (°C)", "Tmin (°C)", "Discharge (m³/s)", "Flow (mm/day)", "Year", "Month",
                          "Day of year", "Water year", "Tmean (°C)", "Rain last 7 days (mm)"])
    put(ws, "N1", "Catchment area (km²)", bold=True, border=True); inp(ws, "O1", area, "0.0")
    for i, rec in enumerate(d.itertuples(), start=2):
        ws.cell(row=i, column=1, value=rec.Date.to_pydatetime()).number_format = "dd-mmm-yyyy"
        for j, v in enumerate([rec.Rain, rec.Tmax, rec.Tmin, rec.Discharge], start=2):
            c = ws.cell(row=i, column=j, value=float(v)); c.font = font(color=BLUE); c.number_format = "0.00"
        ws[f"F{i}"] = f"=E{i}*86.4/$O$1"; ws[f"F{i}"].number_format = "0.000"
        ws[f"G{i}"] = f"=YEAR(A{i})"; ws[f"H{i}"] = f"=MONTH(A{i})"
        ws[f"I{i}"] = f"=A{i}-DATE(YEAR(A{i}),1,0)"; ws[f"I{i}"].number_format = "0"
        ws[f"J{i}"] = f"=IF(H{i}>=6,G{i},G{i}-1)"
        ws[f"K{i}"] = f"=(C{i}+D{i})/2"; ws[f"K{i}"].number_format = "0.0"
        if i >= 8:
            ws[f"L{i}"] = f"=SUM(B{i-6}:B{i})"; ws[f"L{i}"].number_format = "0.0"
    notes = ["F2: =E2*86.4/$O$1 changes m³/s into mm/day over the catchment.",
             "I2: =A2-DATE(YEAR(A2),1,0) gives the day of the year (1 to 366).",
             "DATE(year, 1, 0) means 'day 0 of January', which is 31 December of the year before.",
             "J2: =IF(H2>=6,G2,G2-1): June 2001 to May 2002 is water year 2001.",
             "L8: =SUM(B2:B8) is the rain of the last 7 days. Copied down, the 7-day window moves.",
             "It starts in row 8 because rows 2 to 7 do not have 7 days before them.",
             "Freeze panes (View → Freeze Panes) keeps the header visible while you scroll."]
    for k2, t in enumerate(notes):
        note(ws, f"N{3+k2}", t)
    ws.freeze_panes = "B2"
    last = len(d) + 1
    R = lambda col: f"Daily!${col}$2:${col}${last}"

    ws = wb.create_sheet("Monthly")
    widths(ws, {"A": 8, "B": 8, **{c: 11 for c in "CDEFGHIJ"}, "K": 3, "L": 70})
    title(ws, "Monthly totals from daily data with SUMIFS", "A1")
    header_row(ws, 3, 1, ["Month", "Name", "Rain 2000", "Rain 2001", "Rain 2002", "Rain mean", "Flow 2000", "Flow 2001", "Flow 2002", "Flow mean"])
    for j, yr in enumerate([2000, 2001, 2002]):
        inp(ws, f"{'CDE'[j]}2", yr); inp(ws, f"{'GHI'[j]}2", yr)
    put(ws, "A2", "Year →", bold=True)
    names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    for mth in range(1, 13):
        r = 3 + mth
        put(ws, f"A{r}", mth, border=True); put(ws, f"B{r}", names[mth - 1], border=True)
        for col in "CDE":
            calc(ws, f"{col}{r}", f"=SUMIFS({R('B')},{R('G')},{col}$2,{R('H')},$A{r})", "0")
        calc(ws, f"F{r}", f"=AVERAGE(C{r}:E{r})", "0")
        for col in "GHI":
            calc(ws, f"{col}{r}", f"=SUMIFS({R('F')},{R('G')},{col}$2,{R('H')},$A{r})", "0.0")
        calc(ws, f"J{r}", f"=AVERAGE(G{r}:I{r})", "0.0")
    put(ws, "B16", "Total", bold=True)
    for col in "CDEFGHIJ":
        calc(ws, f"{col}16", f"=SUM({col}4:{col}15)", "0", True)
    note(ws, "L4", "C4: =SUMIFS(Daily!$B$2:$B$1097, Daily!$G$2:$G$1097, C$2, Daily!$H$2:$H$1097, $A4)")
    note(ws, "L5", "In words: add the rain on days where Year = C2 AND Month = A4.")
    note(ws, "L6", "C$2 locks the row (the year), $A4 locks the column (the month),")
    note(ws, "L7", "so one formula fills the whole table.")
    note(ws, "L8", "Flow uses column F of the Daily sheet (mm/day), so the sums are in mm per month.")
    ch = BarChart(); tidy_chart(ch, "Mean monthly rainfall and runoff, 2000 to 2002", "Month", "Depth (mm/month)", 16, 8)
    ch.add_data(Reference(ws, min_col=6, min_row=3, max_row=15), titles_from_data=True)
    ch.add_data(Reference(ws, min_col=10, min_row=3, max_row=15), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=2, min_row=4, max_row=15))
    ws.add_chart(ch, "L11")

    ws = wb.create_sheet("Annual")
    widths(ws, {"A": 16, **{c: 14 for c in "BCDEFGH"}, "I": 3, "J": 70})
    title(ws, "Annual and water-year water balance", "A1")
    header_row(ws, 3, 1, ["Calendar year", "Days with data", "Rain (mm)", "Runoff (mm)", "Runoff ratio (-)", "Mean Tmax (°C)", "Highest flow (m³/s)", "Date of highest flow"])
    for k2, yr in enumerate([2000, 2001, 2002]):
        r = 4 + k2
        inp(ws, f"A{r}", yr)
        calc(ws, f"B{r}", f"=COUNTIFS({R('G')},A{r})")
        calc(ws, f"C{r}", f"=SUMIFS({R('B')},{R('G')},A{r})", "0")
        calc(ws, f"D{r}", f"=SUMIFS({R('F')},{R('G')},A{r})", "0")
        calc(ws, f"E{r}", f"=D{r}/C{r}", "0.00")
        calc(ws, f"F{r}", f"=AVERAGEIFS({R('C')},{R('G')},A{r})", "0.0")
        calc(ws, f"G{r}", f"=_xlfn.MAXIFS({R('E')},{R('G')},A{r})", "0.0")
        calc(ws, f"H{r}", f"=INDEX({R('A')},MATCH(G{r},{R('E')},0))", "dd-mmm-yyyy")
    put(ws, "A7", "All years", bold=True)
    calc(ws, "B7", "=SUM(B4:B6)", None, True); calc(ws, "C7", "=SUM(C4:C6)", "0", True); calc(ws, "D7", "=SUM(D4:D6)", "0", True)
    calc(ws, "E7", "=D7/C7", "0.00", True)
    header_row(ws, 10, 1, ["Water year (June to May)", "Days with data", "Rain (mm)", "Runoff (mm)", "Runoff ratio (-)", "Complete year?"])
    for k2, yr in enumerate([1999, 2000, 2001, 2002]):
        r = 11 + k2
        inp(ws, f"A{r}", yr)
        calc(ws, f"B{r}", f"=COUNTIFS({R('J')},A{r})")
        calc(ws, f"C{r}", f"=SUMIFS({R('B')},{R('J')},A{r})", "0")
        calc(ws, f"D{r}", f"=SUMIFS({R('F')},{R('J')},A{r})", "0")
        calc(ws, f"E{r}", f"=IF(C{r}>0,D{r}/C{r},\"\")", "0.00")
        calc(ws, f"F{r}", f'=IF(B{r}>=365,"Yes","No: do not use")')
    note(ws, "J4", "B4: COUNTIFS counts the days of that year. Always check that a year is complete.")
    note(ws, "J5", "G4: MAXIFS gives the largest flow in that year (Excel 2019 and newer).")
    note(ws, "J6", "H4: INDEX and MATCH find the date on which that flow happened.")
    note(ws, "J11", "Water years 1999 and 2002 are incomplete (our data start in January 2000 and end in")
    note(ws, "J12", "December 2002), so only water years 2000 and 2001 give a fair water balance.")
    note(ws, "J13", "Note: 2001 and 2002 were drought years in Virginia, so the runoff ratio is low.")

    ws = wb.create_sheet("Practice")
    widths(ws, {"A": 3, "B": 80, "C": 16, "D": 14})
    title(ws, "Practice: dates and conditional sums", "B1", "Use the Daily sheet. Example: =SUMIFS(Daily!B2:B1097, Daily!G2:G1097, 2001, Daily!H2:H1097, 3)")
    header_row(ws, 4, 2, ["Task", "Your answer", "Check"])
    tasks = [("1. Total rain in March 2001 (mm)", f"SUMIFS({R('B')},{R('G')},2001,{R('H')},3)", "0.0"),
             ("2. Mean flow in August 2002 (mm/day)", f"AVERAGEIFS({R('F')},{R('G')},2002,{R('H')},8)", "0.000"),
             ("3. Number of days in 2001 with flow above 1 mm/day", f"COUNTIFS({R('G')},2001,{R('F')},\">1\")", "0"),
             ("4. Number of days in the record with Tmin below 0 °C", f"COUNTIF({R('D')},\"<0\")", "0"),
             ("5. Day of the year of 15 August 2001 (use =DATE(2001,8,15)-DATE(2001,1,0))", "DATE(2001,8,15)-DATE(2001,1,0)", "0"),
             ("6. Highest 7-day rainfall total in the record (mm)", f"MAX(Daily!L8:L{last})", "0.0"),
             ("7. Date of the highest discharge in the whole record (format the cell as a date)",
              f"INDEX({R('A')},MATCH(MAX({R('E')}),{R('E')},0))", "dd-mmm-yyyy")]
    for k2, (text, ans, fmt) in enumerate(tasks):
        r = 5 + k2
        put(ws, f"B{r}", text, border=True, wrap=True); todo(ws, f"C{r}", fmt); check(ws, f"D{r}", f"C{r}", ans, tol=0.001)
    wb.save(os.path.join(OUT, "03-dates-and-daily-time-series.xlsx"))


# ------------------------------------------------------------------------------------------------
def lesson04():
    wb = new_workbook()
    att = attributes().set_index("gauge_id")
    basins = ["01022500", "01547700", "02064000", "03015500"]
    short = {"01022500": "Narraguagus (Maine)", "01547700": "Marsh Creek (Pennsylvania)",
             "02064000": "Falling River (Virginia)", "03015500": "Brokenstraw Creek (Pennsylvania)"}
    readme(wb, "Lesson 4: Charts for hydrology",
           ["A hydrograph with the rainfall bars hanging from the top (a combo chart with a reversed second axis)",
            "A flow duration curve with a logarithmic axis, built with LARGE",
            "A double mass curve with running (cumulative) totals",
            "A scatter plot of monthly rainfall against runoff, with a trendline, its equation and R²",
            "Chart tidying: axis titles with units, no clutter, readable in black and white"],
           ["Each sheet has a finished chart and the formulas behind it. Click the chart, then Chart Design → Select Data to see what it plots.",
            "Then make each chart yourself on the Practice sheet, following the steps below.",
            "Hydrograph: select Date, Rain and Flow → Insert → Combo chart → Rain as Clustered Column on the Secondary Axis, Flow as Line.",
            "Then right-click the secondary (rain) axis → Format Axis → tick 'Values in reverse order', and set its Maximum to about 3 times the highest rain.",
            "Flow duration curve: select Exceedance and the flow columns → Insert → Scatter with straight lines → right-click the vertical axis → tick 'Logarithmic scale'.",
            "Trendline: right-click the points → Add Trendline → Linear → tick 'Display equation' and 'Display R-squared'.",
            "Every chart needs axis titles with units: Chart Design → Add Chart Element → Axis Titles."],
           CAMELS_NOTE + " Four catchments, 2000 to 2002.")
    data = {b: load_basin(b) for b in basins}
    ws = wb.create_sheet("Data")
    cols = ["Date"] + [f"Rain {short[b]}" for b in basins] + [f"Flow {short[b]}" for b in basins]
    header_row(ws, 1, 1, ["Date"] + [f"Rain (mm), {short[b]}" for b in basins] + [f"Flow (mm/day), {short[b]}" for b in basins])
    widths(ws, {"A": 12, **{c: 14 for c in "BCDEFGHI"}})
    for i in range(len(data[basins[0]])):
        r = i + 2
        ws.cell(row=r, column=1, value=data[basins[0]].Date[i].to_pydatetime()).number_format = "dd-mmm-yyyy"
        for j, b in enumerate(basins):
            ws.cell(row=r, column=2 + j, value=float(data[b].Rain[i])).number_format = "0.0"
            ws.cell(row=r, column=6 + j, value=float(data[b].Flow[i])).number_format = "0.000"
    ws.freeze_panes = "B2"
    N = len(data[basins[0]]); last = N + 1

    # Hydrograph sheet (2001, Falling River)
    ws = wb.create_sheet("Hydrograph")
    widths(ws, {"A": 12, "B": 10, "C": 12})
    header_row(ws, 1, 1, ["Date", "Rain (mm)", "Flow (mm/day)"])
    start = int((data["02064000"].Date < "2001-01-01").sum()) + 2
    for k in range(365):
        r = 2 + k
        ws[f"A{r}"] = f"=Data!A{start+k}"; ws[f"A{r}"].number_format = "dd-mmm-yy"
        ws[f"B{r}"] = f"=Data!D{start+k}"; ws[f"B{r}"].number_format = "0.0"
        ws[f"C{r}"] = f"=Data!H{start+k}"; ws[f"C{r}"].number_format = "0.000"
    yr = data["02064000"][data["02064000"].Date.dt.year == 2001]
    line = LineChart()
    line.add_data(Reference(ws, min_col=3, min_row=1, max_row=366), titles_from_data=True)
    line.set_categories(Reference(ws, min_col=1, min_row=2, max_row=366))
    line.series[0].graphicalProperties.line.width = 15000
    line.y_axis.title = "Flow (mm/day)"; line.y_axis.scaling.min = 0; line.y_axis.scaling.max = round(float(yr.Flow.max()) * 1.8, 1)
    line.x_axis.number_format = "mmm"; line.x_axis.title = "Date (2001)"
    bar = BarChart()
    bar.add_data(Reference(ws, min_col=2, min_row=1, max_row=366), titles_from_data=True)
    bar.y_axis.axId = 200; bar.y_axis.title = "Rain (mm/day)"
    bar.y_axis.scaling.orientation = "maxMin"; bar.y_axis.scaling.min = 0; bar.y_axis.scaling.max = float(np.ceil(yr.Rain.max() * 2.5 / 10) * 10)
    bar.y_axis.crosses = "max"; bar.x_axis.delete = True; bar.gapWidth = 0; bar.y_axis.delete = False; bar.y_axis.majorGridlines = None
    tidy_chart(line, "Hydrograph and hyetograph: Falling River, Virginia, 2001", "Date (2001)", "Flow (mm/day)", 24, 11)
    line += bar
    ws.add_chart(line, "E2")
    note(ws, "E26", f"The rain axis maximum ({bar.y_axis.scaling.max:.0f} mm) and flow axis maximum were set so the bars and the line do not overlap.")

    # Flow duration curve
    ws = wb.create_sheet("Flow duration")
    widths(ws, {"A": 8, "B": 14, **{c: 16 for c in "CDEF"}, "G": 3, "H": 60})
    header_row(ws, 1, 1, ["Rank", "Exceedance (%)"] + [short[b] for b in basins])
    for k in range(N):
        r = 2 + k
        ws[f"A{r}"] = k + 1
        ws[f"B{r}"] = f"=A{r}/(COUNT($A$2:$A${last})+1)*100"; ws[f"B{r}"].number_format = "0.00"
        for j in range(4):
            col = "CDEF"[j]; src = "FGHI"[j]
            ws[f"{col}{r}"] = f"=LARGE(Data!${src}$2:${src}${last},$A{r})"; ws[f"{col}{r}"].number_format = "0.000"
    note(ws, "H2", "B2: exceedance probability = rank ÷ (n + 1) × 100 (the Weibull formula).")
    note(ws, "H3", "C2: =LARGE(Data!$F$2:$F$1097,$A2) gives the 1st, 2nd, 3rd... largest flow.")
    note(ws, "H4", "So the flows come out sorted from high to low, without using Sort.")
    note(ws, "H5", "A flat curve means steady, groundwater-fed flow; a steep curve means flashy flow.")
    header_row(ws, 7, 8, ["Flow (mm/day) exceeded", "Q5 (high flow)", "Q50 (median)", "Q95 (low flow)"])
    for j in range(4):
        r = 8 + j; src = "FGHI"[j]
        put(ws, f"H{r}", short[basins[j]], border=True)
        calc(ws, f"I{r}", f"=PERCENTILE(Data!{src}2:{src}{last},0.95)", "0.00")
        calc(ws, f"J{r}", f"=MEDIAN(Data!{src}2:{src}{last})", "0.00")
        calc(ws, f"K{r}", f"=PERCENTILE(Data!{src}2:{src}{last},0.05)", "0.000")
    widths(ws, {"I": 14, "J": 14, "K": 14})
    note(ws, "H12", "Careful: Q95 is the flow exceeded 95% of the time, so it is the 5th PERCENTILE.")
    ch = ScatterChart(); tidy_chart(ch, "Flow duration curves, 2000 to 2002", "Exceedance probability (%)", "Flow (mm/day), log scale", 18, 10)
    xs = Reference(ws, min_col=2, min_row=2, max_row=last)
    for j in range(4):
        s = Series(Reference(ws, min_col=3 + j, min_row=1, max_row=last), xs, title_from_data=True)
        s.marker.symbol = "none"; s.smooth = False; ch.series.append(s)
    ch.y_axis.scaling.logBase = 10; ch.y_axis.scaling.min = 0.01; ch.x_axis.scaling.min = 0; ch.x_axis.scaling.max = 100
    ch.y_axis.crossesAt = 0.01
    ws.add_chart(ch, "H14")

    # Double mass curve
    ws = wb.create_sheet("Double mass")
    widths(ws, {"A": 12, **{c: 13 for c in "BCDEFGHI"}, "J": 3, "K": 60})
    header_row(ws, 1, 1, ["Date"] + [f"Cumulative rain (mm), {short[b]}" for b in basins] + [f"Cumulative flow (mm), {short[b]}" for b in basins])
    for k in range(N):
        r = 2 + k
        ws[f"A{r}"] = f"=Data!A{r}"; ws[f"A{r}"].number_format = "dd-mmm-yyyy"
        for j in range(8):
            col = "BCDEFGHI"[j]
            ws[f"{col}{r}"] = f"=Data!{col}{r}" if k == 0 else f"={col}{r-1}+Data!{col}{r}"
            ws[f"{col}{r}"].number_format = "0"
    note(ws, "K2", "B3: =B2+Data!B3 adds today's rain to yesterday's running total.")
    note(ws, "K3", "A straight line means the rain and flow records are consistent.")
    note(ws, "K4", "A sudden bend can mean a moved gauge, a new dam or an error in the data.")
    ch = ScatterChart(); tidy_chart(ch, "Double mass curves", "Cumulative rainfall (mm)", "Cumulative runoff (mm)", 16, 10)
    for j in range(4):
        s = Series(Reference(ws, min_col=6 + j, min_row=2, max_row=last), Reference(ws, min_col=2 + j, min_row=2, max_row=last), title=short[basins[j]])
        s.marker.symbol = "none"; ch.series.append(s)
    ws.add_chart(ch, "K6")

    # Monthly scatter
    ws = wb.create_sheet("Rain and runoff")
    widths(ws, {"A": 12, "B": 14, "C": 14, "D": 3, "E": 60})
    header_row(ws, 1, 1, ["Month", "Rain (mm)", "Runoff (mm)"])
    for k in range(36):
        r = 2 + k
        y, mth = 2000 + k // 12, k % 12 + 1
        ws[f"A{r}"] = f"=DATE({y},{mth},1)"; ws[f"A{r}"].number_format = "mmm-yyyy"
        ws[f"B{r}"] = f"=SUMIFS(Data!$D$2:$D${last},Data!$A$2:$A${last},\">=\"&A{r},Data!$A$2:$A${last},\"<\"&DATE(YEAR(A{r}),MONTH(A{r})+1,1))"
        ws[f"C{r}"] = f"=SUMIFS(Data!$H$2:$H${last},Data!$A$2:$A${last},\">=\"&A{r},Data!$A$2:$A${last},\"<\"&DATE(YEAR(A{r}),MONTH(A{r})+1,1))"
        ws[f"B{r}"].number_format = "0"; ws[f"C{r}"].number_format = "0.0"
    put(ws, "A39", "Correlation, r", bold=True); calc(ws, "B39", "=CORREL(B2:B37,C2:C37)", "0.00")
    put(ws, "A40", "Slope", bold=True); calc(ws, "B40", "=SLOPE(C2:C37,B2:B37)", "0.000")
    put(ws, "A41", "Intercept", bold=True); calc(ws, "B41", "=INTERCEPT(C2:C37,B2:B37)", "0.0")
    put(ws, "A42", "R²", bold=True); calc(ws, "B42", "=RSQ(C2:C37,B2:B37)", "0.00")
    note(ws, "E2", "B2 adds the rain between the 1st of this month and the 1st of next month:")
    note(ws, "E3", "=SUMIFS(rain, dates, \">=\"&A2, dates, \"<\"&DATE(YEAR(A2),MONTH(A2)+1,1))")
    note(ws, "E4", "The & joins the text \">=\" to the date, to make a condition.")
    note(ws, "E5", "CORREL, SLOPE, INTERCEPT and RSQ give the same numbers as the chart trendline.")
    ch = ScatterChart(); tidy_chart(ch, "Monthly rainfall and runoff, Falling River", "Monthly rainfall (mm)", "Monthly runoff (mm)", 14, 9)
    s = Series(Reference(ws, min_col=3, min_row=2, max_row=37), Reference(ws, min_col=2, min_row=2, max_row=37), title="Months")
    points(s)
    s.trendline = Trendline(trendlineType="linear", dispRSqr=True, dispEq=True)
    ch.series.append(s); ch.legend = None
    ws.add_chart(ch, "E8")

    ws = wb.create_sheet("Practice")
    widths(ws, {"A": 3, "B": 90, "C": 14, "D": 14})
    title(ws, "Practice: make the charts yourself", "B1", "Follow the steps on the Read me sheet. Then answer the questions; the green word checks your number.")
    steps = ["1. On a new sheet, make a hydrograph with hyetograph for the Narraguagus (Maine) catchment in 2001 (Data columns B and F).",
             "    Can you see the spring snowmelt peak in April that has no rain above it?",
             "2. Add the Maine catchment to the Rain and runoff idea: make its monthly scatter plot with a trendline.",
             "3. Make a flow duration curve for Marsh Creek only, and change the vertical axis between linear and logarithmic. Which is easier to read?"]
    for k, t in enumerate(steps):
        put(ws, f"B{4+k}", t, wrap=True)
    header_row(ws, 9, 2, ["Question", "Your answer", "Check"])
    qs = [("4. Q95 low flow of Marsh Creek (mm/day). Hint: =PERCENTILE(Data!G2:G1097,0.05)", f"PERCENTILE(Data!G2:G{last},0.05)"),
          ("5. Total runoff of the Maine catchment over the 3 years (mm). Hint: the last cell of a column on the Double mass sheet", "'Double mass'!F1097"),
          ("6. Correlation between daily rain and daily flow at Falling River (Data columns D and H)", f"CORREL(Data!D2:D{last},Data!H2:H{last})")]
    for k, (t, a) in enumerate(qs):
        r = 10 + k
        put(ws, f"B{r}", t, border=True, wrap=True); todo(ws, f"C{r}", "0.000"); check(ws, f"D{r}", f"C{r}", a)
    wb.save(os.path.join(OUT, "04-charts-for-hydrology.xlsx"))


if __name__ == "__main__":
    lesson01(); lesson02(); lesson03(); lesson04()
    print("lessons 1-4 written")
