"""Excel lessons 5 to 8: hydrological analysis, lookups, frequency analysis, trends."""
import os
import numpy as np
import pandas as pd
from openpyxl.chart import LineChart, BarChart, ScatterChart, Reference, Series
from openpyxl.chart.trendline import Trendline
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from common import *


# ------------------------------------------------------------------------------------------------
def lesson05():
    wb = new_workbook()
    b = "02064000"
    att = attributes().set_index("gauge_id")
    d = load_basin(b)
    lat = float(att.loc[b, "gauge_lat"])
    readme(wb, "Lesson 5: Hydrological analysis – PET, water balance, baseflow and recession",
           ["Potential evapotranspiration (PET) by the Hargreaves method, using only temperature and latitude",
            "Water balance: runoff ratio, aridity index, actual ET and the Budyko curve",
            "Baseflow separation with the Lyne–Hollick digital filter, and the Baseflow Index (BFI)",
            "Recession analysis: −dQ/dt = a·Q^b, fitted with SLOPE and INTERCEPT on logarithms",
            "Checking your results against the published CAMELS values"],
           ["Open Settings. The blue cells (latitude, filter parameter α) drive the whole workbook.",
            "Open Analysis: one row per day. Read the headers from left to right: each column is one step of the method.",
            "Open Water balance to see the results, and compare them with the CAMELS values.",
            "Open Recession: the recession points are collected from the Analysis sheet with INDEX and MATCH, then fitted.",
            "Change α in Settings from 0.925 to 0.98 and watch the BFI change. This is why you must always report α.",
            "Do the Practice sheet."],
           CAMELS_NOTE + f" Catchment: Falling River near Naruna, Virginia (latitude {lat:.2f}°N), 2000 to 2002.",
           extra=[("Methods", [
               "Hargreaves: PET = 0.0023 × Ra × (Tmean + 17.8) × √(Tmax − Tmin), with Ra from FAO-56 equations 21 to 25.",
               "Lyne–Hollick filter (one forward pass): f(t) = α·f(t−1) + (1+α)/2 · (Q(t) − Q(t−1)), kept between 0 and Q(t). Baseflow = Q − f.",
               "CAMELS uses three passes (forward, backward, forward), so its BFI is a little lower. The Python course, Lesson 5, does all three passes.",
               "Recession points: days when flow has fallen for at least 3 days in a row. Q = mean of two days, −dQ/dt = drop in flow."])])
    ws = wb.create_sheet("Settings")
    widths(ws, {"A": 3, "B": 40, "C": 12, "D": 70})
    title(ws, "Settings", "B1")
    put(ws, "B3", "Latitude of the catchment (degrees north)"); inp(ws, "C3", round(lat, 3), "0.000")
    put(ws, "B4", "Lyne–Hollick filter parameter, α (-)"); inp(ws, "C4", 0.925, "0.000")
    note(ws, "D3", "Source: CAMELS attribute gauge_lat. For an Indian catchment use its own latitude.")
    note(ws, "D4", "0.925 is the usual value (Nathan and McMahon 1990; used by CAMELS).")

    ws = wb.create_sheet("Analysis")
    hdr = ["Date", "Rain (mm)", "Tmax (°C)", "Tmin (°C)", "Flow (mm/day)", "Day of year", "Earth–Sun distance factor",
           "Solar declination (rad)", "Sunset hour angle (rad)", "Ra (mm/day)", "PET (mm/day)", "Quickflow, f (mm/day)",
           "Baseflow (mm/day)", "Recession day? (1 = yes)", "Recession Q (mm/day)", "Recession −dQ/dt (mm/day²)", "Recession count"]
    header_row(ws, 1, 1, hdr)
    ws.row_dimensions[1].height = 45
    widths(ws, {"A": 12, **{c: 11 for c in "BCDEFGHIJKLMNOPQ"}})
    LAT = "RADIANS(Settings!$C$3)"; AL = "Settings!$C$4"
    for i, rec in enumerate(d.itertuples(), start=2):
        ws.cell(row=i, column=1, value=rec.Date.to_pydatetime()).number_format = "dd-mmm-yyyy"
        for j, v in enumerate([rec.Rain, rec.Tmax, rec.Tmin, rec.Flow], start=2):
            c = ws.cell(row=i, column=j, value=float(v)); c.font = font(color=BLUE); c.number_format = "0.000" if j == 5 else "0.0"
        ws[f"F{i}"] = f"=A{i}-DATE(YEAR(A{i}),1,0)"
        ws[f"G{i}"] = f"=1+0.033*COS(2*PI()*F{i}/365)"
        ws[f"H{i}"] = f"=0.409*SIN(2*PI()*F{i}/365-1.39)"
        ws[f"I{i}"] = f"=ACOS(-TAN({LAT})*TAN(H{i}))"
        ws[f"J{i}"] = f"=0.408*24*60/PI()*0.082*G{i}*(I{i}*SIN({LAT})*SIN(H{i})+COS({LAT})*COS(H{i})*SIN(I{i}))"
        ws[f"K{i}"] = f"=MAX(0,0.0023*J{i}*((C{i}+D{i})/2+17.8)*SQRT(MAX(C{i}-D{i},0)))"
        if i == 2:
            ws[f"L{i}"] = 0; ws[f"M{i}"] = "=E2"
        else:
            ws[f"L{i}"] = f"=MIN(E{i},MAX(0,{AL}*L{i-1}+(1+{AL})/2*(E{i}-E{i-1})))"
            ws[f"M{i}"] = f"=E{i}-L{i}"
        if i >= 5:
            ws[f"N{i}"] = f"=IF(AND(E{i}<E{i-1},E{i-1}<E{i-2},E{i-2}<E{i-3},E{i}>0),1,0)"
            ws[f"O{i}"] = f'=IF(N{i}=1,(E{i}+E{i-1})/2,"")'
            ws[f"P{i}"] = f'=IF(N{i}=1,E{i-1}-E{i},"")'
            ws[f"Q{i}"] = f"=Q{i-1}+N{i}"
        else:
            ws[f"N{i}"] = 0; ws[f"Q{i}"] = 0
        for col, fmt in zip("GHIJKLMOP", ["0.000", "0.000", "0.000", "0.00", "0.00", "0.000", "0.000", "0.000", "0.0000"]):
            ws[f"{col}{i}"].number_format = fmt
    last = len(d) + 1
    ws.freeze_panes = "B2"
    # how many recession points (to size the compact table)
    q = d.Flow.values
    npts = sum(1 for t in range(3, len(q)) if q[t] < q[t-1] < q[t-2] < q[t-3] and q[t] > 0)

    ws = wb.create_sheet("Water balance")
    widths(ws, {"A": 3, "B": 42, "C": 14, "D": 16, "E": 60})
    title(ws, "Water balance and signatures", "B1")
    header_row(ws, 3, 2, ["Quantity", "This workbook", "CAMELS value"])
    A = f"Analysis!$E$2:$E${last}"
    rows = [("Mean rainfall, P (mm/day)", f"=AVERAGE(Analysis!B2:B{last})", float(att.loc[b, "p_mean"]), "0.00"),
            ("Mean streamflow, Q (mm/day)", f"=AVERAGE({A})", float(att.loc[b, "q_mean"]), "0.00"),
            ("Mean PET (mm/day)", f"=AVERAGE(Analysis!K2:K{last})", float(att.loc[b, "pet_mean"]), "0.00"),
            ("Actual ET = P − Q (mm/day)", "=C4-C5", None, "0.00"),
            ("Runoff ratio, Q/P (-)", "=C5/C4", float(att.loc[b, "runoff_ratio"]), "0.00"),
            ("Aridity index, PET/P (-)", "=C6/C4", float(att.loc[b, "aridity"]), "0.00"),
            ("Evaporative index, ET/P (-)", "=C7/C4", None, "0.00"),
            ("Budyko–Fu ET/P for this aridity (w = 2.6)", "=1+C9-(1+C9^2.6)^(1/2.6)", None, "0.00"),
            ("Baseflow index, BFI (-)", f"=SUM(Analysis!M2:M{last})/SUM({A})", float(att.loc[b, "baseflow_index"]), "0.00"),
            ("Q95 low flow, exceeded 95% of days (mm/day)", f"=PERCENTILE({A},0.05)", float(att.loc[b, "q5"]), "0.000"),
            ("Q5 high flow, exceeded 5% of days (mm/day)", f"=PERCENTILE({A},0.95)", float(att.loc[b, "q95"]), "0.00")]
    for k, (lab, f, cam, fmt) in enumerate(rows):
        r = 4 + k
        put(ws, f"B{r}", lab, border=True); calc(ws, f"C{r}", f, fmt)
        if cam is not None:
            inp(ws, f"D{r}", round(cam, 3), fmt)
    note(ws, "E4", "CAMELS values (blue) come from the CAMELS attribute table, period 1989 to 2009.")
    note(ws, "E5", "Our period (2000 to 2002) includes the 2001–2002 drought in Virginia, so less rain became flow.")
    note(ws, "E6", "CAMELS PET uses Priestley–Taylor; Hargreaves often gives higher PET in humid places.")
    note(ws, "E12", "Our BFI uses one filter pass; CAMELS uses three, which gives a lower BFI.")
    note(ws, "E13", "Careful with names: CAMELS calls the low flow 'q5' (5th percentile); hydrologists call it Q95.")
    ws2 = wb["Analysis"]
    ch = LineChart(); tidy_chart(ch, "Streamflow and baseflow, Falling River", "Date", "Flow (mm/day)", 24, 10)
    ch.add_data(Reference(ws2, min_col=5, min_row=1, max_row=last), titles_from_data=True)
    ch.add_data(Reference(ws2, min_col=13, min_row=1, max_row=last), titles_from_data=True)
    ch.set_categories(Reference(ws2, min_col=1, min_row=2, max_row=last))
    ch.x_axis.number_format = "mmm-yy"; ch.series[1].graphicalProperties.line.dashStyle = "dash"
    for s in ch.series:
        s.graphicalProperties.line.width = 12000
    ws.add_chart(ch, "B17")

    ws = wb.create_sheet("Recession")
    widths(ws, {"A": 8, "B": 14, "C": 16, "D": 12, "E": 12, "F": 16, "G": 3, "H": 36, "I": 14, "J": 60})
    header_row(ws, 1, 1, ["Point", "Q (mm/day)", "−dQ/dt (mm/day²)", "ln Q", "ln(−dQ/dt)", "Fitted −dQ/dt"])
    for k in range(npts):
        r = 2 + k
        ws[f"A{r}"] = k + 1
        ws[f"B{r}"] = f"=INDEX(Analysis!$O$2:$O${last},MATCH(A{r},Analysis!$Q$2:$Q${last},0))"
        ws[f"C{r}"] = f"=INDEX(Analysis!$P$2:$P${last},MATCH(A{r},Analysis!$Q$2:$Q${last},0))"
        ws[f"D{r}"] = f"=LN(B{r})"; ws[f"E{r}"] = f"=LN(C{r})"
        ws[f"F{r}"] = f"=$I$3*B{r}^$I$4"
        for col, fmt in zip("BCDEF", ["0.000", "0.0000", "0.00", "0.00", "0.0000"]):
            ws[f"{col}{r}"].number_format = fmt
    L = npts + 1
    put(ws, "H2", "Number of recession points", border=True); calc(ws, "I2", f"=MAX(Analysis!Q2:Q{last})")
    put(ws, "H3", "a (from INTERCEPT)", border=True); calc(ws, "I3", f"=EXP(INTERCEPT(E2:E{L},D2:D{L}))", "0.0000")
    put(ws, "H4", "b (from SLOPE)", border=True); calc(ws, "I4", f"=SLOPE(E2:E{L},D2:D{L})", "0.00")
    put(ws, "H5", "R² of the fit", border=True); calc(ws, "I5", f"=RSQ(E2:E{L},D2:D{L})", "0.00")
    note(ws, "J2", "Point k is found with MATCH(k, Recession count, 0): the first day the count reaches k.")
    note(ws, "J3", "Taking logarithms turns −dQ/dt = a·Q^b into a straight line: ln(−dQ/dt) = ln a + b·ln Q.")
    note(ws, "J4", "So SLOPE gives b and EXP(INTERCEPT) gives a.")
    note(ws, "J5", f"This table has {npts} rows, sized for this data. With new data, check that I2 still equals {npts}.")
    note(ws, "J6", "b = 1 means the catchment drains like one linear reservoir.")
    ch = ScatterChart(); tidy_chart(ch, "Recession plot (log–log)", "Q (mm/day)", "−dQ/dt (mm/day²)", 15, 10)
    s = Series(Reference(ws, min_col=3, min_row=2, max_row=L), Reference(ws, min_col=2, min_row=2, max_row=L), title="Recession points")
    points(s, size=4); ch.series.append(s)
    s2 = Series(Reference(ws, min_col=6, min_row=2, max_row=L), Reference(ws, min_col=2, min_row=2, max_row=L), title="Fitted power law")
    points(s2, "D55E00", 3); ch.series.append(s2)
    ch.x_axis.scaling.logBase = 10; ch.y_axis.scaling.logBase = 10
    ws.add_chart(ch, "H8")

    ws = wb.create_sheet("Practice")
    widths(ws, {"A": 3, "B": 90, "C": 14, "D": 14})
    title(ws, "Practice", "B1", "Use the Analysis sheet. Put Settings!C4 back to 0.925 before you start.")
    header_row(ws, 4, 2, ["Task", "Your answer", "Check"])
    D_ = f"Analysis!$A$2:$A${last}"
    tasks = [("1. Mean annual PET (mm per year). Hint: mean daily PET × 365.25", f"AVERAGE(Analysis!K2:K{last})*365.25"),
             ("2. Highest daily PET in the record (mm/day)", f"MAX(Analysis!K2:K{last})"),
             ("3. Runoff ratio of 2001 only. Hint: SUMIFS with dates between DATE(2001,1,1) and DATE(2001,12,31)",
              f"SUMIFS(Analysis!E2:E{last},{D_},\">=\"&DATE(2001,1,1),{D_},\"<=\"&DATE(2001,12,31))/SUMIFS(Analysis!B2:B{last},{D_},\">=\"&DATE(2001,1,1),{D_},\"<=\"&DATE(2001,12,31))"),
             ("4. Baseflow index of 2002 only", f"SUMIFS(Analysis!M2:M{last},{D_},\">=\"&DATE(2002,1,1))/SUMIFS(Analysis!E2:E{last},{D_},\">=\"&DATE(2002,1,1))"),
             ("5. Total baseflow over the 3 years (mm)", f"SUM(Analysis!M2:M{last})"),
             ("6. Recession rate predicted by the fit at Q = 0.5 mm/day (mm/day²). Hint: a × 0.5^b", "Recession!I3*0.5^Recession!I4")]
    for k, (t, a) in enumerate(tasks):
        r = 5 + k
        put(ws, f"B{r}", t, border=True, wrap=True); todo(ws, f"C{r}", "0.000"); check(ws, f"D{r}", f"C{r}", a)
    wb.save(os.path.join(OUT, "05-hydrological-analysis.xlsx"))


# ------------------------------------------------------------------------------------------------
def lesson06():
    wb = new_workbook()
    att = attributes()
    cols = {"gauge_id": "Gauge ID", "gauge_name": "Name", "gauge_lat": "Latitude", "gauge_lon": "Longitude",
            "area_gages2": "Area (km²)", "elev_mean": "Mean elevation (m)", "slope_mean": "Mean slope (m/km)",
            "p_mean": "Mean rainfall (mm/day)", "pet_mean": "Mean PET (mm/day)", "aridity": "Aridity (-)",
            "frac_snow": "Snow fraction (-)", "frac_forest": "Forest fraction (-)", "soil_depth_pelletier": "Soil depth (m)",
            "q_mean": "Mean flow (mm/day)", "runoff_ratio": "Runoff ratio (-)", "baseflow_index": "Baseflow index (-)",
            "high_q_freq": "High flow days per year"}
    t = att[list(cols)].rename(columns=cols)
    t["Name"] = t["Name"].str.title()
    readme(wb, "Lesson 6: Lookups, tables, sorting, filtering and conditional formatting",
           ["Excel Tables: a named, filterable table that grows by itself",
            "INDEX and MATCH: look up any attribute of any catchment (and why it is better than VLOOKUP)",
            "Drop-down lists with Data Validation",
            "COUNTIFS and AVERAGEIFS for summary tables by class",
            "Sort, Filter and conditional formatting (data bars and colour scales)",
            "PivotTables, step by step"],
           ["Open Catchments: 671 real catchments, one row each. Click the small arrows in the header row to sort and filter.",
            "Try: filter Aridity (-) to 'Greater than 1' to see only dry catchments. Then clear the filter.",
            "Columns R and S are formulas inside the Table. Click R2: the formula uses column names, like [@[Aridity (-)]].",
            "Open Find a catchment and choose a Gauge ID from the drop-down list in C4. Every value updates with INDEX and MATCH.",
            "Open Summary: counts and averages for each climate class and flow regime.",
            "Make a PivotTable (steps below) and check that it gives the same numbers as the Summary sheet.",
            "Do the Practice sheet."],
           CAMELS_NOTE + " Attributes of all 671 CAMELS catchments.",
           extra=[("Making a PivotTable", [
               "1. Click anywhere inside the Catchments table.  2. Insert → PivotTable → New Worksheet → OK.",
               "3. Drag 'Climate class' to Rows, 'Flow regime' to Columns, and 'Gauge ID' to Values (it shows Count).",
               "4. Drag 'Baseflow index (-)' to Values too, click it → Value Field Settings → Average.",
               "5. Compare with the Summary sheet. A PivotTable does in seconds what COUNTIFS does with many formulas."]),
                  ("VLOOKUP and XLOOKUP", [
                      "VLOOKUP only looks to the right and breaks if you insert a column. INDEX/MATCH works in every direction.",
                      "Excel 365 also has XLOOKUP: =XLOOKUP(C4, Catchments[Gauge ID], Catchments[Name]) does the same job in one function."])])
    ws = wb.create_sheet("Catchments")
    last = write_frame(ws, t, fmts={"Latitude": "0.00", "Longitude": "0.00", "Area (km²)": "#,##0", "Mean elevation (m)": "0",
                                     "Mean slope (m/km)": "0.0", "Mean rainfall (mm/day)": "0.00", "Mean PET (mm/day)": "0.00",
                                     "Aridity (-)": "0.00", "Snow fraction (-)": "0.00", "Forest fraction (-)": "0.00",
                                     "Soil depth (m)": "0.00", "Mean flow (mm/day)": "0.00", "Runoff ratio (-)": "0.00",
                                     "Baseflow index (-)": "0.00", "High flow days per year": "0.0"})
    header_row(ws, 1, 18, ["Climate class", "Flow regime"])
    for r in range(2, last + 1):
        ws[f"R{r}"] = f'=IF(J{r}<1,"Humid",IF(J{r}<2,"Semi-arid","Arid"))'
        ws[f"S{r}"] = f'=IF(P{r}>0.6,"Groundwater fed",IF(P{r}<0.35,"Flashy","Mixed"))'
    tab = Table(displayName="Catchments", ref=f"A1:S{last}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(tab)
    widths(ws, {"A": 11, "B": 44, **{c: 11 for c in "CDEFGHIJKLMNOPQ"}, "R": 12, "S": 16})
    ws.row_dimensions[1].height = 45
    ws.freeze_panes = "C2"
    ws.conditional_formatting.add(f"P2:P{last}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="5B9BD5"))
    ws.conditional_formatting.add(f"H2:H{last}", ColorScaleRule(start_type="min", start_color="FFF7BC", end_type="max", end_color="2C7FB8"))
    ws.conditional_formatting.add(f"J2:J{last}", ColorScaleRule(start_type="num", start_value=0.3, start_color="1A9641", mid_type="num",
                                                                 mid_value=1, mid_color="FFFFBF", end_type="num", end_value=3, end_color="D7191C"))
    R = lambda col: f"Catchments!${col}$2:${col}${last}"

    ws = wb.create_sheet("Find a catchment")
    widths(ws, {"A": 3, "B": 30, "C": 34, "D": 18, "E": 18, "F": 3, "G": 70})
    title(ws, "Find a catchment", "B1", "Choose a Gauge ID in the yellow cell. Everything below is looked up with INDEX and MATCH.")
    put(ws, "B4", "Gauge ID", bold=True)
    c = put(ws, "C4", "02064000", fill=YELLOW, bold=True, border=True)
    dv = DataValidation(type="list", formula1=f"={R('A')}", allow_blank=False)
    ws.add_data_validation(dv); dv.add("C4")
    put(ws, "B5", "Row in the table", bold=True); calc(ws, "C5", f"=MATCH(C4,{R('A')},0)")
    header_row(ws, 7, 2, ["Attribute", "Value", "Rank among 671 (1 = highest)", "Percentile (%)"])
    for k, name in enumerate(list(cols.values())[1:]):
        r = 8 + k
        colL = "BCDEFGHIJKLMNOPQ"[k]
        put(ws, f"B{r}", name, border=True)
        calc(ws, f"C{r}", f"=INDEX({R(colL)},$C$5)", "0.00" if k else None)
        if k >= 1:
            calc(ws, f"D{r}", f"=RANK(C{r},{R(colL)},0)")
            calc(ws, f"E{r}", f"=PERCENTRANK({R(colL)},C{r})*100", "0")
    for r, cl in [(24, "R"), (25, "S")]:
        put(ws, f"B{r}", "Climate class" if cl == "R" else "Flow regime", border=True)
        calc(ws, f"C{r}", f"=INDEX({R(cl)},$C$5)")
    note(ws, "G4", "C4 has a drop-down list: Data → Data Validation → List, source = the Gauge ID column.")
    note(ws, "G5", "C5: =MATCH(C4, Gauge ID column, 0) finds the row number. The 0 means 'exact match'.")
    note(ws, "G8", "C8: =INDEX(Name column, C5) returns the value in that row.")
    note(ws, "G9", "MATCH once, then INDEX many times: fast and easy to check.")
    note(ws, "G10", "D: RANK(value, column, 0) gives 1 to the highest value.")
    note(ws, "G11", "E: PERCENTRANK gives the share of catchments with a lower value.")

    ws = wb.create_sheet("Summary")
    widths(ws, {"A": 3, "B": 22, **{c: 15 for c in "CDEFG"}, "H": 3, "I": 60})
    title(ws, "Summary by climate class and flow regime", "B1")
    classes = ["Humid", "Semi-arid", "Arid"]; regimes = ["Groundwater fed", "Mixed", "Flashy"]
    header_row(ws, 3, 2, ["Climate class", "Number of catchments", "Mean runoff ratio", "Mean baseflow index", "Mean rainfall (mm/day)", "Mean aridity"])
    for k, cl in enumerate(classes):
        r = 4 + k
        put(ws, f"B{r}", cl, border=True)
        calc(ws, f"C{r}", f"=COUNTIF({R('R')},B{r})")
        calc(ws, f"D{r}", f"=AVERAGEIF({R('R')},B{r},{R('O')})", "0.00")
        calc(ws, f"E{r}", f"=AVERAGEIF({R('R')},B{r},{R('P')})", "0.00")
        calc(ws, f"F{r}", f"=AVERAGEIF({R('R')},B{r},{R('H')})", "0.00")
        calc(ws, f"G{r}", f"=AVERAGEIF({R('R')},B{r},{R('J')})", "0.00")
    put(ws, "B7", "All", bold=True, border=True); calc(ws, "C7", "=SUM(C4:C6)", None, True)
    put(ws, "B9", "Number of catchments", bold=True)
    header_row(ws, 10, 2, ["Climate class ↓  Flow regime →"] + regimes + ["Total"])
    for k, cl in enumerate(classes):
        r = 11 + k
        put(ws, f"B{r}", cl, border=True)
        for j, rg in enumerate(regimes):
            col = "CDE"[j]
            calc(ws, f"{col}{r}", f"=COUNTIFS({R('R')},$B{r},{R('S')},{col}$10)")
        calc(ws, f"F{r}", f"=SUM(C{r}:E{r})", None, True)
    header_row(ws, 16, 2, ["Rank", "Gauge ID", "Name", "Mean rainfall (mm/day)", "Baseflow index (-)"])
    put(ws, "B15", "The 10 wettest catchments", bold=True)
    for k in range(10):
        r = 17 + k
        put(ws, f"B{r}", k + 1, border=True)
        calc(ws, f"E{r}", f"=LARGE({R('H')},B{r})", "0.00")
        calc(ws, f"C{r}", f"=INDEX({R('A')},MATCH(E{r},{R('H')},0))")
        calc(ws, f"D{r}", f"=INDEX({R('B')},MATCH(E{r},{R('H')},0))")
        calc(ws, f"F{r}", f"=INDEX({R('P')},MATCH(E{r},{R('H')},0))", "0.00")
    ws.column_dimensions["D"].width = 40
    note(ws, "I4", "C4: =COUNTIF(Climate class column, B4)")
    note(ws, "I5", "D4: =AVERAGEIF(Climate class column, B4, Runoff ratio column)")
    note(ws, "I11", "C11: =COUNTIFS(class column, $B11, regime column, C$10): two conditions at once.")
    note(ws, "I17", "LARGE(column, k) gives the k-th largest value; INDEX/MATCH finds its row.")
    note(ws, "I18", "Look at the baseflow index of the wettest catchments. Is there a pattern?")
    ch = BarChart(); tidy_chart(ch, "Number of catchments by class and regime", "Climate class", "Number of catchments", 15, 8)
    ch.add_data(Reference(ws, min_col=3, max_col=5, min_row=10, max_row=13), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=2, min_row=11, max_row=13))
    ws.add_chart(ch, "I21")

    ws = wb.create_sheet("Practice")
    widths(ws, {"A": 3, "B": 90, "C": 14, "D": 14})
    title(ws, "Practice", "B1", "Use the Catchments sheet. Example: =INDEX(Catchments!P2:P672, MATCH(\"01022500\", Catchments!A2:A672, 0))")
    header_row(ws, 4, 2, ["Task", "Your answer", "Check"])
    tasks = [("1. Baseflow index of gauge 01022500 (use INDEX and MATCH; the ID is text, so put it in quotes)",
              f"INDEX({R('P')},MATCH(\"01022500\",{R('A')},0))"),
             ("2. Number of catchments with a snow fraction above 0.3", f"COUNTIF({R('K')},\">0.3\")"),
             ("3. Mean runoff ratio of the Arid catchments", f"AVERAGEIF({R('R')},\"Arid\",{R('O')})"),
             ("4. Area of the largest catchment (km²)", f"MAX({R('E')})"),
             ("5. Latitude of the catchment with the highest baseflow index", f"INDEX({R('C')},MATCH(MAX({R('P')}),{R('P')},0))"),
             ("6. Number of Humid catchments that are Flashy", f"COUNTIFS({R('R')},\"Humid\",{R('S')},\"Flashy\")"),
             ("7. Correlation between Aridity and Runoff ratio (CORREL)", f"CORREL({R('J')},{R('O')})")]
    for k, (tx, a) in enumerate(tasks):
        r = 5 + k
        put(ws, f"B{r}", tx, border=True, wrap=True); todo(ws, f"C{r}", "0.000"); check(ws, f"D{r}", f"C{r}", a)
    wb.save(os.path.join(OUT, "06-lookups-tables-and-filters.xlsx"))


# ------------------------------------------------------------------------------------------------
def debilt():
    k = pd.read_csv(os.path.join(DATA, "knmi-debilt", "debilt-rain-evaporation-1980-2020.csv"), parse_dates=["Date"])
    return k[k.Date <= "2019-12-31"].reset_index(drop=True)


def write_debilt(wb):
    k = debilt()
    ws = wb.create_sheet("Data")
    header_row(ws, 1, 1, ["Date", "Rain (mm)", "Evaporation (mm)"])
    for i, rec in enumerate(k.itertuples(), start=2):
        ws.cell(row=i, column=1, value=rec.Date.to_pydatetime()).number_format = "dd-mmm-yyyy"
        ws.cell(row=i, column=2, value=float(rec.Rain)).number_format = "0.0"
        ws.cell(row=i, column=3, value=float(rec.Evaporation)).number_format = "0.0"
    widths(ws, {"A": 12, "B": 11, "C": 15})
    ws.freeze_panes = "A2"
    return len(k) + 1


def lesson07():
    wb = new_workbook()
    readme(wb, "Lesson 7: Frequency analysis of extreme rainfall",
           ["The annual maximum series, made with MAXIFS",
            "Plotting positions (Weibull) and empirical return periods with RANK",
            "Gumbel (EV1) distribution by the method of moments and by Chow's frequency factor",
            "Log-normal and Log-Pearson Type III distributions with NORMSINV and the Wilson–Hilferty formula",
            "Design rainfall for 2 to 200 years, the return period of a given rainfall, and the risk of failure"],
           ["Open Annual maxima: one row per year. Each value is a MAXIFS over 40 years of daily data.",
            "Open Frequency: ranks, plotting positions and the fitted distributions. Compare the empirical and fitted values on the chart.",
            "Open Design values: change the blue return periods or the design life and read the results.",
            "Do the Practice sheet."],
           KNMI_NOTE,
           extra=[("Formulas", [
               "Weibull plotting position: P = m / (n + 1), return period T = 1 / P, where m is the rank (1 = largest).",
               "Gumbel: β = s·√6/π, u = mean − 0.5772·β, x(T) = u − β·ln(−ln(1 − 1/T)).",
               "Chow: x(T) = mean + K·s, with K = −(√6/π)·(0.5772 + ln(ln(T/(T−1)))). It gives the same answer as above.",
               "Log-normal: x(T) = exp(mean of ln x + z·standard deviation of ln x), with z = NORMSINV(1 − 1/T).",
               "Log-Pearson III: K = (2/Cs)·((1 + Cs·z/6 − Cs²/36)³ − 1), x(T) = 10^(mean of log x + K·sd of log x).",
               "Risk that the T-year event happens at least once in n years: R = 1 − (1 − 1/T)^n."])])
    last = write_debilt(wb)
    D = f"Data!$A$2:$A${last}"; Rn = f"Data!$B$2:$B${last}"
    ws = wb.create_sheet("Annual maxima")
    widths(ws, {"A": 8, "B": 22, "C": 20, "D": 3, "E": 70})
    header_row(ws, 1, 1, ["Year", "Annual maximum daily rain (mm)", "Annual total rain (mm)"])
    years = list(range(1980, 2020))
    for k, y in enumerate(years):
        r = 2 + k
        inp(ws, f"A{r}", y)
        calc(ws, f"B{r}", f'=_xlfn.MAXIFS({Rn},{D},">="&DATE(A{r},1,1),{D},"<"&DATE(A{r}+1,1,1))', "0.0")
        calc(ws, f"C{r}", f'=SUMIFS({Rn},{D},">="&DATE(A{r},1,1),{D},"<"&DATE(A{r}+1,1,1))', "0")
    n = len(years); L = n + 1
    note(ws, "E2", "B2: =MAXIFS(rain, dates, \">=\"&DATE(A2,1,1), dates, \"<\"&DATE(A2+1,1,1))")
    note(ws, "E3", "In words: the largest daily rain between 1 January of this year and 1 January of next year.")
    note(ws, "E4", "MAXIFS needs Excel 2019 or newer. In older Excel use the array formula {=MAX(IF(YEAR(dates)=A2, rain))}.")
    note(ws, "E5", "For India, use the water year (June to May) so one monsoon is not split between two years.")
    ch = BarChart(); tidy_chart(ch, "Annual maximum daily rainfall, De Bilt", "Year", "Rainfall (mm)", 20, 8)
    ch.add_data(Reference(ws, min_col=2, min_row=2, max_row=L)); ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=L))
    ch.legend = None
    ws.add_chart(ch, "E8")

    ws = wb.create_sheet("Frequency")
    widths(ws, {"A": 8, "B": 14, "C": 8, "D": 14, "E": 14, "F": 14, "G": 14, "H": 3, "I": 34, "J": 14, "K": 60})
    header_row(ws, 1, 1, ["Year", "Annual max (mm)", "Rank, m", "Probability, P", "Return period, T (years)", "Gumbel reduced variate, y", "ln of annual max"])
    for k in range(n):
        r = 2 + k
        ws[f"A{r}"] = f"='Annual maxima'!A{r}"
        ws[f"B{r}"] = f"='Annual maxima'!B{r}"; ws[f"B{r}"].number_format = "0.0"
        ws[f"C{r}"] = f"=RANK(B{r},$B$2:$B${L},0)"
        ws[f"D{r}"] = f"=C{r}/($J$2+1)"; ws[f"D{r}"].number_format = "0.000"
        ws[f"E{r}"] = f"=1/D{r}"; ws[f"E{r}"].number_format = "0.0"
        ws[f"F{r}"] = f"=-LN(-LN(1-D{r}))"; ws[f"F{r}"].number_format = "0.00"
        ws[f"G{r}"] = f"=LN(B{r})"; ws[f"G{r}"].number_format = "0.000"
    params = [("Number of years, n", f"=COUNT(B2:B{L})", "0"), ("Mean (mm)", f"=AVERAGE(B2:B{L})", "0.00"),
              ("Standard deviation, s (mm)", f"=STDEV(B2:B{L})", "0.00"), ("Skewness (-)", f"=SKEW(B2:B{L})", "0.00"),
              ("Gumbel scale, β (mm)", "=J4*SQRT(6)/PI()", "0.00"), ("Gumbel location, u (mm)", "=J3-0.5772*J6", "0.00"),
              ("Mean of ln x", f"=AVERAGE(G2:G{L})", "0.0000"), ("Std dev of ln x", f"=STDEV(G2:G{L})", "0.0000"),
              ("Mean of log10 x", f"=AVERAGE(G2:G{L})/LN(10)", "0.0000"), ("Std dev of log10 x", f"=STDEV(G2:G{L})/LN(10)", "0.0000"),
              ("Skewness of log10 x, Cs", f"=SKEW(G2:G{L})", "0.000")]
    put(ws, "I1", "Parameters", bold=True, fill=SUB)
    for k, (lab, f, fmt) in enumerate(params):
        r = 2 + k
        put(ws, f"I{r}", lab, border=True); calc(ws, f"J{r}", f, fmt)
    note(ws, "K2", "D2: Weibull plotting position = rank ÷ (n + 1).")
    note(ws, "K3", "F2: the Gumbel reduced variate. On this axis a Gumbel distribution is a straight line.")
    note(ws, "K12", "Skewness is the same for ln x and log10 x, because they differ only by a constant factor.")
    # line points for chart: T from design table
    header_row(ws, 15, 9, ["T for the line (years)", "y for the line", "Gumbel x (mm)"])
    for k, T in enumerate([1.05, 1.5, 2, 5, 10, 25, 50, 100, 200]):
        r = 16 + k
        inp(ws, f"I{r}", T)
        calc(ws, f"J{r}", f"=-LN(-LN(1-1/I{r}))", "0.00")
        calc(ws, f"K{r}", f"=$J$7+$J$6*J{r}", "0.0")
    ch = ScatterChart(); tidy_chart(ch, "Gumbel probability plot", "Gumbel reduced variate, y (-)", "Annual maximum daily rain (mm)", 16, 10)
    s = Series(Reference(ws, min_col=2, min_row=2, max_row=L), Reference(ws, min_col=6, min_row=2, max_row=L), title="Observed (Weibull)")
    points(s, "000000"); ch.series.append(s)
    s2 = Series(Reference(ws, min_col=11, min_row=16, max_row=24), Reference(ws, min_col=10, min_row=16, max_row=24), title="Gumbel fit")
    curve(s2); ch.series.append(s2)
    ws.add_chart(ch, "I27")

    ws = wb.create_sheet("Design values")
    widths(ws, {"A": 3, "B": 16, **{c: 15 for c in "CDEFGHI"}, "J": 3, "K": 60})
    title(ws, "Design rainfall for different return periods", "B1")
    header_row(ws, 3, 2, ["Return period, T (years)", "Non-exceedance, 1 − 1/T", "Gumbel y(T)", "Gumbel (mm)", "Chow K(T)", "Gumbel by Chow (mm)",
                          "Standard normal z", "Log-normal (mm)", "Log-Pearson III (mm)"])
    F = "Frequency!"
    for k, T in enumerate([2, 5, 10, 25, 50, 100, 200]):
        r = 4 + k
        inp(ws, f"B{r}", T)
        calc(ws, f"C{r}", f"=1-1/B{r}", "0.000")
        calc(ws, f"D{r}", f"=-LN(-LN(C{r}))", "0.000")
        calc(ws, f"E{r}", f"={F}$J$7+{F}$J$6*D{r}", "0.0")
        calc(ws, f"F{r}", f"=-(SQRT(6)/PI())*(0.5772+LN(LN(B{r}/(B{r}-1))))", "0.000")
        calc(ws, f"G{r}", f"={F}$J$3+F{r}*{F}$J$4", "0.0")
        calc(ws, f"H{r}", f"=NORMSINV(C{r})", "0.000")
        calc(ws, f"I{r}", f"=EXP({F}$J$8+H{r}*{F}$J$9)", "0.0")
        calc(ws, f"J{r}", f"=10^({F}$J$10+((2/{F}$J$12)*((1+{F}$J$12*H{r}/6-{F}$J$12^2/36)^3-1))*{F}$J$11)", "0.0")
    ws.column_dimensions["J"].width = 15
    widths(ws, {"K": 3, "L": 60})
    note(ws, "L4", "Columns E and G agree: two ways of writing the same Gumbel formula.")
    note(ws, "L5", "The three distributions agree for small T and differ for large T.")
    note(ws, "L6", "Choose the distribution that best fits the observed points, and report which one you used.")
    section(ws, "B13", "Return period of a given rainfall (Gumbel)", 4)
    put(ws, "B14", "Rainfall (mm)"); inp(ws, "C14", 50)
    put(ws, "B15", "Return period (years)"); calc(ws, "C15", f"=1/(1-EXP(-EXP(-(C14-{F}J7)/{F}J6)))", "0.0")
    section(ws, "B17", "Risk of failure during the design life", 4)
    put(ws, "B18", "Return period, T (years)"); inp(ws, "C18", 100)
    put(ws, "B19", "Design life, n (years)"); inp(ws, "C19", 30)
    put(ws, "B20", "Risk, R (%)"); calc(ws, "C20", "=(1-(1-1/C18)^C19)*100", "0.0")
    note(ws, "D20", "A '100-year' design still has about a 26% chance of being exceeded in 30 years.")

    ws = wb.create_sheet("Practice")
    widths(ws, {"A": 3, "B": 90, "C": 14, "D": 14})
    title(ws, "Practice", "B1", "Use the parameters on the Frequency sheet (column J).")
    header_row(ws, 4, 2, ["Task", "Your answer", "Check"])
    tasks = [("1. Gumbel 1000-year daily rainfall (mm)", f"{F}J7-{F}J6*LN(-LN(1-1/1000))"),
             ("2. Return period (years) of 40 mm in one day, by Gumbel", f"1/(1-EXP(-EXP(-(40-{F}J7)/{F}J6)))"),
             ("3. Log-normal 25-year rainfall (mm)", f"EXP({F}J8+NORMSINV(1-1/25)*{F}J9)"),
             ("4. Risk (as a fraction) that a 50-year event happens at least once in 20 years", "1-(1-1/50)^20"),
             ("5. Empirical return period of the largest observed annual maximum (years)", f"({F}J2+1)/1"),
             ("6. Chow frequency factor K for T = 100 years", "-(SQRT(6)/PI())*(0.5772+LN(LN(100/99)))")]
    for k, (tx, a) in enumerate(tasks):
        r = 5 + k
        put(ws, f"B{r}", tx, border=True, wrap=True); todo(ws, f"C{r}", "0.000"); check(ws, f"D{r}", f"C{r}", a)
    wb.save(os.path.join(OUT, "07-flood-and-rainfall-frequency-analysis.xlsx"))


# ------------------------------------------------------------------------------------------------
def lesson08():
    wb = new_workbook()
    readme(wb, "Lesson 8: Trends, correlation and regression",
           ["Linear trend: SLOPE, INTERCEPT, RSQ and the t-test for the slope",
            "The Mann–Kendall trend test, built from SIGN and SUMPRODUCT",
            "Sen's slope: the median of all pairwise slopes",
            "Moving averages and anomalies",
            "Correlation between two variables (CORREL), and the Data Analysis ToolPak for regression"],
           ["Open Annual: 40 annual totals of rainfall and evaporation, made with SUMIFS from the daily data.",
            "Columns F and G are the Mann–Kendall helper columns. Click F2 and read how it compares one year with all later years.",
            "Open Trend tests: results of the linear and Mann–Kendall tests for rainfall and evaporation.",
            "Open Sen pairs: all 780 pairs of years. Sen's slope is the MEDIAN of their slopes.",
            "Optional: File → Options → Add-ins → Analysis ToolPak → Go → tick it. Then Data → Data Analysis → Regression gives a full regression table.",
            "Do the Practice sheet."],
           KNMI_NOTE,
           extra=[("Mann–Kendall test in plain words", [
               "Compare every year with every later year: +1 if the later one is larger, −1 if smaller, 0 if equal. Add them all up: S.",
               "If there is no trend, S is close to 0. Its variance is n(n−1)(2n+5)/18 (without ties).",
               "Z = (S − 1)/√Var if S > 0, (S + 1)/√Var if S < 0. p-value = 2 × (1 − NORMSDIST(|Z|)). p < 0.05 means a significant trend.",
               "The test does not assume a normal distribution, which is why it is used so widely for rainfall and streamflow."])])
    last = write_debilt(wb)
    D = f"Data!$A$2:$A${last}"
    ws = wb.create_sheet("Annual")
    widths(ws, {"A": 8, "B": 14, "C": 16, "D": 16, "E": 16, "F": 16, "G": 18, "H": 3, "I": 70})
    header_row(ws, 1, 1, ["Year", "Rain (mm)", "Evaporation (mm)", "Rain, 5-year moving average (mm)", "Rain anomaly (mm)",
                          "Mann–Kendall score, rain", "Mann–Kendall score, evaporation"])
    ws.row_dimensions[1].height = 45
    years = list(range(1980, 2020)); n = len(years); L = n + 1
    for k, y in enumerate(years):
        r = 2 + k
        inp(ws, f"A{r}", y)
        calc(ws, f"B{r}", f'=SUMIFS(Data!$B$2:$B${last},{D},">="&DATE(A{r},1,1),{D},"<"&DATE(A{r}+1,1,1))', "0")
        calc(ws, f"C{r}", f'=SUMIFS(Data!$C$2:$C${last},{D},">="&DATE(A{r},1,1),{D},"<"&DATE(A{r}+1,1,1))', "0")
        if k >= 4:
            calc(ws, f"D{r}", f"=AVERAGE(B{r-4}:B{r})", "0")
        calc(ws, f"E{r}", f"=B{r}-AVERAGE($B$2:$B${L})", "0")
        if r < L:
            calc(ws, f"F{r}", f"=SUMPRODUCT(SIGN(B{r+1}:B${L}-B{r}))")
            calc(ws, f"G{r}", f"=SUMPRODUCT(SIGN(C{r+1}:C${L}-C{r}))")
    note(ws, "I2", "B2: SUMIFS adds all daily rain of the year.")
    note(ws, "I3", "D6: the average of this year and the 4 years before it (a 5-year moving average).")
    note(ws, "I4", "F2: =SUMPRODUCT(SIGN(B3:B$41-B2)) compares 1980 with every later year:")
    note(ws, "I5", "SIGN gives +1, 0 or −1 for each later year; SUMPRODUCT adds them.")
    note(ws, "I6", "The sum of column F is the Mann–Kendall statistic S.")
    ch = LineChart(); tidy_chart(ch, "Annual rainfall and evaporation at De Bilt", "Year", "Depth (mm/year)", 22, 10)
    ch.add_data(Reference(ws, min_col=2, max_col=4, min_row=1, max_row=L), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=L))
    ch.series[0].trendline = Trendline(trendlineType="linear", dispEq=True)
    ch.series[1].trendline = Trendline(trendlineType="linear", dispEq=True)
    ch.series[2].graphicalProperties.line.dashStyle = "dash"
    ws.add_chart(ch, "I9")

    # Sen pairs
    wsP = wb.create_sheet("Sen pairs")
    header_row(wsP, 1, 1, ["First year (position i)", "Second year (position j)", "Slope, rain (mm/year)", "Slope, evaporation (mm/year)"])
    widths(wsP, {"A": 14, "B": 14, "C": 16, "D": 18, "E": 3, "F": 60})
    r = 2
    for i in range(1, n):
        for j in range(i + 1, n + 1):
            wsP[f"A{r}"] = i; wsP[f"B{r}"] = j
            wsP[f"C{r}"] = f"=(INDEX(Annual!$B$2:$B${L},B{r})-INDEX(Annual!$B$2:$B${L},A{r}))/(B{r}-A{r})"
            wsP[f"D{r}"] = f"=(INDEX(Annual!$C$2:$C${L},B{r})-INDEX(Annual!$C$2:$C${L},A{r}))/(B{r}-A{r})"
            wsP[f"C{r}"].number_format = "0.00"; wsP[f"D{r}"].number_format = "0.00"
            r += 1
    PL = r - 1
    note(wsP, "F2", f"Every pair of years (i before j): {PL-1} pairs for {n} years, which is n(n−1)/2.")
    note(wsP, "F3", "C2: slope between year i and year j, read with INDEX from the Annual sheet.")
    note(wsP, "F4", "Sen's slope = MEDIAN of column C. It is not pulled by one very wet or dry year.")
    wsP.freeze_panes = "A2"

    ws = wb.create_sheet("Trend tests")
    widths(ws, {"A": 3, "B": 44, "C": 16, "D": 18, "E": 3, "F": 64})
    title(ws, "Trend tests for annual rainfall and evaporation", "B1")
    header_row(ws, 3, 2, ["Statistic", "Rain", "Evaporation"])
    rows = [("Number of years, n", "=COUNT(Annual!{c}2:{c}%d)" % L, "0"),
            ("Mean (mm/year)", "=AVERAGE(Annual!{c}2:{c}%d)" % L, "0"),
            ("Linear trend slope (mm/year)", "=SLOPE(Annual!{c}2:{c}%d,Annual!$A$2:$A$%d)" % (L, L), "0.00"),
            ("Intercept (mm)", "=INTERCEPT(Annual!{c}2:{c}%d,Annual!$A$2:$A$%d)" % (L, L), "0"),
            ("R² of the linear trend", "=RSQ(Annual!{c}2:{c}%d,Annual!$A$2:$A$%d)" % (L, L), "0.000"),
            ("Correlation with time, r", "=CORREL(Annual!{c}2:{c}%d,Annual!$A$2:$A$%d)" % (L, L), "0.000"),
            ("t statistic of the slope", "={col}9*SQRT(({col}4-2)/(1-{col}9^2))", "0.00"),
            ("p-value of the linear trend", "=TDIST(ABS({col}10),{col}4-2,2)", "0.000"),
            ("Mann–Kendall S", "=SUM(Annual!{mk}2:{mk}%d)" % (L - 1), "0"),
            ("Variance of S", "={col}4*({col}4-1)*(2*{col}4+5)/18", "0"),
            ("Z", "=IF({col}12>0,({col}12-1)/SQRT({col}13),IF({col}12<0,({col}12+1)/SQRT({col}13),0))", "0.00"),
            ("p-value (two-sided)", "=2*(1-NORMSDIST(ABS({col}14)))", "0.000"),
            ("Result at 5% level", '=IF({col}15<0.05,IF({col}12>0,"Significant increase","Significant decrease"),"No significant trend")', None),
            ("Sen's slope (mm/year)", "=MEDIAN('Sen pairs'!{sp}2:{sp}%d)" % PL, "0.00"),
            ("Change over 40 years by Sen's slope (mm)", "={col}17*({col}4-1)", "0")]
    for k, (lab, f, fmt) in enumerate(rows):
        r = 4 + k
        put(ws, f"B{r}", lab, border=True)
        for col, c, mk, sp in [("C", "B", "F", "C"), ("D", "C", "G", "D")]:
            calc(ws, f"{col}{r}", f.format(c=c, col=col, mk=mk, sp=sp), fmt)
    note(ws, "F6", "SLOPE(y values, x values): the change in mm for each year.")
    note(ws, "F10", "t = r·√((n−2)/(1−r²)); TDIST gives its two-sided p-value.")
    note(ws, "F12", "S = sum of the Mann–Kendall helper column on the Annual sheet.")
    note(ws, "F15", "NORMSDIST is the standard normal cumulative distribution.")
    note(ws, "F17", "Sen's slope: the median of 780 pairwise slopes.")
    note(ws, "F20", "Evaporation shows a clear rise (warming); rainfall has no significant trend.")
    put(ws, "B21", "Correlation of annual rain with annual evaporation", border=True)
    calc(ws, "C21", f"=CORREL(Annual!B2:B{L},Annual!C2:C{L})", "0.00")

    ws = wb.create_sheet("Practice")
    widths(ws, {"A": 3, "B": 90, "C": 14, "D": 14})
    title(ws, "Practice", "B1", "Work these out yourself with formulas. The Trend tests sheet shows similar formulas.")
    header_row(ws, 4, 2, ["Task", "Your answer", "Check"])
    tasks = [("1. Linear trend of annual rainfall for 2000 to 2019 only (mm/year). Hint: rows 22 to 41 of the Annual sheet",
              "SLOPE(Annual!B22:B41,Annual!A22:A41)"),
             ("2. Mean annual evaporation for 2010 to 2019 (mm)", "AVERAGE(Annual!C32:C41)"),
             ("3. Mann–Kendall S for evaporation (sum of the helper column)", f"SUM(Annual!G2:G{L-1})"),
             ("4. Sen's slope of rainfall (median of the pairwise slopes)", f"MEDIAN('Sen pairs'!C2:C{PL})"),
             ("5. Largest positive rainfall anomaly (mm)", f"MAX(Annual!E2:E{L})"),
             ("6. Correlation between daily rain and daily evaporation (Data sheet)", f"CORREL(Data!B2:B{last},Data!C2:C{last})")]
    for k, (tx, a) in enumerate(tasks):
        r = 5 + k
        put(ws, f"B{r}", tx, border=True, wrap=True); todo(ws, f"C{r}", "0.000"); check(ws, f"D{r}", f"C{r}", a)
    wb.save(os.path.join(OUT, "08-trends-correlation-and-regression.xlsx"))


if __name__ == "__main__":
    lesson05(); lesson06(); lesson07(); lesson08()
    print("lessons 5-8 written")
