"""Excel lessons 9 to 12: bucket model with Solver, groundwater regression, dashboard, own-data template."""
import os
import numpy as np
import pandas as pd
from openpyxl.chart import LineChart, BarChart, ScatterChart, Reference, Series
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from common import *

SHORT = {"01022500": "Narraguagus River, Maine", "01547700": "Marsh Creek, Pennsylvania",
         "02064000": "Falling River, Virginia", "03015500": "Brokenstraw Creek, Pennsylvania"}


# ---------------------------------------------------------------- the model in Python (for checking)
def ra(doy, lat):
    phi = np.radians(lat); dr = 1 + 0.033 * np.cos(2 * np.pi * doy / 365)
    dl = 0.409 * np.sin(2 * np.pi * doy / 365 - 1.39); ws = np.arccos(-np.tan(phi) * np.tan(dl))
    return 0.408 * 24 * 60 / np.pi * 0.082 * dr * (ws * np.sin(phi) * np.sin(dl) + np.cos(phi) * np.cos(dl) * np.sin(ws))


def bucket(rain, pet, temp, Smax, beta, kperc, kfast, kbase, ddf, s0=0.5, g0=10.0):
    S, F, G, snow = s0 * Smax, 0.0, g0, 0.0; Q = np.zeros(len(rain))
    for t in range(len(rain)):
        if temp[t] < 0:
            snow += rain[t]; w = 0.0
        else:
            m = min(snow, ddf * temp[t]); snow -= m; w = rain[t] + m
        wet = S / Smax; run = w * wet ** beta; S += w - run
        et = min(pet[t] * wet, S); S -= et; perc = kperc * S; S -= perc
        if S > Smax:
            run += S - Smax; S = Smax
        F += run; quick = kfast * F; F -= quick
        G += perc; base = kbase * G; G -= base
        Q[t] = quick + base
    return Q


def lesson09():
    from scipy.optimize import differential_evolution
    b = "01022500"
    att = attributes().set_index("gauge_id"); lat = float(att.loc[b, "gauge_lat"])
    d = load_basin(b, end="2002-12-31")
    tmean = ((d.Tmax + d.Tmin) / 2).values
    pet = np.maximum(0, 0.0023 * ra(d.Date.dt.dayofyear.values, lat) * (tmean + 17.8) * np.sqrt(np.maximum(d.Tmax - d.Tmin, 0)))
    obs = d.Flow.values
    cal = ((d.Date >= "2000-07-01") & (d.Date <= "2001-12-31")).values
    def kge(s, o):
        r = np.corrcoef(s, o)[0, 1]; return 1 - np.sqrt((r - 1) ** 2 + (s.std(ddof=1) / o.std(ddof=1) - 1) ** 2 + (s.mean() / o.mean() - 1) ** 2)
    bounds = [(50, 800), (0.5, 8), (0.0001, 0.3), (0.1, 1), (0.001, 0.3), (1, 6)]
    res = differential_evolution(lambda p: 1 - kge(bucket(d.Rain.values, pet, tmean, *p)[cal], obs[cal]), bounds, seed=1, maxiter=60, popsize=10)
    best = res.x

    wb = new_workbook()
    readme(wb, "Lesson 9: A rainfall–runoff model in Excel, calibrated with Solver",
           ["How a conceptual 'bucket' model works: snow, soil, fast flow and groundwater stores",
            "Writing a water balance that is updated day by day (each row uses the row above)",
            "Measuring model performance with NSE and KGE",
            "Calibration and validation periods, and the warm-up period",
            "Automatic calibration with Excel Solver (Evolutionary method)"],
           ["Open Parameters. The six blue parameters control the model. Change one and watch the Model chart and the scores.",
            "Open Model and read the columns from left to right. Each column is one step of the daily water balance.",
            "Row 2 holds the starting storages. Every later row takes its storages from the row above it.",
            "Try to get the calibration KGE above 0.7 by hand (Practice sheet). Then let Solver do it:",
            "Enable Solver once: File → Options → Add-ins → Manage Excel Add-ins → Go → tick Solver Add-in.",
            "Data → Solver. Set Objective: Parameters!$C$26 (calibration KGE), To: Max. By Changing: Parameters!$C$4:$C$9.",
            "Add constraints: each parameter between its lower and upper limit (columns D and E). Select 'Evolutionary' as the method. Click Solve (it takes a few minutes).",
            "Then look at the validation KGE. Is it much lower than the calibration KGE? That would be overfitting.",
            "The 'Best values from Python' table shows what the Python course (Lesson 7) found, so you can compare."],
           CAMELS_NOTE + f" Catchment: Narraguagus River at Cherryfield, Maine (snowy winters), latitude {lat:.2f}°N, 2000 to 2002.",
           extra=[("Model equations (each day)", [
               "Snow: if Tmean < 0 °C rain is stored as snow; otherwise melt = min(snow, ddf × Tmean). Water in = rain + melt.",
               "Soil: wetness = S/Smax. Runoff = water in × wetness^beta. ET = PET × wetness. Percolation = kperc × S. If S > Smax, the extra overflows.",
               "Fast store: quickflow = kfast × (fast store + runoff).   Groundwater: baseflow = kbase × (groundwater + percolation).",
               "Streamflow = quickflow + baseflow.",
               "NSE = 1 − Σ(sim − obs)² / Σ(obs − mean obs)².  KGE = 1 − √((r − 1)² + (α − 1)² + (β − 1)²), α = ratio of standard deviations, β = ratio of means."])])

    ws = wb.create_sheet("Parameters")
    widths(ws, {"A": 3, "B": 46, "C": 14, "D": 12, "E": 12, "F": 18, "G": 3, "H": 62})
    title(ws, "Model parameters and performance", "B1")
    header_row(ws, 3, 2, ["Parameter", "Value", "Lower limit", "Upper limit", "Best values from Python"])
    plist = [("Soil store size, Smax (mm)", 200, "0.0"), ("Runoff shape, beta (-)", 2, "0.00"), ("Percolation rate, kperc (1/day)", 0.05, "0.0000"),
             ("Fast store rate, kfast (1/day)", 0.5, "0.000"), ("Groundwater rate, kbase (1/day)", 0.05, "0.0000"), ("Degree-day factor, ddf (mm/°C/day)", 3, "0.00")]
    for k, (lab, v, fmt) in enumerate(plist):
        r = 4 + k
        put(ws, f"B{r}", lab, border=True); inp(ws, f"C{r}", v, fmt)
        inp(ws, f"D{r}", bounds[k][0], fmt); inp(ws, f"E{r}", bounds[k][1], fmt)
        put(ws, f"F{r}", round(float(best[k]), 4), color=BLUE, fmt=fmt, border=True)
    note(ws, "H4", "Blue values: change them. The starting values are a first guess.")
    note(ws, "H5", "Column F: the best set found by the Python course (Lesson 7) for the same data.")
    note(ws, "H6", "Type them into column C to see how good they are.")
    put(ws, "B11", "Starting soil store (fraction of Smax)", border=True); inp(ws, "C11", 0.5, "0.00")
    put(ws, "B12", "Starting groundwater store (mm)", border=True); inp(ws, "C12", 10, "0.0")
    put(ws, "B13", "Latitude (degrees north)", border=True); inp(ws, "C13", round(lat, 3), "0.000")
    put(ws, "B15", "Calibration period starts", border=True); inp(ws, "C15", pd.Timestamp("2000-07-01").to_pydatetime(), "dd-mmm-yyyy")
    put(ws, "B16", "Calibration period ends", border=True); inp(ws, "C16", pd.Timestamp("2001-12-31").to_pydatetime(), "dd-mmm-yyyy")
    put(ws, "B17", "Validation period starts", border=True); inp(ws, "C17", pd.Timestamp("2002-01-01").to_pydatetime(), "dd-mmm-yyyy")
    note(ws, "H15", "January to June 2000 is the warm-up: the stores start from a guess, so these days are not scored.")

    ws = wb.create_sheet("Model")
    hdr = ["Date", "Rain (mm)", "Tmax (°C)", "Tmin (°C)", "Observed flow (mm/day)", "Tmean (°C)", "Day of year", "Ra (mm/day)", "PET (mm/day)",
           "Snowmelt (mm)", "Snow store (mm)", "Water in (mm)", "Soil wetness (-)", "Runoff (mm)", "ET (mm)", "Percolation (mm)",
           "Overflow (mm)", "Soil store (mm)", "Quickflow (mm)", "Fast store (mm)", "Baseflow (mm)", "Groundwater store (mm)",
           "Simulated flow (mm/day)", "Period"]
    header_row(ws, 1, 1, hdr); ws.row_dimensions[1].height = 45
    widths(ws, {"A": 12, **{c: 10 for c in "BCDEFGHIJKLMNOPQRSTUVW"}, "X": 12})
    P = lambda k: f"Parameters!$C${4+k}"
    Smax, beta, kperc, kfast, kbase, ddf = (P(k) for k in range(6))
    put(ws, "A2", "Start", bold=True)
    ws["K2"] = 0; ws["R2"] = f"=Parameters!$C$11*{Smax}"; ws["T2"] = 0; ws["V2"] = "=Parameters!$C$12"
    phi = "RADIANS(Parameters!$C$13)"
    for i, rec in enumerate(d.itertuples(), start=3):
        p = i - 1
        ws.cell(row=i, column=1, value=rec.Date.to_pydatetime()).number_format = "dd-mmm-yyyy"
        for j, v in enumerate([rec.Rain, rec.Tmax, rec.Tmin, rec.Flow], start=2):
            c = ws.cell(row=i, column=j, value=float(v)); c.font = font(color=BLUE)
        dl = f"(0.409*SIN(2*PI()*G{i}/365-1.39))"
        wsa = f"ACOS(-TAN({phi})*TAN({dl}))"
        f = {
            "F": f"=(C{i}+D{i})/2", "G": f"=A{i}-DATE(YEAR(A{i}),1,0)",
            "H": f"=0.408*24*60/PI()*0.082*(1+0.033*COS(2*PI()*G{i}/365))*({wsa}*SIN({phi})*SIN({dl})+COS({phi})*COS({dl})*SIN({wsa}))",
            "I": f"=MAX(0,0.0023*H{i}*(F{i}+17.8)*SQRT(MAX(C{i}-D{i},0)))",
            "J": f"=IF(F{i}<0,0,MIN(K{p},{ddf}*F{i}))",
            "K": f"=IF(F{i}<0,K{p}+B{i},K{p}-J{i})",
            "L": f"=IF(F{i}<0,0,B{i}+J{i})",
            "M": f"=R{p}/{Smax}",
            "N": f"=L{i}*M{i}^{beta}",
            "O": f"=MIN(I{i}*M{i},R{p}+L{i}-N{i})",
            "P": f"={kperc}*(R{p}+L{i}-N{i}-O{i})",
            "Q": f"=MAX(0,R{p}+L{i}-N{i}-O{i}-P{i}-{Smax})",
            "R": f"=R{p}+L{i}-N{i}-O{i}-P{i}-Q{i}",
            "S": f"={kfast}*(T{p}+N{i}+Q{i})",
            "T": f"=T{p}+N{i}+Q{i}-S{i}",
            "U": f"={kbase}*(V{p}+P{i})",
            "V": f"=V{p}+P{i}-U{i}",
            "W": f"=S{i}+U{i}",
            "X": f'=IF(A{i}>=Parameters!$C$17,"Validation",IF(AND(A{i}>=Parameters!$C$15,A{i}<=Parameters!$C$16),"Calibration","Warm-up"))',
        }
        for col, formula in f.items():
            ws[f"{col}{i}"] = formula
            if col not in "GX":
                ws[f"{col}{i}"].number_format = "0.00"
    last = len(d) + 2
    ws.freeze_panes = "B3"

    # performance on the Parameters sheet
    ws = wb["Parameters"]
    W = f"Model!$W$3:$W${last}"; E = f"Model!$E$3:$E${last}"; X = f"Model!$X$3:$X${last}"
    header_row(ws, 19, 2, ["Performance", "Calibration", "Validation"])
    labels = ["Number of days", "Mean observed (mm/day)", "Mean simulated (mm/day)", "Std dev observed", "Std dev simulated",
              "Correlation, r", "NSE", "KGE", "Volume error (%)"]
    for k, lab in enumerate(labels):
        put(ws, f"B{20+k}", lab, border=True)
    for col, per in [("C", "Calibration"), ("D", "Validation")]:
        m = f'({X}="{per}")'
        calc(ws, f"{col}20", f'=COUNTIF({X},"{per}")')
        calc(ws, f"{col}21", f'=AVERAGEIF({X},"{per}",{E})', "0.000")
        calc(ws, f"{col}22", f'=AVERAGEIF({X},"{per}",{W})', "0.000")
        calc(ws, f"{col}23", f"=SQRT(SUMPRODUCT({m}*({E}-{col}21)^2)/({col}20-1))", "0.000")
        calc(ws, f"{col}24", f"=SQRT(SUMPRODUCT({m}*({W}-{col}22)^2)/({col}20-1))", "0.000")
        calc(ws, f"{col}25", f"=SUMPRODUCT({m}*({E}-{col}21)*({W}-{col}22))/(({col}20-1)*{col}23*{col}24)", "0.000")
        calc(ws, f"{col}26", f"=1-SUMPRODUCT({m}*({W}-{E})^2)/SUMPRODUCT({m}*({E}-{col}21)^2)", "0.000", True)
        calc(ws, f"{col}27", f"=1-SQRT(({col}25-1)^2+({col}24/{col}23-1)^2+({col}22/{col}21-1)^2)", "0.000", True)
        calc(ws, f"{col}28", f"=({col}22/{col}21-1)*100", "0.0")
    # swap rows so that C26 is KGE (the Solver objective named in Read me)
    for col in "CD":
        nse_f, kge_f = ws[f"{col}26"].value, ws[f"{col}27"].value
        ws[f"{col}26"].value, ws[f"{col}27"].value = kge_f, nse_f
    ws["B26"].value, ws["B27"].value = "KGE (Solver objective: maximise C26)", "NSE"
    note(ws, "H20", "Only days marked Calibration (or Validation) in column X of the Model sheet are counted.")
    note(ws, "H21", "SUMPRODUCT((period = \"Calibration\") × (sim − obs)²) adds the squared errors of those days only.")
    note(ws, "H26", "KGE above 0.5 is usually called acceptable for daily flow; above 0.75 is good.")
    ch = LineChart(); tidy_chart(ch, "Observed and simulated streamflow", "Date", "Flow (mm/day)", 26, 10)
    wm = wb["Model"]
    ch.add_data(Reference(wm, min_col=5, min_row=1, max_row=last), titles_from_data=True)
    ch.add_data(Reference(wm, min_col=23, min_row=1, max_row=last), titles_from_data=True)
    ch.set_categories(Reference(wm, min_col=1, min_row=3, max_row=last)); ch.x_axis.number_format = "mmm-yy"
    ch.series[0].graphicalProperties.line.solidFill = "000000"; ch.series[1].graphicalProperties.line.solidFill = "D55E00"
    for s in ch.series:
        s.graphicalProperties.line.width = 12000
    ws.add_chart(ch, "B31")
    ch2 = LineChart(); tidy_chart(ch2, "Water stored in the buckets", "Date", "Storage (mm)", 26, 9)
    for col in [11, 18, 22]:
        ch2.add_data(Reference(wm, min_col=col, min_row=1, max_row=last), titles_from_data=True)
    ch2.set_categories(Reference(wm, min_col=1, min_row=3, max_row=last)); ch2.x_axis.number_format = "mmm-yy"
    ws.add_chart(ch2, "B52")

    ws = wb.create_sheet("Practice")
    widths(ws, {"A": 3, "B": 90, "C": 14, "D": 16})
    title(ws, "Practice", "B1")
    put(ws, "B3", "Challenge: change the parameters by hand until the calibration KGE (Parameters!C26) is above 0.7.", bold=True)
    put(ws, "B4", "Your current calibration KGE:"); calc(ws, "C4", "=Parameters!C26", "0.000")
    put(ws, "D4", '=IF(Parameters!C26>0.7,"Well done!","Keep trying")', bold=True, color=GREEN)
    put(ws, "B5", "Then run Solver (steps on the Read me sheet) and compare its parameters with the Python values.")
    header_row(ws, 7, 2, ["Question (answer with a formula; any parameter values)", "Your answer", "Check"])
    M = "Model!"
    tasks = [("1. Total simulated ET over the whole record (mm)", f"SUM({M}O3:O{last})"),
             ("2. Largest snow store in the record (mm)", f"MAX({M}K3:K{last})"),
             ("3. Total observed flow minus total simulated flow (mm)", f"SUM({M}E3:E{last})-SUM({M}W3:W{last})"),
             ("4. Share of simulated flow that is baseflow (fraction)", f"SUM({M}U3:U{last})/SUM({M}W3:W{last})"),
             ("5. Mean PET in July 2001 (mm/day). Hint: AVERAGEIFS with two date conditions",
              f"AVERAGEIFS({M}I3:I{last},{M}A3:A{last},\">=\"&DATE(2001,7,1),{M}A3:A{last},\"<=\"&DATE(2001,7,31))")]
    for k, (tx, a) in enumerate(tasks):
        r = 8 + k
        put(ws, f"B{r}", tx, border=True, wrap=True); todo(ws, f"C{r}", "0.000"); check(ws, f"D{r}", f"C{r}", a)
    path = os.path.join(OUT, "09-rainfall-runoff-model-and-solver.xlsx")
    wb.save(path)
    sim0 = bucket(d.Rain.values, pet, tmean, 200, 2, 0.05, 0.5, 0.05, 3)
    return path, sim0, best


# ------------------------------------------------------------------------------------------------
def lesson10():
    g = pd.read_csv(os.path.join(DATA, "groundwater", "groundwater-head-rain-evaporation.csv"), parse_dates=["Date"])
    daily = g[["Date", "Rain", "Evaporation"]].dropna(subset=["Evaporation"]).fillna({"Rain": 0}).reset_index(drop=True)
    heads = g.dropna(subset=["Head"])[["Date", "Head"]].reset_index(drop=True)
    wb = new_workbook()
    readme(wb, "Lesson 10: Groundwater levels – multiple regression with LINEST",
           ["Working with irregular data: water levels measured every two weeks, weather every day",
            "Recharge over past windows (30, 90, 180 and 365 days) with SUMIFS on a moving date range",
            "Multiple linear regression with LINEST, and reading its output",
            "Training and testing periods, R² and mean absolute error",
            "The Data Analysis ToolPak regression tool"],
           ["Open Daily: rainfall, evaporation and recharge (rain minus evaporation) for every day.",
            "Open Heads: one row per measurement. Columns C to F add up the recharge of the days before each measurement.",
            "Open Regression: LINEST fits Head = c0 + c1·R30 + c2·R90 + c3·R180 + c4·R365 on the training years (1985 to 2007).",
            "The model is then tested on 2008 to 2015, which it has never seen. Compare training and testing scores.",
            "Optional: Data → Data Analysis → Regression, Input Y = Heads!B2:B472, Input X = Heads!C2:F472, Labels unticked. Check that the coefficients match.",
            "Do the Practice sheet."],
           "Groundwater observation well in the Netherlands with daily rainfall and evaporation (Pastas project example data; Collenteur et al. 2019, Groundwater). "
           "22 days with missing rainfall were set to 0 mm. The same method works for CGWB well data in India.")
    ws = wb.create_sheet("Daily")
    header_row(ws, 1, 1, ["Date", "Rain (mm)", "Evaporation (mm)", "Recharge, rain − evaporation (mm)"])
    widths(ws, {"A": 12, "B": 11, "C": 15, "D": 18})
    for i, rec in enumerate(daily.itertuples(), start=2):
        ws.cell(row=i, column=1, value=rec.Date.to_pydatetime()).number_format = "dd-mmm-yyyy"
        ws.cell(row=i, column=2, value=float(rec.Rain)).number_format = "0.00"
        ws.cell(row=i, column=3, value=float(rec.Evaporation)).number_format = "0.00"
        ws[f"D{i}"] = f"=B{i}-C{i}"; ws[f"D{i}"].number_format = "0.00"
    dl = len(daily) + 1
    ws.freeze_panes = "A2"
    ws = wb.create_sheet("Heads")
    header_row(ws, 1, 1, ["Date", "Head (m)", "Recharge 30 days (mm)", "Recharge 90 days (mm)", "Recharge 180 days (mm)",
                          "Recharge 365 days (mm)", "Set", "Predicted head (m)", "Error (m)"])
    ws.row_dimensions[1].height = 32
    widths(ws, {"A": 12, **{c: 13 for c in "BCDEFGHI"}, "J": 3, "K": 66})
    DA, DR = f"Daily!$A$2:$A${dl}", f"Daily!$D$2:$D${dl}"
    for i, rec in enumerate(heads.itertuples(), start=2):
        ws.cell(row=i, column=1, value=rec.Date.to_pydatetime()).number_format = "dd-mmm-yyyy"
        c = ws.cell(row=i, column=2, value=float(rec.Head)); c.font = font(color=BLUE); c.number_format = "0.000"
        for col, w in zip("CDEF", [30, 90, 180, 365]):
            ws[f"{col}{i}"] = f'=SUMIFS({DR},{DA},">"&$A{i}-{w},{DA},"<="&$A{i})'; ws[f"{col}{i}"].number_format = "0"
        ws[f"G{i}"] = f'=IF(A{i}<DATE(2008,1,1),"Training","Testing")'
        ws[f"H{i}"] = f"=Regression!$C$8+Regression!$C$4*C{i}+Regression!$C$5*D{i}+Regression!$C$6*E{i}+Regression!$C$7*F{i}"
        ws[f"I{i}"] = f"=B{i}-H{i}"
        ws[f"H{i}"].number_format = "0.000"; ws[f"I{i}"].number_format = "0.000"
    hl = len(heads) + 1
    ntrain = int((heads.Date < "2008-01-01").sum()); tl = ntrain + 1
    note(ws, "K2", "C2: =SUMIFS(recharge, dates, \">\"&A2-30, dates, \"<=\"&A2)")
    note(ws, "K3", "In words: the total recharge of the 30 days up to the measurement date.")
    note(ws, "K4", "Groundwater responds slowly, so long windows (180, 365 days) matter.")
    ws.freeze_panes = "B2"

    ws = wb.create_sheet("Regression")
    widths(ws, {"A": 3, "B": 40, "C": 14, "D": 16, "E": 16, "F": 3, "G": 66})
    title(ws, "Multiple regression with LINEST (training years 1985 to 2007)", "B1")
    Y = f"Heads!$B$2:$B${tl}"; Xr = f"Heads!$C$2:$F${tl}"
    LIN = f"LINEST({Y},{Xr},TRUE,TRUE)"
    header_row(ws, 3, 2, ["Term", "Coefficient", "Standard error", "Change in head per 100 mm (cm)"])
    terms = ["Recharge 30 days", "Recharge 90 days", "Recharge 180 days", "Recharge 365 days", "Intercept (m)"]
    for k, tname in enumerate(terms):
        r = 4 + k
        col_in_linest = 4 - k if k < 4 else 5     # LINEST lists the x columns in reverse order
        put(ws, f"B{r}", tname, border=True)
        calc(ws, f"C{r}", f"=INDEX({LIN},1,{col_in_linest})", "0.000000")
        calc(ws, f"D{r}", f"=INDEX({LIN},2,{col_in_linest})", "0.000000")
        if k < 4:
            calc(ws, f"E{r}", f"=C{r}*100*100", "0.00")
    put(ws, "B10", "R² on training data (from LINEST)", border=True); calc(ws, "C10", f"=INDEX({LIN},3,1)", "0.000")
    put(ws, "B11", "Standard error of the estimate (m)", border=True); calc(ws, "C11", f"=INDEX({LIN},3,2)", "0.000")
    header_row(ws, 13, 2, ["Score", "Training", "Testing"])
    G_, B_, H_ = f"Heads!$G$2:$G${hl}", f"Heads!$B$2:$B${hl}", f"Heads!$H$2:$H${hl}"
    for col, per in [("C", "Training"), ("D", "Testing")]:
        m = f'({G_}="{per}")'
        calc(ws, f"{col}14", f'=COUNTIF({G_},"{per}")')
        calc(ws, f"{col}15", f'=1-SUMPRODUCT({m}*({B_}-{H_})^2)/SUMPRODUCT({m}*({B_}-AVERAGEIF({G_},"{per}",{B_}))^2)', "0.000")
        calc(ws, f"{col}16", f"=SUMPRODUCT({m}*ABS({B_}-{H_}))/{col}14*100", "0.0")
    put(ws, "B14", "Number of measurements", border=True); put(ws, "B15", "R² (Nash–Sutcliffe efficiency)", border=True)
    put(ws, "B16", "Mean absolute error (cm)", border=True)
    note(ws, "G4", "C4: =INDEX(LINEST(heads, recharge columns, TRUE, TRUE), 1, 4)")
    note(ws, "G5", "LINEST returns a table: row 1 = coefficients, row 2 = standard errors, row 3 = R² and SE.")
    note(ws, "G6", "Careful: LINEST lists the coefficients in REVERSE order of the x columns, with the intercept last.")
    note(ws, "G7", "INDEX picks one value out of that table, so no array formula is needed.")
    note(ws, "G10", "A coefficient smaller than about 2 × its standard error may not be meaningful.")
    note(ws, "G15", "The testing score is what matters: it shows how the model does on years it has not seen.")
    wh = wb["Heads"]
    ch = ScatterChart(); tidy_chart(ch, "Observed and predicted groundwater level", "Date", "Head (m)", 24, 10)
    s = Series(Reference(wh, min_col=2, min_row=2, max_row=hl), Reference(wh, min_col=1, min_row=2, max_row=hl), title="Observed")
    points(s, "000000", 3); ch.series.append(s)
    s2 = Series(Reference(wh, min_col=8, min_row=2, max_row=hl), Reference(wh, min_col=1, min_row=2, max_row=hl), title="Predicted")
    curve(s2); ch.series.append(s2)
    ch.x_axis.number_format = "yyyy"; ch.x_axis.scaling.min = float(pd.Timestamp("1985-06-01").toordinal() - 693594)
    ch.x_axis.scaling.max = float(pd.Timestamp("2015-12-31").toordinal() - 693594)
    ws.add_chart(ch, "B19")

    ws = wb.create_sheet("Practice")
    widths(ws, {"A": 3, "B": 90, "C": 14, "D": 14})
    title(ws, "Practice", "B1")
    header_row(ws, 4, 2, ["Task", "Your answer", "Check"])
    tasks = [("1. Highest measured groundwater level (m)", f"MAX(Heads!B2:B{hl})"),
             ("2. Mean recharge per year over the daily record (mm/year). Hint: SUM ÷ number of days × 365.25", f"SUM(Daily!D2:D{dl})/COUNT(Daily!D2:D{dl})*365.25"),
             ("3. R² of a simple regression of head on the 365-day recharge only, training rows (RSQ)", f"RSQ(Heads!B2:B{tl},Heads!F2:F{tl})"),
             ("4. Slope of that simple regression (m per mm), SLOPE", f"SLOPE(Heads!B2:B{tl},Heads!F2:F{tl})"),
             ("5. Largest absolute error in the testing period (m). Hint: MAX(ABS(...)) needs Ctrl+Shift+Enter in old Excel; or use MAX and MIN",
              f"MAX(MAX(Heads!I{tl+1}:I{hl}),-MIN(Heads!I{tl+1}:I{hl}))")]
    for k, (tx, a) in enumerate(tasks):
        r = 5 + k
        put(ws, f"B{r}", tx, border=True, wrap=True); todo(ws, f"C{r}", "0.0000"); check(ws, f"D{r}", f"C{r}", a)
    path = os.path.join(OUT, "10-groundwater-regression-with-linest.xlsx")
    wb.save(path)
    return path, daily, heads


# ------------------------------------------------------------------------------------------------
def lesson11():
    att = attributes().set_index("gauge_id")
    basins = list(SHORT)
    wb = new_workbook()
    readme(wb, "Lesson 11: An interactive dashboard, Excel Tables and PivotTables",
           ["Building a dashboard that updates when you choose a catchment and a year from drop-down lists",
            "SUMIFS, AVERAGEIFS, COUNTIFS and MAXIFS with several conditions",
            "Charts that follow the dashboard choice",
            "Conditional formatting to highlight results",
            "PivotTables and Slicers: summarise thousands of rows in seconds"],
           ["Open Dashboard. Choose a catchment in C4 and a year in C5 (yellow cells). All numbers and both charts update.",
            "Click any number on the dashboard and read its formula: each one filters the Daily table by catchment and year.",
            "Open Daily: 4 catchments × 3 years = 4 384 rows in one Excel Table. This 'long' layout (one row per catchment per day) is the best way to store data.",
            "Make a PivotTable: click inside the Daily table → Insert → PivotTable → New Worksheet.",
            "Drag Catchment to Rows, Month to Columns, Flow (mm/day) to Values. Click the value → Value Field Settings → Average.",
            "Add a Slicer: click inside the PivotTable → PivotTable Analyze → Insert Slicer → tick Year. Click a year to filter.",
            "Do the Practice sheet."],
           CAMELS_NOTE + " Four catchments, 2000 to 2002.")
    ws = wb.create_sheet("Daily")
    header_row(ws, 1, 1, ["Gauge ID", "Catchment", "Date", "Year", "Month", "Rain (mm)", "Tmean (°C)", "Flow (mm/day)"])
    r = 2
    for b in basins:
        d = load_basin(b)
        for rec in d.itertuples():
            ws.cell(row=r, column=1, value=b); ws.cell(row=r, column=2, value=SHORT[b])
            ws.cell(row=r, column=3, value=rec.Date.to_pydatetime()).number_format = "dd-mmm-yyyy"
            ws[f"D{r}"] = f"=YEAR(C{r})"; ws[f"E{r}"] = f"=MONTH(C{r})"
            ws.cell(row=r, column=6, value=float(rec.Rain)).number_format = "0.0"
            ws.cell(row=r, column=7, value=round(float((rec.Tmax + rec.Tmin) / 2), 2)).number_format = "0.0"
            ws.cell(row=r, column=8, value=float(rec.Flow)).number_format = "0.000"
            r += 1
    last = r - 1
    tab = Table(displayName="DailyData", ref=f"A1:H{last}"); tab.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(tab)
    widths(ws, {"A": 11, "B": 32, "C": 12, "D": 7, "E": 7, "F": 10, "G": 11, "H": 13})
    ws.freeze_panes = "A2"
    R = lambda col: f"Daily!${col}$2:${col}${last}"

    wsb = wb.create_sheet("Catchments")
    header_row(wsb, 1, 1, ["Gauge ID", "Catchment", "Area (km²)", "Latitude", "Mean elevation (m)", "Snow fraction (-)"])
    for k, b in enumerate(basins):
        rr = 2 + k
        wsb.cell(row=rr, column=1, value=b); wsb.cell(row=rr, column=2, value=SHORT[b])
        for j, key in enumerate(["area_gages2", "gauge_lat", "elev_mean", "frac_snow"]):
            c = wsb.cell(row=rr, column=3 + j, value=round(float(att.loc[b, key]), 3)); c.font = font(color=BLUE)
    widths(wsb, {"A": 11, "B": 32, "C": 12, "D": 10, "E": 16, "F": 14})
    note(wsb, "A8", "Source: CAMELS attribute table (area_gages2, gauge_lat, elev_mean, frac_snow).")

    ws = wb.create_sheet("Dashboard", 1)
    ws.sheet_view.showGridLines = False
    widths(ws, {"A": 3, "B": 30, "C": 34, "D": 3, "E": 10, "F": 14, "G": 14, "H": 14, "I": 3, "J": 14, "K": 14, "L": 14, "M": 14})
    put(ws, "B1", "Catchment dashboard", bold=True, size=18, color="1F4E78")
    put(ws, "B2", "Choose a catchment and a year in the yellow cells", italic=True, color=GREY)
    put(ws, "B4", "Catchment", bold=True); put(ws, "C4", SHORT["02064000"], fill=YELLOW, bold=True, border=True)
    dv = DataValidation(type="list", formula1="=Catchments!$B$2:$B$5"); ws.add_data_validation(dv); dv.add("C4")
    put(ws, "B5", "Year", bold=True); put(ws, "C5", 2001, fill=YELLOW, bold=True, border=True, align="left")
    dv2 = DataValidation(type="list", formula1='"2000,2001,2002"'); ws.add_data_validation(dv2); dv2.add("C5")
    put(ws, "B6", "Gauge ID"); calc(ws, "C6", "=INDEX(Catchments!$A$2:$A$5,MATCH(C4,Catchments!$B$2:$B$5,0))")
    put(ws, "B7", "Area (km²)"); calc(ws, "C7", "=INDEX(Catchments!$C$2:$C$5,MATCH(C4,Catchments!$B$2:$B$5,0))", "#,##0")
    cond = f'{R("A")},$C$6,{R("D")},$C$5'
    kpis = [("Total rainfall (mm)", f"=SUMIFS({R('F')},{cond})", "#,##0"),
            ("Total runoff (mm)", f"=SUMIFS({R('H')},{cond})", "#,##0"),
            ("Runoff ratio (-)", "=C10/C9", "0.00"),
            ("Mean temperature (°C)", f"=AVERAGEIFS({R('G')},{cond})", "0.0"),
            ("Rainy days (2.5 mm or more)", f'=COUNTIFS({cond},{R("F")},">=2.5")', "0"),
            ("Wettest day (mm)", f"=_xlfn.MAXIFS({R('F')},{cond})", "0.0"),
            ("Highest daily flow (mm/day)", f"=_xlfn.MAXIFS({R('H')},{cond})", "0.00"),
            ("Highest daily flow (m³/s)", "=C15*C7/86.4", "0.0"),
            ("Days below 0.1 mm/day of flow", f'=COUNTIFS({cond},{R("H")},"<0.1")', "0")]
    put(ws, "B8", "Key numbers for the chosen year", bold=True, fill=SUB); ws["C8"].fill = SUB
    for k, (lab, f, fmt) in enumerate(kpis):
        rr = 9 + k
        put(ws, f"B{rr}", lab, border=True); calc(ws, f"C{rr}", f, fmt, bold=True)
    ws["C9"].font = font(True, size=12); ws["C11"].font = font(True, size=12)
    header_row(ws, 4, 5, ["Month", "Rain (mm)", "Runoff (mm)", "Tmean (°C)"])
    names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    for mth in range(1, 13):
        rr = 4 + mth
        put(ws, f"E{rr}", names[mth - 1], border=True)
        calc(ws, f"F{rr}", f"=SUMIFS({R('F')},{cond},{R('E')},{mth})", "0")
        calc(ws, f"G{rr}", f"=SUMIFS({R('H')},{cond},{R('E')},{mth})", "0.0")
        calc(ws, f"H{rr}", f"=AVERAGEIFS({R('G')},{cond},{R('E')},{mth})", "0.0")
    ws.conditional_formatting.add("F5:F16", ColorScaleRule(start_type="min", start_color="FFFFFF", end_type="max", end_color="6BAED6"))
    ws.conditional_formatting.add("G5:G16", ColorScaleRule(start_type="min", start_color="FFFFFF", end_type="max", end_color="74C476"))
    header_row(ws, 4, 10, ["Catchment", "Rain (mm)", "Runoff (mm)", "Runoff ratio (-)"])
    for k, b in enumerate(basins):
        rr = 5 + k
        put(ws, f"J{rr}", f"=Catchments!B{2+k}", border=True)
        calc(ws, f"K{rr}", f'=SUMIFS({R("F")},{R("A")},Catchments!A{2+k},{R("D")},$C$5)', "0")
        calc(ws, f"L{rr}", f'=SUMIFS({R("H")},{R("A")},Catchments!A{2+k},{R("D")},$C$5)', "0")
        calc(ws, f"M{rr}", f"=L{rr}/K{rr}", "0.00")
    ws.column_dimensions["J"].width = 32
    ws.conditional_formatting.add("J5:M8", __import__("openpyxl").formatting.rule.FormulaRule(formula=["$J5=$C$4"], fill=YELLOW))
    note(ws, "J10", "The chosen catchment is highlighted (conditional formatting with a formula).")
    note(ws, "B19", "C9: =SUMIFS(Rain column, Gauge ID column, C6, Year column, C5)")
    note(ws, "B20", "F5: the same with a third condition: Month = 1.")
    ch = BarChart(); tidy_chart(ch, "Monthly rainfall and runoff for the chosen catchment and year", "Month", "Depth (mm/month)", 18, 9)
    ch.add_data(Reference(ws, min_col=6, max_col=7, min_row=4, max_row=16), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=5, min_row=5, max_row=16))
    ws.add_chart(ch, "F22")
    ch2 = BarChart(); ch2.type = "bar"; tidy_chart(ch2, "Runoff ratio of each catchment in the chosen year", "Catchment", "Runoff ratio (-)", 12.5, 9)
    ch2.add_data(Reference(ws, min_col=13, min_row=4, max_row=8), titles_from_data=True)
    ch2.set_categories(Reference(ws, min_col=10, min_row=5, max_row=8)); ch2.legend = None
    ws.add_chart(ch2, "B22")

    ws = wb.create_sheet("Practice")
    widths(ws, {"A": 3, "B": 90, "C": 14, "D": 14})
    title(ws, "Practice", "B1", "Use the Daily sheet. Then check one of your answers with a PivotTable.")
    header_row(ws, 4, 2, ["Task", "Your answer", "Check"])
    tasks = [("1. Total rain at Marsh Creek (01547700) in 2002 (mm)", f'SUMIFS({R("F")},{R("A")},"01547700",{R("D")},2002)'),
             ("2. Mean flow of the Maine catchment in April 2001 (mm/day)", f'AVERAGEIFS({R("H")},{R("A")},"01022500",{R("D")},2001,{R("E")},4)'),
             ("3. Number of days with rain of 25 mm or more, all catchments, all years", f'COUNTIF({R("F")},">=25")'),
             ("4. Highest daily flow of Brokenstraw Creek (03015500) in 2000 (mm/day)", f'_xlfn.MAXIFS({R("H")},{R("A")},"03015500",{R("D")},2000)'),
             ("5. Mean January temperature of the Maine catchment, all years (°C)", f'AVERAGEIFS({R("G")},{R("A")},"01022500",{R("E")},1)')]
    for k, (tx, a) in enumerate(tasks):
        rr = 5 + k
        put(ws, f"B{rr}", tx, border=True, wrap=True); todo(ws, f"C{rr}", "0.000"); check(ws, f"D{rr}", f"C{rr}", a)
    wb.save(os.path.join(OUT, "11-dashboard-tables-and-pivottables.xlsx"))


# ------------------------------------------------------------------------------------------------
def lesson12():
    att = attributes().set_index("gauge_id")
    b = "02064000"; d = load_basin(b)
    area = float(att.loc[b, "area_gages2"])
    CAP = 7305                      # 20 years of daily rows
    wb = new_workbook()
    readme(wb, "Lesson 12: Template – analyse your own catchment (CAMELS-IND, CWC or IMD data)",
           ["A reusable workbook: paste in daily rainfall and streamflow, and get a full catchment summary",
            "Formulas that cope with empty rows and missing values (IF, N, COUNT)",
            "Water-year water balance, flow duration percentiles, baseflow index and monthly regime",
            "Checking data quality before trusting results"],
           ["Fill the yellow cells on the Settings sheet: catchment name, area and the filter parameter.",
            "Open Your data. Delete the example values in columns A to C (Falling River, USA), then paste your own:",
            "    Column A: dates (one row per day, no gaps in the dates if possible). Column B: rainfall (mm/day). Column C: discharge (m³/s).",
            "    Leave a cell empty if the value is missing. Do not type −999 or 'NA'.",
            "Do not type in the grey columns D to I: they are formulas. There is room for 20 years (7 305 days).",
            "Open Summary: data quality checks first, then the signatures, the water-year table and the charts.",
            "CAMELS-IND: streamflow is in m³/s and rainfall in mm/day (from IMD); copy one catchment's columns in.",
            "IMD gridded rainfall for a catchment can be made with the imdlib Python package (Python-ML-for-WRE course, Lesson 13) or exported from Earth Engine (GEE-for-WRE course, Lesson 14)."],
           "The example is the Falling River, Virginia (CAMELS, 2000 to 2002). Replace it with your own data.")
    ws = wb.create_sheet("Settings")
    widths(ws, {"A": 3, "B": 38, "C": 30, "D": 60})
    title(ws, "Settings", "B1")
    put(ws, "B3", "Catchment name"); put(ws, "C3", "Falling River near Naruna (example)", fill=YELLOW, border=True)
    put(ws, "B4", "Catchment area (km²)"); put(ws, "C4", area, fill=YELLOW, border=True, fmt="0.0")
    put(ws, "B5", "Lyne–Hollick filter parameter, α"); put(ws, "C5", 0.925, fill=YELLOW, border=True, fmt="0.000")
    note(ws, "D4", "Take the area from CAMELS-IND (attribute file) or the CWC gauge record.")
    note(ws, "D5", "0.925 is standard. Report the value you used.")

    ws = wb.create_sheet("Your data")
    hdr = ["Date", "Rain (mm/day)", "Discharge (m³/s)", "Flow (mm/day)", "Water year (June to May)", "Month", "Quickflow (mm/day)", "Baseflow (mm/day)", "Rainy day (1 = yes)"]
    header_row(ws, 1, 1, hdr, YELLOW)
    for col in "DEFGHI":
        ws[f"{col}1"].fill = LIGHT
    ws.row_dimensions[1].height = 32
    widths(ws, {"A": 12, "B": 13, "C": 15, **{c: 13 for c in "DEFGHI"}})
    AR = "Settings!$C$4"; AL = "Settings!$C$5"
    for i in range(2, CAP + 2):
        k = i - 2
        if k < len(d):
            ws.cell(row=i, column=1, value=d.Date[k].to_pydatetime())
            ws.cell(row=i, column=2, value=float(d.Rain[k])); ws.cell(row=i, column=3, value=float(d.Discharge[k]))
        ws[f"A{i}"].number_format = "dd-mmm-yyyy"
        ws[f"D{i}"] = f'=IF(OR(A{i}="",C{i}=""),"",C{i}*86.4/{AR})'
        ws[f"E{i}"] = f'=IF(A{i}="","",IF(MONTH(A{i})>=6,YEAR(A{i}),YEAR(A{i})-1))'
        ws[f"F{i}"] = f'=IF(A{i}="","",MONTH(A{i}))'
        if i == 2:
            ws[f"G{i}"] = f'=IF(D{i}="","",0)'
        else:
            ws[f"G{i}"] = f'=IF(D{i}="","",IF(D{i-1}="",0,MIN(D{i},MAX(0,{AL}*N(G{i-1})+(1+{AL})/2*(D{i}-D{i-1})))))'
        ws[f"H{i}"] = f'=IF(D{i}="","",D{i}-G{i})'
        ws[f"I{i}"] = f'=IF(B{i}="","",IF(B{i}>=2.5,1,0))'
        for col in "DGH":
            ws[f"{col}{i}"].number_format = "0.000"
    L = CAP + 1
    ws.freeze_panes = "A2"
    YD = lambda c: f"'Your data'!${c}$2:${c}${L}"

    ws = wb.create_sheet("Summary")
    widths(ws, {"A": 3, "B": 44, "C": 16, "D": 3, "E": 14, "F": 12, "G": 12, "H": 12, "I": 12, "J": 12})
    put(ws, "B1", "=Settings!C3", bold=True, size=16, color="1F4E78")
    put(ws, "B2", "Catchment summary", italic=True, color=GREY)
    section(ws, "B4", "1. Data quality", 2)
    q = [("First date", f"=MIN({YD('A')})", "dd-mmm-yyyy"), ("Last date", f"=MAX({YD('A')})", "dd-mmm-yyyy"),
         ("Number of days", f"=COUNT({YD('A')})", "#,##0"), ("Expected days (no gaps)", "=C6-C5+1", "#,##0"),
         ("Days with rainfall", f"=COUNT({YD('B')})", "#,##0"), ("Days with discharge", f"=COUNT({YD('C')})", "#,##0"),
         ("Missing discharge (%)", "=(1-C10/C7)*100", "0.0"),
         ("Negative values found (should be 0)", f'=COUNTIF({YD("B")},"<0")+COUNTIF({YD("C")},"<0")', "0"),
         ("Data check", '=IF(AND(C7=C8,C12=0,C11<10),"OK","Check your data: gaps, negatives or more than 10% missing")', None)]
    for k, (lab, f, fmt) in enumerate(q):
        r = 5 + k
        put(ws, f"B{r}", lab, border=True); calc(ws, f"C{r}", f, fmt)
    ws.conditional_formatting.add("C13", CellIsRule(operator="equal", formula=['"OK"'], fill=PatternFill("solid", fgColor="C6EFCE")))
    ws.conditional_formatting.add("C13", CellIsRule(operator="notEqual", formula=['"OK"'], fill=PatternFill("solid", fgColor="FFC7CE")))
    section(ws, "B15", "2. Hydrological signatures", 2)
    s = [("Mean rainfall (mm/day)", f"=AVERAGE({YD('B')})", "0.00"), ("Mean annual rainfall (mm/year)", "=C16*365.25", "#,##0"),
         ("Mean flow (mm/day)", f"=AVERAGE({YD('D')})", "0.000"), ("Mean discharge (m³/s)", f"=AVERAGE({YD('C')})", "0.00"),
         ("Runoff ratio (-)", f"=SUMIFS({YD('D')},{YD('B')},\">=0\")/SUMIFS({YD('B')},{YD('D')},\">=0\")", "0.00"),
         ("Baseflow index (-)", f"=SUM({YD('H')})/SUM({YD('D')})", "0.00"),
         ("Q5 high flow, exceeded 5% of days (mm/day)", f"=PERCENTILE({YD('D')},0.95)", "0.000"),
         ("Q50 median flow (mm/day)", f"=MEDIAN({YD('D')})", "0.000"),
         ("Q95 low flow, exceeded 95% of days (mm/day)", f"=PERCENTILE({YD('D')},0.05)", "0.000"),
         ("High flow days per year (flow > 9 × median)", f'=COUNTIF({YD("D")},">"&9*C23)/(C10/365.25)', "0.0"),
         ("Zero-flow days (%)", f'=COUNTIF({YD("D")},0)/C10*100', "0.0"),
         ("Rainy days per year", f"=SUM({YD('I')})/(C9/365.25)", "0")]
    for k, (lab, f, fmt) in enumerate(s):
        r = 16 + k
        put(ws, f"B{r}", lab, border=True); calc(ws, f"C{r}", f, fmt)
    note(ws, "B29", "Runoff ratio uses only days that have both rainfall and flow.")
    # water-year table
    section(ws, "E4", "3. Water-year (June to May) balance", 6)
    header_row(ws, 5, 5, ["Water year", "Days", "Rain (mm)", "Runoff (mm)", "Runoff ratio", "Use?"])
    for k in range(21):
        r = 6 + k
        calc(ws, f"E{r}", f"=IF(COUNT({YD('E')})=0,\"\",MIN({YD('E')})+{k})")
        calc(ws, f"F{r}", f'=IF(E{r}="","",COUNTIF({YD("E")},E{r}))')
        calc(ws, f"G{r}", f'=IF(OR(E{r}="",F{r}=0),"",SUMIFS({YD("B")},{YD("E")},E{r}))', "#,##0")
        calc(ws, f"H{r}", f'=IF(OR(E{r}="",F{r}=0),"",SUMIFS({YD("D")},{YD("E")},E{r}))', "#,##0")
        calc(ws, f"I{r}", f'=IF(OR(E{r}="",F{r}=0),"",IF(G{r}>0,H{r}/G{r},""))', "0.00")
        calc(ws, f"J{r}", f'=IF(OR(E{r}="",F{r}=0),"",IF(F{r}>=365,"Yes","Incomplete"))')
    note(ws, "E28", "Use only complete water years (365 or 366 days) for annual statistics.")
    # monthly regime
    section(ws, "E30", "4. Monthly regime (mean daily values)", 4)
    header_row(ws, 31, 5, ["Month", "Rain (mm/day)", "Flow (mm/day)", "Baseflow (mm/day)"])
    names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    for mth in range(1, 13):
        r = 31 + mth
        put(ws, f"E{r}", names[mth - 1], border=True)
        for col, src in [("F", "B"), ("G", "D"), ("H", "H")]:
            calc(ws, f"{col}{r}", f'=IFERROR(AVERAGEIFS({YD(src)},{YD("F")},{mth}),"")', "0.00")
    # FDC percentiles
    section(ws, "B32", "5. Flow duration curve", 2)
    header_row(ws, 33, 2, ["Exceedance (%)", "Flow (mm/day)"])
    for k, p in enumerate([1, 2, 5, 10, 20, 30, 40, 50, 60, 70, 80, 90, 95, 98, 99]):
        r = 34 + k
        inp(ws, f"B{r}", p)
        calc(ws, f"C{r}", f"=MAX(PERCENTILE({YD('D')},1-B{r}/100),0.0001)", "0.000")
    note(ws, "B49", "Values of 0 are shown as 0.0001 so they appear on the log axis.")
    ch = ScatterChart(); tidy_chart(ch, "Flow duration curve", "Exceedance probability (%)", "Flow (mm/day), log scale", 14, 9)
    sr = Series(Reference(ws, min_col=3, min_row=34, max_row=48), Reference(ws, min_col=2, min_row=34, max_row=48), title="Flow")
    points(sr); sr.graphicalProperties.line.noFill = False; sr.graphicalProperties.line.solidFill = "0072B2"; ch.series.append(sr)
    ch.y_axis.scaling.logBase = 10; ch.x_axis.scaling.min = 0; ch.x_axis.scaling.max = 100; ch.legend = None
    ws.add_chart(ch, "L4")
    ch2 = BarChart(); tidy_chart(ch2, "Monthly regime", "Month", "Mean depth (mm/day)", 14, 9)
    ch2.add_data(Reference(ws, min_col=6, max_col=8, min_row=31, max_row=43), titles_from_data=True)
    ch2.set_categories(Reference(ws, min_col=5, min_row=32, max_row=43))
    ws.add_chart(ch2, "L23")
    wb.save(os.path.join(OUT, "12-template-for-your-own-catchment.xlsx"))


if __name__ == "__main__":
    p, sim0, best = lesson09()
    np.save("/tmp/sim0.npy", sim0); np.save("/tmp/best.npy", best)
    lesson10(); lesson11(); lesson12()
    print("lessons 9-12 written; best", np.round(best, 4))
