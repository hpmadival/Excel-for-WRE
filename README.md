# Excel-for-WRE: Microsoft Excel for Water Resources Engineering and Hydrology

An A-to-Z Excel course: 12 workbooks that go from typing your first formula to calibrating a rainfall–runoff model with Solver.
Every workbook uses **real hydrological data** and explains each formula in plain English, right next to it.

## How each workbook works

Every workbook has the same layout:

| Sheet | What it is |
|---|---|
| **Read me** | What you will learn, step-by-step instructions, and the methods used |
| **Lesson sheets** | Worked examples. Click any black number to read its formula; grey notes explain it in words |
| **Practice** | Tasks for you. Type a formula in each **yellow** cell; a green **Correct** or **Try again** appears beside it |

Colour code: **blue** numbers are inputs you can change, **black** numbers are formulas, **yellow** cells are for you to fill in.

Download a workbook from the `workbooks` folder (click it on GitHub, then the download button), open it in Excel and start with the Read me sheet.
Works in Excel 2019, 2021 and Microsoft 365. Lessons 3, 7 and 11 use MAXIFS, which needs Excel 2019 or newer.
Google Sheets and LibreOffice open them too, but Solver (Lesson 9), Tables, Slicers and PivotTables work best in Excel.

## Lessons

| No. | Workbook | You will learn | Data |
|---|---|---|---|
| 1 | [Excel basics and hydraulic formulas](workbooks/01-excel-basics-and-hydraulic-formulas.xlsx) | formulas, relative and absolute references, unit conversion, Rational Method, SCS Curve Number table, Manning rating curve | textbook values |
| 2 | [Functions for rainfall statistics](workbooks/02-functions-for-rainfall-statistics.xlsx) | SUM, AVERAGE, STDEV, PERCENTILE, COUNTIF, SUMIF, nested IF (IMD rainfall categories), RANK, INDEX/MATCH, heat maps | 39 years of monthly rainfall; daily rainfall |
| 3 | [Dates and daily time series](workbooks/03-dates-and-daily-time-series.xlsx) | how Excel stores dates, YEAR, MONTH, day of year, the June–May water year, SUMIFS, AVERAGEIFS, COUNTIFS, MAXIFS, moving totals | CAMELS daily data |
| 4 | [Charts for hydrology](workbooks/04-charts-for-hydrology.xlsx) | hydrograph with hanging rainfall bars, flow duration curve (log axis), double mass curve, scatter with trendline | 4 CAMELS catchments |
| 5 | [Hydrological analysis](workbooks/05-hydrological-analysis.xlsx) | Hargreaves PET, water balance, Budyko curve, Lyne–Hollick baseflow filter, baseflow index, recession analysis | CAMELS daily data |
| 6 | [Lookups, tables and filters](workbooks/06-lookups-tables-and-filters.xlsx) | Excel Tables, drop-down lists, INDEX/MATCH, COUNTIFS and AVERAGEIFS by class, sort, filter, conditional formatting, PivotTables | 671 CAMELS catchments |
| 7 | [Flood and rainfall frequency analysis](workbooks/07-flood-and-rainfall-frequency-analysis.xlsx) | annual maxima, Weibull plotting positions, Gumbel, log-normal and Log-Pearson III, design rainfall, risk of failure | 40 years of daily rainfall |
| 8 | [Trends, correlation and regression](workbooks/08-trends-correlation-and-regression.xlsx) | linear trend and t-test, Mann–Kendall test, Sen's slope, moving averages, Analysis ToolPak | 40 years of rainfall and evaporation |
| 9 | [Rainfall–runoff model and Solver](workbooks/09-rainfall-runoff-model-and-solver.xlsx) | a snow + soil + groundwater bucket model, NSE and KGE, calibration and validation, automatic calibration with Solver | CAMELS daily data (snowy catchment) |
| 10 | [Groundwater regression with LINEST](workbooks/10-groundwater-regression-with-linest.xlsx) | irregular data, recharge windows with SUMIFS, multiple regression with LINEST, training and testing | 30 years of groundwater levels |
| 11 | [Dashboard, tables and PivotTables](workbooks/11-dashboard-tables-and-pivottables.xlsx) | an interactive dashboard with drop-down lists, linked charts, PivotTables and Slicers | 4 CAMELS catchments |
| 12 | [Template for your own catchment](workbooks/12-template-for-your-own-catchment.xlsx) | paste in your own daily rainfall and discharge (CAMELS-IND, CWC, IMD) and get a full catchment summary | your data |

## How the three courses fit together

- **Excel** (this course): see every step of a calculation, cell by cell. Best for learning a method and for small data.
- **Python** ([Python-ML-for-WRE](https://github.com/hpmadival/Python-ML-for-WRE)): the same methods for many catchments and long records, plus machine learning.
- **Google Earth Engine** ([GEE-for-WRE](https://github.com/hpmadival/GEE-for-WRE)): get rainfall, land cover, ET and catchment attributes from satellites; export them as CSV files for Excel or Python.

Many lessons match on purpose. For example, Excel Lesson 5 and Python Lesson 5 compute the same baseflow index and recession curve, and Excel Lesson 9 is the same bucket model as Python Lesson 7, giving identical results.

## Checked

Every workbook was recalculated with no formula errors, and every Practice answer was checked automatically.
Key results were checked against Python: the bucket model matches the Python model to within 0.000001 mm/day, and the LINEST coefficients, Gumbel values, Mann–Kendall statistic and recession fit match NumPy and SciPy.

The workbooks are built by `tools/excel/` (Python scripts using openpyxl) from the files in `data/`, so they can be rebuilt or extended.

## Data

The data are stored inside each workbook. Sources and licences are listed in [data/README.md](data/README.md): CAMELS (USA) catchments and attributes, KNMI De Bilt rainfall and evaporation, and a Dutch groundwater well.

## The course series

Five free, A-to-Z courses for Water Resources Engineering and Hydrology students, all on real data:

| Repository | Course | Runs in |
|---|---|---|
| [Excel-for-WRE](https://github.com/hpmadival/Excel-for-WRE) | Microsoft Excel for hydrology (12 workbooks) | Excel |
| [Python-ML-for-WRE](https://github.com/hpmadival/Python-ML-for-WRE) | Python and Machine Learning for hydrology (14 notebooks) | Google Colab |
| [Statistics-for-WRE](https://github.com/hpmadival/Statistics-for-WRE) | Statistics for hydrology, explained and applied in Python (14 notebooks) | Google Colab |
| [GEE-for-WRE](https://github.com/hpmadival/GEE-for-WRE) | JavaScript for Google Earth Engine (16 scripts) | Earth Engine Code Editor |
| [Publication-Figures-for-WRE](https://github.com/hpmadival/Publication-Figures-for-WRE) | Publication-ready charts, plots and maps (14 notebooks) | Google Colab |

## Author

Harshit Prakash Madival, M.Tech. (Water Resources Engineering and Management), Department of Water Resources and Ocean Engineering, NITK Surathkal.
Suggestions and corrections are welcome as GitHub issues.

## Licence

Workbooks and code: MIT (see LICENSE). The data keep their original licences, listed in `data/README.md`.
