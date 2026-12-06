## Dashboard Overview:
<img width="1587" height="922" alt="Screenshot 2026-12-06 070326" src="https://github.com/user-attachments/assets/ac9d4d1d-00b8-4186-91bf-f79a027efe29" />


# Excel capital and income dashboard

An Excel dashboard project for exploring capital, income, expenses, asset allocation, audience activity, and productivity indicators. The supplied workbook contains seven dashboard views in both dark and light themes, supported by a monthly source table, PivotTables, and chart helper formulas.

This guide explains how to build a comparable dashboard from the source data. The simplified formulas and VBA below are tutorial implementations, not a transcription of every object or macro in the original file.

## Project files

- `Chart184_Plum_Rose.xlsm`: the revised workbook with seven plum-and-rose dark pages and seven light-pink pages.
- `Chart184.xlsm`: the original workbook, if you also choose to retain it in your repository.
- `dashboard_data.csv`: the 36 source records extracted from the workbook's `mydata` table.
- `dashboard_overview.mp4`: a visual overview reconstructed from that data; it is not an Excel screen recording.
- `LinkedIn_caption.txt`: accompanying post text.
- `README.md`: this build guide.

The CSV and video cover January 2028–December 2030. Those future-dated records are supplied workbook data, not verified historical financial results. The video uses all records unless a scene explicitly says “latest month.”

## What is in the workbook?

| Worksheet | Purpose |
|---|---|
| DASHBOARD | Summary view |
| Total Capital | Capital view |
| Cost and Income | Income and expense view |
| Income vs Capital | Comparison view |
| Leverage Index | Productivity and leverage indicators |
| Traffic Top Rank | Traffic/activity comparison |
| Capital Efficiency | Efficiency indicators |
| Matching worksheets ending in Light | Light versions of the seven views |
| Data | Source table named `mydata`, range A1:AJ37 |
| Control | PivotTable summaries |
| Processing | Formulas and chart helper ranges |
| Resources | Design resources and formatting references |

The current sun and moon icons use worksheet hyperlinks. They change the active sheet; they do not recolor the same sheet. All seven dark-to-light and seven reverse targets were checked in the file structure.

## Before you begin

Use desktop Excel with support for PivotTables, slicers, and VBA. Save your working file as `.xlsm` if using the macros below. Excel for the web does not run VBA. Menu labels may differ between versions.

Keep the source workbook unchanged and build in a separate copy. Only enable macros in a file whose code you have reviewed and trust.

## 1. Prepare the source table

1. Open a blank workbook and rename its first sheet `Data`.
2. Select **Data → From Text/CSV**, choose `dashboard_data.csv`, and load it to `Data!A1`.
3. If the imported range is not already an Excel Table, select it and press **Ctrl+T**. Confirm that it has headers.
4. On **Table Design**, name the table `mydata`.
5. Confirm that the table contains 36 records and the original 36 columns, A:AJ.
6. Format monetary columns as currency and activity counts as whole numbers. Keep Year, Num Month, and Count numeric.
7. Retain the source field spelling `Affilate Marketing` when reproducing existing formulas. Rename it only if you update its dependencies too.
8. Add a final column named `Date` using:

```excel
=DATE([@Year],[@[Num Month]],1)
```

Format `Date` as `mmm yyyy`. Verify that the dates run from January 2028 to December 2030, without duplicate Year/Num Month combinations. The tutorial now has 37 columns because Date is an addition.

### Understand the fields before aggregating

| Field group | Source fields | Handling |
|---|---|---|
| Period identifiers | Year, Month, Num Month, Count | Use Date or Year plus Num Month to order records |
| Period flows | Expenses, Income, Salary, Excel Templates, YouTube, Affilate Marketing | Sum over a selected period when the field represents a monthly flow |
| Capital series | Planned, Actual | Confirm balance semantics; the tutorial treats these as month-end balances |
| Allocation | Saving, Investments, Cash Reserve, Digital Craft, Other Assets | Compare one month's values; avoid adding balances across months |
| Activity | YouTube Videos, Blog Articles, Templates Etsy, Instagram Reels, Pinterest Pins | Units are undocumented; call them activity values until their meaning is confirmed |
| Indicators | Automation, Copyability, Evergen, Audience, Discoverability, Conversion, Scalability, Independence | Preserve raw values; do not assume they are percentages or combine them into an invented score |
| Model fields | Wealth Engine, Scenario 1, Scenario 2, Scenario 3, Scenarios, Capital Velocity | Require business definitions before reproducing model logic |

Do not treat a total of monthly capital balances as current capital. The original workbook includes summary displays that need business validation before publication as financial results.

## 2. Create the calculation sheets

Add `Control` and `Processing` worksheets.

- `Data` owns imported records.
- `Control` owns PivotTables.
- `Processing` owns formulas and chart-ready series.
- Dashboard sheets display linked results.

Keep source data separate from visual objects. A later source update should not require editing a chart's numbers manually.

## 3. Build the first PivotTable

1. Click inside `mydata`.
2. Select **Insert → PivotTable → From Table/Range**.
3. Place it at `Control!A3` and name it `ptMonthly`.
4. Add Year and Month to Rows, and Income and Expenses to Values.
5. In Value Field Settings, confirm **Sum**, not Count.
6. Add Num Month if needed to sort month labels correctly. An alphabetic month order is incorrect.
7. Use Tabular Form and remove subtotals where they add clutter.

For additional PivotTables, copy the first PivotTable to another clear area of Control before changing its field layout. This helps keep them on the same PivotCache for shared slicers.

Recommended summaries:

| Summary | Rows | Values |
|---|---|---|
| Monthly flows | Date | Sum of Income; Sum of Expenses |
| Capital trend | Date | Max of Planned; Max of Actual |
| Income sources | Date | Sum of Salary, Excel Templates, YouTube, Affilate Marketing |
| Allocation | Date | Max of Saving, Investments, Cash Reserve, Digital Craft, Other Assets |
| Activity | Date | Sum of each activity field |

Max is safe for the capital/asset summaries only when there is exactly one source record per period. If that grain changes, define a proper latest-balance rule first. Do not use a PivotTable grand total of balances as a KPI.

## 4. Add filters and connect them

1. Select the first PivotTable.
2. Choose **PivotTable Analyze → Insert Slicer** and add Year and Month.
3. Select each slicer, open **Report Connections**, and tick every compatible PivotTable it should control.
4. Test a single year and month. Check every linked PivotTable.
5. If a PivotTable is absent from Report Connections, check whether it uses a different cache or source. Copying an existing compatible PivotTable and rebuilding its layout is often the simplest fix.

Make the selected period visible on each dashboard. A balance view should default to one month or explicitly show the latest selected month. A flow view may sum several months.

## 5. Build transparent chart helper ranges

On Processing, create headers `Date`, `Income`, `Expenses`, `Net income`, `Planned`, `Actual`, `Gap`, and `Attainment` in A1:H1.

Enter `=Data!AK2` in A2 if Date was added in column AK, then fill down through the 36 dates. These example formulas use the unfiltered source table:

```excel
B2 =SUMIFS(mydata[Income],mydata[Date],$A2)
C2 =SUMIFS(mydata[Expenses],mydata[Date],$A2)
D2 =B2-C2
E2 =SUMIFS(mydata[Planned],mydata[Date],$A2)
F2 =SUMIFS(mydata[Actual],mydata[Date],$A2)
G2 =F2-E2
H2 =IF(E2=0,NA(),F2/E2)
```

Fill B2:H2 through row 37. These capital formulas assume exactly one record per month. `NA()` prevents an undefined attainment rate from appearing as 0% in a chart.

For slicer-responsive dashboards, use PivotTable results instead of these unfiltered SUMIFS ranges. Type `=` in a helper cell and click the desired PivotTable value to let Excel generate the correct GETPIVOTDATA formula. Inspect the generated field captions and period arguments before copying it.

Example pattern, if Income is captioned “Sum of Income” and Year is a PivotTable field:

```excel
=GETPIVOTDATA("Sum of Income",Control!$A$3,"Year",2028)
```

The existing workbook uses GETPIVOTDATA extensively, with IF, IFERROR, and NA helper formulas to control chart visibility. Do not replace every error with zero: missing or filtered-out periods are different from measured zero values.

## 6. Define the KPI cards

Build these formulas in clearly labeled Processing cells, then link dashboard text boxes to those cells:

```excel
Total income       =SUM(mydata[Income])
Total expenses     =SUM(mydata[Expenses])
Net income         =SUM(mydata[Income])-SUM(mydata[Expenses])
Latest date        =MAX(mydata[Date])
Latest actual      =SUMIFS(mydata[Actual],mydata[Date],MAX(mydata[Date]))
Latest planned     =SUMIFS(mydata[Planned],mydata[Date],MAX(mydata[Date]))
```

These are full-source formulas. For a filtered view, link to the connected PivotTables and define how the latest selected month is identified. Never mix an all-years KPI with a filtered chart without labeling the difference.

For the supplied December 2030 row, Planned is 100,000 and Actual is 78,100. Under the tutorial's balance interpretation, attainment is 78.1% and the gap is -21,900. The five allocation fields total 78,860, which is 760 above Actual; excluding Saving gives 78,100. Confirm whether Saving is intentionally excluded from capital before presenting the allocation as a reconciliation.

## 7. Build the overview layout

1. Create a sheet named `DASHBOARD` and turn off gridlines for presentation.
2. Choose a consistent canvas width, zoom, and row/column dimensions before positioning objects.
3. Add a background rectangle. Send it behind all other objects.
4. Add a header containing the title and selected reporting period.
5. Add four aligned cards for income, expenses, net income, and latest capital.
6. Add a capital trend chart, income/expense comparison, allocation chart, and source/activity comparison.
7. Insert a text box for each KPI. Select its border, click the formula bar, and enter a reference such as `=Processing!$K$2`.
8. Use **Shape Format → Align** and **Distribute** to keep spacing consistent.
9. Use the Selection Pane to name objects clearly, such as `KPI_Income`, `Chart_Capital`, and `Button_Refresh`.

Keep units, dates, and legends visible. Remove redundant chart backgrounds and heavy borders. Use readable labels rather than shrinking text to fit an overcrowded page.

## 8. Build the seven views

| Page | Comparable tutorial construction |
|---|---|
| DASHBOARD | KPI cards plus a small selection of the charts below |
| Total Capital | Line chart of Planned and Actual by Date; latest balance and gap cards |
| Cost and Income | Clustered columns for monthly Income and Expenses; Net income line |
| Income vs Capital | Two aligned charts with separate units: monthly income and month-end capital |
| Leverage Index | Horizontal bars for the latest raw indicator values; explain that no validated composite index is supplied |
| Traffic Top Rank | Descending horizontal bars for activity values, with period and units stated |
| Capital Efficiency | Line chart of the supplied Capital Velocity field; do not label it ROI or a percentage without a definition |

Select each helper range, choose **Insert**, and select the stated chart type. Point chart series at formulas, not manually typed numbers. For traffic ranking, total the chosen activity fields in a helper table, sort descending, and chart that sorted range.

The source workbook contains more elaborate charts and decorative objects than this tutorial. Start with the simpler working charts, validate them, then add rings, progress markers, and gradients if they improve readability.

## 9. Add paired light and dark themes

1. Complete and validate the dark dashboard first.
2. Duplicate it and rename the copy `DASHBOARD Light`.
3. Repeat for all six detail pages, preserving the exact pair names listed above.
4. Change fills, text, chart labels, slicers, and borders on the light sheets. Keep formulas and chart references consistent.
5. Use a single theme consistently rather than coloring every object differently.

Suggested light palette: background `#FFF1F5`, cards `#FFFFFF`, accent `#DB2777`, secondary accent `#A78BFA`, text `#452238`.

The revised workbook applies plum background `#21152D`, plum cards `#342342`, rose `#F472B6`, and lavender `#C4B5FD` to the seven dark pages. The seven light pages use the pink palette above. It includes the SK logo, mode switch, refresh/reset, and full-screen controls in matching upper-left positions on all fourteen pages. Native chart rendering and macro execution still require a final check in desktop Excel.

## 10. Add the four upper-left controls

Insert your SK logo and three separate controls: mode switch, refresh, and full screen. Grouping all four into one object can interfere with separate click actions, so keep each control independently selectable.

1. Position the four controls on the master dashboard.
2. In **Size & Properties**, record each object's horizontal position, vertical position, height, and width.
3. Copy them to every dashboard and apply the same coordinates.
4. Choose **Don't move or size with cells** where appropriate.
5. Keep the existing logo artwork intact. A logo needs no click action unless you deliberately want a home link.

### Mode switch

On the dark sheet, right-click the sun icon and choose **Link → Place in This Document**. Point it to A1 of the matching Light sheet. On the light sheet, point the moon icon to A1 of its dark counterpart.

| Dark sheet | Sun target | Moon target on light sheet |
|---|---|---|
| DASHBOARD | 'DASHBOARD Light'!A1 | 'DASHBOARD'!A1 |
| Total Capital | 'Total Capital Light'!A1 | 'Total Capital'!A1 |
| Cost and Income | 'Cost and Income Light'!A1 | 'Cost and Income'!A1 |
| Income vs Capital | 'Income vs Capital Light'!A1 | 'Income vs Capital'!A1 |
| Leverage Index | 'Leverage Index Light'!A1 | 'Leverage Index'!A1 |
| Traffic Top Rank | 'Traffic Top Rank Light'!A1 | 'Traffic Top Rank'!A1 |
| Capital Efficiency | 'Capital Efficiency Light'!A1 | 'Capital Efficiency'!A1 |

Set the page-navigation menu to stay within the current theme. Test dark → matching light → matching dark for all seven pairs.

### Refresh and full screen

Press **Alt+F11**, choose **Insert → Module**, and add the following tutorial code. These procedures are intended for a local-table/PivotTable version of the project:

```vb
Option Explicit

Public Sub RefreshDataAndClearFilters()
    Dim sc As SlicerCache
    Dim pc As PivotCache
    On Error GoTo Failed
    Application.ScreenUpdating = False
    For Each sc In ThisWorkbook.SlicerCaches
        sc.ClearManualFilter
    Next sc
    For Each pc In ThisWorkbook.PivotCaches
        pc.Refresh
    Next pc
    Application.CalculateFull
CleanExit:
    Application.ScreenUpdating = True
    Exit Sub
Failed:
    MsgBox "Refresh could not finish: " & Err.Description, vbExclamation
    Resume CleanExit
End Sub

Public Sub ToggleFullScreen()
    Application.DisplayFullScreen = Not Application.DisplayFullScreen
End Sub
```

Return to Excel. Right-click the refresh picture, select **Assign Macro**, and choose the procedure in the current workbook. Assign ToggleFullScreen to the full-screen picture. Repeat on each dashboard. The refresh macro clears slicers across the workbook; rename the control “Refresh and reset filters” if users need that behavior made explicit.

If you later add external connections, refreshing PivotCaches alone does not refresh those sources. Design and test the connection refresh sequence separately; `RefreshAll` may run connections in the background. Do not show a success message merely because the method returned.

In the supplied file, the first refresh picture references `[1]!Module2.RefreshDataAndClearFilters`, with an external path to `HR_Team_Dashboard.xlsm`. The file also contains a local refresh procedure. Reassigning the picture to the reviewed local procedure is necessary before relying on it as a self-contained refresh control. The revised copy reassigns all fourteen refresh controls to `[0]!RefreshDataAndClearFilters` and the full-screen controls to `[0]!ToggleFullScreen`. Existing VBA code was preserved unchanged. The assignments and navigation targets were verified in the saved file, but the procedures have not been executed in desktop Excel here.

## 11. Validate before sharing

- Confirm 36 unique monthly records and a continuous 2028–2030 date sequence.
- Compare monthly Income and Expenses with source rows, then reconcile yearly totals.
- Check that latest capital uses one period, not a sum of monthly balances.
- Investigate December 2030 allocation: all five fields total 78,860; Actual is 78,100. The difference equals Saving (760). Confirm inclusion rules before using a reconciliation.
- Test every slicer against every intended PivotTable and chart.
- Check all fourteen mode links and the navigation links on each theme.
- Test refresh/reset and full-screen controls in desktop Excel.
- Distinguish intentional `#N/A` chart gaps from unexpected `#REF!`, `#VALUE!`, or `#DIV/0!` errors.
- Close and reopen the saved `.xlsm`; verify that macros and links still refer to the current file.
- Check labels, contrast, clipping, chart units, and currency conventions at normal zoom.
- On a disposable copy, change one source Income value, refresh, confirm its monthly/yearly outputs change by the same amount, and discard that test copy.

## 12. Publish the project

Add this README and the accompanying CSV, caption, and video to your repository. Add the original workbook only if you have the right to redistribute it and have removed private data and unnecessary machine-specific external references. Preview the README on GitHub and play the MP4 before publishing.

For a native Excel demonstration, record the actual workbook separately: show the overview, select a year/month, visit the six detail pages, switch one page to light mode and back, and demonstrate refresh and full screen after testing them. The included MP4 is a data-based visual overview, so it does not demonstrate those interactions.

## Source and attribution

The supplied workbook contains multiple references to [ExcelTable](https://exceltable.com/). Its exact template origin and redistribution terms have not been established here. Preserve existing credits and check the applicable terms before presenting the entire design as original work or redistributing it. No license for third-party workbook content is granted by this README.

The data units and definitions for several indicator fields are not documented. Treat this as a portfolio learning project until those definitions and the financial aggregation rules are confirmed.

## Microsoft references

- [Use slicers to filter data](https://support.microsoft.com/en-us/excel/get-started/use-slicers-to-filter-data)
- [Create and share an Excel dashboard](https://support.microsoft.com/en-us/excel/create-and-share-a-dashboard-with-excel-and-microsoft-groups)
- [Workbook.RefreshAll](https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.refreshall)
- [CalculateUntilAsyncQueriesDone](https://learn.microsoft.com/en-us/office/vba/api/excel.application.calculateuntilasyncqueriesdone)
