# Power BI dashboard

There are two ways to use Power BI. Pick one:

| | Power BI website (Mac or Windows) | Power BI Desktop (Windows) |
|---|---|---|
| Data | One small table with the dashboard totals | All the cost rows |
| Each month | Run the tool, then paste one query | Run the tool and click **Refresh** |
| Status | Built with made-up data; numbers match the PDF | Steps not tested yet |

## Power BI website
The report **PMO Executive Dashboard** uses the semantic model **PMO Costs**. It has the same two pages as the PDF.
Amber means over budget or needs attention. Blue means normal.

Every number, headline, chart title and footer comes from the model's one table, `PMO_Pivot_Data`. Nothing in the report
needs retyping. Each month, after running the tool:
1. Open `output/powerbi/Power BI query.txt`. Select all and copy.
2. In Power BI, open **My workspace > PMO Costs** and its model view. Switch **Viewing** to **Editing** at the top right.
3. Click **Transform data** (on a narrow window it is under **Queries**).
4. On the Home tab, open **Advanced editor**. Select everything in it, paste, then click **OK** and **Save**.
5. Open the report and compare the six numbers on page 1 with the PDF.

The model has no link to the file, so **it does not update until you do this**. The query holds the totals and the names
of projects and vendors, so treat the file like the cost data itself.

`output/powerbi/PMO dashboard data.xlsx` is a second small file with the totals, for building your own charts.

## Power BI Desktop
The steps below are for the full data. Do them once.
They have **not yet been tested in Power BI**. Use the check numbers at the end to confirm your setup.

### 1. Connect the data
**Home > Transform data > Manage parameters > New.** Name it `FolderPath`, type Text, and enter the full path of
`output\powerbi\`, including the last `\`.

Then **New source > Blank query > Advanced editor** twice, once for each query.

Name this one `clean_costs`:
```
let
    Source = Csv.Document(File.Contents(FolderPath & "clean_costs.csv"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Typed = Table.TransformColumnTypes(Headers, {{"Date", type date}, {"Amount", type number}}, "en-US")
in
    Typed
```

Name this one `forecast`:
```
let
    Source = Csv.Document(File.Contents(FolderPath & "forecast.csv"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Blanks = Table.ReplaceValue(Headers, "", null, Replacer.ReplaceValue, Table.ColumnNames(Headers)),
    Typed = Table.TransformColumnTypes(Blanks, {{"Budget", type number}, {"End Date", type date},
        {"Actual to Date", type number}, {"Monthly Average", type number}, {"Months Left", Int64.Type},
        {"Adjustment", type number}, {"Forecast at Completion", type number}, {"Under / (Over) Budget", type number}}, "en-US")
in
    Typed
```
Click **Close & Apply**.

### 2. Add dates and relationships
**Modeling > New table:**
```
Dates = ADDCOLUMNS(
    CALENDAR(DATE(YEAR(MIN(clean_costs[Date])), 1, 1), DATE(YEAR(MAX(clean_costs[Date])), 12, 31)),
    "Month", FORMAT([Date], "mmm yyyy"),
    "Month Sort", YEAR([Date]) * 100 + MONTH([Date]))
```
Select `Month`, then **Sort by column > Month Sort**. In Model view, connect:
- `forecast[Project]` (one) to `clean_costs[Project]` (many)
- `Dates[Date]` (one) to `clean_costs[Date]` (many)

### 3. Add measures
**Modeling > New measure**, one at a time:
```
Actual Cost = SUM(clean_costs[Amount])
```
```
Total Budget = SUM(forecast[Budget])
```
```
Total Forecast = SUM(forecast[Forecast at Completion])
```
```
Budget Variance = SUM(forecast[Under / (Over) Budget])
```
```
Projects Over Budget = COUNTROWS(FILTER(forecast, forecast[Under / (Over) Budget] < 0)) + 0
```

### 4. Build two pages
**Page 1: Portfolio**
- Cards: Total Budget, Actual Cost, Total Forecast, Projects Over Budget
- Clustered column chart: `forecast[Project]` with Total Budget and Total Forecast
- Table: Project, End Date, Total Budget, Total Forecast, Budget Variance (amber when below 0)

**Page 2: Cost detail**
- Slicers: `forecast[Project]`, `clean_costs[Category]`
- Column chart: `Dates[Month]` with Actual Cost
- Bar chart: `clean_costs[Category]` with Actual Cost
- Table: Vendor Name with Actual Cost, largest first

Keep budget and forecast off page 2. They exist only per project, so category and month filters do not change them.

### 5. Check it
With the made-up data, page 1 should show:

| Total Budget | Actual Cost | Total Forecast | Projects Over Budget |
|---|---|---|---|
| 426,000,000 | 264,717,119 | 447,543,653 | 3 |

With real data, these should match the Summary sheet in `PMO report.xlsx`.
Rows still waiting for review are not included in either.
