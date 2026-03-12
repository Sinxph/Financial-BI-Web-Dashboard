// ============================================================
//  FILE:   PowerQuery_M_Code.pq
//  PROJECT: Retail Sales Intelligence — Power BI Portfolio
//  AUTHOR:  [Your Name]
//  DATE:    2024
//
//  HOW TO USE:
//  1. In Power BI Desktop: Home > Transform Data > Power Query Editor
//  2. For each table: Home > Advanced Editor
//  3. Replace the entire contents with the relevant M code below
// ============================================================


// ════════════════════════════════════════════════════════════
//  QUERY 1 — FactSales  (load and clean transactions)
// ════════════════════════════════════════════════════════════
let
    // Step 1: Connect to source Excel file
    Source = Excel.Workbook(
        File.Contents("C:\PowerBI_Project\PowerBI_Dataset.xlsx"),
        null, true
    ),

    // Step 2: Navigate to FactSales sheet
    FactSales_Sheet = Source{[Item="FactSales", Kind="Sheet"]}[Data],

    // Step 3: Promote first non-banner row as headers
    // (Row 3 in the workbook is the header row, row 1-2 are the title banner)
    Promoted_Headers = Table.PromoteHeaders(
        Table.Skip(FactSales_Sheet, 2),
        [PromoteAllScalars=true]
    ),

    // Step 4: Remove null rows (blank rows from formatting)
    Removed_Nulls = Table.SelectRows(
        Promoted_Headers,
        each [OrderID] <> null and [OrderID] <> ""
    ),

    // Step 5: Set correct data types for every column
    Typed = Table.TransformColumnTypes(
        Removed_Nulls,
        {
            {"OrderID",     Int64.Type},
            {"DateKey",     Int64.Type},
            {"CustomerKey", Int64.Type},
            {"ProductKey",  Int64.Type},
            {"RegionKey",   Int64.Type},
            {"Quantity",    Int64.Type},
            {"UnitPrice",   type number},
            {"UnitCost",    type number},
            {"Discount%",   type number},
            {"Revenue",     type number},
            {"Cost",        type number},
            {"Profit",      type number}
        }
    ),

    // Step 6: Rename Discount% column (% sign causes issues in DAX)
    Renamed_Disc = Table.RenameColumns(
        Typed,
        {{"Discount%", "DiscountPct"}}
    ),

    // Step 7: Add a derived column — Profit Margin %
    Added_Margin = Table.AddColumn(
        Renamed_Disc,
        "ProfitMarginPct",
        each if [Revenue] = 0 then 0 else [Profit] / [Revenue],
        type number
    ),

    // Step 8: Add OrderDate column parsed from DateKey (YYYYMMDD → Date)
    Added_Date = Table.AddColumn(
        Added_Margin,
        "OrderDate",
        each Date.FromText(
            Text.Start(Text.From([DateKey]), 4) & "-" &
            Text.Middle(Text.From([DateKey]), 4, 2) & "-" &
            Text.End(Text.From([DateKey]), 2)
        ),
        type date
    ),

    // Step 9: Add Year and Month columns for quick slicing
    Added_Year = Table.AddColumn(
        Added_Date, "OrderYear", each Date.Year([OrderDate]), Int64.Type
    ),
    Added_Month = Table.AddColumn(
        Added_Year, "OrderMonth", each Date.Month([OrderDate]), Int64.Type
    ),
    Added_MonthName = Table.AddColumn(
        Added_Month, "OrderMonthName",
        each Date.ToText([OrderDate], "MMM"),
        type text
    ),

    // Step 10: Filter out any future-dated rows (data quality gate)
    Filtered_Future = Table.SelectRows(
        Added_MonthName,
        each [OrderDate] <= DateTime.Date(DateTime.LocalNow())
    ),

    // Step 11: Sort by OrderDate ascending (recommended for time intelligence)
    Sorted = Table.Sort(
        Filtered_Future,
        {{"OrderDate", Order.Ascending}}
    )

in
    Sorted


// ════════════════════════════════════════════════════════════
//  QUERY 2 — DimDate  (generate a full calendar table)
// ════════════════════════════════════════════════════════════
// TIP: Generate this in Power Query instead of importing the sheet
// so it auto-extends when your data grows.

let
    // Step 1: Define date range parameters
    StartDate = #date(2022, 1, 1),
    EndDate   = #date(2024, 12, 31),

    // Step 2: Calculate number of days
    DayCount  = Duration.Days(EndDate - StartDate) + 1,

    // Step 3: Generate list of dates
    DateList  = List.Dates(StartDate, DayCount, #duration(1,0,0,0)),

    // Step 4: Convert to table
    DateTable = Table.FromList(DateList, Splitter.SplitByNothing(), {"Date"}),

    // Step 5: Set Date type
    Typed     = Table.TransformColumnTypes(DateTable, {{"Date", type date}}),

    // Step 6: Add all calendar columns
    Added_Year     = Table.AddColumn(Typed,     "Year",       each Date.Year([Date]),                 Int64.Type),
    Added_Quarter  = Table.AddColumn(Added_Year,"QuarterNum", each Date.QuarterOfYear([Date]),         Int64.Type),
    Added_QLabel   = Table.AddColumn(Added_Quarter,"Quarter", each "Q" & Text.From([QuarterNum]),      type text),
    Added_Month    = Table.AddColumn(Added_QLabel,  "MonthNum",each Date.Month([Date]),                Int64.Type),
    Added_MName    = Table.AddColumn(Added_Month,   "MonthName",each Date.ToText([Date], "MMM"),       type text),
    Added_MLong    = Table.AddColumn(Added_MName,   "MonthLong",each Date.ToText([Date], "MMMM"),      type text),
    Added_Week     = Table.AddColumn(Added_MLong,   "WeekNum",  each Date.WeekOfYear([Date]),          Int64.Type),
    Added_DOW      = Table.AddColumn(Added_Week,    "DayOfWeek",each Date.DayOfWeek([Date], Day.Monday)+1, Int64.Type),
    Added_DOWName  = Table.AddColumn(Added_DOW,     "DayName",  each Date.ToText([Date], "ddd"),       type text),
    Added_IsWknd   = Table.AddColumn(Added_DOWName, "IsWeekend",
                         each if Date.DayOfWeek([Date], Day.Monday) >= 5 then true else false,
                         type logical),
    Added_DateKey  = Table.AddColumn(Added_IsWknd,  "DateKey",
                         each Date.Year([Date]) * 10000 +
                              Date.Month([Date]) * 100 +
                              Date.Day([Date]),
                         Int64.Type),
    Added_FQ       = Table.AddColumn(Added_DateKey, "FiscalQuarter",
                         each "FY" & Text.From([Year]) & "-Q" & Text.From([QuarterNum]),
                         type text),
    Added_YM       = Table.AddColumn(Added_FQ,      "YearMonth",
                         each Text.From([Year]) & "-" &
                              Text.PadStart(Text.From([MonthNum]),2,"0"),
                         type text),

    // Step 7: Reorder columns cleanly
    Reordered = Table.ReorderColumns(
        Added_YM,
        {"DateKey","Date","Year","Quarter","MonthNum","MonthName","MonthLong",
         "WeekNum","DayOfWeek","DayName","IsWeekend","FiscalQuarter","YearMonth"}
    )

in
    Reordered


// ════════════════════════════════════════════════════════════
//  QUERY 3 — DimProduct  (load and clean product dimension)
// ════════════════════════════════════════════════════════════
let
    Source = Excel.Workbook(
        File.Contents("C:\PowerBI_Project\PowerBI_Dataset.xlsx"),
        null, true
    ),
    Sheet     = Source{[Item="DimProduct", Kind="Sheet"]}[Data],
    Headers   = Table.PromoteHeaders(Table.Skip(Sheet, 2), [PromoteAllScalars=true]),
    No_Nulls  = Table.SelectRows(Headers, each [ProductKey] <> null),
    Typed     = Table.TransformColumnTypes(No_Nulls, {
        {"ProductKey",  Int64.Type},
        {"ProductName", type text},
        {"Category",    type text},
        {"SubCategory", type text},
        {"UnitCost",    type number},
        {"UnitPrice",   type number},
        {"Margin%",     type number}
    }),

    // Rename Margin% to avoid DAX issues
    Renamed = Table.RenameColumns(Typed, {{"Margin%", "GrossMarginPct"}}),

    // Add Price Tier column (segmentation for slicers)
    Added_Tier = Table.AddColumn(
        Renamed, "PriceTier",
        each if [UnitPrice] >= 500 then "Premium"
             else if [UnitPrice] >= 100 then "Mid-Range"
             else "Budget",
        type text
    )
in
    Added_Tier


// ════════════════════════════════════════════════════════════
//  QUERY 4 — DimCustomer  (load and clean customer dimension)
// ════════════════════════════════════════════════════════════
let
    Source = Excel.Workbook(
        File.Contents("C:\PowerBI_Project\PowerBI_Dataset.xlsx"),
        null, true
    ),
    Sheet   = Source{[Item="DimCustomer", Kind="Sheet"]}[Data],
    Headers = Table.PromoteHeaders(Table.Skip(Sheet, 2), [PromoteAllScalars=true]),
    No_Nulls= Table.SelectRows(Headers, each [CustomerKey] <> null),
    Typed   = Table.TransformColumnTypes(No_Nulls, {
        {"CustomerKey",  Int64.Type},
        {"CompanyName",  type text},
        {"Segment",      type text},
        {"IndustryType", type text},
        {"RegionKey",    Int64.Type},
        {"AccountTier",  type text},
        {"JoinDate",     type date}
    }),

    // Add Tenure (years as customer) — useful for cohort analysis
    Added_Tenure = Table.AddColumn(
        Typed, "CustomerTenureYears",
        each Duration.Days(DateTime.Date(DateTime.LocalNow()) - [JoinDate]) / 365.25,
        type number
    ),

    // Round tenure to 1 decimal
    Rounded_Tenure = Table.TransformColumns(
        Added_Tenure,
        {{"CustomerTenureYears", each Number.Round(_, 1), type number}}
    )
in
    Rounded_Tenure


// ════════════════════════════════════════════════════════════
//  QUERY 5 — DimRegion  (simple load)
// ════════════════════════════════════════════════════════════
let
    Source = Excel.Workbook(
        File.Contents("C:\PowerBI_Project\PowerBI_Dataset.xlsx"),
        null, true
    ),
    Sheet   = Source{[Item="DimRegion", Kind="Sheet"]}[Data],
    Headers = Table.PromoteHeaders(Table.Skip(Sheet, 2), [PromoteAllScalars=true]),
    No_Nulls= Table.SelectRows(Headers, each [RegionKey] <> null),
    Typed   = Table.TransformColumnTypes(No_Nulls, {
        {"RegionKey",  Int64.Type},
        {"RegionName", type text},
        {"Country",    type text},
        {"Timezone",   type text}
    })
in
    Typed


// ════════════════════════════════════════════════════════════
//  QUERY 6 — Data Quality Check  (run as diagnostic)
// ════════════════════════════════════════════════════════════
let
    // Load FactSales (reference the cleaned query above)
    Facts = FactSales,

    // Check 1: Null OrderIDs
    Null_Orders = Table.RowCount(
        Table.SelectRows(Facts, each [OrderID] = null)
    ),

    // Check 2: Negative revenue
    Neg_Revenue = Table.RowCount(
        Table.SelectRows(Facts, each [Revenue] < 0)
    ),

    // Check 3: Orphan CustomerKeys (not in DimCustomer)
    Cust_Keys    = List.Distinct(DimCustomer[CustomerKey]),
    Orphan_Custs = Table.RowCount(
        Table.SelectRows(Facts, each not List.Contains(Cust_Keys, [CustomerKey]))
    ),

    // Check 4: Orphan ProductKeys
    Prod_Keys    = List.Distinct(DimProduct[ProductKey]),
    Orphan_Prods = Table.RowCount(
        Table.SelectRows(Facts, each not List.Contains(Prod_Keys, [ProductKey]))
    ),

    // Build results summary
    Summary = Table.FromRecords({
        [Check = "Null OrderIDs",          Count = Null_Orders,  Status = if Null_Orders  = 0 then "PASS" else "FAIL"],
        [Check = "Negative Revenue Rows",   Count = Neg_Revenue,  Status = if Neg_Revenue  = 0 then "PASS" else "FAIL"],
        [Check = "Orphan CustomerKeys",     Count = Orphan_Custs, Status = if Orphan_Custs = 0 then "PASS" else "FAIL"],
        [Check = "Orphan ProductKeys",      Count = Orphan_Prods, Status = if Orphan_Prods = 0 then "PASS" else "FAIL"]
    })
in
    Summary
