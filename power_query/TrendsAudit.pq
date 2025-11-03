// Optimized Power Query (M) script for auditing Google Trends data
// The script is organised into reusable functions so it can be pasted into
// the Advanced Editor of Power Query. Each function returns a table that can
// be referenced by other queries.

// fnPrepareTrends cleans source data and normalises column types.
let
    fnPrepareTrends = (optional sourceTable as table, optional requiredColumns as list) as table =>
        let
            RawSource = if (sourceTable <> null) then sourceTable else Excel.CurrentWorkbook(){[Name = "rawTrends"]}[Content],
            CleanHeaders = Table.TransformColumnNames(RawSource, each Text.Proper(Text.Clean(Text.Trim(_)))),
            PromoteHeaders = Table.PromoteHeaders(CleanHeaders, [PromoteAllScalars = true]),
            DefaultTypeMap = #table(type table [ColumnName = text, ColumnType = type], {
                {"Date", type date},
                {"Searchterm", type text},
                {"Region", type text},
                {"Category", Int64.Type},
                {"Value", type number}
            }),
            RequiredMap = if (requiredColumns <> null)
                then Table.SelectRows(DefaultTypeMap, each List.Contains(List.Transform(requiredColumns, Text.Proper), [ColumnName]))
                else DefaultTypeMap,
            AppliedTypes = Table.TransformColumnTypes(PromoteHeaders, Table.ToRows(RequiredMap)),
            RemoveEmptyRows = Table.SelectRows(AppliedTypes, each List.NonNullCount(Record.FieldValues(_)) > 0),
            RemoveNullSearchTerm = Table.SelectRows(RemoveEmptyRows, each Record.Field(_, "Searchterm") <> null and Text.Length(Text.Trim(Record.Field(_, "Searchterm"))) > 0),
            Result = Table.Buffer(RemoveNullSearchTerm)
        in
            Result,

// fnAddDateParts adds the Year, Month and Week columns only once using cached lists.
    fnAddDateParts = (inputTable as table) as table =>
        let
            Buffered = Table.Buffer(inputTable),
            WithYear = Table.AddColumn(Buffered, "Year", each Date.Year([Date]), Int64.Type),
            WithMonthNumber = Table.AddColumn(WithYear, "MonthNumber", each Date.Month([Date]), Int64.Type),
            WithMonthName = Table.AddColumn(WithMonthNumber, "Month", each Date.MonthName([Date]), type text),
            WithWeek = Table.AddColumn(WithMonthName, "Week", each Date.StartOfWeek([Date], Day.Monday), type date)
        in
            WithWeek,

// fnAggregateTrends groups the data and computes summary statistics in a single pass.
    fnAggregateTrends = (inputTable as table, optional groupColumns as list) as table =>
        let
            NonNullInput = Table.SelectRows(inputTable, each [Value] <> null),
            GroupCols = if groupColumns <> null and List.Count(groupColumns) > 0
                then groupColumns
                else {"Searchterm", "Region", "Week"},
            Aggregated = Table.Group(NonNullInput, GroupCols, {
                {"AverageValue", each List.Average([Value]), type number},
                {"PeakValue", each List.Max([Value]), type number},
                {"Observations", each List.Count([Value]), Int64.Type}
            }),
            WithTrendScore = Table.AddColumn(Aggregated, "TrendScore", each if [PeakValue] <> 0 then Number.Round([AverageValue] / [PeakValue], 4) else null, type number)
        in
            WithTrendScore,

// fnAttachDimensions merges buffered dimension tables without recomputing lookups.
    fnAttachDimensions = (factTable as table, optional regionsDim as table, optional categoriesDim as table) as table =>
        let
            FactBuffered = Table.Buffer(factTable),
            RegionsBuffered = if regionsDim <> null then Table.Buffer(regionsDim) else null,
            CategoriesBuffered = if categoriesDim <> null then Table.Buffer(categoriesDim) else null,
            AddRegion = if RegionsBuffered <> null
                then Table.NestedJoin(FactBuffered, {"Region"}, RegionsBuffered, {"RegionCode"}, "RegionDimension", JoinKind.LeftOuter)
                else FactBuffered,
            ExpandRegion = if RegionsBuffered <> null
                then Table.ExpandTableColumn(AddRegion, "RegionDimension", {"RegionName", "RegionGroup"}, {"RegionName", "RegionGroup"})
                else AddRegion,
            AddCategory = if CategoriesBuffered <> null
                then Table.NestedJoin(ExpandRegion, {"Category"}, CategoriesBuffered, {"CategoryId"}, "CategoryDimension", JoinKind.LeftOuter)
                else ExpandRegion,
            ExpandCategory = if CategoriesBuffered <> null
                then Table.ExpandTableColumn(AddCategory, "CategoryDimension", {"CategoryName", "CategoryGroup"}, {"CategoryName", "CategoryGroup"})
                else AddCategory
        in
            ExpandCategory,

// TrendsAudit query orchestrates all functions.
    TrendsAudit = let
        Prepared = fnPrepareTrends(null, {"Date", "Searchterm", "Region", "Category", "Value"}),
        WithDates = fnAddDateParts(Prepared),
        Aggregated = fnAggregateTrends(WithDates, {"Searchterm", "Region", "Week"}),
        Final = fnAttachDimensions(Aggregated, try Excel.CurrentWorkbook(){[Name = "dimRegions"]}[Content] otherwise null, try Excel.CurrentWorkbook(){[Name = "dimCategories"]}[Content] otherwise null)
    in
        Final
in
    [
        fnPrepareTrends = fnPrepareTrends,
        fnAddDateParts = fnAddDateParts,
        fnAggregateTrends = fnAggregateTrends,
        fnAttachDimensions = fnAttachDimensions,
        TrendsAudit = TrendsAudit
    ]
