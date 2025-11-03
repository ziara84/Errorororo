// Optimized Power Query (M) script for auditing Google Trends data
// The script is organised into reusable functions so it can be pasted into
// the Advanced Editor of Power Query. Each function returns a table that can
// be referenced by other queries.

// fnPrepareTrends cleans source data and normalises column types.
let
    fnPrepareTrends = (optional sourceTable as table, optional requiredColumns as list) as table =>
        let
            // Load the source table from the optional argument or fallback workbook query.
            SourceTable = if (sourceTable <> null) then sourceTable else Excel.CurrentWorkbook(){[Name = "rawTrends"]}[Content],

            // Normalise header casing/spacing once so downstream column references are consistent.
            NormalisedHeaders = Table.TransformColumnNames(SourceTable, each Text.Proper(Text.Clean(Text.Trim(_)))),

            // Promote the first row to headers before applying types.
            PromotedHeaders = Table.PromoteHeaders(NormalisedHeaders, [PromoteAllScalars = true]),

            // Define the default column type expectations.
            DefaultTypeMap = #table(type table [ColumnName = text, ColumnType = type], {
                {"Date", type date},
                {"Searchterm", type text},
                {"Region", type text},
                {"Category", Int64.Type},
                {"Value", type number}
            }),

            // When required columns are supplied, align their casing once and filter the default map.
            SanitisedRequiredColumns = if (requiredColumns <> null)
                then List.Transform(requiredColumns, each Text.Proper(Text.Clean(Text.Trim(_))))
                else null,
            RequiredTypeMap = if (SanitisedRequiredColumns <> null)
                then Table.SelectRows(DefaultTypeMap, each List.Contains(SanitisedRequiredColumns, [ColumnName]))
                else DefaultTypeMap,

            // Enforce column data types before removing unusable records.
            TypedColumns = Table.TransformColumnTypes(PromotedHeaders, Table.ToRows(RequiredTypeMap)),

            // Filter out rows that are entirely empty to avoid misleading aggregations.
            NonEmptyRows = Table.SelectRows(TypedColumns, each List.NonNullCount(Record.FieldValues(_)) > 0),

            // Ensure the Searchterm column has a usable value.
            ValidSearchterms = Table.SelectRows(NonEmptyRows, each Record.Field(_, "Searchterm") <> null and Text.Length(Text.Trim(Record.Field(_, "Searchterm"))) > 0),

            // Buffer once to keep the cleaned data cached for repeated downstream consumption.
            PreparedResult = Table.Buffer(ValidSearchterms)
        in
            PreparedResult,

// fnAddDateParts adds the Year, Month and Week columns only once using cached lists.
    fnAddDateParts = (inputTable as table) as table =>
        let
            // Buffer the fact rows to prevent repeated scans when adding multiple date-derived columns.
            BufferedFacts = Table.Buffer(inputTable),

            // Add a numeric year value for grouping.
            WithYear = Table.AddColumn(BufferedFacts, "Year", each Date.Year([Date]), Int64.Type),

            // Add numeric and textual month representations.
            WithMonthNumber = Table.AddColumn(WithYear, "MonthNumber", each Date.Month([Date]), Int64.Type),
            WithMonthName = Table.AddColumn(WithMonthNumber, "Month", each Date.MonthName([Date]), type text),

            // Align weekly aggregation to Monday.
            WithWeekStart = Table.AddColumn(WithMonthName, "Week", each Date.StartOfWeek([Date], Day.Monday), type date)
        in
            WithWeekStart,

// fnAggregateTrends groups the data and computes summary statistics in a single pass.
    fnAggregateTrends = (inputTable as table, optional groupColumns as list) as table =>
        let
            // Remove records without a numeric value before grouping.
            NonNullValues = Table.SelectRows(inputTable, each [Value] <> null),

            // Default to core grouping columns when none are supplied.
            GroupingColumns = if groupColumns <> null and List.Count(groupColumns) > 0
                then groupColumns
                else {"Searchterm", "Region", "Week"},

            // Aggregate in a single Table.Group call for efficiency.
            AggregatedStats = Table.Group(NonNullValues, GroupingColumns, {
                {"AverageValue", each List.Average([Value]), type number},
                {"PeakValue", each List.Max([Value]), type number},
                {"Observations", each List.Count([Value]), Int64.Type}
            }),

            // Calculate a relative trend score once the aggregates are available.
            WithTrendScore = Table.AddColumn(AggregatedStats, "TrendScore", each if [PeakValue] <> 0 then Number.Round([AverageValue] / [PeakValue], 4) else null, type number)
        in
            WithTrendScore,

// fnAttachDimensions merges buffered dimension tables without recomputing lookups.
    fnAttachDimensions = (factTable as table, optional regionsDim as table, optional categoriesDim as table) as table =>
        let
            // Buffer inputs that are reused during joins to reduce repeated scans.
            BufferedFacts = Table.Buffer(factTable),
            BufferedRegions = if regionsDim <> null then Table.Buffer(regionsDim) else null,
            BufferedCategories = if categoriesDim <> null then Table.Buffer(categoriesDim) else null,

            // Join the regional metadata when provided.
            RegionJoined = if BufferedRegions <> null
                then Table.NestedJoin(BufferedFacts, {"Region"}, BufferedRegions, {"RegionCode"}, "RegionDimension", JoinKind.LeftOuter)
                else BufferedFacts,
            RegionExpanded = if BufferedRegions <> null
                then Table.ExpandTableColumn(RegionJoined, "RegionDimension", {"RegionName", "RegionGroup"}, {"RegionName", "RegionGroup"})
                else RegionJoined,

            // Join the category metadata when provided.
            CategoryJoined = if BufferedCategories <> null
                then Table.NestedJoin(RegionExpanded, {"Category"}, BufferedCategories, {"CategoryId"}, "CategoryDimension", JoinKind.LeftOuter)
                else RegionExpanded,
            CategoryExpanded = if BufferedCategories <> null
                then Table.ExpandTableColumn(CategoryJoined, "CategoryDimension", {"CategoryName", "CategoryGroup"}, {"CategoryName", "CategoryGroup"})
                else CategoryJoined
        in
            CategoryExpanded,

// TrendsAudit query orchestrates all functions.
    TrendsAudit = let
        // Prepare and cache the base trend dataset with only the required columns.
        PreparedFacts = fnPrepareTrends(null, {"Date", "Searchterm", "Region", "Category", "Value"}),

        // Append reusable date attributes used for aggregations and reporting.
        TrendsWithDates = fnAddDateParts(PreparedFacts),

        // Aggregate the data by default grain.
        AggregatedFacts = fnAggregateTrends(TrendsWithDates, {"Searchterm", "Region", "Week"}),

        // Attach optional dimensions if they exist in the workbook.
        FinalOutput = fnAttachDimensions(
            AggregatedFacts,
            try Excel.CurrentWorkbook(){[Name = "dimRegions"]}[Content] otherwise null,
            try Excel.CurrentWorkbook(){[Name = "dimCategories"]}[Content] otherwise null
        )
    in
        FinalOutput
in
    [
        fnPrepareTrends = fnPrepareTrends,
        fnAddDateParts = fnAddDateParts,
        fnAggregateTrends = fnAggregateTrends,
        fnAttachDimensions = fnAttachDimensions,
        TrendsAudit = TrendsAudit
    ]
