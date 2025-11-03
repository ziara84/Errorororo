# Power Query Optimisation Notes

This document explains the optimisations applied to the Power Query (M) scripts
in `power_query/TrendsAudit.pq` and gives guidance on how to extend them.

## Highlights

- **Reusable functions:** The script exports functions (`fnPrepareTrends`,
  `fnAddDateParts`, `fnAggregateTrends`, and `fnAttachDimensions`) plus a ready
  to use query `TrendsAudit`. You can invoke them individually in Power Query
  or copy only the functions you need for other workbooks.
- **Column type management:** A dynamic type map enforces consistent data types
  without repeating `Table.TransformColumnTypes` statements across queries.
- **Reduced recomputation:** Expensive tables are buffered only once
  (`Table.Buffer`) before joins or derived calculations so that Power Query
  does not re-evaluate the same steps multiple times.
- **Single pass aggregation:** Summary statistics are calculated through a
  single `Table.Group` call with three aggregations, avoiding nested grouping or
  separate queries per metric.
- **Defensive merging:** Optional dimension tables (regions and categories) are
  merged only when they exist. This keeps the query robust when the supporting
  tables are absent.

## Using the script

1. Copy the contents of `TrendsAudit.pq` into the Power Query advanced editor.
2. Ensure your workbook contains the tables mentioned in the script:
   - `rawTrends` (fact table with at least Date, SearchTerm, Region, Category,
     and Value columns)
   - Optional lookup tables `dimRegions` and `dimCategories`
3. Load the record returned at the end of the script and reference the
   `TrendsAudit` field to materialise the cleaned and aggregated results.

## Extending the solution

- If your dataset uses different column names, adjust the `DefaultTypeMap`
  table or pass the desired columns list to `fnPrepareTrends`.
- Use the `groupColumns` parameter of `fnAggregateTrends` to build custom
  aggregations (for example by adding `Year` or `Category`).
- Wrap expensive merges with additional `Table.Buffer` calls only when needed;
  this script intentionally limits buffering to reusable inputs to avoid
  unnecessary memory pressure.
- When adding new metrics, prefer combining them inside a single
  `Table.Group` step to reduce the number of scans over the fact table.

