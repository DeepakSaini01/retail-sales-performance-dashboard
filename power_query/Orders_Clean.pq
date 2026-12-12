// Power Query (M) - clean the Superstore Orders sheet.
// Excel: Data > Get Data > Launch Power Query Editor > New Source > Blank Query >
//        Advanced Editor > paste this. Power BI: Transform data > New Source > Blank Query > Advanced Editor.
// Change FilePath to where "Sample - Superstore.xlsx" sits on your computer.
// Create the Returns_Clean and People queries (below) first, as separate blank queries.

let
    FilePath   = "C:\Users\deepa\Downloads\data analyst project\retail-sales-performance-dashboard\data\raw\Sample - Superstore.xlsx",
    Source     = Excel.Workbook(File.Contents(FilePath), null, true),
    OrdersRaw  = Source{[Item = "Orders", Kind = "Sheet"]}[Data],
    Promoted   = Table.PromoteHeaders(OrdersRaw, [PromoteAllScalars = true]),

    Typed = Table.TransformColumnTypes(Promoted, {
        {"Row ID", Int64.Type}, {"Order Date", type date}, {"Ship Date", type date},
        {"Postal Code", type text}, {"Sales", type number}, {"Quantity", Int64.Type},
        {"Discount", type number}, {"Profit", type number}}),

    // 1. Postal codes lost their leading zero when stored as numbers (6824 -> 06824)
    FixPostal = Table.TransformColumns(Typed, {{"Postal Code", each Text.PadStart(_, 5, "0"), type text}}),

    // 2. Remove exact duplicate order lines (compare every column except the Row ID counter)
    ColsNoId  = List.RemoveItems(Table.ColumnNames(FixPostal), {"Row ID"}),
    Deduped   = Table.Distinct(FixPostal, ColsNoId),

    // 3. One product name per Product ID (keep the most frequent name)
    NameCounts = Table.Group(Deduped, {"Product ID", "Product Name"}, {{"n", each Table.RowCount(_), Int64.Type}}),
    Sorted     = Table.Buffer(Table.Sort(NameCounts, {{"Product ID", Order.Ascending}, {"n", Order.Descending}})),
    Canonical  = Table.Distinct(Sorted, {"Product ID"}),
    NoName     = Table.RemoveColumns(Deduped, {"Product Name"}),
    WithName   = Table.ExpandTableColumn(
                    Table.NestedJoin(NoName, {"Product ID"}, Canonical, {"Product ID"}, "c", JoinKind.LeftOuter),
                    "c", {"Product Name"}),

    // 4. Flag every line of a returned order, add the regional manager
    WithReturn = Table.AddColumn(WithName, "Returned",
                    each if List.Contains(Returns_Clean[Order ID], [Order ID]) then "Yes" else "No", type text),
    WithMgr    = Table.ExpandTableColumn(
                    Table.NestedJoin(WithReturn, {"Region"}, People, {"Region"}, "p", JoinKind.LeftOuter),
                    "p", {"Person"}, {"Regional Manager"}),

    // Helper columns
    Margin     = Table.AddColumn(WithMgr, "Margin", each if [Sales] = 0 then 0 else [Profit] / [Sales], type number),
    Band       = Table.AddColumn(Margin, "Discount Band", each if [Discount] > 0.2 then "Above 20%" else "20% or less", type text),
    Year       = Table.AddColumn(Band, "Order Year", each Date.Year([Order Date]), Int64.Type)
in
    Year


// ---------- Query: Returns_Clean ----------
// let
//     Source   = Excel.Workbook(File.Contents(FilePath), null, true),
//     Raw      = Source{[Item = "Returns", Kind = "Sheet"]}[Data],
//     Promoted = Table.PromoteHeaders(Raw, [PromoteAllScalars = true]),
//     Deduped  = Table.Distinct(Promoted, {"Order ID"})
// in
//     Deduped

// ---------- Query: People ----------
// let
//     Source   = Excel.Workbook(File.Contents(FilePath), null, true),
//     Raw      = Source{[Item = "People", Kind = "Sheet"]}[Data],
//     Promoted = Table.PromoteHeaders(Raw, [PromoteAllScalars = true])
// in
//     Promoted
// (In these two queries, replace FilePath with the same full path string as above.)
