let
    Lookup = Excel.CurrentWorkbook(){[Name="tblDepartments"]}[Content],
    Clean = Table.TransformColumns(Lookup, {
        {"DepartmentCode", each Text.Upper(Text.Trim(Text.From(_))), type text},
        {"Department", each Text.Trim(Text.From(_)), type text}
    }),
    Counts = Table.Group(Clean, {"DepartmentCode"}, {{"Rows", each Table.RowCount(_), Int64.Type}}),
    BadKeys = Table.SelectRows(Counts, each [DepartmentCode] = null or [DepartmentCode] = "" or [Rows] <> 1),
    BadNames = Table.SelectRows(Clean, each [Department] = null or [Department] = ""),
    Checked = if not Table.IsEmpty(BadKeys) or not Table.IsEmpty(BadNames)
        then error "Fix empty/duplicate department keys or empty names before grouping."
        else Clean,
    Joined = Table.NestedJoin(qAccepted, {"DepartmentCode"}, Checked, {"DepartmentCode"}, "Lookup", JoinKind.LeftOuter),
    Unmatched = Table.SelectRows(Joined, each Table.IsEmpty([Lookup])),
    Safe = if not Table.IsEmpty(Unmatched) then error "Unmatched department code; report preparation blocked." else Joined,
    Expanded = Table.ExpandTableColumn(Safe, "Lookup", {"Department"}),
    Period = Table.AddColumn(Expanded, "Period", each Date.ToText([TransactionDate], [Format="yyyy-MM", Culture="en-US"]), type text),
    Grouped = Table.Group(Period, {"Period", "Department"}, {
        {"RecordCount", each Table.RowCount(_), Int64.Type},
        {"Amount", each List.Sum([Amount]), type number}
    }),
    Output = Table.Sort(Grouped, {{"Period", Order.Ascending}, {"Department", Order.Ascending}})
in
    Output
