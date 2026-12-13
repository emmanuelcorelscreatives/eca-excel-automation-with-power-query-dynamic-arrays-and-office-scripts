let
    Source = Excel.CurrentWorkbook(){[Name="AcceptedRows"]}[Content],
    Columns = Table.SelectColumns(Source, {"RecordID", "Month", "DepartmentKey", "Amount"}),
    Typed = Table.TransformColumnTypes(Columns, {{"RecordID", type text}, {"Month", type text}, {"DepartmentKey", type text}, {"Amount", Currency.Type}}, "en-US"),
    Bad = Table.SelectRows(Typed, each [RecordID] = null or Text.Trim([RecordID]) = "" or [Month] = null or Text.Trim([Month]) = "" or [DepartmentKey] = null or Text.Trim([DepartmentKey]) = "" or [Amount] = null),
    Output = if not Table.IsEmpty(Bad) then error "AcceptedRows requires nonblank ID, month, key and numeric amount." else Typed
in
    Output
