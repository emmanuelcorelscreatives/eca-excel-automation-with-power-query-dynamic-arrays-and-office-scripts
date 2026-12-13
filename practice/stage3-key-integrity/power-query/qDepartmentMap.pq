let
    Source = Excel.CurrentWorkbook(){[Name="DepartmentMap"]}[Content],
    Columns = Table.SelectColumns(Source, {"DepartmentKey", "Department"}),
    Typed = Table.TransformColumnTypes(Columns, {{"DepartmentKey", type text}, {"Department", type text}}),
    Bad = Table.SelectRows(Typed, each [DepartmentKey] = null or Text.Trim([DepartmentKey]) = "" or [Department] = null or Text.Trim([Department]) = ""),
    Output = if not Table.IsEmpty(Bad) then error "DepartmentMap requires nonblank keys and names." else Typed
in
    Output
