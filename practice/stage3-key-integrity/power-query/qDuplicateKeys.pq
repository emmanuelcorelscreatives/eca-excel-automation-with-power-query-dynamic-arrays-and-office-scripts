let
    Counts = Table.Group(qDepartmentMap, {"DepartmentKey"}, {{"LookupRows", each Table.RowCount(_), Int64.Type}}),
    Output = Table.SelectRows(Counts, each [LookupRows] > 1)
in
    Output
