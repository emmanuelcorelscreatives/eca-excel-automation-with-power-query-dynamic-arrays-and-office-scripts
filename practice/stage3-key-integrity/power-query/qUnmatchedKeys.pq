let
    Missing = Table.NestedJoin(qAccepted, {"DepartmentKey"}, qDepartmentMap, {"DepartmentKey"}, "Lookup", JoinKind.LeftAnti),
    Output = Table.RemoveColumns(Missing, {"Lookup"})
in
    Output
