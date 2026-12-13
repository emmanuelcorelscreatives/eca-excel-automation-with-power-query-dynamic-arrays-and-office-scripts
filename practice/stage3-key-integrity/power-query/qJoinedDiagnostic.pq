let
    Joined = Table.NestedJoin(qAccepted, {"DepartmentKey"}, qDepartmentMap, {"DepartmentKey"}, "Lookup", JoinKind.LeftOuter),
    Output = Table.ExpandTableColumn(Joined, "Lookup", {"Department"}, {"Department"})
in
    Output
