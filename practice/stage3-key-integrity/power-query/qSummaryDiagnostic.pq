let
    // Deliberately diagnostic: exposes multiplied totals and null departments, never release this output.
    Grouped = Table.Group(qJoinedDiagnostic, {"Month", "Department"}, {
        {"RecordCount", each Table.RowCount(_), Int64.Type},
        {"TotalAmount", each List.Sum([Amount]), Currency.Type}
    }),
    Output = Table.Sort(Grouped, {{"Month", Order.Ascending}, {"Department", Order.Ascending}})
in
    Output
