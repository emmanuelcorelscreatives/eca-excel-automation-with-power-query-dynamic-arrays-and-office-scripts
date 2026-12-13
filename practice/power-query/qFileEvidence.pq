let
    Output = Table.Group(qIngestion, {"SourceFile"}, {
        {"SourceRows", each Table.RowCount(_), Int64.Type},
        {"AcceptedRows", each Table.RowCount(Table.SelectRows(_, each [Status] = "Accepted")), Int64.Type},
        {"RejectedRows", each Table.RowCount(Table.SelectRows(_, each [Status] = "Rejected")), Int64.Type},
        {"AcceptedAmount", each let amounts = Table.SelectRows(_, each [Status] = "Accepted")[Amount] in if List.IsEmpty(amounts) then 0 else List.Sum(amounts), type number}
    })
in
    Output
