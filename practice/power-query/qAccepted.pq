let
    Accepted = Table.SelectRows(qIngestion, each [Status] = "Accepted"),
    Output = Table.SelectColumns(Accepted, {"SourceFile", "SourceRow", "RecordID", "TransactionDate", "DepartmentCode", "Amount"})
in
    Output
