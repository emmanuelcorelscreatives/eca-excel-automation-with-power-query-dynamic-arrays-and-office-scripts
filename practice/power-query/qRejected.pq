let
    Rejected = Table.SelectRows(qIngestion, each [Status] = "Rejected"),
    Output = Table.SelectColumns(Rejected, {"SourceFile", "SourceRow", "RecordID", "RawDate", "DepartmentCode", "RawAmount", "RejectReason"})
in
    Output
