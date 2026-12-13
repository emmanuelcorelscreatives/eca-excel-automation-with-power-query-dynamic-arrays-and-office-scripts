let
    Source = Folder.Contents(pSourceFolder),
    Files = Table.SelectRows(Source, each [Extension] <> null and Text.Lower([Extension]) = ".csv" and Text.StartsWith([Name], "monthly_")),
    CheckedFiles = if Table.IsEmpty(Files) then error "No monthly CSV files found." else Files,
    WithRows = Table.AddColumn(CheckedFiles, "DataRows", each
        let
            fileName = [Name],
            csv = Csv.Document([Content], [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
            headed = Table.PromoteHeaders(csv, [PromoteAllScalars = true]),
            required = {"RecordID", "TransactionDate", "DepartmentCode", "Amount"},
            checked = if Table.ColumnNames(headed) = required then headed else error ("Unexpected columns in " & fileName),
            renamed = Table.RenameColumns(checked, {{"TransactionDate", "RawDate"}, {"Amount", "RawAmount"}}),
            tagged = Table.AddColumn(renamed, "SourceFile", each fileName, type text),
            numbered = Table.AddIndexColumn(tagged, "SourceRow", 2, 1, Int64.Type)
        in
            numbered),
    Expanded = Table.ExpandTableColumn(WithRows, "DataRows", {"RecordID", "RawDate", "DepartmentCode", "RawAmount", "SourceFile", "SourceRow"}),
    Kept = Table.SelectColumns(Expanded, {"SourceFile", "SourceRow", "RecordID", "RawDate", "DepartmentCode", "RawAmount"}),
    CleanText = Table.TransformColumns(Kept, {
        {"RecordID", each if _ = null then "" else Text.Trim(_), type text},
        {"DepartmentCode", each if _ = null then "" else Text.Upper(Text.Trim(_)), type text}
    }),
    DateTry = Table.AddColumn(CleanText, "DateTry", each try Date.FromText(Text.Trim([RawDate]), [Format = "yyyy-MM-dd", Culture = "en-US"])),
    AmountTry = Table.AddColumn(DateTry, "AmountTry", each try Number.FromText(Text.Trim([RawAmount]), "en-US")),
    Dated = Table.AddColumn(AmountTry, "TransactionDate", each if [DateTry][HasError] then null else [DateTry][Value], type nullable date),
    Numbered = Table.AddColumn(Dated, "Amount", each if [AmountTry][HasError] then null else [AmountTry][Value], type nullable number),
    WithReason = Table.AddColumn(Numbered, "RejectReason", each Text.Combine(List.RemoveNulls({
        if [RecordID] = "" then "Missing record ID" else null,
        if [DepartmentCode] = "" then "Missing department code" else null,
        if [RawDate] = null or Text.Trim([RawDate]) = "" then "Missing date" else if [DateTry][HasError] then "Invalid date" else null,
        if [RawAmount] = null or Text.Trim([RawAmount]) = "" then "Missing amount" else if [AmountTry][HasError] then "Invalid amount" else null
    }), "; "), type text),
    Classified = Table.AddColumn(WithReason, "Status", each if [RejectReason] = "" then "Accepted" else "Rejected", type text),
    Output = Table.RemoveColumns(Classified, {"DateTry", "AmountTry"})
in
    Output
