let
    Output = if not Table.IsEmpty(qDuplicateKeys) or not Table.IsEmpty(qUnmatchedKeys)
        then error "Unmatched or duplicate department keys; correct the lookup, not the accepted records."
        else qSummaryDiagnostic
in
    Output
