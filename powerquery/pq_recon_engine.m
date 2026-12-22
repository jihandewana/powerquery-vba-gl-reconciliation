let
    Source = pq_gl_by_je,
    #"Merged Queries" = Table.NestedJoin(Source, {"journal_entry_id"}, pq_ap_base, {"journal_entry_id"}, "pq_ap_base", JoinKind.FullOuter),
    #"Expanded pq_ap_base" = Table.ExpandTableColumn(#"Merged Queries", "pq_ap_base", {"invoice_amount_gbp"}, {"invoice_amount_gbp"}),
    #"Added Custom" = Table.AddColumn(#"Expanded pq_ap_base", "recon_status", each if [gl_total_gbp] = null and [invoice_amount_gbp] = null then "Check Data (Both Null)"
else if [gl_total_gbp] = null then "AP Only (Unposted / Missing GL)"
else if [invoice_amount_gbp] = null then
  if Text.Contains(Text.Upper(Text.From([source_system] ?? "")), "PAYROLL")
     or Text.Contains(Text.Upper(Text.From([source_system] ?? "")), "AR_")
     or Text.Contains(Text.Upper(Text.From([source_system] ?? "")), "BILLING") then
    "Scope Exclusion (Non-AP GL)"
  else
    "GL Only (Missing AP)"
else if Number.Abs([gl_total_gbp] - [invoice_amount_gbp]) = 0 then "Matched"
else if Number.Abs([gl_total_gbp] - [invoice_amount_gbp]) <= 1 then "Tolerance Match"
else "Variance / Review"),
    #"Filtered Rows" = Table.SelectRows(#"Added Custom", each true),
    #"Changed Type" = Table.TransformColumnTypes(#"Filtered Rows",{{"recon_status", type text}, {"invoice_amount_gbp", type number}})
in
    #"Changed Type"
