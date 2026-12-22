let
    Source = pq_recon_engine,
    #"Grouped Rows" = Table.Group(Source, {"recon_status"}, {{"row_count", each Table.RowCount(_), Int64.Type}, {"gl_total_gbp", each List.Sum([gl_total_gbp]), type nullable number}, {"ap_total_gbp", each List.Sum([invoice_amount_gbp]), type nullable number}})
in
    #"Grouped Rows"
