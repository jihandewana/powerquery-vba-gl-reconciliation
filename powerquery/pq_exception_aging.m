let
    Source = pq_recon_engine,
    #"Filtered Rows" = Table.SelectRows(Source, each ([recon_status] = "GL Only (Missing AP)")),
    #"Added Custom" = Table.AddColumn(#"Filtered Rows", "age_days", each Duration.TotalDays(#date(2026, 12, 31) - Date.From([posting_date]))),
    #"Added Custom1" = Table.AddColumn(#"Added Custom", "aging_bucket", each if [age_days] <= 30 then "0-30 Days"
else if [age_days] <= 60 then "31-60 Days"
else if [age_days] <= 90 then "61-90 Days"
else "90+ Days"),
    #"Added Custom2" = Table.AddColumn(#"Added Custom1", "days_since_refresh", each Duration.TotalDays(Date.From(DateTime.LocalNow()) - Date.From([posting_date])))
in
    #"Added Custom2"
