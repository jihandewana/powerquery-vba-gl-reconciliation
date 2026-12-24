# GL & AP Reconciliation Engine

Excel workbook using Power Query (M) and VBA to match General Ledger entries against Accounts Payable invoices, built on the Kaggle dataset [`tundesundayadebayo/corporate-finance-fp-and-a-and-general-ledger-dataset-`](https://www.kaggle.com/datasets/tundesundayadebayo/corporate-finance-fp-and-a-and-general-ledger-dataset). Data period covered: January 2025 – October 2026.

Month-end AP tie-outs usually fall apart in two places: duplicate rows when a journal entry spans multiple lines, and noisy exception lists full of non-AP postings. Here, GL lines roll up to `journal_entry_id` in `pq_gl_by_je` before a full outer join against `pq_ap_base` inside `pq_recon_engine`. Rows that don't belong in AP (payroll, for example) get bucketed as scope exclusions instead of looking like broken invoices.

Two reference tables drive the workbook: `Summary` (`pq_recon_summary`) for the tie-out and `Exceptions_Aging` (`pq_exception_aging`) for open `GL Only (Missing AP)` items.

| recon_status | row_count | gl_total_gbp | ap_total_gbp |
| :--- | ---: | ---: | ---: |
| Matched | 4,924 | 258,481,051.4* | 258,481,051.4* |
| Scope Exclusion (Non-AP GL) | 1,742 | 414,375,179.7* | null |
| GL Only (Missing AP) | 701 | 202,218,812.7* | null |
| **Total** | **7,367** | — | — |

*\*Swap in the exact numbers from `Summary` after refresh.*

`vba/Module1.bas` wires up the **Run Recon & Export** button. It turns off background refresh on `Query -` connections, waits for `RefreshAll` to finish, looks up columns by header name (so adding `pct_of_rows` or extra KPIs on the right won't shift indices), checks total rows against `Config!B2` (falling back to `7,367` if that sheet isn't there), verifies `Matched` GL vs. AP within `0.01`, and writes `Exports/Exception_Log_YYYYMMDD_HHMM.xlsx`.

To run it locally, grab the CSVs from Kaggle, repoint the connection-only queries, open the `.xlsm` with macros enabled, and click the button. Raw CSVs, the `.xlsm`, and `Exports/` stay out of git via `.gitignore`.
