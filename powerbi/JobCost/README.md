# Construction Job-Cost Dashboard (Power BI Project)

A two-page Power BI report for construction job-cost and WIP reporting, saved as a **Power BI Project (PBIP)**, so the model and report are plain text and diff cleanly in Git.

**All data is fictitious.** Jobs, vendors, people and amounts are generated, and shaped like a typical Sage 300 CRE job-cost export.

## Pages

| Page | Shows |
|---|---|
| **Job Overview** | KPI cards (Contract, Actual Cost, Cost to Complete, Over/Under Billing, Projected Margin %), budget vs. estimated cost at completion vs. actual by job, a WIP summary table, and a job status slicer |
| **Cost Detail** | Budget vs. actual by cost category, monthly cost vs. billings, and cost-code detail |

## Model

- **Fact tables:** Job Budget, Job Cost (transactions), Commitments, Billings
- **Dimensions:** Jobs, Cost Codes, Date (DAX calendar)
- **Key Measures:** Contract Amount, Total Budget, Actual Cost, Committed Cost, Open Commitments, Estimated Cost at Completion, Cost to Complete, Budget Variance, Percent Complete (cost-to-cost), Earned Revenue, Billed to Date, Over/Under Billing, Projected Margin %

Over/Under Billing = Billed to Date − (Contract × Percent Complete). Positive means overbilled (a liability); negative means underbilled (an asset).

## Open it

1. Install **Power BI Desktop** (current version).
2. Clone or download this repository.
3. Open `JobCost.pbip`.
4. Go to **Transform data → Edit parameters**, set **DataFolder** to the full path of this folder's `data` subfolder (for example `C:\Repos\m365-admin-toolkit\powerbi\JobCost\data`), then select **Refresh**.

## Use your own data

Replace the CSV files in `data/` with exports that have the same column names. For a live Sage 300 CRE source, point each table's query at your ODBC or SQL view instead of the CSV. The measures don't change.

## Files

```
JobCost.pbip                      open this in Power BI Desktop
JobCost.SemanticModel/model.bim   tables, relationships, DAX measures, Power Query
JobCost.Report/report.json        pages and visuals
data/*.csv                        fictitious sample data
```
