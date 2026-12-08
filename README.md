# Factory MIS Dashboard

A factory MIS built in Excel and Google Sheets with Apps Script automation. It tracks production, quality control, inventory, dispatch and factory setup in one linked system.

**All data is dummy data.** No employer or confidential information is used.

## Dashboard

![Dashboard](screenshots/dashboard.png)

## What it does

| Area | What it tracks |
|---|---|
| Production MIS | Planned vs actual output, downtime and reasons for 4 machines, OEE per entry |
| Quality control | Defects by type, marked as rework or scrap, feeding rejection into production |
| Inventory | Receipts, issues, closing stock, days of cover, stock value, reorder alerts |
| Dispatch | Orders vs promised date, on-time %, delay days, fill rate |
| Setup tracker | Factory setup milestones with planned vs actual dates and delay status |
| Dashboard | 12 KPIs and 4 charts on one page |

## How the data flows

Data is entered in four places only: `Production_Log`, `QC_Log`, `Stock_Movements` and `Dispatch`.

`QC_Log` feeds rework and rejected quantity into `Production_Log`, which feeds `Summary`, which feeds `Dashboard`. Nothing is entered twice.

## Workbook tabs

- **Dashboard:** KPI cards and charts (OEE by machine, daily plan vs actual, downtime Pareto, defect Pareto)
- **Summary:** machine performance, downtime by reason, defects by type, daily output
- **Production_Log:** daily entries with availability, performance, quality and OEE
- **QC_Log:** defect entries by type and disposition
- **Inventory:** closing stock, days of cover, reorder status
- **Stock_Movements:** receipts and issues
- **Dispatch:** order status, delay days, fill %
- **Setup_Tracker:** milestone status and delays
- **Products:** cycle times and material norms
- **Assumptions:** report date, working days, OEE, rejection and on-time targets

Blue cells are inputs, black cells are formulas, green cells link to another sheet.

## Key formulas

- **OEE** = Availability x Performance x Quality
- **Availability** = Run time / Planned run time
- **Performance** = Earned minutes / Run time (cycle time from the Products tab)
- **Quality** = Good qty / Actual qty
- **Days of cover** = Closing stock / Average daily issue
- Functions used: `SUMIFS`, `INDEX/MATCH`, `IF`, `COUNTIF`, `SUMPRODUCT`, conditional formatting

## Sample month results (Nov 2026)

- Plant OEE: 83.7%
- Rejection: 0.6%
- Materials below reorder level: 3
- Overdue orders: 5
- On-time dispatch: 55%

## Automation (Google Apps Script)

`Factory_MIS_Automation.gs` adds a **MIS Tools** menu with:

- Daily KPI summary email (can be scheduled for 8 AM)
- Low stock alert
- Overdue dispatch alert
- Dashboard PDF export to Drive
- Data checks that highlight wrong entries in Production_Log and QC_Log

### Setup

1. Upload `Factory_MIS_Sample_Nov2026.xlsx` to Google Drive and open it with Google Sheets.
2. Go to **Extensions > Apps Script** and paste in `Factory_MIS_Automation.gs`.
3. Set `recipients` at the top to your email.
4. Run `onOpen` once and approve the permissions.
5. Reload the sheet and use the **MIS Tools** menu.

## Possible next reports

- Downtime root-cause tracker with owner and closure date
- Material consumption variance report
- Preventive maintenance compliance report
- Order-wise production vs dispatch report
- Cost of poor quality report
- Supplier delivery and quality scorecard

## Files

```
factory-mis-dashboard/
  Factory_MIS_Sample_Nov2026.xlsx
  Factory_MIS_Automation.gs
  README.md
  screenshots/
```

## Author

Pavan Talada | pavantwork@gmail.com
