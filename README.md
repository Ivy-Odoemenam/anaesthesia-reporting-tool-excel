An Excel data-entry and dashboard tool for a hospital anaesthesia department, rebuilt from scratch using entirely fictional data. Staff choose every entry from a drop-down list, and the dashboard updates itself as cases are added.
Author: Ivy Odoemenam | ['LinkedIn'](https://www.linkedin.com/in/ivy-o-97107b181/) 

Background
While working as Administrative Manager at Cedarcrest Hospitals in Abuja, I built an Excel system for the anaesthesia department. Staff chose options from drop-down lists in every column instead of typing, and dashboards updated automatically as data was entered. It reduced monthly report preparation from almost a month to near real time.
That original contained real hospital records, so I cannot share it. This repo is a new build from my experience, created over five years later, to show the same approach using fictional data. 
The categories (specialties, anaesthesia types, complications and so on) are illustrative, not a clinical standard.

What it does

Controlled data entry: Every categorical field is a drop-down, so "Orthopaedics" can never be typed three different ways. Numbers and dates are restricted to sensible ranges, and duplicate case IDs are rejected.

A self-updating dashboard: Summary tables use `COUNTIFS` and `AVERAGEIFS` on a structured Excel table, so adding a row changes every number and chart immediately. There is nothing to refresh.

Four charts and four headline figures: cases per month, cases by specialty, complication rate by anaesthesia type, and average duration by specialty.

How it is built

| Sheet	    | Purpose |
|-----------|--------------------------------------------------------------------------------
|`Lists`    | The items behind each drop-down, each range named (for example `List_Specialty`) |
|`Data`     | The entry table (`tblCases`), with validation rules and two calculated columns (`Month`, `HadComplication`) |
|`Calc`	    | Summary tables built with `COUNTIFS` and `AVERAGEIFS`, plus the headline figures |
|`Dashboard`|	Headline figures and four charts |
|`ReadMe`   | Notes on use inside the workbook |


Validation rules on the data table:
Drop-down lists for Specialty, Urgency, ASA grade, Anaesthesia type, Anaesthetist ID, Complication, Outcome and Age group
Date: must fall within 2026
Duration: whole number between 5 and 600 minutes
Case ID: must be unique


Using it
Open `Anaesthesia_Tool.xlsx` and go to the `Data` sheet.
Add a case in the first empty row of the table, choosing every category from its drop-down.
Open `Dashboard`. The figures and charts have already updated.
To load a batch of cases, paste with Paste Special, Values. An ordinary paste overwrites the drop-downs.


How I tested it

Loaded 420 fictional cases (`data/Anaesthesia_FakeData.csv`, randomly generated for this project) and checked the summary tables against totals worked out independently: 420 cases, 10.0% complication rate, 17.9% emergency share, average duration 88.5 minutes.
Reconciled the tables: Cases per month add up to 420, and so do cases by specialty.
Ran Excel's Circle Invalid Data check: It flagged 54 rows because two specialties were missing from my list. I fixed the list, not the data, and the check came back clean.
Tested live updating. Adding one case changed the total from 420 to 421 and the matching month and specialty counts by one. I then removed it.
Tried to break the drop-downs with misspellings, an out-of-range duration and a duplicate case ID. Excel refused each one.


What the dashboard shows

These results are from fictional data and say nothing about real hospitals. With the generated cases, General Surgery has the most cases (93), Plastic Surgery has the longest average duration (128.1 minutes), and Epidural has the highest complication rate (15.4%) but from only 13 cases, so that rate swings widely.


Limitations

The data is fictional, and the categories are illustrative.
The monthly table covers April to September 2026. A case dated outside that range will not appear in the monthly chart until the table is extended.
Complication rates for small groups (Epidural, Local) are unstable and should not be over-read.
When adding an item to a drop-down list, the named range must be extended to include it, and any summary table that depends on the list must be extended too.


What I learned

Pasting over validated cells removes the drop-downs, so use Paste Special, Values.
A named range does not always grow when you add an item to the list.
Excel stores dates as numbers, and a chart can mistake a date column for data unless the axis labels are set explicitly.
Percentages from small groups need a warning beside them.


Possible next steps

Rebuild the dashboard in Power BI
Make the month table extend automatically
Protect the calculation sheets so only the entry table can be edited


Tools
Excel (tables, data validation, named ranges, structured references, `COUNTIFS`, `AVERAGEIFS`, charts)

Files
|File	| What it is |
|-----|------------|
|`Anaesthesia_Tool.xlsx` |	The workbook |
|`data/Anaesthesia_FakeData.csv`|	420 fictional cases for testing |
|`images/dashboard.png` |	Screenshot of the dashboard |
|`summary/Anaesthesia_Dashboard.pdf` |	One-page PDF of the dashboard. |
