# P11 — HR Attendance & Payroll Dashboard: Full Documentation

I am Muhammad Hashir. I built this project as a sample delivery for a service I offer small companies: one Excel workbook that runs the month's attendance and payroll together, so a late day or an absence shows up in the pay slip automatically, and every deduction is explained by a formula instead of typed in by hand.

This document explains the whole project in order. It covers the problem, the data, the workbook design, the payroll rules, the checks, and the limits. Every number in this document comes from the code or the sample data in this repo. I checked each number before writing it.

One warning first. The company in this sample, "CityWorks Pvt Ltd", is fictional. All 24 employees are SAMPLE data. I generated them with a script in this repo. No real employee, salary, or attendance record is involved. The workbook, the formulas, and the payroll rules are the real product here. The numbers only prove that the method works.

## 1. Overview

This project is one Excel workbook with four sheets.

The **Dashboard** sheet shows 18 headline KPIs, a by-department table, and a native Excel chart of attendance rate by department. Every number on it is a live formula over the other sheets.

The **Attendance** sheet summarises each of the 24 employees: Present, Late, Half-day, Leave, and Absent counts, total days, and attendance percentage. Every count is a `COUNTIFS` formula over the Data sheet.

The **Payroll** sheet has 22 columns. It pulls each employee's salary inputs from the Data sheet and their attendance counts from the Attendance sheet, then computes overtime pay, gross pay, each deduction, and net pay. Every pay component is a formula.

The **Data** sheet holds the source: a 528-row attendance log and a 24-row salary table, both as proper Excel Tables.

The sample covers one month, October 2026, with 22 working days, Monday to Friday, 1 to 30 October. There are 24 employees in 4 departments: Operations 8, Sales 6, Accounts 4, and HR & Admin 6. That gives 528 employee-days.

The key design choice is that attendance drives payroll. There is no manual link between the register and the pay slip. Change a status on the Data sheet and the employee's counts, deductions, net pay, and every dashboard KPI update together. Change a salary and the whole month's pay for that employee re-runs. Nothing is re-typed.

The tools are plain on purpose:

- Excel, or Google Sheets, as the client's tool. The workbook uses live formulas and one native chart, nothing exotic.
- Python with openpyxl 3.1.2, pinned in `requirements.txt`, to build the workbook. The builder writes formulas, not values, so the file calculates when opened.

There is no database, no server, and no paid service in this project.

## 2. Business problem

A small company owner usually has attendance in one register and pay in another. The link between them is manual arithmetic at month end.

That arithmetic is where the money leaks. A late day is forgotten. An absence is deducted at the wrong rate. Overtime is paid from memory. The owner cannot say who actually showed up, which department carries the attendance problem, or why a pay slip is what it is. The employee asks, and nobody can show the working.

The business question behind this project is:

> "Who actually showed up this month, who didn't, and what does everyone get paid — with every deduction explained, not just typed in?"

That gave me four requirements for the build:

1. **Attendance drives payroll.** One status change must flow into counts, deductions, and net pay with no re-typing. If the link is manual, the workbook is just a prettier register.
2. **Every deduction explained.** Late, half-day, absence, EOBI, and tax each get their own column and their own formula, so any pay slip can be defended line by line.
3. **The problem named by formula.** The dashboard names the top absentee, the most-late employee, and the weakest department by formula, so the names update themselves next month instead of being typed into a report.
4. **Rules written on the sheet.** The payroll rules sit on the Payroll sheet itself, in plain words, so the owner and the employee read the same rules the formulas apply.

## 3. What it delivers

The deliverable is `outputs/hr_attendance_payroll_dashboard_SAMPLE.xlsx`. It is in this repo, it is 32,688 bytes, and it carries SAMPLE labelling on every sheet so it can never be passed off as a real company's payroll.

Sheet by sheet, in the order the file opens:

- **Dashboard.** Title, month line, and 18 KPIs: total employees 24, working days 22, employee-days 528, attendance rate 92.71%, present 450 days, late 34, half-days 11, leave 19, absent 14, total gross pay PKR 1,726,205, total deductions PKR 96,248, total net pay PKR 1,629,957, top absentee Shahid Iqbal with 6 absent days, most late Tariq Aziz with 5 late days, and lowest attendance Shahid Iqbal at 68.2%. Below the KPIs sits the by-department table — employees, the five status counts, and attendance percentage per department — and a column chart of attendance rate by department.
- **Data.** The 528-row attendance log as the Excel Table `AttendanceLog`, and the 24-row salary table as the Excel Table `SalaryTable`, side by side with a SAMPLE note under the log.
- **Attendance.** One row per employee with the five status counts, total days, and attendance percentage, plus a TOTAL row and the attendance-percentage definition written under the table.
- **Payroll.** One row per employee across 22 columns: identity, salary inputs, overtime, gross pay, attendance counts, daily wage, the five deductions, total deductions, and net pay, plus a TOTAL row and the payroll rules written under the table.

**Checks.** `src/checks.py` runs 69 checks. It recomputes every headline number from the CSVs independently of the workbook, and it asserts the live formulas on all four sheets. All 69 pass on the sample. Section 9 lists what they cover.

**Package note.** `PACKAGE-NOTE.md` describes how I sell this as a service, with three tiers. That file is about the offer, not the build, so I only mention it here and in the file list.

What this project does not deliver is just as clear. It does not file anything with FBR or EOBI. It does not track leave balances. It does not merge multiple months. Section 12 covers these limits in full.

## 4. Data

Two CSV files hold the sample data. Both are in this repo.

`data/raw/attendance_SAMPLE.csv` holds 528 SAMPLE attendance rows. The grain is one row per employee per working day: 24 employees × 22 days. Columns are `date`, `employee_id`, `employee_name`, `department`, and `status`. Status is one of Present, Late, Half-day, Leave, or Absent. Dates run 2026-10-01 to 2026-10-30, weekdays only. There are no duplicate employee-date pairs, and every employee has exactly 22 rows.

`data/raw/employees_SAMPLE.csv` holds 24 SAMPLE employees. The grain is one row per employee. Columns are `employee_id`, `employee_name`, `department`, `designation`, `basic_salary_pkr`, `transport_allowance_pkr`, `medical_allowance_pkr`, and `overtime_hours`. Basic salaries run from PKR 32,000 to PKR 120,000. Overtime hours run from 0 to 16, and the four managers work 0 overtime hours by design. Total overtime is 143 hours.

I generated both files with `src/generate_data.py`. The script uses random seed 11. Re-running it reproduces the identical CSVs. Anyone can regenerate the data and get the same numbers I report here.

The generator is built to behave the way a real month behaves, so the dashboard has a realistic story to find. The 24 employees, their departments, designations, salaries, and overtime hours are a fixed list in the script. Attendance is drawn per employee from behaviour weights. Most staff are regular, about 88% present. Three named patterns give the data a story a manager can act on: Tariq Aziz is chronically late, Shahid Iqbal is chronically absent, and Imran Shah takes a longer leave spell. The weights are in the script, in the open.

I state the generator's shape openly for a reason. The sample is designed so one department carries the attendance problem and one employee drives the absence story. The dashboard then finds that pattern. On a real client's register, the pattern will be whatever their data says, and the same formulas will report it. The method is the product. The pattern in the sample is illustrative, not evidence about any real company.

Status totals across the 528 employee-days: Present 450, Late 34, Half-day 11, Leave 19, Absent 14. The attendance rate is 92.71%, by the definition in section 7. Leave is paid leave: it never deducts pay.

The data dictionary lives in `data/README.md`, and this section repeats it so the document stands alone.

For a real client, their attendance register and salary list replace these two CSVs in the same columns, and the workbook rebuilds from them. Section 10 and section 12 explain honestly what has to change for that reuse, because the builder currently expects this sample's exact shape: 24 employees, 528 attendance rows, 22 working days, and the same four department names.

## 5. Architecture / pipeline

The pipeline has three small scripts. Each one does one job.

```text
src/generate_data.py ──▶ data/raw/attendance_SAMPLE.csv   (seed 11)
                         data/raw/employees_SAMPLE.csv
                                  │
                                  ▼
src/build_workbook.py ──▶ outputs/hr_attendance_payroll_
        (openpyxl)          dashboard_SAMPLE.xlsx
                            Dashboard / Data /
                            Attendance / Payroll
                                  │
                                  ▼
src/checks.py ──▶ 69 pass/fail checks: numbers recomputed
                  from the CSVs + live-formula assertions
```

**Step 1: generate.** `src/generate_data.py` writes the two SAMPLE CSVs and prints the employee count, attendance row count, and working days. It is only needed to reproduce the sample. A real client's register and salary list take its place — and the generator must not be run over a client's files, because it overwrites them with the sample.

**Step 2: build.** `src/build_workbook.py` reads the two CSVs and builds the four sheets with openpyxl: the Data tables first, then Attendance with its `COUNTIFS` counts, then Payroll with its `INDEX`/`MATCH` pulls and pay formulas, then the Dashboard with its KPI formulas, department table, and native chart. It prints the output path and the sheet names.

**Step 3: check.** `src/checks.py` recomputes the attendance and payroll numbers from the CSVs in plain Python, then opens the workbook and asserts its structure and formula strings. It exits with a failure code if any check fails. Section 9 gives the details.

Inside the workbook, the flow is a chain, and each link is a formula:

```text
Data (status log + salary table)
  ──COUNTIFS──▶ Attendance (counts + attendance % per employee)
  ──INDEX/MATCH──▶ Payroll (salary inputs + counts → net pay)
Attendance + Payroll + Data ──SUM / COUNTIFS / INDEX-MATCH──▶ Dashboard
```

The builder also styles the workbook for reading and printing. Titles sit in row 1 of the Attendance and Payroll sheets, headers in row 2, employee rows below, and the TOTAL row is shaded. Money columns use a thousands format, percentages show one decimal, and the hourly rate shows two decimals. Panes are frozen below the headers on the Data, Attendance, and Payroll sheets, so names stay visible while scrolling the month. Each sheet is set to fit to page for printing. None of the styling carries numbers; it only makes the formula results readable for the owner and for an employee checking a pay slip.

One design point runs through the build. The builder writes formulas, not cached values. openpyxl cannot calculate formulas, so the workbook carries the formulas themselves and Excel or Google Sheets calculates them on open. That is the honest way to ship a live workbook: the client sees the working, not a frozen copy of my numbers. The trade-off is stated in section 12: a raw file reader that does not calculate formulas shows blanks instead of KPI values.

## 6. Database design

This project has no database. I want to say that plainly instead of dressing up a spreadsheet as one.

A one-month attendance and payroll run for 24 employees does not need a database. The workbook is the system: the Data sheet is the store, and the other three sheets are views over it, held together by formulas. Adding a database would add setup cost and buy nothing at this size, and it would take the tool away from the owner, who already knows Excel.

What stands in place of a database design is the structure of the workbook:

- **Two source tables on the Data sheet.** `AttendanceLog` at A1:E529 holds the 528 attendance rows. `SalaryTable` at G1:N25 holds the 24 salary rows. Both are proper Excel Tables with banded rows, so the source is readable and filterable.
- **The key is `employee_id`.** It is `CW-001` to `CW-024`, unique in the salary table, and it repeats across each employee's 22 attendance rows. Every lookup in the workbook joins on this key: `COUNTIFS` counts attendance by employee id, and `INDEX`/`MATCH` pulls salary inputs and attendance counts by employee id. Names are display text, never keys, so two employees sharing a name would not break the workbook.
- **Name and department are repeated on each attendance row.** That mirrors a real register export and lets the department table count straight from the log with `COUNTIFS` on department and status. The cost is duplication: if a department name were typed two ways, the counts would split. The checks guard the sample against that; a real register needs the same care.
- **Dates are text in `YYYY-MM-DD` form** on the Data sheet, matching the CSV. Nothing in the workbook does date arithmetic — the month is fixed — so text dates are enough here. A multi-month version would need real date values.
- **Derived values are never stored.** Counts, percentages, and every pay component are formulas. There is no stored total anywhere that could silently disagree with its parts. The TOTAL rows are `SUM` formulas over the employee rows.
- **Row positions are fixed by the builder.** Attendance and Payroll data sit in rows 3 to 26, totals in row 27, and the dashboard formulas point at those exact ranges. That is simple and checkable, and it is also the main reuse limit: a different headcount means rebuilding with adjusted ranges, as section 12 states.

If a client wanted this across many months and branches, with history and approvals, the honest next step would be a small database with the workbook as a monthly view. That is a different project. For one month and one company, the workbook is the right size.

## 7. Transformation & analysis logic

This section lists every calculation, so the logic can be checked against the CSVs.

### Attendance counting

Each employee's five status counts are `COUNTIFS` formulas over the Data log: count rows where the employee id matches and the status matches. Total Days is the sum of the five counts, 22 for every employee in the sample. Attendance percentage is:

```text
Attendance % = (Present + Late + 0.5 × Half-day) / Total Days
```

A late day counts as attended. A half-day counts as half. Leave and Absent count as not attended in this percentage, even though leave is paid and never deducts pay. That is a deliberate reading: the percentage measures presence, the payroll rules measure pay. The overall attendance rate uses the same formula over the totals: (450 + 34 + 0.5 × 11) / 528 = 92.71%.

Department attendance uses the same definition over department counts. The department table counts statuses straight from the Data log with `COUNTIFS` on department and status, and divides by employees × 22 working days.

| Department | Employees | Present | Late | Half-day | Leave | Absent | Attendance % |
|---|---|---|---|---|---|---|---|
| Operations | 8 | 142 | 11 | 3 | 10 | 10 | 87.8% |
| Sales | 6 | 115 | 10 | 3 | 3 | 1 | 95.8% |
| Accounts | 4 | 79 | 4 | 3 | 2 | 0 | 96.0% |
| HR & Admin | 6 | 114 | 9 | 2 | 4 | 3 | 93.9% |

### Payroll rules

The rules are written on the Payroll sheet itself. Each one is a formula column:

- **Daily wage** = basic salary / 26, rounded to whole rupees.
- **Hourly rate** = basic salary / 208, which is 26 days × 8 hours, rounded to 2 decimals.
- **Overtime pay** = overtime hours × hourly rate × 1.5, rounded to whole rupees. Total overtime pay is PKR 52,205 on 143 hours.
- **Gross pay** = basic + transport allowance + medical allowance + overtime pay. Total basic is PKR 1,433,000, total allowances PKR 241,000, total gross PKR 1,726,205.
- **Late deduction** = whole groups of 3 lates × daily wage. Every 3 lates cost 1 day. One or two lates cost nothing. The formula is `FLOOR(late / 3, 1) × daily wage`. Total late deductions are PKR 8,961 from 34 late days, because the first 2 lates per employee are free.
- **Half-day deduction** = half-days × 0.5 × daily wage, rounded. Total PKR 12,136 from 11 half-days.
- **Absence deduction** = absences × daily wage. Total PKR 28,810 from 14 absences.
- **Leave** is paid. No deduction, and no leave balance is tracked.
- **EOBI** = 1% of basic salary, rounded. Total PKR 14,330.
- **Income tax** is charged on gross pay: 0% up to PKR 50,000; 5% on the part from PKR 50,001 to PKR 100,000; above PKR 100,000, PKR 2,500 plus 10% of the part above PKR 100,000. Total tax is PKR 32,011. Note the order of operations: tax is computed on gross before attendance deductions, so an absence does not reduce the tax in this sample's rules.
- **Total deductions** = late + half-day + absence + EOBI + tax. Total PKR 96,248.
- **Net pay** = gross pay − total deductions. Total PKR 1,629,957. Average net pay is PKR 67,915.

All money is rounded to whole rupees. The checks script re-derives the same rules in Python with Excel's round-half-away-from-zero, so the workbook formulas and the independent recompute agree to the rupee.

### Dashboard logic

The 18 KPIs are formulas over the other sheets. Employee count is a `COUNTA` over the Attendance sheet. Employee-days is a `COUNTA` over the Data log. Status totals and pay totals are `SUM` formulas. The attendance rate divides the attended total by employee-days. The named KPIs — top absentee, most late, lowest attendance — use `INDEX`/`MATCH` on `MAX` or `MIN` over the Attendance columns, so the name follows the data. If two employees tie, `MATCH` returns the first of them; the sample has no tie at the top. One KPI is not a formula: working days, 22, is a typed value, because it is a calendar fact about the sample month. The department attendance formulas also use 22 as the working-days divisor.

The chart is a native Excel column chart over the department table's attendance percentages. Its value axis starts at 80%, which makes the department gap easy to see. That choice also exaggerates the visual gap, and section 12 says so plainly.

### What I deliberately did not do

I did not add leave balances, loan or advance deductions, night-shift or weekend premiums, or statutory filing. The sample data does not carry those inputs, so those columns would be invented. They belong to a real order fitted to the client's policy, as `PACKAGE-NOTE.md` describes, and the sample does not claim them.

## 8. Outputs

The project produces one output file. It is in this repo.

**`outputs/hr_attendance_payroll_dashboard_SAMPLE.xlsx`** — the deliverable. Four sheets: Dashboard, Data, Attendance, Payroll, in that order. It carries SAMPLE labelling on every sheet, 18 KPI formulas, the by-department table, one native chart, 120 `COUNTIFS` count formulas on the Attendance sheet (24 employees × 5 statuses), and a full formula chain on the Payroll sheet. In the repo copy it is 32,688 bytes. I rebuilt it from a clean copy and confirmed the same structure, and I recalculated it in LibreOffice to confirm the values: 92.71% attendance, PKR 1,726,205 gross, PKR 1,629,957 net, top absentee Shahid Iqbal.

**`data/raw/attendance_SAMPLE.csv`** and **`data/raw/employees_SAMPLE.csv`** — the SAMPLE inputs. They are inputs, but I list them here because they are also the proof trail: every number in the workbook traces back to these two files through formulas.

There is no PDF and no separate dashboard file in this project. The workbook is the deliverable, and the Dashboard sheet is its front page.

One output fact needs stating plainly. The workbook carries formulas without cached values, because openpyxl writes formulas and does not calculate them. Opened in Excel or Google Sheets, every KPI calculates and shows. Read by a tool that does not calculate formulas, the KPI cells show as blanks. The checks script works around this honestly: it recomputes the numbers from the CSVs and asserts the formula strings, instead of pretending to read calculated values.

## 9. Data-quality checks

`src/checks.py` holds 69 checks. I ran it on the sample and all 69 pass. The expected values were computed from the CSVs, not typed from the workbook. If the data changes, the checks fail loudly instead of silently disagreeing with the dashboard.

The checks fall into four groups.

**Data quality on the CSVs (12 checks):** 24 employees; 4 departments; department sizes 8/6/4/6; 528 attendance rows; 22 working days from 2026-10-01 to 2026-10-30; no weekend dates; only the five valid statuses; no duplicate employee-date rows; every employee has exactly 22 days; no nulls in key columns; basic salaries positive and within PKR 32,000–120,000; overtime hours 0–16 with managers at 0.

**Attendance findings recomputed from the CSVs (5 checks):** status totals Present 450 / Late 34 / Half-day 11 / Leave 19 / Absent 14; attendance rate 92.71%; top absentee Shahid Iqbal with 6 absences; most late Tariq Aziz with 5 lates; lowest attendance Shahid Iqbal at 68.2%.

**Payroll recomputed independently in Python (20 checks):** total basic PKR 1,433,000; total allowances PKR 241,000; overtime pay PKR 52,205; gross PKR 1,726,205; late deductions PKR 8,961; half-day deductions PKR 12,136; absence deductions PKR 28,810; EOBI PKR 14,330; income tax PKR 32,011; total deductions PKR 96,248; net pay PKR 1,629,957; deduction components sum to the total; gross minus deductions equals net; every net pay is a whole rupee; Ahmed Raza net PKR 127,800, the highest; Shahid Iqbal net PKR 38,040, the lowest; Sana Malik net PKR 114,669; Fatima Zahra net PKR 98,242; no net pay exceeds gross; net pay by department — Operations PKR 552,621, Sales PKR 411,541, Accounts PKR 322,428, HR & Admin PKR 343,367.

**Workbook structure and live formulas (32 checks):** sheet names and order; Data log and salary table extents; both Excel Tables present; Attendance and Payroll row counts; `COUNTIFS` counts in all 24 rows × 5 statuses; attendance percentage formulas in all 24 rows; TOTAL rows are `SUM` formulas; Payroll salary pulls are `INDEX`/`MATCH` into Data; attendance pulls are `INDEX`/`MATCH` into Attendance; overtime, late-deduction, and tax formula shapes; net pay is gross minus deductions in all 24 rows; every Payroll formula column matches its row pattern in all 24 rows; the Data sheet matches both CSVs cell for cell on all 528 attendance rows and all 24 salary rows; Dashboard employee count, employee-days, attendance rate, and gross/net totals are live formulas; top absentee, most late, and lowest attendance are `INDEX`/`MATCH` on `MAX`/`MIN`; every department-table formula matches in all 4 department rows; the Dashboard carries exactly one bar chart.

Beyond the script, I verified a few things by hand for this document. The department status counts sum back to the company totals. The department attendance percentages match a fresh grouping of the CSV. I rebuilt the whole project from a clean copy — generate, build, check — and all 69 checks passed there too, with the attendance CSV reproduced identically. I also recalculated the rebuilt workbook in LibreOffice and read the Dashboard values back: 24 employees, 528 employee-days, 92.7% attendance, PKR 1,726,205 gross, PKR 96,248 deductions, PKR 1,629,957 net, Shahid Iqbal top absentee and lowest attendance, Tariq Aziz most late. The formulas calculate to the same numbers the Python recompute produces.

What the checks do not cover, I should state. They pin the SAMPLE's expected values and this sample's exact shape — 24 employees, 528 rows, fixed row ranges. On a real client's data they will fail by design until the expected values and ranges are updated. They assert formula strings, not calculated values, because openpyxl does not calculate; the LibreOffice recalculation above is the value proof, done by hand for this document. And they cannot check the tax slabs or EOBI rate against current law, because those are the sample's simplified rules, stated as such.

## 10. How to run / reproduce

From a fresh clone of this repo, five steps reproduce the sample:

1. Clone the repo and move into its folder: `git clone https://github.com/mhkh-stock/p11-hr-attendance-payroll-dashboard` then `cd p11-hr-attendance-payroll-dashboard`.
2. Install the pinned dependency: `pip install -r requirements.txt` (openpyxl 3.1.2, verified with Python 3.12).
3. Open `outputs/hr_attendance_payroll_dashboard_SAMPLE.xlsx` in Excel or Google Sheets. That is the deliverable, and the formulas calculate on open: 92.71% attendance, PKR 1,629,957 total net pay, Shahid Iqbal named top absentee.
4. To rebuild from scratch: `python3 src/generate_data.py`, then `python3 src/build_workbook.py`, then `python3 src/checks.py`. Expect "ALL CHECKS PASS" with 69 passing checks. Seed 11 makes the CSVs identical to the ones in the repo.
5. To test the live link: change one status on the Data sheet, for example one of Shahid Iqbal's Absent days to Present, and watch his Attendance counts, his absence deduction, his net pay, and the Dashboard KPIs update together. Undo the change afterwards; do not save over the sample.

For a real client, the honest reuse path is this. Their register and salary list replace the two CSVs in the same columns. But the builder currently asserts this sample's shape — exactly 528 attendance rows and 24 employees — and its formulas point at fixed row ranges, fixed department names, a typed 22 working days, and October 2026 titles. So reuse means adjusting those constants in `src/build_workbook.py` to the client's headcount, month, and departments, updating the expected values in `src/checks.py`, and then running the builder and the checks. The generator must not be run on client files, because it overwrites the CSVs with the sample. Until the checks are updated, they will fail on client data by design; that failure is the reminder to update them, not a sign the workbook is wrong.

## 11. Results

These results describe the SAMPLE data. They show what the workbook surfaces. They are not claims about any real company, and the generator was shaped so these patterns could appear, as section 4 states openly.

**Operations carries the attendance problem.** Operations runs at 87.8% attendance against Accounts' 96.0%, Sales' 95.8%, and HR & Admin's 93.9%. Ten of the month's 14 absences sit in Operations, with 8 people, while Accounts, with 4 people, had zero absences. The attendance conversation is a one-department conversation, not a company-wide one. The by-department table and chart exist so the owner sees that in one glance.

**One employee drives the absence story.** Shahid Iqbal, a Driver in Operations, was absent 6 of 22 days. His attendance is 68.2%, the lowest in the company. His daily wage is PKR 1,462, so absences alone cost him PKR 8,772 of pay. His net pay is PKR 38,040, the lowest of the month, against an average of PKR 67,915 and a highest of PKR 127,800 for Ahmed Raza, the Operations Manager. The Dashboard names him by formula, so next month the name updates itself.

**Attendance, not tax, is the biggest deduction.** Attendance-related deductions total PKR 49,907: absence PKR 28,810, half-day PKR 12,136, and late PKR 8,961. That is 51.9% of all PKR 96,248 deducted, ahead of income tax at PKR 32,011 and EOBI at PKR 14,330. Fixing attendance pays more than renegotiating any allowance. The late rule is lenient by design: 34 late days produced only PKR 8,961 of deductions, because the first 2 lates per employee are free and only whole groups of 3 are charged. Tariq Aziz, the most-late employee at 5 lates, is charged for 1 day.

**Payroll totals.** Gross pay is PKR 1,726,205: basic PKR 1,433,000, allowances PKR 241,000, overtime PKR 52,205 on 143 hours. Deductions are PKR 96,248. Net pay is PKR 1,629,957. By department, net pay is Operations PKR 552,621, Sales PKR 411,541, HR & Admin PKR 343,367, and Accounts PKR 322,428. Operations is both the largest payroll and the weakest attendance, which is exactly the combination an owner needs to see together.

**The workbook held up.** All 69 checks pass. A clean rebuild reproduces the CSVs and the workbook. A LibreOffice recalculation of the formulas matches the independent Python recompute to the rupee. Every figure traces to the two CSVs through formulas the client can inspect.

If this were a real client's month, my reading would be: deal with Operations attendance first, speak to the top absentee directly, and keep the late rule as it is, because it already balances fairness and cost. The next question would be whether absence is a transport, shift, or supervision problem, which attendance data alone cannot answer. I would not pretend it can.

## 12. Limitations & honest notes

I keep this section blunt. A client should know the edges before paying, not after.

- **SAMPLE data only.** CityWorks Pvt Ltd is fictional. The 24 employees are a fixed list and their attendance is generated, seed 11, with named behaviour patterns built in. The findings show the method working. They are not evidence about any real company.
- **One month, fixed shape.** The builder asserts exactly 528 attendance rows and 24 employees, points formulas at fixed row ranges, hardcodes the four department names, types working days as 22, and titles the sheets October 2026. A different headcount, month, or department list means adjusting those constants in `src/build_workbook.py` before rebuilding. It is a fitted template, not yet a paste-any-register tool.
- **The generator overwrites the CSVs.** `src/generate_data.py` writes the sample. Running it over a client's register and salary list would replace their data with the sample. On a real order it is not run at all; the client's files go straight to the builder.
- **Tax and EOBI are simplified sample rules.** Tax is 0% / 5% / 10% on monthly gross, computed before attendance deductions. EOBI is a flat 1% of basic. Real payroll must use the current FBR slabs and the company's actual EOBI registration. The workbook computes amounts; statutory filing stays with the client's accountant.
- **Leave is paid and uncapped.** No leave balance is tracked. An employee on 22 days of leave would still be paid in full, while their attendance percentage would read 0%, because leave counts as not attended in the percentage but never deducts pay. Both halves of that rule are deliberate, and both are stated on the sheets.
- **Overtime is hours × rate only.** No night-shift or weekend premium and no approval workflow. The OT Hours column is the input, taken as given.
- **Formulas need a calculating app.** The workbook carries live formulas without cached values. Excel and Google Sheets calculate them on open. A raw file reader that does not calculate formulas shows blanks instead of KPI values.
- **Ties go to the first employee.** The top absentee, most late, and lowest attendance KPIs use `MATCH` on `MAX` or `MIN`, which returns the first employee in a tie. The sample has no tie at the top, but a real month might, and the dashboard would name only one of them.
- **The chart axis starts at 80%.** The department chart's value axis is floored at 80% so the gap is visible. That exaggerates the visual difference between 87.8% and 96.0%. The table beside it carries the exact figures.
- **Checks pin the sample.** The expected values and row ranges in `src/checks.py` are the sample's. They must be updated before the checks mean anything on client data. They assert formula strings, not calculated values; value proof comes from recalculating in Excel, Sheets, or LibreOffice.

None of these limits break the core promise. The owner gets one workbook where attendance drives payroll, every deduction is explained by a formula, and the dashboard names the problem. The limits mark where this project ends and a bigger engagement would begin.

## 13. File structure

Every file below is in this repo on GitHub. I checked the repo contents directly before writing this list. There are no local-only files in this project: both CSVs and the workbook are committed. This project has no `sql/` folder and no database; the workbook structure in section 6 stands in their place.

```text
p11-hr-attendance-payroll-dashboard/
├── README.md                    Project summary, payroll rules,
│                                and verified numbers
├── DOCUMENTATION.md             This document
├── PACKAGE-NOTE.md              Service tiers and what is not included
├── LICENSE                      Licence file
├── requirements.txt             openpyxl 3.1.2, pinned
├── .gitignore                   Python, OS, and local-database rules
├── data/
│   ├── README.md                Data dictionary and rules
│   └── raw/
│       ├── attendance_SAMPLE.csv  528 SAMPLE attendance rows,
│       │                          Oct 2026, 22 working days
│       └── employees_SAMPLE.csv   24 SAMPLE employees, salaries,
│                                  allowances, overtime hours
├── outputs/
│   └── hr_attendance_payroll_dashboard_SAMPLE.xlsx
│                                The deliverable: Dashboard, Data,
│                                Attendance, Payroll — all formulas
└── src/
    ├── generate_data.py         Writes the SAMPLE CSVs, seed 11
    ├── build_workbook.py        Builds the 4-sheet workbook with
    │                            live formulas and native chart
    └── checks.py                69 checks: recomputed numbers
                                 and live-formula assertions
```

How the files connect, in one line each:

- `generate_data.py` writes the two CSVs. Nothing else writes data.
- `build_workbook.py` reads the CSVs and writes the workbook. It is the only file that creates the deliverable.
- `checks.py` reads the CSVs and the workbook. It writes nothing.
- Inside the workbook, Data feeds Attendance by `COUNTIFS`, Attendance and Data feed Payroll by `INDEX`/`MATCH`, and all three feed the Dashboard.
- `README.md` is the short version of this document. I left it untouched when adding this file.

That is the whole project. One register and one salary list in, one workbook out, attendance driving payroll throughout, and a checks script keeping every number and every formula honest.
