# HR Workforce Analytics Dashboard (Power BI)

A multi-page **Power BI** workforce analytics and retention risk solution built on structured HR records (`HRDataset.xlsx`). The project transforms raw multi-sheet employee records into a unified semantic data model and an executive-ready, three-page interactive dashboard covering workforce demographics, an employee-level audit directory, and stakeholder retention risk & absence cost exposure.

![HR Workforce Dashboard — Executive Summary](docs/images/executive-summary.png)

> **Disclaimer (from Report):** This report and all associated visuals and data analyses are based on fictive, synthetic data and do not reflect real individuals, organizations, or business operations. The project is designed for educational and portfolio demonstration of Power BI data modeling, analytical storytelling, and multi-theme UI design.

---

## Table of Contents

- [1. Project Overview](#1-project-overview)
- [2. Business Understanding](#2-business-understanding)
- [3. Business Questions & Key Performance Indicators](#3-business-questions--key-performance-indicators)
- [4. Data Sources & Data Understanding](#4-data-sources--data-understanding)
- [5. Exploratory Data Analysis (EDA)](#5-exploratory-data-analysis-eda)
- [6. Data Cleaning & Preprocessing](#6-data-cleaning--preprocessing)
- [7. Analytical Methodology](#7-analytical-methodology)
- [8. Data Visualization & Dashboard](#8-data-visualization--dashboard)
- [9. Key Insights & Findings](#9-key-insights--findings)
- [10. Business Recommendations](#10-business-recommendations)
- [11. Conclusion](#11-conclusion)
- [12. Limitations & Future Improvements](#12-limitations--future-improvements)
- [13. Tools & Technologies](#13-tools--technologies)
- [14. Repository Structure](#14-repository-structure)
- [15. Installation & Reproducibility](#15-installation--reproducibility)
- [16. References & Acknowledgements](#16-references--acknowledgements)

---

## 1. Project Overview

| Attribute | Details |
| :--- | :--- |
| **Project Name** | HR Workforce Dashboard (`K53-Dang Minh Phat.pbix`) |
| **Business Domain** | Human Resources (HR) & People Analytics |
| **Main Objective** | Monitor workforce composition, diagnose turnover drivers, and surface retention risk and absence cost exposure for leadership |
| **Technologies Used** | Power BI Desktop (PBIR format), Power Query, DAX, Microsoft Excel, JSON Custom Themes |
| **Project Scope** | **298** active-model employee records across 6 departments, 30 positions, and 21 unique managers (plus 13 incremental records in `EmployeeNew`; hiring span: 2006–2018; workbook labeled *"Data as of Jan 2025"*) |

### Why It Matters

High employee turnover, unmonitored absenteeism, and uneven engagement directly affect operational continuity, payroll efficiency, and management capacity. This project consolidates multi-sheet HR workbook data into a single analytical model so executives and HR partners can move seamlessly from **macro workforce KPIs** to **individual employee records** and **high-risk retention watchlists**.

---

## 2. Business Understanding

### Hypothetical Business Scenario

*(Note: Because the dataset is synthetic with no named real-world client, the business scenario below frames the analytical problem addressed by the report.)*

An organization's HR and executive leadership team maintains employee records and organizational lookup tables across separate Excel worksheets. Leadership needs a centralized BI solution to understand workforce health, pinpoint why and where attrition is occurring, evaluate recruitment channel effectiveness, and prioritize retention interventions for high-risk staff.

### Business Problem

- Workforce data is stored across raw Excel sheets with metadata banner rows, composite identifier columns, trailing whitespace, and mixed date formats alongside separate lookup tables.
- Without unified KPI tracking, leadership lacks visibility into which departments, managers, or recruitment sources drive disproportionate turnover and absence costs.

### Analytical Objectives

1. **Clean and model** raw multi-sheet HR data into a relational Power BI semantic model.
2. **Track core HR KPIs** (`Total Employees`, `Employee Turnover Rate`, `Avg. Absenteeism Rate`, `Total Salary Expenses`, `Avg. Satisfaction Score`, `Avg. Tenure`, `Avg. Age`) across organizational dimensions.
3. **Identify attrition patterns** across departments, recruitment sources, and termination reasons.
4. **Assess retention risk and cost exposure** by manager, department, and payroll tier to support targeted HR action.

---

## 3. Business Questions & Key Performance Indicators

The following business questions and KPIs are directly implemented in [`report/K53-Dang Minh Phat.pbix`](report/K53-Dang%20Minh%20Phat.pbix):

| Business Question | KPI / Metric (Model Reference) | Observed Dashboard Scope | Analytical Purpose |
| :--- | :--- | :--- | :--- |
| **What is the overall size, cost, and health of the workforce?** | `Total Employees` (298), `Total Salary Expenses` (\$20.44M), `Avg. Tenure` (13.47 yrs), `Avg. Age` (47.9 yrs), `Avg. Satisfaction Score` (3.88), `Avg. Engagement Score` (4.11) | Top KPI cards and dimension matrix on *Executive Summary* | Establish baseline workforce scale, payroll commitment, and sentiment |
| **How severe is employee attrition and why are employees leaving?** | `Employee Turnover Rate` (34.90%), headcount by `TerminationReason`, `Termination` (`Yes`/`No`) | KPI card, *Turnover Rate by Department*, *Departure Reason* bar chart (excluding `null` / `NA-StillEmployed`) | Quantify overall and departmental turnover and separate voluntary vs. involuntary drivers |
| **Which recruitment channels deliver higher volume and stronger retention/engagement?** | `Total Employees`, `Employee Turnover Rate`, `Avg. Engagement Score`, `Avg. Tenure` by `RecruitmentSource` | *Top Recruitment Sources* funnel chart with engagement & tenure tooltips | Evaluate sourcing quality beyond raw hire volume |
| **How do workforce metrics vary across demographic dimensions?** | Dynamic breakdown via `Dimension` Field Parameter (`Demographics`) | *Workforce Metrics Overview by Dimension* matrix on *Executive Summary* | Enable self-service slicing across 7 dimensions (`Department`, `Position`, `Gender`, `Citizenship`, `Age`, `Marital Status`, `Ethnicity`) |
| **Which departments, managers, and employees carry the highest retention risk and absence cost?** | `High Retention Risk` (19), `Est. Absence Cost` (\$820K), `Total Absence Days` (3K), `Payroll Exposure` | *Stakeholder Insights* KPIs, scatter risk matrix, manager bar chart, and *Priority Retention Watchlist* | Direct management attention toward high-payroll/high-risk segments and absence cost concentrations |

> **Note on Calculation Formulas:** Exact DAX expressions inside the `Measure` table and calculated columns (`Age Category`, `Retention Risk`, `Cost per Absence`, `Age`, `Absenteeism Rate`) reside inside the compressed binary `DataModel` in `.pbix` and should be inspected directly in Power BI Desktop.

---

## 4. Data Sources & Data Understanding

- **Source File:** [`data/HRDataset.xlsx`](data/HRDataset.xlsx)
- **Origin / License:** Synthetic HR dataset commonly used for educational HR analytics (explicitly noted as fictive/synthetic in the report's Disclaimer modal; original public URL not documented in project files).
- **Period Covered:** Worksheet `Employee` carries header `"Data as of Jan 2025"`; observed `DateofHire` spans `2006-09-01` to `2018-09-07`, and `DateofTermination` spans `2010-08-30` to `2018-10-11`.

### Workbook Sheets & Record Counts

| Worksheet | Header Offset | Rows (Data) | Columns | Status in Power BI Model |
| :--- | :--- | :---: | :---: | :--- |
| `Employee` | Row 3 (2 title rows above) | 298 | 20 | Loaded as core `Employee` fact/entity table (**298** rows in report) |
| `Position` | Row 2 (1 title row above) | 30 | 3 | Loaded as `Position` dimension (`PositionID` -> `DeptID`) |
| `Department` | Row 2 (1 title row above) | 6 | 2 | Loaded as `Department` dimension (`DeptID`, `Department`) |
| `MaritalStatus` | Row 2 (1 title row above) | 5 | 2 | Loaded as `MaritalStatus` dimension (`MaritalStatusID`, `MaritalDesc`) |
| `Performance` | Row 2 (1 title row above) | 4 | 2 | Loaded as `Performance` dimension (`PerfScoreID`, `PerformanceScore`) |
| `Manager` | Row 1 | 23 | 2 | Loaded as `Manager` dimension (`ManagerID`, `ManagerName`; 21 unique names) |
| `EmployeeNew` | Row 1 | 13 | 20 | Present in workbook (13 incremental `Active` hires); **not merged** into current report model |

### Data Dictionary (`Employee` Sheet — 298 Records Loaded in Dashboard)

| Column | Raw Excel Format | Nulls (of 298) | Description & Observed Values |
| :--- | :--- | :---: | :--- |
| `Employee` | Composite `"ID-Name"` text | 0 | Split into `EmployeeID` & `EmployeeName` (298 unique employees) |
| `ManagerID` | Integer (FK -> `Manager`) | 0 | Foreign key to reporting manager (100% referential match) |
| `PositionID` | Integer (FK -> `Position`) | 0 | Foreign key to role and department (30 distinct positions; 100% match) |
| `MaritalStatusID` | Integer (FK -> `MaritalStatus`) | 0 | Values `0–4`: `Single`, `Married`, `Divorced`, `Separated`, `Widowed` |
| `PerformanceScoreID` | Integer (FK -> `Performance`) | 0 | Values `1–4`: `Not To Keep`, `Needs Improvement`, `Fully Meets`, `Exceeds` |
| `Location` | Text | 0 | US State abbreviation (264 `MA`, 6 `CT`, and 28 across 26 other states) |
| `Birthday` | Mixed Excel Date & `MM/DD/YY` text | 0 | Birthdates (163 stored as 2-digit year strings; spans `1951–1992` when mapped to `19xx`) |
| `Gender` | `'F'` (169) / `'M '` (129) | 0 | Standardized to `Female` (**56.71%**) and `Male` (**43.29%**) |
| `CitizenDesc` | Text | 0 | Citizenship status |
| `RaceDesc` | Text | 0 | Employee ethnicity/race description |
| `DateofHire` | Mixed Excel Date & `M/D/YYYY` text | 0 | Hire date (`2006-09-01` to `2018-09-07`; 138 stored as text) |
| `RecruitmentSource` | Text | 0 | 9 sourcing channels (e.g., `Indeed`, `LinkedIn`, `Google Search`, `Employee Referral`) |
| `EmploymentStatus` | Text | 0 | `Active` (194), `Voluntarily Terminated` (88), `Terminated for Cause` (16) |
| `Termination` | Integer `0` / `1` | 0 | Standardized to `No` (194) and `Yes` (104) |
| `DateofTermination` | Mixed Excel Date & `M/D/YYYY` text | 194 | Populated only for the 104 terminated staff (`2010-08-30` to `2018-10-11`) |
| `TerminationReason` | Text | 194 | Populated for terminated staff (17 distinct reasons) |
| `Salary` | Numeric | 0 | Annual salary (`$45,046` to `$250,000`; Mean `$68,588.81`; Median `$62,586.50`) |
| `EngagementScore` | Decimal | 0 | Employee engagement rating (Mean `4.11`) |
| `SatisfactionScore` | Integer | 0 | Employee satisfaction rating (Mean `3.88`) |
| `AbsenceDays` | Integer | 0 | Recorded absence days (`1` to `20`; Total `3,069`; Mean `10.30`) |

---

## 5. Exploratory Data Analysis (EDA)

Auditing the **298** `Employee` records in [`data/HRDataset.xlsx`](data/HRDataset.xlsx) alongside the rendered Power BI visuals reveals the key patterns behind the dashboard:

### 5.1 Univariate & Workforce Baseline Analysis
- **Headcount & Status:** Out of **298** employees in the model, **194 (65.10%)** are `Active` and **104 (34.90%)** are `Terminated` (**88** voluntarily terminated; **16** terminated for cause).
- **Compensation:** Total payroll is **\$20,439,464** (Mean: **\$68,588.81**, Median: **\$62,586.50**, Range: **\$45,046–\$250,000**), indicating right-skewness from specialized technical and executive roles.
- **Sentiment & Attendance:** Average Satisfaction Score is **3.88**, average Engagement Score is **4.11**, and total absence across the cohort is **3,069 days** (Mean: **10.30 days**, Avg. Absenteeism Rate: **0.21%**).
- **Demographics:** **169 Female (56.71%)** and **129 Male (43.29%)** employees; age distribution concentrates in **35–44** (`132` employees) and **45–54** (`102` employees), with overall `Avg. Age` **47.9** years and `Avg. Tenure` **13.47** years in the report.

### 5.2 Departmental & Organizational Distribution
- **Headcount Concentration:** `Production` accounts for **203 of 298 employees (68.12%)**, followed by `IT/IS` (**45**), `Sales` (**30**), `Software Engineering` (**10**), `Admin Offices` (**9**), and `Executive Office` (**1**).
- **Risk Tier Mix (from *Stakeholder Insights*):** Payroll exposure is distributed across **\$10.8M** (`Low` risk), **\$8.5M** (`Medium` risk), and **\$1.2M** (`High` risk — **19** employees), with estimated total absence cost reaching **\$820K**.

### 5.3 Bivariate & Attrition Analysis
- **Turnover by Department:** `Production` exhibits the highest turnover at **40.89%** (**83/203**), followed by `Admin Offices` (**33.33%**, 3/9), `Software Engineering` (**30.00%**, 3/10), `IT/IS` (**22.22%**, 10/45), and `Sales` (**16.67%**, 5/30). Within `Production`, `Production Technician II` reaches **47.27%** turnover vs. **39.10%** for `Production Technician I`.
- **Turnover by Gender:** Attrition rates are closely aligned between `Female` (**35.50%**, 60/169) and `Male` (**34.11%**, 44/129).
- **Turnover by Recruitment Source:** `Indeed` (**81** hires, **25.93%** turnover) and `LinkedIn` (**73** hires, **24.66%**) achieve substantially lower attrition than `Google Search` (**49** hires, **61.22%**), `Diversity Job Fair` (**28** hires, **57.14%**), and `CareerBuilder` (**22** hires, **50.00%**). `Employee Referral` (**30** hires, **16.67%**) and `Website` (**12** hires, **8.33%**) retain employees best among multi-hire channels.
- **Performance vs. Engagement & Attrition:** `Exceeds` (`n=36`) averages **4.49** engagement and **22.22%** turnover; `Fully Meets` (`n=233`) averages **4.23** engagement and **35.19%** turnover; `Needs Improvement` (`n=17`) drops to **3.01** engagement with **58.82%** turnover (`10/17`) and **11.76** average absence days; `Not To Keep` (`n=12`) averages **2.24** engagement and **33.33%** turnover (`4/12`).
- **Linear Correlation Check:** Pairwise Pearson correlations among `Salary`, `EngagementScore`, `SatisfactionScore`, and `AbsenceDays` are weak (`|r| <= 0.21`), with `EngagementScore` vs. `SatisfactionScore` at **r = 0.2085** and `AbsenceDays` vs. `EngagementScore` at **r = -0.0254**.

---

## 6. Data Cleaning & Preprocessing

Inspecting Power Query's **Applied Steps** alongside raw Excel data confirms structured ETL preparation inside the `Employee` query:

![Power Query Applied Steps for Employee](docs/images/power-query-steps.png)

| Original Data Issue (Observed in Excel) | Action Taken in Power Query / Report | Business & Technical Rationale | Impact on Resulting Dataset |
| :--- | :--- | :--- | :--- |
| **Title banner rows above column headers** in `Employee`, `Position`, `Department`, `MaritalStatus`, `Performance` | Removed top metadata rows and promoted true headers | Prevents schema errors during refresh | Clean tabular headers across all 6 imported tables |
| **Composite `Employee` identifier** (`"10026-Adinolfi, Wilson  K"`) | Split into `EmployeeID` & `EmployeeName`, renamed columns, and applied `Trimmed Text` | Enables clean employee directory display and search slicers | Consistent employee names on Page 2 & Page 3 matrices |
| **Inconsistent categorical values & whitespace** (`Gender`: `'M '` / `'F'`; `Termination`: `0`/`1`; `Department`: `'Production       '`) | Applied `Trimmed Text` and multiple `Replaced Value` steps (`Gender` -> `Male`/`Female`; `Termination` -> `Yes`/`No`) | Prevents fragmented categories in slicers, donut charts, and KPI filters | Accurate grouping across all gender, department, and status visuals |
| **Mixed Excel date serials & US-format text dates** (`Birthday`, `DateofHire`, `DateofTermination`) | Applied `Changed Type with Locale` (`en-US`) and `Changed Type` steps | Prevents locale errors (`DD/MM` vs. `MM/DD`) when computing tenure and age | Unified date columns for `Age`, `Age Category`, and `Tenure` calculations |
| **Nulls & placeholder values in `TerminationReason`** (194 nulls for active staff) | Visual-level filter excludes `null` and `'NA-StillEmployed'` in *Departure Reason* | Prevents active staff from distorting exit-driver rankings | Isolates the **104** terminated records for attrition analysis |
| **Missing analytical segmentation fields** | Derived `Age`, `Age Category`, `Absenteeism Rate`, `Retention Risk`, and `Cost per Absence` | Converts raw HR fields into executive risk tiers and financial exposure metrics | Powers *Executive Summary* age cohorts and *Stakeholder Insights* risk/cost visuals |

---

## 7. Analytical Methodology

The project applies a **Semantic Modeling & Progressive Disclosure** BI architecture:

![Power BI Semantic Data Model](docs/images/data-model.png)

1. **Star/Snowflake Semantic Modeling (Power BI):**
   - `Employee` acts as the central fact/entity table connected via many-to-one (`*:1`) single-direction relationships to `Manager` (`ManagerID`), `MaritalStatus` (`MaritalStatusID`), `Performance` (`PerfScoreID`), and `Position` (`PositionID`), with a snowflake link from `Position` to `Department` (`DeptID`).
   - Core KPIs are isolated inside a dedicated `Measure` table for maintainability.
2. **Dynamic Field Parameterization:**
   - A disconnected `Dimension` table (`Demographics`, `Demographics Fields`, `Demographics Order`) powers a tile slicer so users can dynamically pivot the *Workforce Metrics Overview by Dimension* matrix across 7 demographic cuts without duplicating report pages.
3. **Three-Tier Analytical Storytelling:**
   - **Tier 1 — Executive Summary:** High-level KPIs, demographics, sourcing funnel, and departmental turnover.
   - **Tier 2 — Workforce Database:** Granular employee-level directory for operational audit and lookup.
   - **Tier 3 — Stakeholder Insights:** Retention risk segmentation, satisfaction-vs-turnover risk matrix, manager absence cost ranking, and an actionable *Priority Retention Watchlist*.

---

## 8. Data Visualization & Dashboard

The Power BI report ([`report/K53-Dang Minh Phat.pbix`](report/K53-Dang%20Minh%20Phat.pbix)) uses a `1920 x 1080` (`FitToPage`) PBIR layout and ships with 3 custom JSON themes in `assets/themes/` (`Theme1.json` — *Mint Emerald HR Analytics* [active], `Theme2.json` — *Slate Steel Workforce Directory*, and `Theme3.json` — *Executive Sapphire & Amber*).

### Page 1: Executive Summary
- **Objectives:** Deliver an at-a-glance health check of workforce scale, compensation, sentiment, demographics, and attrition.
- **KPI Cards (7):** `Total Employees` (**298**), `Total Salary Expenses` (**\$20.44M**), `Employee Turnover Rate` (**34.90%**), `Avg. Tenure` (**13.47**), `Avg. Absenteeism Rate` (**0.21%**), `Avg. Satisfaction Score` (**3.88**), `Avg. Age` (**47.9**).
- **Visualizations:** *Age Distribution* (bar chart with `Age Category` -> `Department` drill-down), *Gender Distribution* (donut chart), *Departure Reason* (bar chart), *Turnover Rate by Department* (column chart), *Workforce Metrics Overview by Dimension* (matrix with conditional data bars & KPI icons), and *Top Recruitment Sources* (funnel chart).
- **Interactions:** Slicers for `Department`, `Performance Score`, `Manager Name`, and the 7-tile `Demographics` field parameter; Page Navigator; Info/Disclaimer popup (`bm_show_disclaimer` / `bm_hide_disclaimer`).

![Executive Summary — Interactive Filtering (Production & Position Dimension)](docs/images/executive-interaction.png)
*Example interaction on Page 1: filtering `Department = Production` (**203** employees, **40.89%** turnover) and switching the `Demographics` field parameter to `Position`.*

### Page 2: Workforce Database

![Workforce Database Overview](docs/images/workforce-database.png)

- **Objectives:** Provide HR analysts and managers an auditable, searchable directory of all employee records.
- **Visualizations:** *Global Employee Directory & Metrics Audit* matrix showing `Salary`, `Tenure (Yrs)`, `Position`, `Absence Rate`, `Satisfaction`, `Source`, `Gender`, `Marital Status`, `Performance`, `Retention Risk`, `Ethnicity`, and `Status` per employee.
- **Interactions:** Slicers for `Employee Name`, `Department`, `Performance Score`, and `Manager Name`.

### Page 3: Stakeholder Insights (*Stakeholder Brief: Retention Risk & Cost Exposure*)

![Stakeholder Insights — Retention Risk & Cost Exposure](docs/images/stakeholder-insights.png)

- **Objectives:** Translate HR metrics into retention risk prioritization and absence cost exposure for leadership.
- **KPI Cards (6):** `Active Workforce` (**194**), `Departed Staff` (**104**), `High Retention Risk` (**19**), `Total Absence Days` (**3K**), `Est. Absence Cost` (**\$820K**), `Avg. Engagement` (**4.11**).
- **Visualizations:**
  - *Department Risk Matrix: Satisfaction vs. Turnover* (bubble scatter sized by headcount)
  - *Retention Risk Distribution by Department* (100% stacked bar chart)
  - *Payroll Exposure by Retention Risk Tier* (`Low`: **\$10.8M**, `Medium`: **\$8.5M**, `High`: **\$1.2M**)
  - *Absence Cost Exposure by Manager* (led by `Janet King` **\$73K**, `Simon Roup` **\$61K**, `Kelley Spirea` **\$57K**, `Webster Butler` **\$53K**)
  - *Priority Retention Watchlist (High-Risk Employees)* filtered to `Retention Risk = High` and sorted by salary impact (e.g., `Monroe, Peter` — `IT Manager`, **\$157,000**, `Needs Improvement`, `2.39` engagement, `13` absence days, **\$7,850** absence cost).

---

## 9. Key Insights & Findings

All quantitative insights below match [`data/HRDataset.xlsx`](data/HRDataset.xlsx) (`Employee` sheet, `n=298`) and the verified dashboard visuals:

### Insight 1: Attrition Is Heavily Concentrated in Production Operations
- **Finding:** `Production` drives nearly **80%** of company terminations and records the highest departmental turnover rate.
- **Evidence:** `Production` accounts for **203 of 298 employees (68.12%)** and **83 of 104 terminations (79.81%)**, yielding a **40.89%** turnover rate — nearly double `IT/IS` (**22.22%**, 10/45) and more than double `Sales` (**16.67%**, 5/30). Within `Production`, `Production Technician II` reaches **47.27%** turnover vs. **39.10%** for `Production Technician I`. `Production` also has the lowest average salary (**\$60,035.98** vs. **\$96,146.40** in `IT/IS`).
- **Interpretation:** Retention risk is concentrated in front-line production operations rather than evenly distributed across functions.
- **Business Implication:** Company-wide retention policies will underperform unless tailored specifically to `Production` compensation, shift schedules, and technician career progression.

### Insight 2: Voluntary Departures & Preventable Push/Pull Factors Dominate Exits
- **Finding:** Over **84%** of exits are voluntary, led by external offers, dissatisfaction, pay, and hours.
- **Evidence:** Of **104** terminated staff, **88 (84.62%)** were `Voluntarily Terminated` and **16 (15.38%)** were `Terminated for Cause`. Top exit reasons are `Another position` (**20**), `unhappy` (**14**), `more money` (**11**), `career change` (**9**), and `hours` (**8**) — totaling **62 of 104 exits (59.62%)**.
- **Interpretation:** Most attrition stems from controllable employee-experience and compensation factors rather than involuntary misconduct or performance dismissals.
- **Business Implication:** Structured stay-interviews, workload/schedule review, and pay benchmarking directly target the largest share of departures.

### Insight 3: Recruitment Channels Show Wide Retention Disparities
- **Finding:** Several sourcing channels exhibit more than double the attrition rate of referral and direct channels.
- **Evidence:** `Google Search` (**49** hires) has **61.22%** turnover (30 exits), `Diversity Job Fair` (**28** hires) has **57.14%** (16 exits), and `CareerBuilder` (**22** hires) has **50.00%** (11 exits). By contrast, `Indeed` (**81** hires, **25.93%**), `LinkedIn` (**73** hires, **24.66%**), `Employee Referral` (**30** hires, **16.67%**), and `Website` (**12** hires, **8.33%**) retain staff far better.
- **Interpretation:** Candidate-role expectation fit appears to vary substantially across channels, though departmental hiring mix (e.g., `Production` hiring via `Google Search`) may partially confound raw channel rates.
- **Business Implication:** Audit channel performance within each department before reallocating recruiting spend away from high-turnover channels.

### Insight 4: "Needs Improvement" Staff Show Acute Disengagement and High Turnover
- **Finding:** Engagement drops sharply below baseline in lower performance tiers, while `Needs Improvement` shows the highest attrition and absenteeism.
- **Evidence:** `Exceeds` (`n=36`) averages **4.49** engagement and **22.22%** turnover; `Fully Meets` (`n=233`) averages **4.23** engagement and **35.19%** turnover. In contrast, `Needs Improvement` (`n=17`) averages **3.01** engagement, **58.82%** turnover (**10/17**), and **11.76** absence days, while `Not To Keep` (`n=12`) averages **2.24** engagement.
- **Interpretation:** Low engagement and elevated absenteeism co-occur with performance difficulties, though cross-sectional data cannot prove causal direction.
- **Business Implication:** Early coaching and manager support for `Needs Improvement` employees can intervene before disengagement leads to resignation or termination.

### Insight 5: High-Value Retention Risk & Absence Cost Concentrate in Key Teams and Roles
- **Finding:** **19** high-risk employees represent **\$1.2M** in payroll exposure, while estimated absence costs (**\$820K** total) concentrate under specific managers rather than correlating linearly with salary or satisfaction.
- **Evidence:** Pairwise correlations with `AbsenceDays` are near zero (`Salary` **r = 0.0632**, `SatisfactionScore` **r = 0.0710**, `EngagementScore` **r = -0.0254**). Meanwhile, `Stakeholder Insights` identifies top manager absence cost exposure under `Janet King` (**\$73K**), `Simon Roup` (**\$61K**), `Kelley Spirea` (**\$57K**), and `Webster Butler` (**\$53K**), and flags critical individual exposures such as `Monroe, Peter` (`IT Manager`, **\$157,000** salary, **\$7,850** absence cost, `Active`).
- **Interpretation:** Financial exposure depends on individual salary levels, team size, and localized absence patterns rather than a single linear survey metric.
- **Business Implication:** Using the *Priority Retention Watchlist* and manager absence rankings provides much sharper intervention targeting than tracking company-wide averages alone.

---

## 10. Business Recommendations

1. **Launch a Targeted Retention Program in `Production`:**
   - *Supporting Finding:* `Production` drives **79.81%** of terminations (**40.89%** turnover; **47.27%** in `Production Technician II`) and has the lowest average salary (**\$60,035.98**).
   - *Action & Validation:* Benchmark pay bands for `Production Technician I/II` and conduct structured stay-interviews focused on shift `hours` and workload. Pilot improvements in one Production unit and monitor 6-month attrition before scaling.
2. **Audit Recruitment Channel ROI by Department:**
   - *Supporting Finding:* `Google Search` (**61.22%**) and `Diversity Job Fair` (**57.14%**) show >2x the turnover of `Indeed` (**25.93%**), `LinkedIn` (**24.66%**), and `Employee Referral` (**16.67%**).
   - *Action & Validation:* Cross-tabulate channel turnover within `Production` vs. `IT/IS`/`Sales` to isolate channel quality from role mix, and expand structured employee referral programs.
3. **Operationalize the *Priority Retention Watchlist* for Early Intervention:**
   - *Supporting Finding:* **19** high-risk staff represent **\$1.2M** in payroll exposure, and `Needs Improvement` staff show **58.82%** turnover and **3.01** engagement.
   - *Action & Validation:* Establish monthly HR-manager reviews using Page 3's watchlist (prioritizing active high-salary/low-engagement roles such as `IT Manager` and `Production Technician I/II`) to deploy coaching or role-fit adjustments early.
4. **Integrate Incremental `EmployeeNew` Records & Strengthen Source Data Governance:**
   - *Supporting Finding:* `EmployeeNew` (**13** active rows) is currently excluded from the 298-row Power BI model; raw `Birthday` strings include 2-digit years; `Manager` contains duplicate names under separate IDs (`1`/`3` and `22`/`30`).
   - *Action & Validation:* Standardize intake validation (ISO `YYYY-MM-DD` dates, unique `ManagerID` keys, consistent `Gender`/`Termination` picklists) and decide whether to append `EmployeeNew` in Power Query.

---

## 11. Conclusion

This project delivers a complete HR Business Intelligence solution that cleans raw multi-sheet Excel data (`Employee` + 5 lookup tables) via Power Query, models it in a Star/Snowflake schema in Power BI, and communicates workforce health across three executive-ready pages. It successfully answers leadership's core questions on workforce scale (**298** employees, **\$20.44M** payroll), attrition concentration (`Production` at **40.89%** vs. **34.90%** overall), voluntary exit drivers (**84.62%** voluntary), sourcing quality (**8.33%–61.22%** turnover), and high-risk retention/absence exposure (**19** high-risk staff, **\$1.2M** payroll exposure, **\$820K** estimated absence cost).

---

## 12. Limitations & Future Improvements

- **Synthetic Cross-Sectional Data:** The dataset is synthetic and lacks historical monthly/annual snapshots of satisfaction, engagement, or salary progression, preventing time-series forecasting or causal proof.
- **Unmerged `EmployeeNew` Worksheet:** `HRDataset.xlsx` contains **13** additional `Active` rows in `EmployeeNew` that are not currently appended into the **298**-row Power BI `Employee` table.
- **Two-Digit Year Parsing Risk in Raw `Birthday` Data:** **163 of 298** `Birthday` values in `Employee` are stored as `MM/DD/YY` strings (e.g., `'04/17/66'`), which require careful century-cutoff handling so `19xx` birth years are not parsed into `20xx`.
- **Duplicate Manager Names with Multiple IDs:** `Brandon R. LeBlanc` (`ManagerID` 1 and 3) and `Michael Albert` (`ManagerID` 22 and 30) each have two IDs in the `Manager` table.
- **Binary `.pbix` Storage:** Storing the semantic model in compressed `.pbix` (`DataModel`) rather than plain-text `.pbip`/TMDL prevents direct Git diffing of DAX formulas and Power Query M scripts.
- **Future Improvements:**
  1. Append `EmployeeNew` (`13` rows) into `Employee` in Power Query after harmonizing `Gender`, `Termination`, and missing `Location`.
  2. Export to **Power BI Project (`.pbip`) with TMDL** for full plain-text version control of DAX and M code.
  3. Add a dedicated **Date Calendar** table to analyze hiring cohorts and attrition trends over time.

---

## 13. Tools & Technologies

| Category | Tool / Technology | Purpose in Project |
| :--- | :--- | :--- |
| **Business Intelligence** | Power BI Desktop (PBIR v3.5) | Semantic data modeling, 3-page interactive report, bookmarks, field parameters |
| **ETL & Calculations** | Power Query & DAX | Multi-sheet ingestion, locale/type cleansing, `Measure` table & calculated columns |
| **Data Source** | Microsoft Excel (`.xlsx`) | Multi-sheet raw HR workbook (`HRDataset.xlsx`) |
| **UI & Styling** | Power BI JSON Custom Themes & PNG Icons | Multi-theme color/typography specifications (`Theme1`–`Theme3`) and KPI iconography |

---

## 14. Repository Structure

```text
.
├── assets/
│   ├── icons/
│   │   ├── theme1/              # 10 PNG icons for Theme 1 KPIs, info button, and gender visual
│   │   └── theme3/              # 6 PNG icons for Theme 3 stakeholder KPI cards
│   └── themes/
│       ├── Theme1.json          # Mint Emerald HR Analytics (active report theme)
│       ├── Theme2.json          # Slate Steel Workforce Directory
│       └── Theme3.json          # Executive Sapphire & Amber
├── data/
│   └── HRDataset.xlsx           # Source HR workbook (7 sheets)
├── docs/
│   └── images/                  # Dashboard, Data Model, and Power Query screenshots
│       ├── executive-summary.png
│       ├── executive-interaction.png
│       ├── workforce-database.png
│       ├── stakeholder-insights.png
│       ├── data-model.png
│       └── power-query-steps.png
├── report/
│   └── K53-Dang Minh Phat.pbix  # Power BI Desktop report (PBIR format + embedded DataModel)
├── .gitignore                   # Ignores .pbi local/cache files, Office lock files, OS/IDE clutter
└── README.md                    # Project & analytical documentation
```

---

## 15. Installation & Reproducibility

### Prerequisites
- **Microsoft Power BI Desktop** (recommended: Dec 2026 release or newer supporting PBIR / `Fluent2-CY26SU11` base theme).
- **Microsoft Excel** (optional, to inspect `data/HRDataset.xlsx`).

### Opening & Refreshing the Report
1. Clone this repository:
   ```bash
   git clone https://github.com/753minhphat753/HR-Analysis.git
   cd HR-Analysis
   ```
2. Open [`report/K53-Dang Minh Phat.pbix`](report/K53-Dang%20Minh%20Phat.pbix) in **Power BI Desktop**.
   - All visuals, embedded themes/icons, and cached data load immediately without extra setup.
3. *(Optional)* If you want to **Refresh** data from [`data/HRDataset.xlsx`](data/HRDataset.xlsx) after cloning:
   - In Power BI Desktop, go to **Home** -> **Transform data** -> **Data source settings**.
   - Select the `HRDataset.xlsx` source -> click **Change Source...** -> browse to `<repo-root>/data/HRDataset.xlsx` -> click **OK** -> **Close & Apply**.
4. *(Optional)* To preview alternative styling (`Theme2.json` or `Theme3.json`), go to **View** -> **Themes** -> **Browse for themes** and select a JSON file from `assets/themes/`.

---

## 16. References & Acknowledgements

- **Author:** Dang Minh Phat (`K53-Dang Minh Phat.pbix`)
- **Dataset:** Synthetic HR dataset (`HRDataset.xlsx`, modeled after standard educational HR analytics datasets with `"Data as of Jan 2025"`).
- **Documentation References:**
  - [Microsoft Power BI Documentation](https://learn.microsoft.com/en-us/power-bi/)
  - [Power BI Report Themes (JSON)](https://learn.microsoft.com/en-us/power-bi/create-reports/desktop-report-themes)
  - [Power BI Enhanced Report Format (PBIR)](https://learn.microsoft.com/en-us/power-bi/developer/projects/projects-report)
