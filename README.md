# HR Workforce Analytics Dashboard (Power BI)

A multi-page **Power BI** workforce analytics and retention risk solution built on structured HR records (`HRDataset.xlsx`). The project transforms raw multi-sheet employee records into a unified semantic data model and an executive-ready, three-page interactive dashboard covering workforce demographics, an employee-level audit directory, and stakeholder retention risk & absence cost exposure.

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
| **Project Scope** | 311 combined employee records across 6 departments, 30 positions, and 21 unique managers (hiring span: 2006–2018; dataset labeled *"Data as of Jan 2025"*) |

### Why It Matters

High employee turnover, unmonitored absenteeism, and uneven engagement directly affect operational continuity, payroll efficiency, and management capacity. This project consolidates fragmented HR workbook sheets into a single analytical model so executives and HR partners can move smoothly from **macro workforce KPIs** to **individual employee records** and **high-risk retention watchlists**.

---

## 2. Business Understanding

### Hypothetical Business Scenario

*(Note: Because the dataset is synthetic with no named real-world client, the business scenario below frames the analytical problem addressed by the report.)*

An organization's HR and executive leadership team maintains employee master data, new-hire records, and organizational lookup tables across separate Excel worksheets. Leadership needs a centralized BI solution to understand workforce health, pinpoint why and where attrition is occurring, evaluate recruitment channel effectiveness, and prioritize retention interventions for high-risk staff.

### Business Problem

- Workforce data is split across legacy (`Employee`) and incremental (`EmployeeNew`) tables with inconsistent schemas, mixed date formats, and separate lookup sheets.
- Without unified KPI tracking, leadership lacks visibility into which departments, managers, or recruitment sources drive disproportionate turnover and absence costs.

### Analytical Objectives

1. **Consolidate and standardize** multi-sheet HR data into a clean, relational Power BI semantic model.
2. **Track core HR KPIs** (Headcount, Turnover Rate, Absenteeism, Salary Expenses, Satisfaction, Engagement, Tenure, Age) across organizational dimensions.
3. **Identify attrition patterns** across departments, recruitment sources, and termination reasons.
4. **Assess retention risk and cost exposure** by manager, department, and payroll tier to support targeted HR action.

---

## 3. Business Questions & Key Performance Indicators

The following business questions and KPIs are directly supported by the visuals and semantic model in `report/K53-Dang Minh Phat.pbix`:

| Business Question | KPI / Metric (Model Reference) | Observed Scope / Visual Usage | Analytical Purpose |
| :--- | :--- | :--- | :--- |
| **What is the overall size, cost, and health of the workforce?** | `Total Employees`, `Total Salary Expenses`, `Avg. Tenure`, `Avg. Age`, `Avg. Satisfaction Score`, `Avg. Engagement Score` | Top KPI cards and dimension matrix on *Executive Summary* | Establish baseline workforce scale, payroll commitment, and sentiment |
| **How severe is employee attrition and why are employees leaving?** | `Employee Turnover Rate`, headcount by `TerminationReason`, `Termination` (`Yes`/`No`) | KPI card, *Turnover Rate by Department*, *Departure Reason* bar chart (excluding `null` / `NA-StillEmployed`) | Quantify overall and departmental turnover and separate voluntary vs. involuntary drivers |
| **Which recruitment channels deliver higher volume and stronger retention/engagement?** | `Total Employees`, `Employee Turnover Rate`, `Avg. Engagement Score`, `Avg. Tenure` by `RecruitmentSource` | *Top Recruitment Sources* funnel chart with engagement & tenure tooltips | Evaluate sourcing quality beyond raw hire volume |
| **How do workforce metrics vary across demographic dimensions?** | Dynamic breakdown via `Dimension` Field Parameter (`Demographics`) | *Workforce Metrics Overview by Dimension* matrix on *Executive Summary* | Enable self-service slicing across 7 demographic dimensions without duplicating visuals |
| **Which departments, managers, and employees carry the highest retention risk and absence cost?** | `High Retention Risk` count (`Retention Risk = "High"`), `Cost per Absence`, `AbsenceDays`, `Payroll Exposure` | *Stakeholder Insights* KPIs, scatter risk matrix, manager bar chart, and *Priority Retention Watchlist* | Direct management attention toward high-payroll/high-risk segments and absence cost concentrations |

> **Note on Calculation Formulas:** The exact DAX expressions inside the `Measure` table and calculated columns (`Age Category`, `Retention Risk`, `Cost per Absence`) reside in the compressed binary `DataModel` inside `.pbix` and could not be extracted via text inspection (`Xpress9` SSAS backup compression). Exact formulas should be verified directly in Power BI Desktop.

---

## 4. Data Sources & Data Understanding

- **Source File:** [`data/HRDataset.xlsx`](data/HRDataset.xlsx)
- **Origin / License:** Synthetic HR dataset commonly used for educational HR analytics (explicitly noted as fictive/synthetic in the report's Disclaimer modal; original public URL not documented in project files).
- **Period Covered:** Worksheet `Employee` carries header `"Data as of Jan 2025"`; observed `DateofHire` spans `2006-09-01` to `2018-09-07`, and `DateofTermination` spans `2010-08-30` to `2018-10-11`.

### Workbook Sheets & Record Counts

| Worksheet | Header Offset | Rows (Data) | Columns | Role in Model |
| :--- | :--- | :---: | :---: | :--- |
| `Employee` | Row 3 (2 title rows above) | 298 | 20 | Primary historical employee fact/profile records |
| `EmployeeNew` | Row 1 | 13 | 20 | Incremental new employee records (all `Active`) |
| `Position` | Row 2 (1 title row above) | 30 | 3 | Job position dimension (`PositionID` → `DeptID`) |
| `Department` | Row 2 (1 title row above) | 6 | 2 | Department lookup (`DeptID`, `Department`) |
| `MaritalStatus` | Row 2 (1 title row above) | 5 | 2 | Marital status lookup (`MaritalStatusID`, `MaritalDesc`) |
| `Performance` | Row 2 (1 title row above) | 4 | 2 | Performance tier lookup (`PerfScoreID`, `PerformanceScore`) |
| `Manager` | Row 1 | 23 | 2 | Manager lookup (`ManagerID`, `ManagerName`; 21 unique names) |

### Data Dictionary (Combined `Employee` + `EmployeeNew` Schema: 311 Records)

| Column | Type / Format in Raw Excel | Nulls (of 311) | Description & Observed Values |
| :--- | :--- | :---: | :--- |
| `EmployeeID` / `Employee` | Int (`EmployeeNew`) / Composite `"ID-Name"` (`Employee`) | 0 | Unique employee identifier (`EmployeeID` has 311 unique values across both sheets with 0 overlap) |
| `ManagerID` | Integer (FK → `Manager`) | 0 | Foreign key to reporting manager (100% referential match) |
| `PositionID` | Integer (FK → `Position`) | 0 | Foreign key to role and department (30 distinct positions; 100% match) |
| `MaritalStatusID` | Integer (FK → `MaritalStatus`) | 0 | Values `0–4`: `Single`, `Married`, `Divorced`, `Separated`, `Widowed` |
| `PerformanceScoreID` | Integer (FK → `Performance`) | 0 | Values `1–4`: `Not To Keep`, `Needs Improvement`, `Fully Meets`, `Exceeds` |
| `Location` | Text (`Employee` only) | N/A in `EmployeeNew` | US State abbreviation (264 `MA`, 6 `CT`, and 28 across 26 other states) |
| `Birthday` | Mixed Excel Date & `MM/DD/YY` text | 0 | Birthdates; spans `1951-02-01` to `1992-08-17` (when 2-digit years are mapped to `19xx`) |
| `Gender` | `'F'` / `'M '` (`Employee`) & `'Female'` / `'Male'` (`EmployeeNew`) | 0 | Standardized to `Female` (176) and `Male` (135) |
| `CitizenDesc` | Text | 0 | Citizenship status |
| `RaceDesc` | Text | 0 | Employee ethnicity/race description |
| `DateofHire` | Mixed Excel Date & `M/D/YYYY` text | 0 | Hire date (`2006-09-01` to `2018-09-07`) |
| `RecruitmentSource` | Text | 0 | 9 sourcing channels (e.g., `Indeed`, `LinkedIn`, `Google Search`, `Employee Referral`) |
| `EmploymentStatus` | Text | 0 | `Active` (207), `Voluntarily Terminated` (88), `Terminated for Cause` (16) |
| `Termination` | `0`/`1` (`Employee`) & `'No'` (`EmployeeNew`) | 0 | Binary/text termination flag (`Yes`: 104, `No`: 207) |
| `DateofTermination` | Mixed Excel Date & `M/D/YYYY` text | 207 | Populated only for the 104 terminated employees (`2010-08-30` to `2018-10-11`) |
| `TerminationReason` | Text | 207 | Populated for terminated staff (17 distinct reasons) |
| `Salary` | Numeric | 0 | Annual salary (`$45,046` to `$250,000`; Mean `$69,020.68`; Median `$62,810.00`) |
| `EngagementScore` | Decimal | 0 | Employee engagement rating (Mean `4.11`) |
| `SatisfactionScore` | Integer / Decimal | 0 | Employee satisfaction rating (Mean `3.89`) |
| `AbsenceDays` | Integer | 0 | Recorded absence days (`1` to `20`; Total `3,184`; Mean `10.24`) |

### Model Tables Observed in Power BI (`DiagramLayout`)

The Power BI semantic model contains **8 tables**:
- Fact/Entity table: `Employee` (combining `Employee` + `EmployeeNew`, plus engineered fields `Age Category`, `Retention Risk`, `Cost per Absence`, and denormalized helper attributes such as `Position`, `Performance`, `MaritalStatus`)
- Dimension tables: `Department`, `Position`, `Manager`, `MaritalStatus`, `Performance`
- Utility / Presentation tables: `Measure` (centralized DAX measures) and `Dimension` (Field Parameter for dynamic demographic slicing)

---

## 5. Exploratory Data Analysis (EDA)

Auditing `data/HRDataset.xlsx` across all 311 combined records reveals the key distributions and relationships underlying the dashboard visuals:

### 5.1 Univariate & Workforce Baseline Analysis
- **Headcount & Status:** Out of **311 total employees**, **207 (66.56%)** are `Active` and **104 (33.44%)** are `Terminated` (**88** voluntarily terminated; **16** terminated for cause).
- **Compensation:** Total payroll across the dataset is **$21,465,433** (Mean: **$69,020.68**, Median: **$62,810.00**, Range: **$45,046–$250,000**), indicating right-skewness driven by senior/technical and executive roles.
- **Sentiment & Attendance:** Average Satisfaction Score is **3.89**, average Engagement Score is **4.11**, and total recorded absence is **3,184 days** (Mean: **10.24 days/employee**, Range: **1–20**).
- **Demographics:** **176 Female (56.59%)** and **135 Male (43.41%)** employees. Corrected birthdates span **1951–1992** (approx. **32.4 to 73.9 years**, average **45.9 years** as of Jan 2025).

### 5.2 Departmental & Organizational Distribution
- **Headcount Concentration:** `Production` accounts for **209 of 311 employees (67.20%)**, followed by `IT/IS` (**50**), `Sales` (**31**), `Admin Offices` (**10**), `Software Engineering` (**10**), and `Executive Office` (**1**).
- **Manager Span & Absence Volume:** Top managers by total absence days include `Kelley Spirea` (250 days across 22 staff), `Webster Butler` (249 days across 21 staff), `Michael Albert` (240 days across 22 staff), and `Kissy Sullivan` (233 days across 22 staff).

### 5.3 Bivariate & Attrition Analysis
- **Turnover by Department:** `Production` has both the largest headcount and highest turnover at **39.71%** (83 of 209), compared to **20.00%** in `IT/IS` (10 of 50) and **16.13%** in `Sales` (5 of 31). `Admin Offices` and `Software Engineering` each have **30.00%** (3 of 10).
- **Turnover by Gender:** Turnover rates are similar between `Female` (**34.09%**, 60/176) and `Male` (**32.59%**, 44/135), while average salary is **$67,786.73** for Female and **$70,629.40** for Male employees (unadjusted for role mix).
- **Turnover by Recruitment Source:** High-volume channels `Indeed` (**87** hires, **24.14%** turnover) and `LinkedIn` (**76** hires, **23.68%** turnover) show substantially lower attrition than `Google Search` (**49** hires, **61.22%** turnover), `Diversity Job Fair` (**29** hires, **55.17%**), and `CareerBuilder` (**23** hires, **47.83%**). `Employee Referral` (**31** hires, **16.13%**) and `Website` (**13** hires, **7.69%**) show the lowest turnover among multi-hire channels.
- **Performance vs. Engagement & Attrition:** Employees rated `Needs Improvement` (`n=18`) average **2.99** engagement and **55.56%** turnover (10/18), and `Not To Keep` (`n=13`) average **2.40** engagement and **30.77%** turnover (4/13), whereas `Exceeds` (`n=37`) averages **4.48** engagement and **21.62%** turnover (8/37).
- **Linear Correlation Check:** Pairwise Pearson correlations among numeric variables (`Salary`, `EngagementScore`, `SatisfactionScore`, `AbsenceDays`) are weak (`|r| <= 0.19`), with the strongest linear pair being `EngagementScore` vs. `SatisfactionScore` (**r = 0.1871**).

---

## 6. Data Cleaning & Preprocessing

Comparing the raw worksheets in `data/HRDataset.xlsx` against the resulting semantic model (`DiagramLayout` and PBIR `visual.json` projections) highlights the following data quality issues and transformations:

| Original Data Issue (Observed in Excel) | Action / Standardization | Business & Technical Rationale | Impact on Dataset |
| :--- | :--- | :--- | :--- |
| **Title banner rows above headers** in `Employee` (2 rows), `Position`, `Department`, `MaritalStatus`, `Performance` (1 row each) | Promoted actual header rows after skipping metadata rows | Prevents header corruption and ensures clean column typing on import | Clean tabular schemas across all lookup and fact tables |
| **Split employee sources** (`Employee`: 298 rows vs. `EmployeeNew`: 13 rows) with mismatched schemas (`Employee` composite vs. `EmployeeID` + `EmployeeName`; `Location` absent in `EmployeeNew`) | Split `"ID-Name"` composite field and appended `EmployeeNew` into a unified `Employee` model table | Consolidates historical and new-hire cohorts into a single source of truth | Unified **311** non-overlapping employee records (`EmployeeNew` no longer separate in model) |
| **Inconsistent categorical encoding** (`Gender`: `'M '` with trailing space / `'F'` vs. `'Male'` / `'Female'`; `Termination`: `0`/`1` vs. `'No'`; `Department`: `'Production       '` trailing spaces) | Trimmed whitespace and standardized `Gender` (`Male`/`Female`) and `Termination` (`Yes`/`No`, confirmed by PBIR visual filters) | Prevents split categories in slicers, donut charts, and KPI filters | Accurate grouping across all gender, department, and status visuals |
| **Mixed date types & 2-digit year strings** (`Birthday`: 169 strings like `'08/26/80'` mixed with `datetime`; `DateofHire`: 138 text dates; `DateofTermination`: 58 text dates) | Parsed mixed date formats into unified Date types | Required for accurate `Avg. Age`, `Age Category`, and `Avg. Tenure` calculations | Consistent age and tenure computation *(see [Limitations](#12-limitations--future-improvements) on 2-digit year century risk)* |
| **Nulls & placeholder values in `TerminationReason`** (207 nulls for active staff) | Visual-level filter excludes `null` and `'NA-StillEmployed'` in *Departure Reason* chart | Prevents active employees from distorting departure driver rankings | Isolates the **104** terminated records for attrition root-cause analysis |
| **Missing analytical segmentation fields** | Derived `Age Category`, `Retention Risk` (`High`, etc.), and `Cost per Absence` on `Employee` | Translates raw attributes into executive risk tiers and financial exposure metrics | Enables Page 3 (*Stakeholder Insights*) risk & cost analysis |

> **Audit Transparency:** Because Power Query M scripts and DAX expressions inside the `DataModel` binary could not be decompressed directly, the exact M steps and DAX formulas are inferred from comparing the verified raw Excel schema against the verified PBIR model tables/columns (`DiagramLayout`, `visual.json`).

---

## 7. Analytical Methodology

The project follows a structured **BI Semantic Modeling & Progressive Disclosure** workflow rather than ad-hoc scripting:

1. **Relational Star/Snowflake Modeling (Power BI):**
   - `Employee` serves as the central entity table linked via integer keys (`ManagerID`, `PositionID`, `MaritalStatusID`, `PerformanceScoreID`) and `Position` → `Department` (`DeptID`).
   - All core KPIs are decoupled into a dedicated `Measure` table (`Total Employees`, `Employee Turnover Rate`, `Avg. Absenteeism Rate`, `Total Salary Expenses`, `Avg. Satisfaction Score`, `Avg. Engagement Score`, `Avg. Tenure`, `Avg. Age`).
2. **Dynamic Parameterization:**
   - A `Dimension` Field Parameter (`Demographics`) allows users to dynamically switch row groupings in the *Workforce Metrics Overview by Dimension* matrix across 7 demographic cuts from a single tile slicer (`p1_slc_dim`).
3. **Three-Tier Analytical Storytelling:**
   - **Tier 1 — Executive Summary:** Macro KPIs, demographic profile, hiring channels, and departmental turnover.
   - **Tier 2 — Workforce Database:** Granular employee-level audit matrix for operational verification and HR lookup.
   - **Tier 3 — Stakeholder Insights:** Risk-weighted segmentation (`Retention Risk`), department risk matrix (Satisfaction vs. Turnover scatter), manager-level absence cost exposure, and an actionable *Priority Retention Watchlist*.

---

## 8. Data Visualization & Dashboard

The Power BI report ([`report/K53-Dang Minh Phat.pbix`](report/K53-Dang%20Minh%20Phat.pbix)) is built on a `1920 x 1080` (`FitToPage`) canvas using the **PBIR** report definition format and supports 3 interchangeable JSON themes stored in `assets/themes/`:
- `Theme1.json`: **Mint Emerald HR Analytics** (currently active in `report.json`)
- `Theme2.json`: **Slate Steel Workforce Directory**
- `Theme3.json`: **Executive Sapphire & Amber**

### Page 1: Executive Summary
- **Objectives:** Deliver an at-a-glance health check of workforce scale, compensation, sentiment, demographics, and attrition.
- **KPI Cards (7):** `Total Employees`, `Employee Turnover Rate`, `Avg. Absenteeism Rate`, `Total Salary Expenses`, `Avg. Satisfaction Score`, `Avg. Tenure`, `Avg. Age`.
- **Visualizations:**
  - *Age Distribution* (bar chart with drill-down from `Age Category` to `Department`)
  - *Gender Distribution* (donut chart with center icon & turnover rate tooltip)
  - *Departure Reason* (horizontal bar chart filtered to terminated staff)
  - *Top Recruitment Sources* (funnel chart with engagement & tenure tooltips)
  - *Turnover Rate by Department* (clustered column chart)
  - *Workforce Metrics Overview by Dimension* (multi-metric matrix driven by the 7-option `Demographics` field parameter slicer)
- **Interactions:** Slicers for `Department`, `Manager Name`, `Performance Score`, and `Demographics`; Page Navigator (`p1_nav`); interactive Info/Disclaimer popup controlled by bookmarks (`bm_show_disclaimer` / `bm_hide_disclaimer`).

### Page 2: Workforce Database
- **Objectives:** Provide HR analysts and managers an auditable, searchable directory of individual employee records.
- **Visualizations:** *Global Employee Directory & Metrics Audit* matrix displaying `Salary`, `Tenure (Yrs)`, `Position`, `Absence Rate`, `Satisfaction`, `Recruitment Source`, `Gender`, `Marital Status`, `Performance`, `Retention Risk`, `Ethnicity`, and `Status` per `EmployeeName`.
- **Interactions:** Slicers for `Department`, `Employee Name`, `Manager Name`, and `Performance Score`.

### Page 3: Stakeholder Insights (*Stakeholder Brief: Retention Risk & Cost Exposure*)
- **Objectives:** Translate HR metrics into retention risk prioritization and financial/absence exposure for executive stakeholders.
- **KPI Cards (6):** `Active Workforce` (`Termination = "No"`), `Departed Staff` (`Termination = "Yes"`), `High Retention Risk` (`Retention Risk = "High"`), `Avg. Engagement`, `Total Absence Days`, `Est. Absence Cost`.
- **Visualizations:**
  - *Department Risk Matrix: Satisfaction vs. Turnover* (scatter chart sized by `Total Employees` with `Total Salary Expenses` & `Avg. Engagement Score` tooltips)
  - *Retention Risk Distribution by Department* (100% stacked bar chart)
  - *Payroll Exposure by Retention Risk Tier* (clustered column chart with headcount, turnover, and absence cost tooltips)
  - *Absence Cost Exposure by Manager* (bar chart ranked by `Est. Absence Cost`)
  - *Priority Retention Watchlist (High-Risk Employees)* (pivot table filtered to `Retention Risk = "High"`)
- **Interactions:** Slicers for `Department`, `Manager Name`, and `Performance Score`.

> **Dashboard Screenshots:** No exported dashboard PNG screenshots are currently committed in the repository. *(See [Recommendations Before Publishing](#missing-items--pre-publish-checklist) in the audit summary for suggested screenshot additions.)*

---

## 9. Key Insights & Findings

All numerical findings below are directly verified from [`data/HRDataset.xlsx`](data/HRDataset.xlsx) (311 combined records):

### Insight 1: Attrition Is Heavily Concentrated in Production Operations
- **Finding:** `Production` drives nearly **80%** of all company departures and exhibits the highest departmental turnover rate.
- **Evidence:** `Production` employs **209 of 311 staff (67.20%)** and accounts for **83 of 104 terminations (79.81%)**, resulting in a **39.71%** turnover rate — nearly double `IT/IS` (**20.00%**, 10/50) and more than double `Sales` (**16.13%**, 5/31). `Production` also carries the lowest average salary (**$59,953.55** vs. **$97,064.64** in `IT/IS`).
- **Interpretation:** Operational retention risk is disproportionately concentrated in front-line manufacturing/production roles rather than evenly spread across the business.
- **Business Implication:** Company-wide retention initiatives will underperform unless tailored specifically to `Production` working conditions, compensation competitiveness, and shift/attendance pressures.

### Insight 2: Voluntary Departures & Compensation/Satisfaction Issues Dominate Exits
- **Finding:** Over **84%** of terminations are voluntary, led by career progression, dissatisfaction, and pay-related reasons.
- **Evidence:** Of the **104** terminated employees, **88 (84.62%)** were `Voluntarily Terminated` and **16 (15.38%)** were `Terminated for Cause`. Top recorded exit reasons are `Another position` (**20**), `unhappy` (**14**), `more money` (**11**), `career change` (**9**), and `hours` (**8**) — totaling **62 of 104 exits (59.62%)**.
- **Interpretation:** Most departures reflect preventable pull/push factors (external opportunities, pay, schedule hours, workplace satisfaction) rather than involuntary performance or misconduct dismissals.
- **Business Implication:** Improving manager check-ins, scheduling flexibility, and pay benchmarking could address the largest controllable share of attrition.

### Insight 3: Recruitment Channel Mix Strongly Correlates with Turnover Disparities
- **Finding:** Several high-volume recruitment channels suffer extreme attrition compared to referral and direct sources.
- **Evidence:** `Google Search` (**49** hires) has a **61.22%** turnover rate (30 exits), `Diversity Job Fair` (**29** hires) has **55.17%** (16 exits), and `CareerBuilder` (**23** hires) has **47.83%** (11 exits). Conversely, `Indeed` (**87** hires, **24.14%**), `LinkedIn` (**76** hires, **23.68%**), `Employee Referral` (**31** hires, **16.13%**), and `Website` (**13** hires, **7.69%**) retain staff far better.
- **Interpretation:** Sourcing channels appear to differ substantially in candidate-role fit or expectation alignment, though department mix (e.g., Production vs. IT hiring per channel) may also play a confounding role.
- **Business Implication:** Recruiting budgets and screening efforts should be audited by channel-department pairing before scaling spend on high-attrition sources.

### Insight 4: Low Performance Aligns with Sharp Drops in Engagement and High Turnover in the "Needs Improvement" Tier
- **Finding:** Engagement falls sharply below average in lower performance tiers, with `Needs Improvement` showing the highest attrition.
- **Evidence:** `Exceeds` (`n=37`) averages **4.48** engagement and **21.62%** turnover, and `Fully Meets` (`n=243`) averages **4.23** engagement and **33.74%** turnover. In contrast, `Needs Improvement` (`n=18`) drops to **2.99** engagement with **55.56%** turnover (10/18) and the highest average absence (**11.33 days**), while `Not To Keep` (`n=13`) averages **2.40** engagement.
- **Interpretation:** Disengagement and elevated absence appear to co-occur with performance struggles, though directionality (whether low engagement drives poor performance or vice versa) cannot be established from cross-sectional data alone.
- **Business Implication:** Early coaching and structured performance-support plans for `Needs Improvement` staff may recover productivity or reduce disruptive unplanned exits.

### Insight 5: Absence Volume Is Distributed Across Teams Rather Than Driven by One Single Linear Factor
- **Finding:** Absence days total **3,184** across the workforce (mean **10.24 days**), and top managers oversee roughly **192–250 absence days** each, yet pairwise linear correlations with salary, satisfaction, and engagement are near zero.
- **Evidence:** Linear correlation coefficients between `AbsenceDays` and `Salary` (`r = 0.0824`), `SatisfactionScore` (`r = 0.0752`), and `EngagementScore` (`r = -0.0088`) are negligible. Managers with the highest cumulative absence days include `Kelley Spirea` (**250 days**, 22 staff), `Webster Butler` (**249 days**, 21 staff), `Michael Albert` (**240 days**, 22 staff), and `Kissy Sullivan` (**233 days**, 22 staff).
- **Interpretation:** Absence exposure at the manager level reflects team headcount size (21–22 direct reports, primarily in Production) and localized operational patterns rather than a simple linear relationship with pay or survey scores.
- **Business Implication:** Monitoring absence cost exposure at the manager and individual watchlist level (as implemented on Page 3) is more actionable than relying on aggregate satisfaction scores to predict absenteeism.

---

## 10. Business Recommendations

1. **Launch a Targeted Retention Review in `Production`:**
   - *Supporting Finding:* `Production` accounts for **79.81%** of all terminations (**39.71%** turnover) and the lowest mean salary (**$59,953.55**).
   - *Action & Validation:* Conduct market compensation benchmarking for `Production Technician I/II` roles and structured stay-interviews focusing on shift `hours` and pay expectations. Pilot changes in high-attrition Production teams first and track 6-month retention changes.
2. **Rebalance Recruitment Channel Mix & Validate Role Confounding:**
   - *Supporting Finding:* `Google Search` (**61.22%**) and `Diversity Job Fair` (**55.17%**) show 2–3x higher turnover than `Indeed` (**24.14%**), `LinkedIn` (**23.68%**), and `Employee Referral` (**16.13%**).
   - *Action & Validation:* Before cutting channels, cross-tabulate recruitment source by department/position to separate channel quality from role-level turnover (e.g., Production hiring). Expand structured employee referral incentives where appropriate.
3. **Establish Early-Intervention Coaching for `Needs Improvement` Staff:**
   - *Supporting Finding:* `Needs Improvement` employees show **55.56%** turnover, **2.99** engagement, and **11.33** average absence days.
   - *Action & Validation:* Use Page 3's *Priority Retention Watchlist* to trigger manager 1-on-1 check-ins and targeted development plans for active high-risk employees before dissatisfaction turns into resignation.
4. **Standardize HR Data Governance at Source:**
   - *Supporting Finding:* Duplicate `ManagerID` mappings (`Brandon R. LeBlanc`: IDs `1` & `3`; `Michael Albert`: IDs `22` & `30`), mixed date formats with 2-digit years, trailing spaces, and inconsistent `Gender`/`Termination` schemas exist in `HRDataset.xlsx`.
   - *Action & Validation:* Enforce data validation rules in HR intake templates (ISO `YYYY-MM-DD` dates, controlled picklists, unique `ManagerID` keys) to prevent silent date-century or aggregation errors.

---

## 11. Conclusion

This project delivers an end-to-end HR Business Intelligence solution that transforms fragmented, multi-sheet Excel data (**311** employees across 7 sheets) into a structured Power BI semantic model and a three-page executive dashboard. It successfully answers key leadership questions around workforce composition, departmental turnover (**39.71%** in `Production` vs. **33.44%** overall), voluntary departure drivers (**84.62%** voluntary exits), recruitment channel retention disparities (**7.69%–61.22%**), and manager/payroll risk exposure—packaged with clean multi-theme visual design for portfolio and stakeholder presentation.

---

## 12. Limitations & Future Improvements

- **Synthetic Dataset & Missing Temporal Snapshots:** The dataset is synthetic and lacks longitudinal monthly/annual snapshots of satisfaction, engagement, salary changes, and absence records, limiting causal inference and time-series trend forecasting.
- **Two-Digit Year Parsing Risk in Raw `Birthday` Data:** **169 of 311** `Birthday` entries in `HRDataset.xlsx` are stored as `MM/DD/YY` text strings (e.g., `'08/26/80'`, `'04/17/66'`). Depending on parser/locale pivot rules (e.g., `1930–2029` vs. `1969` cutoff), older birth years can misparse into `20xx` unless explicitly adjusted.
- **Duplicate Manager Names with Multiple IDs:** In the `Manager` sheet, `Brandon R. LeBlanc` (`ManagerID` 1 and 3) and `Michael Albert` (`ManagerID` 22 and 30) each have two IDs, which requires care when reporting at `ManagerID` vs. `ManagerName` grain.
- **Unobserved `Location` in `EmployeeNew`:** The 13 records in `EmployeeNew` omit the `Location` state column present in `Employee`.
- **Inaccessible Binary `DataModel` in Audit:** Because `.pbix` stores the semantic model (`DataModel`) in `Xpress9`-compressed binary format rather than plain-text `.pbip`/TMDL files, exact DAX measure formulas and Power Query M transformations cannot be version-controlled or diffed on GitHub.
- **Future Improvements:**
  1. Export the report to **Power BI Project (`.pbip`) with TMDL** so DAX measures, relationships, and Power Query M scripts are plain-text and Git-diffable.
  2. Add a dedicated **Date Calendar** table to analyze hiring cohorts, seasonal attrition, and monthly turnover trends.
  3. Add exported dashboard screenshots under `docs/images/` for visual preview directly on GitHub.

---

## 13. Tools & Technologies

| Category | Tool / Technology | Purpose in Project |
| :--- | :--- | :--- |
| **Business Intelligence** | Power BI Desktop (PBIR v3.5) | Semantic modeling, interactive multi-page report, bookmarks, field parameters |
| **ETL & Calculations** | Power Query & DAX *(inside `.pbix`)* | Multi-sheet ingestion, schema standardization, `Measure` table & calculated columns |
| **Data Source** | Microsoft Excel (`.xlsx`) | Multi-sheet raw HR workbook (`HRDataset.xlsx`) |
| **UI & Styling** | Power BI JSON Custom Themes & PNG Icons | Multi-theme color/typography specifications (`Theme1`–`Theme3`) and KPI iconography |

---

## 14. Repository Structure

```text
.
├── assets/
│   ├── icons/
│   │   ├── theme1/          # 10 PNG icons for Theme 1 KPIs, info button, and gender visual
│   │   └── theme3/          # 6 PNG icons for Theme 3 stakeholder KPI cards
│   └── themes/
│       ├── Theme1.json      # Mint Emerald HR Analytics (active report theme)
│       ├── Theme2.json      # Slate Steel Workforce Directory
│       └── Theme3.json      # Executive Sapphire & Amber
├── data/
│   └── HRDataset.xlsx       # Source HR workbook (7 sheets, 311 combined employee records)
├── report/
│   └── K53-Dang Minh Phat.pbix  # Power BI Desktop report (PBIR format + embedded DataModel)
├── .gitignore               # Ignores .pbi local/cache files, Office lock files, OS/IDE clutter
└── README.md                # Project & analytical documentation
```

---

## 15. Installation & Reproducibility

### Prerequisites
- **Microsoft Power BI Desktop** (recommended: Dec 2026 release or newer supporting PBIR / `Fluent2-CY26SU11` base theme).
- **Microsoft Excel** (optional, to inspect `data/HRDataset.xlsx`).

### Opening & Refreshing the Report
1. Clone this repository:
   ```bash
   git clone <your-repository-url>
   cd <repository-folder>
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
