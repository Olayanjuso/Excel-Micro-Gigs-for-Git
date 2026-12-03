# 📊 Interactive HR & Payroll KPI Dashboard
### Power Query + Power Pivot + DAX | Executive HR Analytics in Excel

> ▶️ **Watch Demo:** [Watch 2-Minute Video Walkthrough on YouTube](https://youtu.be/zvzmMB0dE2E)

![Excel](https://img.shields.io/badge/Excel-2021%2B-217346?style=flat-square&logo=microsoft-excel&logoColor=white)
![Power Query](https://img.shields.io/badge/Power_Query-ETL-F2C811?style=flat-square)
![Power Pivot](https://img.shields.io/badge/Power_Pivot-Data_Model-0F2A44?style=flat-square)
![DAX](https://img.shields.io/badge/DAX-Measures-0078D4?style=flat-square)
![HR Analytics](https://img.shields.io/badge/HR-Payroll_KPI-2ECC71?style=flat-square)
![Status](https://img.shields.io/badge/Status-Complete-2ECC71?style=flat-square)

> An executive-ready, single-page **HR & Payroll Analytics Dashboard** built in Microsoft Excel using **Power Query**, **Power Pivot (Data Model)**, and **DAX Measures**. Analyze a 1,000-employee roster by **Department** and **Employment Type** with a single click, without exposing raw tables or clutter.

![Client Brief and Scenario](Images/01_client_brief.png)

---

## Table of Contents

- [Business Problem & Project Brief](#-business-problem--project-brief)
- [Executive Dashboard Preview](#-executive-dashboard-preview)
- [Technical Architecture & ETL Pipeline](#-technical-architecture--etl-pipeline)
- [How to Use This Workbook](#-how-to-use-this-workbook)
- [Project Structure](#-project-structure)
- [Tools & Skills Demonstrated](#-tools--skills-demonstrated)

---

## 🎯 Business Problem & Project Brief

An operations manager needed to present company headcount and payroll budget allocations to senior executives using a flat 1,000-row HR export containing employee IDs, names, departments, base salaries, employment types, and hire dates.

**Key Deliverables:**
- **Automated Data Cleaning:** Standardize messy text casing, trim trailing spaces, and enforce strict data types before analysis.
- **Benchmark vs. Filtered Visibility:** Display **company-wide static totals** alongside **dynamic slicer-filtered KPIs** so executives never lose macro context when drilling down.
- **Smart Slicer Architecture:** Prevent charts from collapsing into single-bar views by selectively disconnecting redundant slicer-to-chart links.

---

## 🖥️ Executive Dashboard Preview

> Shown below unfiltered: **1,000 employees** | **$100,030,844 total payroll** | **$100,031 average salary**.
> After adding 7 new employees in the demo: **1,007 employees** | **$100,803,842 total payroll** | **$100,103 average salary**.

![HR & Payroll KPI Dashboard](Images/05_dashboard.png)

### Key Dashboard Highlights

**Dual-State KPI Cards:**

| Card Type | Measures | Behaviour |
| :--- | :--- | :--- |
| Static Enterprise Benchmarks (`ALL` Context) | `Total Salary ($100,030,844)`, `Average Salary ($100,031)`, `Total Employee (1,000)` | Stay locked as permanent baselines |
| Dynamic Slicer Cards | `Filtered Salary`, `Filtered Ave Salary`, `Employee Count` | Recalculate instantly when slicers are clicked |

**Live Slicer Examples From Demo:**

| Filter Applied | Filtered Salary | Filtered Count | Filtered Avg Salary |
| :--- | :--- | :--- | :--- |
| Department = Engineering | $26,895,605 | 271 | $99,098 |
| Employment Type = Contractor | $7,194,041 | 72 | $99,926 |
| Employment Type = Part-Time | $5,952,410 | 59 | $100,888 |

**6 Interactive Visuals:**

| Group | Visuals |
| :--- | :--- |
| By Employment Type | Total Salary (Column), Average Salary (Column), Headcount Share (Pie Chart) |
| By Department | Total Salary (Bar), Employee Count (Column), Average Salary (Bar) |

---

## ⚙️ Technical Architecture & ETL Pipeline

This workbook uses a clean multi-layer separation:

```text
Employee_Raw_data → Power Query (Employee_data) → Power Pivot Data Model → Dashboard
```

### 1. Raw Data Source (`Employee_Raw_data`)
Structured 1,000-record master roster (`EMP-1000` to `EMP-1999`) covering 6 departments (*Engineering, Sales, Marketing, Finance, Operations, HR*) and 3 contract classifications (*Full-Time, Contractor, Part-Time*).

![Raw Employee Roster Table](Images/02_raw_employee_data.png)

| Column | Example | Notes |
| :--- | :--- | :--- |
| Employee ID | `EMP-1000` | Unique key |
| Full Name | `John Smith` | Cleaned in Power Query |
| Department | `Marketing` | 6 departments |
| Base_Salary | `$96,591` | Currency enforced |
| Employment_Type | `Full-Time` | 3 classifications |
| Hire date | `2021-03-15` | Date enforced |

### 2. Data Ingestion & Cleaning (`Power Query`)
The raw 1,000-row table (`Employee_Raw_data`) is ingested into Power Query (`Employee_data`) with automated transformation steps:

- **Text Standardization:** Applied `Trimmed Text` and `Capitalized Each Word` across employee names, departments, and employment types.
- **Type Enforcement:** Enforced currency formatting on `Base_Salary` and strict `Date` formatting on `Hire date`.

![Power Query ETL Pipeline](Images/03_pq_cleanup.png)

### 3. Data Modeling & DAX Measures (`Power Pivot`)
Loaded the cleaned query into the **Excel Data Model** and authored 6 custom DAX measures (alongside derived `Year` and `Month Name` columns) to power both static benchmarks and dynamic KPIs:

```dax
// Dynamic Measures (Respond to Slicers)
Filtered Total Salary   := SUM(Employee_data[Base_Salary])
Filtered Average Salary := AVERAGE(Employee_data[Base_Salary])
Filtered Employee Count := COUNTROWS(Employee_data)

// Static Enterprise Benchmarks (Ignore Slicers)
Total Salary         := CALCULATE(SUM(Employee_data[Base_Salary]), ALL(Employee_data))
Average Salary       := CALCULATE(AVERAGE(Employee_data[Base_Salary]), ALL(Employee_data))
Total Employee Count := CALCULATE(COUNTROWS(Employee_data), ALL(Employee_data))
```

![Power Pivot Data Model](Images/04_data_model.png)

| DAX Concept | Used For |
| :--- | :--- |
| `SUM` / `AVERAGE` / `COUNTROWS` | Dynamic KPIs |
| `CALCULATE` + `ALL` | Static benchmarks that ignore slicers |
| `Year` / `Month Name` | Derived date columns for future time analysis |

---

## 🚀 How to Use This Workbook

This is exactly how it works in the demo video.

### Step 1: Add New Employees
1. Copy your new employee rows from your source file (`Ctrl + C`). Keep the exact same 6 headers: `Employee_ID`, `Full_Name`, `Department`, `Base_Salary`, `Employment_Type`, `Hire_date`.
2. Go to the `Employee_Raw_data` tab.
3. Scroll to the bottom of the table.
4. Paste at the next empty row (`Ctrl + V`). The Excel Table will auto-expand.

In the demo: 7 new employees `EMP-2034` to `EMP-2040` were pasted, taking the roster from 1,000 to 1,007.

### Step 2: Refresh Pipeline
Navigate to **Data > Refresh All** (or press `Ctrl + Alt + F5`) to run Power Query transformations and update all DAX measures and Pivot Charts.

### Step 3: Filter Interactively
Use the **Department** and **Employment_Type** slicers at the top of the `Dashboard` tab to slice payroll and headcount metrics in real time.

| Quick Check | Where To Look |
| :--- | :--- |
| Company totals | `Dashboard` → Static KPI cards (top) |
| Filtered payroll | `Dashboard` → Dynamic KPI cards |
| By Employment Type | `Dashboard` → Column + Pie charts |
| By Department | `Dashboard` → Bar + Column charts |

---

## 📁 Project Structure

```text
Project 6 The Interactive HR & Payroll KPI Dashboard/
├── README.md
├── Interactive HR & Payroll KPI Dashboard.xlsx
Images/
    ├── 01_client_brief.png
    ├── 02_raw_employee_data.png
    ├── 03_pq_cleanup.png
    ├── 04_data_model.png
    └── 05_dashboard.png
```

| Sheet Order | Sheet Name | Purpose |
| :--- | :--- | :--- |
| 1 | `Start Here` | Instructions + Video Walkthrough + How To Use |
| 2 | `Employee_Raw_data` | Paste / Append raw HR roster |
| 3 | `Dashboard` | Single-page executive dashboard + slicers + 6 charts |

Power Query (`Employee_data`) and the Pivot Charts live inside the Data Model behind the `Dashboard`, so the workbook stays clean with only 3 visible tabs.

---

## 🛠️ Tools & Skills Demonstrated

| Tool | Use |
| :--- | :--- |
| Microsoft Excel 2021+ | Workbook + Pivot Charts + Slicers |
| Power Query (M) | Automated ETL, Text Trimming, Case Normalization, Data Typing |
| Power Pivot & DAX | `CALCULATE`, `ALL`, Aggregation Measures, Relational Data Modeling |
| Executive UI Design | Report Connections, Dual-State KPIs, Single-Page Layout |

---

## ✅ Key Features Summary

| Feature | Included |
| :--- | :--- |
| One-click Refresh | Yes |
| Automated Data Cleaning | Yes |
| Static vs. Filtered KPIs | Yes |
| Department + Employment Type Slicers | Yes |
| 6 Interactive Visuals | Yes |
| Smart Slicer Architecture | Yes |
| Executive-ready Single Page | Yes |
| No VBA / No Macros Needed | Yes |

---

## 🎥 Demo

> ▶️ **Watch Demo:** [Watch 2-Minute Video Walkthrough on YouTube](https://youtu.be/zvzmMB0dE2E)

---

## Author

Built for Operations Managers and HR Directors who need fast, clear, and executive-ready headcount and payroll insights without leaving Excel.