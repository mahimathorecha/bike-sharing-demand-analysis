# 🚲 Bike Sharing Demand Analysis
**NextHikes IT Solutions | Submitted: 25th May 2026**

---

## 📌 Project Overview

This project analyzes bike-sharing data to understand how **weather conditions**, **time of day**, **holidays**, and **user types** affect bike rental demand. Using Microsoft Excel, the project covers data cleaning, merging, visualization, advanced analysis, and full automation via VBA macros.

> "Organized data leads to better decisions faster."

---

## 📁 Repository Structure

```
bike-sharing-demand-analysis/
│
├── data/                                        ← Raw datasets
│   ├── dataset_1.csv                            (hourly bike rental records)
│   ├── dataset_2.xlsx                           (weather data)
│   └── dataset_3.csv                            (holiday & season data)
│
├── Excel_Macro-Enabled_Workbook_xlsm.xlsm       ← Main analysis workbook
│   ├── Sheet: Raw_Data                          (merged + original data)
│   ├── Sheet: Cleaned_Data                      (after cleaning macros)
│   ├── Sheet: AutoReport                        (auto-generated summary)
│   └── Sheet: Dashboard                         (interactive charts & slicers)
│
├── VBA_Macros.txt                               ← All VBA automation code
├── Bike_Analysis_Summary.docx                   ← Final summary report (≤10 pages)
├── Project_1_nexthikes.pdf                      ← Original project brief
└── README.md                                    ← This file
```

---

## 📊 Project Tasks Completed

### 1. Excel Foundations & Data Handling
- Navigated Excel interface with shortcuts
- Entered, sorted, and filtered data accurately
- Applied `SUM`, `AVERAGE`, `COUNT`, `LEFT`, `RIGHT`, `LEN` formulas
- Applied conditional formatting for demand highlighting

### 2. Data Loading, Merging & Cleaning
- Imported all three datasets
- Merged on common keys: `instant`, `dteday`, `hr`
- Used **Power Query** and **VLOOKUP / INDEX-MATCH** for joining
- Removed duplicates, handled missing values, corrected data types

### 3. Conditional Logic & Lookup Functions
- Used `IF` statements to classify weekday vs weekend
- Applied `VLOOKUP`, `INDEX`, `MATCH` to link tables

### 4. Advanced Data Analysis
- Created **Pivot Tables** and **Pivot Charts** for demand by time, weather, user type
- Used `COUNTIF`, `SUMIF`, `STDEV`, `CORREL` for statistics
- Grouped and aggregated data with calculated fields

### 5. Data Visualization & Business Intelligence
- Built **interactive dashboards** with line charts, bar charts, and heatmaps
- Added **Slicers** and **Timelines** for dynamic filtering
- Used **Forecast Sheet** and anomaly detection tools

### 6. Automation with VBA Macros
Three macros were written and tested (see `VBA_Macros.txt`):

| Macro | Purpose |
|-------|---------|
| `Auto_CleanData` | Removes zero-rental and blank rows from `Raw_Data` |
| `GenerateSummaryReport` | Creates hourly `AVERAGEIF` / `SUMIF` report in `AutoReport` sheet |
| `ApplyConditionalFormatting` | Colors `Total Rentals` column: 🟢 High / 🟡 Moderate / 🔴 Low |

### 7. Final Automated Report
- Combined all skills into a fully automated reporting workflow
- Dashboard auto-updates when new data is loaded
- AI-powered Forecast Sheet for trend prediction

---

## 🤖 VBA Macros — Quick Reference

### How to Run
1. Open `Excel_Macro-Enabled_Workbook_xlsm.xlsm`
2. Press `Alt + F8` → Select macro name → Click **Run**

### Macro Details

#### `Auto_CleanData`
Scans the `Raw_Data` sheet and deletes any row where **Total Rentals (column Q) = 0 or blank**.
Loops backwards to safely delete without skipping rows.

#### `GenerateSummaryReport`
Auto-creates a new `AutoReport` sheet with hour-by-hour summaries (hours 0–23):
- Average rentals per hour (`AVERAGEIF`)
- Total rentals per hour (`SUMIF`)
- Count of records per hour (`COUNTIF`)

#### `ApplyConditionalFormatting`
Applies color-coded formatting to the `Total Rentals` column in `Cleaned_Data`:
- 🟢 **Green** → > 200 rentals (High demand)
- 🟡 **Yellow** → 100–200 rentals (Moderate demand)
- 🔴 **Red** → < 100 rentals (Low demand)

---

## 📈 Key Findings

- **Peak rental hours:** 8 AM and 5–6 PM (commuter patterns)
- **Weather impact:** Clear weather drives 3× more rentals than rainy conditions
- **Seasonal trends:** Summer and Fall show highest demand
- **User split:** Registered users account for ~80% of total rentals
- **Weekend pattern:** Casual users spike on weekends; registered users drop slightly

---

## ⚙️ How to Use This Project

1. **Download** all files from this repository
2. **Open** `Excel_Macro-Enabled_Workbook_xlsm.xlsm` in Microsoft Excel
3. **Enable macros** when prompted
4. Go to **Developer tab → Macros** to run any of the 3 VBA macros
5. View the **Dashboard** sheet for interactive visualizations
6. Read `Bike_Analysis_Summary.docx` for full methodology and recommendations

> ⚠️ **Note:** The workbook must be saved as `.xlsm` (macro-enabled) for VBA to work. If you see `.xlsx`, re-save via *File → Save As → Excel Macro-Enabled Workbook (.xlsm)*.

---

## 🗂️ Dataset Description

| Column | Description |
|--------|-------------|
| `instant` | Record index |
| `dteday` | Date |
| `hr` | Hour (0–23) |
| `season` | 1=Spring, 2=Summer, 3=Fall, 4=Winter |
| `holiday` | 1 if public holiday |
| `weekday` | Day of week (0=Sunday) |
| `weathersit` | 1=Clear, 2=Mist, 3=Light Rain, 4=Heavy Rain |
| `temp` | Normalized temperature |
| `hum` | Normalized humidity |
| `windspeed` | Normalized wind speed |
| `casual` | Casual user rentals |
| `registered` | Registered user rentals |
| `cnt` | Total rentals (casual + registered) |

---

## 🛠️ Tools & Technologies

![Excel](https://img.shields.io/badge/Microsoft_Excel-217346?style=flat&logo=microsoft-excel&logoColor=white)
![VBA](https://img.shields.io/badge/VBA-Automation-blue)
![Power Query](https://img.shields.io/badge/Power_Query-Data_Cleaning-orange)

- Microsoft Excel (Office 365 / 2019+)
- VBA (Visual Basic for Applications)
- Power Query
- Excel Forecast Sheet (AI-powered)

---

## 👤 Author

**NextHikes IT Solutions**
Submission Deadline: **25th May 2026**

---

## 📄 License

This project is submitted as part of an academic/training program. All rights reserved © NextHikes IT Solutions 2026.
