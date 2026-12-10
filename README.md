# Kevanshitank_ExcelDashboard
# 📊 Superstore Analyzer — Sales & Profit Analytics

<div align="center">

<img src="https://readme-typing-svg.demolab.com?font=Fira+Code&weight=700&size=28&duration=3000&pause=1000&color=2F80ED&center=true&vCenter=true&width=800&lines=Superstore+Analyzer+%E2%80%94+Sales+%26+Profit+Analytics;Data+Cleaning+%7C+Formulas+%7C+Pivot+Tables;Interactive+Excel+Business+Intelligence+Dashboard" alt="Typing SVG" />

<br/>

![Excel](https://img.shields.io/badge/Microsoft_Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![Data Analytics](https://img.shields.io/badge/Data_Analytics-Pivot_%26_Dashboard-0078D4?style=for-the-badge)
![Status](https://img.shields.io/badge/Project_Status-Completed-2EA44F?style=for-the-badge)
![Records](https://img.shields.io/badge/Dataset-9,994_Rows-orange?style=for-the-badge)

**An end-to-end Excel Data Analytics & Business Intelligence Project**

Data Cleaning | Formula Automation | Pivot Tables | Slicers | Dashboard

</div>

---

## 📊 Executive KPI Snapshot

| Metric | Value | Business Insight |
|:---|:---:|:---|
| 💰 **Total Sales** | **$2,297,200.86** | 9,994 order lines / 5,009 unique orders |
| 📈 **Total Profit** | **$286,397.02** | 12.47% profit margin |
| 🏷️ **Average Discount** | **15.62%** | High discounts hurt profit |
| 👥 **Active Customers** | **793** | Top 10 customers = 6.7% of sales |
| 🏆 **Top Region** | **West** | $725,457.82 sales |
| 📚 **Top Category** | **Technology** | $836,154.03 sales |

---

## 🗂️ Workbook Architecture

This project contains 4 structured worksheets:

1. **Data_Set** — Raw Superstore data (9,994 rows × 21 columns).
2. **Cleaned_Data** — Corrected dates, trimmed names and 5 automated formula columns.
3. **Pivot_Analysis** — 3 Pivot Tables, summary table and 5 charts.
4. **Dashboard** — KPI cards, 4 charts and slicers (Category, Region, Segment).

---

## ⚙️ Automation Layer

| Column | Feature | Formula |
|:---|:---|:---|
| V | Product Lookup | `=VLOOKUP(N2,$N$2:$Q$9995,4,FALSE)` |
| W | Profit Status | `=IF(U2>0,"Profit",IF(U2<0,"Loss","Break Even"))` |
| X | Sales Category | `=IF(R2>=500,"High",IF(R2>=100,"Medium","Low"))` |
| Y | Index_Match | `=INDEX($Q$2:$Q$9995,MATCH(N2,$N$2:$N$9995,0))` |
| Z | Clean Customer Name | `=TRIM(G2)` |

**Dashboard KPIs** (auto-update): `SUM` for Sales & Profit, `C4/A4` for Margin, `AVERAGE` for Discount, `COUNTA` for Orders.

**Interactive:** 🎚️ Slicers → 🔄 Pivot Tables → 📈 Charts update with one click.

---

## 🔍 Key Analytical Findings

### 1. Category Performance

| Category | Sales | Profit |
|:---|---:|---:|
| 💻 Technology | $836,154.03 | $145,454.95 |
| 🪑 Furniture | $741,999.80 | $18,451.27 |
| 📎 Office Supplies | $719,047.03 | $122,490.80 |

Furniture has high sales but very low profit.

### 2. Regional Performance

| Region | Sales | Profit |
|:---|---:|---:|
| 🥇 West | $725,457.82 | $108,418.45 |
| 🥈 East | $678,781.24 | $91,522.78 |
| 🥉 Central | $501,239.89 | $39,706.36 |
| 4 South | $391,721.90 | $46,749.43 |

### 3. Yearly Growth

| Year | Sales | Profit |
|:---:|---:|---:|
| 2014 | $484,247.50 | $49,543.97 |
| 2015 | $470,532.51 | $61,618.60 |
| 2016 | $609,205.60 | $81,795.17 |
| 2017 | $733,215.26 | $93,439.27 |

Sales grew about 51% from 2014 to 2017.

### 4. Profit Drivers & Loss Makers

- ✅ **Most profitable sub-categories:** Copiers ($55,617.82), Phones ($44,515.73), Accessories ($41,936.64).
- ❌ **Loss-making sub-categories:** Tables (-$17,725.48), Bookcases (-$3,472.56), Supplies (-$1,189.10).
- ⚠️ **Discount impact:** Orders with discount above 20% lost $135,376 in total, while the rest earned $421,773.

### 5. Segment Performance

| Segment | Sales | Profit |
|:---|---:|---:|
| 🛒 Consumer | $1,161,401.34 | $134,119.21 |
| 🏢 Corporate | $706,146.37 | $91,979.13 |
| 🏠 Home Office | $429,653.15 | $60,298.68 |

### 6. Top Customers by Sales

| Rank | Customer | Total Sales | Total Profit |
|:---:|:---|---:|---:|
| 🥇 1 | Sean Miller | $25,043.05 | -$1,980.74 |
| 🥈 2 | Tamara Chand | $19,052.22 | $8,981.32 |
| 🥉 3 | Raymond Buch | $15,117.34 | $6,976.10 |
| 4 | Tom Ashbrook | $14,595.62 | $4,703.79 |
| 5 | Adrian Barton | $14,473.57 | $5,444.81 |

---

## 🛠️ Excel Skills & Functions Used

- Data Cleaning (TRIM, date correction)
- VLOOKUP / INDEX-MATCH
- Nested IF Logic
- SUM / AVERAGE / COUNTA
- Pivot Tables
- Slicers
- Interactive Charts (Column, Line, Doughnut)
- KPI Dashboard Design
- Dynamic Formulas

---

## 🚀 How to Use

1. Clone or download this repository.
2. Open `Final_Precticle_Exam_Superstore.xlsx` in desktop Microsoft Excel (2013 or later).
3. Go to the **Dashboard** sheet and use the slicers (Category, Region, Segment).
4. After editing data, click **Data → Refresh All** to update pivots and charts.
5. Open **Pivot_Analysis** to see detailed summaries.

---

## 💡 Business Recommendations

- Review pricing and discounts on **Tables** and **Bookcases**, as they run at a loss.
- Cap discounts at 20%, because heavy discounting wipes out profit.
- Focus on **Technology** (Copiers, Phones, Accessories) for higher margins.
- Invest in the **West** and **East** regions, which drive the most sales and profit.

---

## 🎯 Project Objective

To transform raw sales data into meaningful business insights using Microsoft Excel. This project demonstrates practical skills in data cleaning, formula automation, pivot analysis and dashboard design.

---

<div align="center">

### ⭐ Thank You for Visiting My Project!

**Built with Microsoft Excel | Data Analytics | Business Intelligence**

👤 *KEVANSHI TANK* · BCA First Year *** AI_ML&DATA_SCIENCE STUDENT ***
<div align="center">

<img src="https://capsule-render.vercel.app/api?type=waving&color=2F80ED&height=100&section=footer" width="100%" />

</div>

<img src="https://readme-typing-svg.demolab.com?font=Fira+Code&weight=600&size=18&duration=3000&pause=1000&color=2F80ED&center=true&vCenter=true&width=600&lines=Turning+Data+into+Decisions+%F0%9F%93%8A;If+you+liked+it%2C+give+it+a+%E2%AD%90" alt="Typing SVG" />

<br/><br/>

<img src="https://capsule-render.vercel.app/api?type=venom&color=gradient&customColorList=6,11,20&height=220&section=footer&text=Thank%20You!&fontSize=60&fontColor=ffffff&animation=twinkling&fontAlignY=65&desc=Superstore%20Analyzer%20%7C%20Excel%20%7C%20Data%20Analytics&descAlignY=85&descSize=18" width="100%" />

</div>
