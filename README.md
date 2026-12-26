<a id="top"></a>

# 🚲 Smart City Bike Sharing Analysis

![Power BI](https://img.shields.io/badge/Power%20BI-Dashboard-F2C811?logo=powerbi&logoColor=black)
![DAX](https://img.shields.io/badge/DAX-Measures-14532D)
![Power Query](https://img.shields.io/badge/Power%20Query-Data%20Prep-2F7D4F)
![Excel](https://img.shields.io/badge/Source-Excel%20%2B%20CSV-217346?logo=microsoftexcel&logoColor=white)

Module-end assignment (Data Analytics): data transformation, modelling and visualisation in Power BI, using a snapshot of
2,856 bike-sharing stations in 25 contract cities.

**Prepared by:** Oviya &nbsp;|&nbsp; **Domain:** Smart City / Urban Mobility &nbsp;|&nbsp; **Report date:** December 2026

---

## 🧭 Contents

1. [Project Summary](#-1-project-summary)
2. [Dashboard Preview](#-2-dashboard-preview)
3. [Files in This Package](#-3-files-in-this-package)
4. [Dataset](#-4-dataset)
5. [Cleaning and Transformation (Power Query)](#-5-cleaning-and-transformation-power-query)
6. [Data Model](#-6-data-model)
7. [DAX](#-7-dax)
8. [Key Insights](#-8-key-insights)
9. [Recommendations](#-9-recommendations)
10. [Data Limitations](#-10-data-limitations)
11. [How to Open](#-11-how-to-open)

---

## 📌 1. Project Summary

| Measure | Value |
|---|---|
| 🚉 Stations | 2,856 |
| 🅿️ Docks | 57,203 |
| 🚲 Bikes available | 19,646 |
| 📊 Availability rate (bikes ÷ docks) | 34.3% |
| ⛔ Closed stations | 206 (7.2%) |
| 🔧 Offline docks | 5,455 (9.5%) |
| 🕳 Open stations with no bike | 516 (19.5% of open stations) |
| 📐 Bikes per station: mean / median / std. dev. | 6.9 / 5 / 7.4 |

[⬆ Back to top](#top)

---

## 🖼 2. Dashboard Preview

Both pages have page navigation buttons (top right) and four slicers: Country, City, Station Status and Card Payment.

### Page 1: Network Overview

<img src="screenshots/01_Dashboard_Network_Overview.png" alt="Network Overview" width="100%">

### Page 2: City Performance

<img src="screenshots/02_Dashboard_City_Performance.png" alt="City Performance" width="100%">

[⬆ Back to top](#top)

---

## 📁 3. Files in This Package

| Item | Description |
|---|---|
| [powerbi/Smart_City_Bike_Sharing.pbix](powerbi/Smart_City_Bike_Sharing.pbix) | Power BI dashboard (data included) |
| [report/Bike_Sharing_Summary_Report.pdf](report/Bike_Sharing_Summary_Report.pdf) | One-page summary report (PDF) |
| [report/Bike_Sharing_Summary_Report.docx](report/Bike_Sharing_Summary_Report.docx) | One-page summary report (Word) |
| [report/Dashboard_Export.pdf](report/Dashboard_Export.pdf) | Images of both dashboard pages |
| [screenshots](screenshots) | Dashboard, cleaning steps and data model screenshots |
| [data/bike-stations-sharing-data.xlsx](data/bike-stations-sharing-data.xlsx) | Source dataset |
| [data/city_lookup.csv](data/city_lookup.csv) | City and country lookup table prepared for this project |
| [scripts](scripts) | Scripts that generate the Power BI project and the summary report |

[⬆ Back to top](#top)

---

## 🗃 4. Dataset

| Dimension | Detail |
|---|---|
| Source | [bike-stations-sharing-data.xlsx](https://github.com/GeethaGunasekaran1/Project-Dataset/raw/refs/heads/main/bike-stations-sharing-data.xlsx) (link given in the assignment) |
| Size | 2,856 rows × 12 columns |
| Columns | number, name, address, position, banking, bonus, status, Contract Name, Bike Stands, Available Bike Stands, Available Bikes, Last Update |
| Second source | `city_lookup.csv`: maps each contract name to a city, country and city-centre coordinates. Prepared for this project; not part of the original dataset. |

[⬆ Back to top](#top)

---

## 🧹 5. Cleaning and Transformation (Power Query)

| # | Step | Result |
|---|---|---|
| 1 | Promoted headers and set data types | Correct field types |
| 2 | Trimmed text and fixed status casing | `Open` / `Closed` |
| 3 | Removed duplicates and blank rows | None found; 2,856 rows kept |
| 4 | Renamed columns | Readable names |
| 5 | Split `position` into Latitude and Longitude | Numeric coordinates |
| 6 | Converted `Last Update` to Report Date | Date type |
| 7 | Changed Banking and Bonus to Yes / No | Readable flags |
| 8 | Added Offline Docks = Total − Bikes − Free (minimum 0) | Capacity not reporting |
| 9 | Merged with the city lookup (left outer join) | City, Country, coordinates |
| 10 | Added Location Check and a station key | 11 stations flagged "Check coordinates"; 12 test entries have no city centre |

<img src="screenshots/03_PowerQuery_Applied_Steps.png" alt="Power Query applied steps" width="100%">

<details>
<summary>🔍 Full Power Query (M) code</summary>

<img src="screenshots/04_PowerQuery_Cleaning_Code.png" alt="Power Query code" width="100%">

The complete code, including the long lines, is in [scripts/build_pbip.py](scripts/build_pbip.py).

</details>

[⬆ Back to top](#top)

---

## 🧩 6. Data Model

A star schema with one fact table and four dimensions, using single-direction many-to-one relationships.

<img src="screenshots/05_Data_Model_Star_Schema.png" alt="Star schema" width="100%">

| Table | Type | Joined on |
|---|---|---|
| FactStationStatus | Fact | |
| DimStation | Dimension | StationKey |
| DimCity | Dimension | CityKey |
| DimStatus | Dimension | StatusKey |
| DimDate | Calculated date table | Report Date → Date |

[⬆ Back to top](#top)

---

## 🧮 7. DAX

| Measure | DAX |
|---|---|
| Total Stations | `COUNTROWS ( FactStationStatus )` |
| Docks Total | `SUM ( FactStationStatus[Total Docks] )` |
| Bikes Available | `SUM ( FactStationStatus[Available Bikes] )` |
| Availability Rate | `DIVIDE ( [Bikes Available], [Docks Total] )` |
| Offline Dock Rate | `DIVIDE ( [Docks Offline], [Docks Total] )` |
| Closed Stations | `CALCULATE ( [Total Stations], DimStatus[Status] = "Closed" ) + 0` |
| Closed Station % | `DIVIDE ( [Closed Stations], [Total Stations] )` |
| Empty Open Stations | `CALCULATE ( [Total Stations], FILTER ( FactStationStatus, FactStationStatus[Available Bikes] = 0 ), DimStatus[Status] = "Open" ) + 0` |
| Mean / Median / Std Dev | `AVERAGE`, `MEDIAN`, `STDEV.P` of Available Bikes |
| City Rank by Availability | `RANKX` over all cities |
| Updates YoY Change % | Growth in stations by last-update year |

**Calculated columns:** `Availability Band` (Empty, Low under 25%, Medium, High 75% and above) and
`Performance` (Underperforming if availability is under 15% or closed stations exceed 25%; Watch if availability is
under 35%; otherwise Healthy).

**Calculated table:** `DimDate`, built with `CALENDAR` and `ADDCOLUMNS`.

[⬆ Back to top](#top)

---

## 💡 8. Key Insights

| Area | Finding |
|---|---|
| 🏙 Largest networks | Lyon (448 stations), Toulouse (431), Brussels (357) |
| 🏆 Best availability | Lund 54.0%, Ljubljana 49.2%, Namur 47.1% (JCDecaux test entry excluded) |
| 🔻 Underperforming | Vilnius, Rouen, Cergy-Pontoise, Mulhouse, Santander, Marseille, Lillestrom |
| 🔧 Offline docks | Marseille 1,173, Lyon 861, Brussels 763 |
| 🕳 Empty stations | 19.5% of open stations had no bike |

[⬆ Back to top](#top)

---

## ✅ 9. Recommendations

- Repair or formally retire closed stations in the underperforming cities, starting with Marseille and Vilnius.
- Run dock health checks where the offline share is high (Vilnius 78%, Marseille 62%, Rouen 26%).
- Rebalance bikes towards empty stations at peak times and set a minimum-bikes alert per station.
- Fix data quality: wrong coordinates and a test contract mixed into live data.
- Collect trips, distance, revenue and cost data.

[⬆ Back to top](#top)

---

## ⚠️ 10. Data Limitations

- The dataset has **no revenue, distance or cost columns**. The assignment's example questions on revenue per km, revenue
  over the years and cost efficiency cannot be answered from it. Availability, closed stations and offline docks are used
  as efficiency measures instead.
- It is a single status snapshot, so it shows no usage trend. "Last Update" only shows how recent each record is.
- Station names and addresses look generated, so they are not used for conclusions.

[⬆ Back to top](#top)

---

## ▶️ 11. How to Open

1. Download the repository and open `powerbi/Smart_City_Bike_Sharing.pbix` in Power BI Desktop. The data is already loaded.
2. To refresh, copy the two files in `data` to a folder, then go to **Transform data → Edit parameters** and set
   `DataFolder` to that folder, ending with a backslash.

[⬆ Back to top](#top)
