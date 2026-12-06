# Startup Industry Analysis - Excel + SQL + Power BI

A three-tool analysis of 5,000 startups across 10 industries and 10 countries. Excel explores industry averages and maturity, SQL measures funding efficiency and exit rates and Power BI brings the results together in one interactive dashboard.

> **Dataset:** 5,000 startups across 10 industries and 10 countries, founded between 2000 and 2022. Each record has a funding stage, total funding ($M), employees, annual revenue ($M), valuation ($B), customer base (millions) and acquired and IPO flags. The data is complete, with no missing values and no duplicate startups.

---

## 🔄 Project Workflow

![One dataset, three ways to explore it](images/startup-workflow-diagram.png)

The same raw data is analysed three ways, each suited to a different job.

| Tool | Best for | In this project |
|---|---|---|
| **Excel** | Quick exploration with PivotTables | Industry averages, startup growth over time and industry maturity |
| **SQL (MySQL)** | Repeatable calculations, ratios and rankings | 15 queries on funding, efficiency, funding stages, exit rates and country rankings |
| **Power BI** | Interactive reporting that combines sources | One dashboard that loads the CSV plus four of the SQL results |

---

## 📊 Dashboard Preview

### Excel

![Excel dashboard](images/excel-dashboard.png)

| Component | Type | What it shows |
|---|---|---|
| **Industry Distribution of Startups** | Bar chart | Number of startups in each industry |
| **Average Funding / Revenue / Valuation by Industry** | Column charts | What a typical startup raises, earns and is valued at, by industry |
| **Average Customer Base / Employees by Industry** | Bar charts | Typical customer base and team size, by industry |
| **Evolution of Startups in Industries** | Line chart | Startups founded each year, by industry |
| **Maturity of Industry** | Stacked column chart | Mix of Seed, Series A, B, C and IPO startups in each industry |
| **Country / Industry / Funding Stage** | Slicers | Filter some of the charts (see the tip under Getting Started) |

### Power BI

![Power BI dashboard](images/power-bi-dashboard.png)


| Component | Type | What it shows |
|---|---|---|
| **Total Funding & Total Revenue by Industry** | Clustered bar chart | Funding raised and annual revenue for each industry |
| **Total Valuation by Industry** | Bar chart | Combined valuation for each industry |
| **Total Funding by Country** | Map | Funding for each of the 10 countries, shown as bubbles |
| **Funding Efficiency** | Scatter plot | Revenue and valuation per $1M of funding, one bubble per industry, sized by total funding |
| **Acquisition & IPO Rate by Industry** | Clustered bar chart | Share of startups acquired and share that went public |
| **Industry / Country** | Slicers | Filter the funding, revenue and valuation charts and the map |

---

## 💼 Business Value

Investors, accelerators and founders keep asking the same questions. Which industries turn capital into results? Which are still young and which are mature? How do startups in each industry usually end up? Raw startup data does not answer these on its own, and a single chart or spreadsheet only ever shows one side of it. This project answers them with measures that compare industries fairly, in three formats a team can actually use.

**What the project delivers**

- **Efficiency, not just size.** Revenue, valuation and customers per $1M of funding show which industries get the most out of their capital, rather than which are simply the biggest.
- **Lifecycle and exit context.** Funding-stage mix and acquisition and IPO rates show how mature each industry is and how its startups tend to end up.
- **Geography.** Funding and startup counts by country, with rankings inside each industry.
- **Three views of one answer.** SQL gives repeatable calculations, Excel gives quick exploration and Power BI gives interactive reporting, all built on the same 5,000 records.
- **Reusable.** The queries and reports can be pointed at a different startup or portfolio dataset with the same columns.

**Decisions it can support**

| Business question | Where to look | Example decision |
|---|---|---|
| Which industries use capital most efficiently? | Efficiency queries (SQL), Funding Efficiency scatter (Power BI) | Favour industries that return more revenue and valuation per $1M raised |
| Where is each industry in its lifecycle? | Maturity chart (Excel), stage queries (SQL) | Match investment timing and risk to how early or late-stage an industry is |
| How do startups in each industry usually end up? | Acquisition and IPO rates (SQL, Power BI) | Set exit expectations by industry |
| Where are startups and funding concentrated? | Map (Power BI), country rankings (SQL) | Find hubs, or markets that are under-served |
| How does a typical startup look in each industry? | Average charts (Excel) | Benchmark a company against its industry's averages |

### Sample insights from the data

Figures come from the SQL queries and dashboards in this repository. Rows marked † were calculated from the underlying data.

| Area | Finding |
|---|---|
| **A typical startup †** | Raised **$251M**, earns **$496M** a year, has about **2,485 employees**, is valued at **$25.2B** and serves **49M customers** |
| **Industries are closely matched †** | The best and worst industry differ by less than **1.2×** on every efficiency ratio, so rankings are indicative rather than decisive |
| **Funding efficiency** | **FoodTech** raised the least funding ($111.8B) but earns the most per dollar: **2.18 of revenue per $1M** raised and 106.2 of valuation, against 1.83 for Energy and 93.0 for Logistics |
| **More funding is not more efficiency** | **Logistics** raised the most ($136.1B) but has the lowest valuation per $1M. **Energy** raised the third most ($131.9B) but has the lowest revenue per $1M and per employee |
| **Revenue and productivity** | **Tech** has the highest total revenue ($262.4B). **Healthcare** and **FoodTech** earn the most revenue per employee (about $0.21M each), and **AI** earns the most per customer ($10.40) |
| **Maturity** | Across all startups, 40.2% are early stage (Seed or Series A), 19.7% Series B and 40.1% late stage (Series C or IPO). **Energy** is the most mature (44.7% late stage) and **EdTech** the youngest (42.9% early stage) |
| **Exits** | 50.7% of startups are flagged as acquired and 47.9% as IPO. **Gaming** has the highest acquisition rate (53.1%). **Logistics** has the lowest (46.6%) and the highest IPO rate (51.1%), while **Tech** has the lowest IPO rate (43.5%) |
| **Geography** | Funding is spread evenly: **Germany** leads with $134.9B and the most startups (539), and **India** is lowest with $115.6B and 478 startups |
| **Typical startup, by industry** | **Logistics** startups raise the most on average ($267M) and **FoodTech** the least ($240M). FoodTech also has the highest average revenue ($524M) |

> **Note on exits:** `acquired` and `IPO` are separate yes/no flags in the source data, and they do not line up with each other or with the funding stage. For example, 475 Seed-stage startups are flagged IPO = Yes, and 1,212 startups are flagged as both acquired and IPO. The IPO rate in this project uses the IPO flag, not the IPO funding stage.

---

## 🧱 How Each Part Works

### Excel: `excel/startup-industry-analysis.xlsx`

| Sheet | Purpose |
|---|---|
| `Dataset` | The 5,000 startups as an Excel Table (`IndustryandStartups`, 12 columns) |
| `Pivot Tables` | Nine PivotTables: startups by industry, average funding, revenue, valuation, customer base and employees by industry, startups by founding year, industry by country and industry by funding stage |
| `Visualizations` | The dashboard: 8 charts and 3 slicers under the title *Global Startup Industry Analysis* |

### SQL: `sql/startup-industry-analysis.sql`

Fifteen queries, grouped by the question they answer:

| Group | Queries |
|---|---|
| **Totals by industry** | Total funding, total revenue, total valuation |
| **Efficiency** | Revenue per $1M funding, valuation per $1M funding, customers per $1M funding, revenue per employee, revenue per customer |
| **Funding stages** | Funding by stage (Seed, Series A, B, C, IPO) for each industry |
| **Stage concentration** | Share of early-stage, growth-stage and late-stage startups |
| **Exits** | Acquisition rate and IPO rate |
| **Rankings** | Country rank within each industry for startup count, funding and valuation |

Four of these results (revenue per $1M, valuation per $1M, acquisition rate and IPO rate) are loaded straight into Power BI from MySQL.

### Power BI: `power-bi/startup-industry-dashboard.pbix`

| Table | Source | Purpose |
|---|---|---|
| `Global Startup Dataset` | CSV | The 5,000 startups, used for totals, the map and the slicers |
| `Revenue Per $1M Funding` | MySQL query | One row per industry, used on the scatter plot |
| `Valuation Per $1M Funding` | MySQL query | One row per industry, used on the scatter plot |
| `Acquisition Rate` | MySQL query | One row per industry, used on the exit chart |
| `IPO Rate` | MySQL query | One row per industry, used on the exit chart |

---

## 🧮 SQL Highlights

**Efficiency ratio**: dividing totals, not averaging per-startup ratios, so larger startups carry proportionate weight.

```sql
SELECT industry,
    ROUND(SUM(`annual_revenue ($M)`) / SUM(`total_funding ($M)`), 2) AS revenue_per_1m_funding
FROM startup_dataset
GROUP BY industry
ORDER BY revenue_per_1m_funding DESC;
```

**Stage concentration**: conditional counting turns a category into a percentage.

```sql
SELECT industry,
    COUNT(*) AS total_startups,
    SUM(CASE WHEN funding_stage IN ('Series C', 'IPO') THEN 1 ELSE 0 END) AS late_stage_startups,
    ROUND(SUM(CASE WHEN funding_stage IN ('Series C', 'IPO') THEN 1 ELSE 0 END) * 100.0 / COUNT(*), 2) AS late_stage_percentage
FROM startup_dataset
GROUP BY industry
ORDER BY late_stage_percentage DESC;
```

**Country rankings inside each industry**: a CTE aggregates by industry and country, then `RANK()` orders countries within each industry three different ways.

```sql
WITH country_industry AS (
    SELECT industry, country,
        COUNT(*) AS startup_count,
        SUM(`total_funding ($M)`) AS total_funding,
        ROUND(SUM(`valuation ($B)`), 2) AS total_valuation
    FROM startup_dataset
    GROUP BY industry, country
),
ranked AS (
    SELECT *,
        RANK() OVER (PARTITION BY industry ORDER BY startup_count DESC)   AS startup_rank,
        RANK() OVER (PARTITION BY industry ORDER BY total_funding DESC)   AS funding_rank,
        RANK() OVER (PARTITION BY industry ORDER BY total_valuation DESC) AS valuation_rank
    FROM country_industry
)
SELECT * FROM ranked
ORDER BY startup_rank, funding_rank, valuation_rank;
```

---

## 🛠️ Skills Demonstrated

| Category | Skills |
|---|---|
| **Excel** | Excel Tables, PivotTables, PivotCharts, slicers, dashboard layout |
| **SQL** | Aggregation, ratio metrics, conditional aggregation with `CASE`, CTEs, window functions (`RANK`, `PARTITION BY`) |
| **Power BI** | Combining a CSV with MySQL query results, relationships, scatter, bar and map visuals, slicers |
| **Analysis** | Funding efficiency, industry maturity, exit-rate analysis, geographic concentration |
| **Business communication** | Presenting the same findings in three formats for different audiences |

---

## 🚀 Getting Started

**Excel:** open `excel/startup-industry-analysis.xlsx` in Microsoft Excel (desktop recommended for slicers) and go to the **Visualizations** sheet.

**SQL:** MySQL 8.0 or later (the queries use CTEs and window functions).

1. Create a database (the Power BI report expects `global_startup`) and import `raw-data.csv` into a table named `startup_dataset`, keeping the column names the queries use, such as `funding_stage`.
2. Run the queries in `sql/startup-industry-analysis.sql` one at a time.

**Power BI:** open `power-bi/startup-industry-dashboard.pbix` in [Power BI Desktop](https://powerbi.microsoft.com/desktop/) (free, Windows). It opens with its data already loaded. To refresh it, use **Home → Transform data → Data source settings** to point the CSV source at `raw-data.csv` and the MySQL source at your server (the saved settings use `localhost` and the `global_startup` database).

> **Excel slicers:** *Country* filters the Industry Distribution, Average Funding, Average Revenue and Average Valuation charts. *Funding Stage* filters those four plus the Evolution of Startups chart. *Industry* filters the Evolution of Startups chart only. The Customer Base, Maturity and Employees charts are not connected to any slicer.
>
> **Power BI slicers:** *Industry* and *Country* filter the funding and revenue chart, the valuation chart and the map. The scatter plot's positions and the acquisition and IPO chart come from the SQL result tables, so the slicers do not change them.

---

## 📁 Repository Structure

```text
startup-industry-analysis/
├── raw-data.csv                              # Source data: 5,000 startups
├── sql/
│   └── startup-industry-analysis.sql         # 15 analysis queries
├── excel/
│   └── startup-industry-analysis.xlsx        # PivotTables, charts and slicers
├── power-bi/
│   └── startup-industry-dashboard.pbix       # Power BI dashboard
├── images/
│   ├── startup-workflow-diagram.png          # Workflow diagram used in this README
│   ├── power-bi-dashboard.png                # Power BI screenshot used in this README
│   └── excel-dashboard.png                   # Excel screenshot used in this README
└── README.md
```

---

## 🔭 Potential Enhancements

- **Use DAX measures instead of precomputed SQL tables** for the ratios and exit rates, so every Power BI visual responds to the slicers.
- **Sync the Excel slicers** to all eight charts so one selection filters the whole dashboard.
- **Add headline KPI cards** (startups, total funding, average revenue) to both dashboards.
- **Clarify the acquired and IPO fields** in the source data, so exit rates can be compared with funding stages.
- **Use fields left out of the report**, such as tech stack and social media followers, to compare startups beyond funding and revenue.
- **Add a time view** of funding or exits by founding year to show how each industry has changed.

---

## 👤 Author

**Riffansari** · [GitHub](https://github.com/riffansari)

*This project uses sample data for portfolio and learning purposes.*
