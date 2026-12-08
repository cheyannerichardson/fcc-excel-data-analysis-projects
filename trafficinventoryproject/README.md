# Stanley Park Seawall Multi-Modal Traffic Inventory

### Introduction

This Excel architecture and technical documentation suite demonstrates how to build a dynamic multi-modal traffic inventory system tailored for urban planning mobility surveys along the Stanley Park Seawall. The workbook standardizes observational vehicle, cyclist, and pedestrian records to support rigorous analysis of congestion patterns, throughput bottlenecks, and modal conflicts within this high-traffic corridor. Because the Stanley Park Seawall experiences frequent operational friction between pedestrians, cyclists, and service vehicles—particularly during peak periods and seasonal events—this system applies structured data validation, PivotTable aggregation, and conditional alerting to help planners isolate safety hotspots and guide evidence-based infrastructure design.

## Project Overview

The **Stanley Park Seawall Multi-Modal Traffic Inventory** is a structured spreadsheet database engineered to capture, categorize, and analyze corridor mobility metrics. Designed for urban planners and cross-functional stakeholders, the workbook centralizes multi-modal volume counts, directional flows, and conflict incidents into an auditable reporting framework.

## Project Objectives

- Design a normalized Excel table (`TrafficData`) to record and analyze multi-modal traffic and mobility data.  
- Track pedestrian counts, cycling rates, vehicular access, and micromobility movements across standardized survey intervals.  
- Isolate high-conflict zones between user groups, such as shared pathways and low-visibility intersections.  
- Support inclusive infrastructure planning that improves mobility equity, safety, and corridor throughput.  
- Establish an evidence-based reporting baseline for seawall redevelopment and traffic management decisions.  
- Deliver a reusable, documented data-collection template for longitudinal mobility assessments.

## Table of Contents

- [Introduction](#introduction)  
- [Project Overview](#project-overview)  
- [Project Objectives](#project-objectives)  
- [Data Collection Methodology](#data-collection-methodology)  
- [How to Build the Stanley Seawall Traffic Inventory Spreadsheet](#how-to-build-the-stanley-seawall-traffic-inventory-spreadsheet)  
- [Applying the System to Urban Planning](#applying-the-system-to-urban-planning)  
- [How to Use This Table for Your Own Projects](#how-to-use-this-table-for-your-own-projects)  
- [Conclusion](#conclusion)

## Data Collection Methodology

If an urban planner were creating the dataset for this project, they would begin by selecting survey points along key sections of the Stanley Park Seawall that represent different user conditions — such as high-traffic intersections, narrow shared pathways, scenic rest areas, and access points to nearby amenities. Survey teams would use consistent observation periods, typically covering peak and off-peak times across weekdays and weekends, to capture variation in user patterns. Data would be collected manually through tally sheets or digital counters, then entered into the Excel inventory using standardized categories for pedestrians, cyclists, micromobility devices, and adaptive mobility users. This structured approach ensures that measurements are comparable, reliable, and representative of real-world movement dynamics along the seawall.

### Select Survey Points

Hotspots (4 locations, 15-min intervals):
- Pipeline Road (vehicle pinchpoint)
- Second Beach (pedestrian heavy) 
- Ferguson Point (cyclist-ped conflicts)
- Causeway (all modes converge)

## How to Build the Stanley Seawall Traffic Inventory Spreadsheet

### Phase 1: Sheet Setup

1. **Create New File**  
   File → New → Blank Workbook → Save As **"SeawallTraffic_YYYYMMDD.xlsx"**

2. **Set Up Main Sheet**  
   Rename **Sheet1** to **"Seawall_Data"**  
   Add headers in **A1:H1**:  
   `ID | Type | Location | Count | Time | Direction | Status | Notes`

3. **Pre-Fill Dropdown Lists**  
   Use **Data → Data Validation**:

   - **Type (B:B):** Vehicle, Bike, Ped  
   - **Location (C:C):** Pipeline Rd, Second Beach, Causeway, Ferguson Pt  
   - **Direction (F:F):** CCW, CW  
   - **Status (G:G):** Normal, Slow, Conflict, Stopped

4. **Format for Field Use**  
   - View → Freeze Panes → **Freeze Top Row**  
   - Bold headers, yellow fill (Home → Fill Color)  
   - Auto-fit all columns  
   - Add **100 blank rows** for data entry  

5. **Convert Data to Table**  
   Select **A1:H100 → Insert → Table → Check “Headers” → OK**  
   Table Design → Rename table: **TrafficData**

6. **Add Visual Alerts (Conditional Formatting)**  
   For **Column G (Status):**

   - Select **G2:G100 → Home → Conditional Formatting → New Rule**  
   - Use formula: `=$G2="Conflict"`  
   - Format → **Yellow Fill → OK**
---

### Phase 2: Create Analysis Sheets

   **Sheet2: “Flow_Pivot”**  
   - Insert → PivotTable → New Worksheet  
   - Add fields:
     - **Rows:** Time (right-click → Group → Hours only → Format: h"PM")  
     - **Columns:** Type  
     - **Values:** Count (Sum)  
     - **Filters:** Location  
   - Insert → Slicer → Type (adds Bike/Ped toggle buttons)

   **Sheet3: “Conflicts_Pivots”**  
   - Rows: Location  
   - Columns: Type  
   - Filters: Status = Conflict only  
   - Values: Count (Sum)  
   - Insert → PivotChart → Clustered Column  

### Phase 3: Build Dashboard Summary

| Cell | Label / Formula | Description |
|------|------------------|--------------|
| A25 | **Total Conflicts** | Summary of all entries marked as "Conflict" |
| B25 | `=SUMIF(TrafficData[Status],"Conflict",TrafficData[Count])` | Calculates total conflicts |
| A26 | **Total Counts** | Total observed users (all types) |
| B26 | `=SUM(TrafficData[Count])` | Adds all counts in dataset |
| A27 | **Conflict Percentage** | Proportion of conflicts among total counts |
| B27 | `=B25/B26` | Calculates conflict rate (as a percent) |

**Tip:** Format **B27** as a percentage (Home → Number → %).

## Phase 4: Dashboard Creation and Reporting
 1. **Create the Chart**
   - With the PivotTable selected, go to **Insert → PivotChart → Clustered Column**.
   - This will generate a chart showing *locations* on the bottom (x-axis) and *number of conflicts* on the side (y-axis), grouped by *direction*.

2. **Customize Chart Appearance**
   - Add axis titles:
     - X-axis: “Location and Direction”
     - Y-axis: “Conflict Count”
   - Add chart title: **“Conflict Counts by Location and Direction”**

3. **Refine Visualization**
   - Ensure gridlines and legends are visible for clarity.
   - Format the legend labels clearly to match user types.
   - Resize and position the chart on your **Dashboard** worksheet for a balanced layout.

**Tip:**  
For presentation, right-click the chart → **Copy as Picture** → paste into a PowerPoint or PDF summary for visual reporting.
## Applying the System to Urban Planning

The Stanley Park Seawall serves as one of Vancouver’s most iconic recreational corridors, accommodating pedestrians, cyclists, adaptive mobility users, and micromobility devices within a fragile coastal environment. Its scenic design attracts both local residents and tourists, generating frequent congestion, directional conflicts, and accessibility bottlenecks. Urban planners evaluating redevelopment alternatives must therefore establish a clear empirical baseline of how, when, and where users move through the seawall network.

By deploying this Excel-based traffic inventory architecture, planners can structure observational field data using standardized relational attributes—categorizing movements by user type, timestamp, location, and operational status. This standardization brings analytical rigor to complex multi-modal interactions. The structured dataset enables direct cross-site comparison, isolating which zones experience the highest conflict ratios or speed disparities. Across longitudinal survey cycles, trend analysis reveals whether congestion stems from physical infrastructure constraints, seasonal volume shifts, or external disruptions such as special events and construction detours.

These empirical findings directly inform targeted engineering interventions—such as widening pathways, installing regulatory signage, or reconfiguring lane separation. Within long-term mobility governance, the inventory provides a repeatable baseline for post-implementation auditing, measuring how physical modifications (e.g., new bollards, rerouted paths, or wayfinding upgrades) impact throughput and safety outcomes.

Beyond Stanley Park, this documented Excel framework establishes a standardized methodology for active transportation studies across urban trails, public plazas, and waterfront corridors. It institutionalizes evidence-based planning practices aligned with accessibility, sustainability, and equitable infrastructure investment—ensuring every redesign optimizes operational safety, user experience, and environmental stewardship.

---

## Adapting This System for Your Own Projects

This traffic inventory architecture is engineered to be **modular and configurable** across diverse urban mobility assessments. Once the core table schema (`TrafficData`) is initialized—with standardized fields for **Location**, **Type**, **Direction**, **Count**, and **Status**—planners, researchers, or municipal teams can readily adapt the template for **neighborhood greenways**, **waterfront trails**, or **transit hub corridors**:

1. **Configure Site & Modal Parameters:** Replace the sample site names in the validation lookup lists with your target **survey locations** and update the **dropdown menus** to match the specific travel modes under observation.
2. **Ingest Field Survey Data:** Enter observational records directly into the structured table, where **built-in formulas** automatically compute total corridor volumes and conflict percentages.
3. **Filter & Analyze Dynamic Outputs:** Review the preconfigured **PivotTables and PivotCharts** to summarize flow rates, directional splits, and conflict intensity. Adjusting interactive slicers and filters isolates patterns by **time interval**, **location**, or **mobility mode**—delivering enterprise-grade analytical visibility without specialized traffic-modeling software.

---

### Conclusion

The **Stanley Park Seawall Multi-Modal Traffic Inventory** demonstrates how a structured, well-documented spreadsheet system can function as a reliable framework for collecting, validating, and visualizing active transportation data. By integrating relational data governance, urban design principles, and standardized field methodology, this platform enables planning teams and stakeholders to convert raw observational counts into auditable operational insights. Whether deployed to guide corridor redesigns, evaluate mobility equity, or substantiate safety interventions, this approach establishes transparent, repeatable decision support across shared public infrastructure.
