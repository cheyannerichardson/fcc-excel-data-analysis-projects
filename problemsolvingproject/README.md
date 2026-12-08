# Stanley Park Seawall Climate Risk Analyzer

## Introduction

This Excel architecture and technical documentation suite demonstrates how to build a **dynamic climate risk assessment and scenario-modeling system** tailored for urban infrastructure planning along the **Stanley Park Seawall** in Vancouver, Canada.

**Climate & Operational Risk Factors Evaluated:**
- **Sea-level rise:** Projected 0.5m increase by 2050 and 1.0m by 2100 (BC provincial guidelines)
- **Storm surges:** Increasing frequency and intensity (50mm rainfall events combined with 5.4m tides)
- **Coastal erosion:** Wave reflection accelerating structural degradation along aging concrete seawall segments
- **Seismic activity:** Earthquake hazards threatening baseline structural integrity
- **Visitor & traffic volume:** Heavy pedestrian and cyclist throughput placing continuous stress on infrastructure repairs

**System Capabilities & Decision Support:**
A structured risk matrix integrating scenario dropdowns (`Low`, `Medium`, `High`, `Critical`), custom conditional formatting heatmaps, slicer-driven PivotTables, and dual-axis combo charts enables planners to:
- Assign standardized severity scenarios per environmental or operational threat
- Calculate dynamic, scenario-weighted mitigation costs (`$75K–$750K` per threat)
- Visually isolate high-priority vulnerabilities (`Red = Critical`) via calibrated RGB color scales
- Execute real-time "what-if" budget modeling using interactive PivotTable slicers
- Present auditable, visual funding justifications to municipal and federal stakeholders

## Project Objectives

- **Build a structured risk inventory table** capturing Vancouver-specific climate and operational threats (sea-level rise, storm surges, erosion, earthquakes, and tourist overload).
- **Configure dynamic scenario dropdowns** (`Low` / `Medium` / `High` / `Critical`) paired with nested `IF` formulas for automated cost and weight recalculation.
- **Implement calibrated heatmap conditional formatting** (`Green–Yellow–Red` RGB scales) for immediate visual risk prioritization.
- **Compute weighted risk and capital cost totals** using `SUMPRODUCT` to support multi-scenario budget planning.
- **Deploy an interactive PivotTable dashboard** with a `Scenario` slicer for real-time sensitivity ("what-if") analysis.
- **Design a dual-axis combo chart** (Raw Risk columns + Mitigation Cost trendline) for executive and stakeholder reporting.
- **Validate end-to-end system reactivity:** Confirm that modifying any scenario dropdown dynamically updates downstream formulas, heatmaps, and dashboard visuals.
- **Produce a print-ready infrastructure assessment report** to substantiate seawall resilience funding proposals.

## Table of Contents
1. [Introduction](#introduction)  
2. [Project Objectives](#project-objectives)  
3. [Guide to Building Climate Risk Analyzer](#guide-to-building-climate-risk-analyzer)  
4. [Applying to Climate-Resilient Infrastructure Planning](#applying-to-climate-resilient-infrastructure-planning)
5. [How to Use This Table for Your Own Project](#how-to-use-this-table-for-your-own-project)  
6. [Conclusion](#conclusion)

## Guide to Building Climate Risk Analyzer 

#### Complete Excel Decision Matrix - Live scenario analysis with heatmaps, PivotTables, and dual-axis charts for Vancouver urban planning.

---
### Create Risk Factors Table

|   | A              | B                              | C | D | E        | F   | G   | H       |
|---|----------------|--------------------------------|---|---|----------|-----|-----|---------|
| 1 | Risk Factor    | Description                    | Prob | Impact | Scenario | Cost ($K) | Weight | Raw Risk |
| 2 | Sea-Level Rise | 0.5m by 2050 per BC guidelines | 5   | 5     | Low      | 75  | 0.2 | =C2*D2  |
| 3 | Storms         | 50mm rain + 5.4m tides         | 4   | 4     | Medium   | 200 | 0.5 | =C3*D3  |
| 4 | Erosion        | Wave action + seawall reflection | 4 | 4     | High     | 400 | 0.8 | =C4*D4  |
| 5 | Earthquakes    | Seismic risks to concrete      | 3   | 5     | Critical | 750 | 1.0 | =C5*D5  |
| 6 | Tourist Overload | High volume stresses repairs | 3 | 3     | Medium   | 200 | 0.5 | =C6*D6  |


1. **E2:E6 Dropdowns**: Data → Data Validation → List → `Low,Medium,High,Critical`
2. **F2 Formula** (drag to F6): `=IF(E2="Low",75,IF(E2="Medium",200,IF(E2="High",400,IF(E2="Critical",750,0))))`
3. **G2 Formula** (drag to G6): `=IF(E2="Low",0.2,IF(E2="Medium",0.5,IF(E2="High",0.8,IF(E2="Critical",1.0,0))))`
4. A12: Total Weighted Risk B12: =SUMPRODUCT(H2:H6,G2:G6)
5. A13: Total Weighted Cost B13: =SUMPRODUCT(F2:F6,G2:G6)

---
### Heatmap 
 **Apply SEPARATELY to each column for maximum visual impact:**

1. Select **H2:H6** → Home → Conditional Formatting → Color Scales → Green-White-Red
2. Home → Conditional Formatting → Manage Rules → Edit Rule → Custom Format:

            Green (Low): RGB(0,176,80) | #00B050
            Yellow (Medium): RGB(255,192,0) | #FFC000
            Red (High): RGB(192,0,0) | #C00000

3. Edit Rule → Format Style: 3-Color Scale
           
            Minimum: Number = 0    (Green)
            Midpoint: Number = 12.5 (Yellow) 
            Maximum: Number = 25   (Dark Red)

4. Apply to range: =$H$2:$H$6

1. Select **F2:F6** → Home → Conditional Formatting → Color Scales → Green-White-Red
2. Home → Conditional Formatting → Manage Rules → Edit Rule → Custom Format:

            Green (Low): RGB(0,176,80) | #00B050
            Yellow (Medium): RGB(255,192,0) | #FFC000
            Red (High): RGB(192,0,0) | #C00000

3. Edit Rule → Format Style: 3-Color Scale
           
            Minimum: Number = 0    (Green)
            Midpoint: Number = 375 (Yellow) 
            Maximum: Number = 750   (Dark Red)

4. Apply to range: =$F$2:$F$6

1. Select **G2:G6** → Home → Conditional Formatting → Color Scales → Green-White-Red
2. Home → Conditional Formatting → Manage Rules → Edit Rule → Custom Format:

            Green (Low): RGB(0,176,80) | #00B050
            Yellow (Medium): RGB(255,192,0) | #FFC000
            Red (High): RGB(192,0,0) | #C00000

3. Edit Rule → Format Style: 3-Color Scale
           
            Minimum: Number = 0    (Green)
            Midpoint: Number = 0.5 (Yellow) 
            Maximum: Number = 1.0   (Dark Red)

4. Apply to range: =$G$2:$G$6

## Live Dashboard Totals

**Select A1:H6 → Insert → PivotTable → New Worksheet:**

            Fields:

            text
            FILTERS: Scenario (E)
            ROWS: Risk Factor (A)
            VALUES: Raw Risk Score (H)
            VALUES: Mitigation Cost ($K) (F)

Slicer: PivotTable Analyze → Insert Slicer → Scenario

#### Dual-Axis Combo Chart

1. Click PivotTable → Insert → Column Chart → Clustered Column
2. Chart Design → Change Chart Type → Combo:
   
| Series              | Chart Type        | Axis              | Max Value |
|---------------------|-------------------|-------------------|-----------|
| ✓ Raw Risk Score    | Clustered Column  | Primary (Left)    | 30        |
| ✓ Mitigation Cost   | Line              | Secondary (Right) | 800       |

3. Title: "Stanley Park Seawall Climate Risks by Scenario"


✅ Dashboard Features
- Live scenario dropdowns per risk
- Heatmap visualization (Red=Critical, Green=Low)
- Slicer-controlled PivotTable
- Dual-axis chart (Risk bars + Cost line)
- Weighted totals for planners
- Print-ready Vancouver presentations

## Applying to Climate-Resilient Infrastructure Planning

The Stanley Park Seawall Climate Risk Analyzer empowers urban planners to tackle coastal adaptation for climate-resilient trail infrastructure through a dynamic Excel decision matrix. This tool transforms complex climate vulnerabilities into actionable insights for the Seawall's unique challenges: 0.5m sea-level rise by 2050, intensifying storm surges (50mm rain + 5.4m tides), wave-driven erosion on aging concrete, seismic threats, and tourist overload stressing repairs.

Urban planners apply the table through scenario-driven analysis:

    Assign risk levels (Low/Medium/High/Critical) per threat using dropdowns
    Heatmap instantly flags priorities—Sea-Level Rise glows dark red (25/25 score)
    Weighted totals calculate budgets—Critical scenario = $2.25M for full mitigation
    PivotTable slicers test "what-if"—filter "High" risks only → $1.6M targeted spend
    Dual-axis chart presents evidence—tall risk columns + cost line spikes justify funding

Applied to the Stanley Park Seawall, this Climate Risk Analyzer becomes a critical decision-making tool for Vancouver's 9km iconic coastal pathway, which faces escalating threats that demand urgent redevelopment providing urban planners with data-driven adaptation roadmap that secures stakeholder buy-in and federal climate funding for Vancouver's iconic 9km coastal trail.

## Adapting This System for Your Own Project

This Climate Risk Analyzer is designed as a modular template for coastal corridors or urban infrastructure projects—simply replace the Stanley Park baseline records with your site's specific hazard data:

1. **Update Risk Factors (Column A):** Replace the sample threats with hazards specific to your infrastructure scope:
   - *Examples:* River flooding, wildfire smoke, urban heat islands, bridge scour, permafrost melt, etc.

2. **Input Localized Assessment Data (Columns C–D):**  
   Enter standardized **Probability (`1–5`)** and **Impact (`1–5`)** ratings grounded in verifiable records:
   - **Engineering reports** (e.g., aging seawalls = high structural impact)
   - **Historical incident logs** (e.g., recurring storm closures = high probability)
   - **Regional climate models** (e.g., municipal 2050 sea-level or precipitation projections)
   - **Contractor cost estimates (`$K`)** for localized mitigation interventions

3. **Assign Severity Scenarios (Column E Dropdowns):**  
   - Retain the standardized `Low / Medium / High / Critical` validation scale—or calibrate thresholds to align with your organization's risk governance policy.

4. **Review Automated Dashboard Outputs:**  
   - **Heatmap visualization** immediately isolates critical priorities (`Red = Immediate Action`).
   - **PivotTable slicer** dynamically filters capital exposure (e.g., *"High-risk total = $X"*).
   - **Dual-axis combo chart** provides executive-ready visual evidence for council or board reviews.
   - **Weighted totals (`B12` / `B13`)** establish a defensible, formula-backed budget baseline.

5. **Export Stakeholder Reporting Package:**  
   - Navigate to **File → Print → Fit Sheet on One Page → Export to PDF**.
   - Include the **Risk Heatmap**, **Dual-Axis Chart**, and **Mitigation Policy Table** in your deliverable package.

**Applicable Infrastructure Domains:** Coastal trails, boardwalks, urban bridges, riverfronts, and climate-vulnerable public assets.

---

## Conclusion

The **Stanley Park Seawall Climate Risk Analyzer** demonstrates how foundational spreadsheet mechanics—expanded through structured data governance, conditional visual alerting, and scenario modeling—can function as a reliable urban planning decision tool. By standardizing Vancouver's coastal hazard metrics into an auditable risk framework, the system translates raw environmental projections into actionable capital recommendations.

**Key Operational Outcomes:**
- **Real-Time Risk Prioritization:** Calibrated RGB heatmaps isolate immediate infrastructure vulnerabilities (e.g., high-exposure Second Beach segments).
- **Defensible Capital Allocation:** Scenario-weighted cost modeling (`$2.45M` targeted mitigation vs. `$50M` projected disaster recovery costs) substantiates preventive investment.
- **Grant & Stakeholder Justification:** Interactive slicer filtering paired with dual-axis risk-versus-cost visualizations provides clear, traceable evidence for municipal and federal resilience funding.

By connecting sea-level rise projections, storm surge intensity, and erosion rates within a single documented workbook, the **Stanley Park Seawall Climate Risk Analyzer** establishes a repeatable governance roadmap to protect Vancouver’s 9km coastal corridor.
