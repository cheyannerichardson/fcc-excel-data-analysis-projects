# Stanley Park Seawall Community Feedback & Impact Gradebook

A structured multi-criteria decision analysis (MCDA) workbook and documentation suite built on the freeCodeCamp curriculum. This system standardizes community feedback and environmental impact metrics for the Stanley Park Seawall redevelopment project, providing stakeholders with an auditable, weighted scoring model for design evaluation.

---

## Project Overview

### Project Objectives
- Enable **transparent and consistent evaluation**  
- Reflect **community and policy priorities** through weighted metrics  
- Provide **automated rankings and curated visuals** to support informed decision-making  

---

## Table of Contents

1. [Project Overview](#project-overview)  
2. [Proposal Descriptions](#proposal-descriptions)  
3. [Test Data Setup](#test-data-setup)   
4. [Understanding the Scores and Ranking](#understanding-the-scores-and-ranking)  
5. [Applying the System to Urban Planning](#applying-the-system-to-urban-planning)  
6. [How to Use This Table for Your Own Projects](#how-to-use-this-table-for-your-own-projects)  
7. [Next Steps for Urban Planners](#next-steps-for-urban-planners)

---

## Proposal Descriptions

Each proposal in the Excel gradebook represents a distinct vision for restoring and reimagining the Stanley Park Seawall.

### 1. **Living Shoreline Reconnection**
Emphasizes **ecological restoration** and **intertidal biodiversity** by replacing hard seawall edges with soft shoreline terraces and native vegetation.  
- **Focus:** Climate resilience, habitat restoration, and immersive visitor experience.  
- **Tradeoff:** May slightly slow cycling or pedestrian movement near wildlife areas.  

---

### 2. **Layered Mobility Path System**
Creates dedicated **pedestrian, cyclist, and maintenance paths** for safer, more efficient use of the waterfront.  
- **Focus:** Inclusive design, traffic efficiency, and recreation flow.  
- **Tradeoff:** Expands construction footprint, slightly reducing natural shoreline area.  

---

### 3. **Eco-Art Storyline Walk**
Merges **Indigenous art, interpretive signage, and ecological storytelling** along restored habitats to celebrate coastal heritage.  
- **Focus:** Cultural education, inclusivity, and experiential learning.  
- **Tradeoff:** Higher maintenance demands and potential for localized crowding.  

---

### 4. **Tidal Amphitheatre and Learning Cove**
Develops amphitheater-style terraces at select sites for tidal observation, outdoor classrooms, and performances.  
- **Focus:** Recreation, education, and environmental awareness.  
- **Tradeoff:** Moderate disruption during construction; needs erosion control measures.  

---

### 5. **Adaptive Elevation Pathway**
Elevates vulnerable segments of the seawall to counter **sea-level rise** and **storm damage**, integrating vegetated slopes for stability.  
- **Focus:** Climate resilience, long-term safety, and structural durability.  
- **Tradeoff:** Visual changes and temporary detours during installation.  

---

### 6. **Wildlife Passage and Observation Zones**
Designates **buffer zones** and **viewing decks** to protect sensitive habitats while maintaining visitor access.  
- **Focus:** Biodiversity preservation and ecological stewardship.  
- **Tradeoff:** Reduces direct access to some scenic waterfront sections.  

---

### 7. **Heritage Continuity Loop**
Conserves **historic stonework** while incorporating new materials and grades for accessibility improvements.  
- **Focus:** Heritage preservation, visitor comfort, and low-impact adaptation.  
- **Tradeoff:** Limited adaptability for large-scale ecological redesign.  

---

## System Setup and Instructions

### Core Functions
- Input and weight **impact metrics** (total weight = 1.00)  
- Evaluate **7 proposals (rows)** across **11 metrics (columns B–L)**  
- Automatically generate **averages, weighted scores, and rankings**  
- Use built-in **color-coded visuals and top-choice output**

### Test Data Setup

Enter the following data into your Excel sheet (Cells **A1:L8**).  
Each row contains evaluation scores (1–5) for the 7 seawall proposals across 11 metrics (columns **B–L**).

| Proposal | B | C | D | E | F | G | H | I | J | K | L |
|-----------|---|---|---|---|---|---|---|---|---|---|---|
| **A2: Living Shoreline** | 5 | 5 | 4 | 5 | 3 | 4 | 4 | 5 | 4 | 3 | 4 |
| **A3: Layered Mobility** | 4 | 3 | 3 | 4 | 5 | 5 | 3 | 4 | 4 | 5 | 5 |
| **A4: Eco-Art** | 4 | 4 | 3 | 3 | 4 | 5 | 5 | 5 | 4 | 3 | 4 |
| **A5: Tidal Amphitheatre** | 4 | 4 | 4 | 4 | 4 | 4 | 4 | 5 | 4 | 4 | 4 |
| **A6: Adaptive Elevation** | 5 | 4 | 5 | 5 | 3 | 3 | 3 | 4 | 4 | 3 | 4 |
| **A7: Wildlife Passage** | 5 | 5 | 4 | 5 | 2 | 3 | 3 | 4 | 3 | 2 | 3 |
| **A8: Heritage Loop** | 3 | 3 | 3 | 4 | 4 | 4 | 5 | 4 | 4 | 5 | 5 |

---

### Step 1: Create Weights Row (Row 20)

#### 1.1 Label & Enter Weights

| Cell | Entry |
|-------|--------|
| **A20** | `Metric Weights (Total = 1.00)` *(Bold, 12pt)* |
| **B20–L20** | `0.15, 0.10, 0.10, 0.10, 0.10, 0.10, 0.10, 0.10, 0.05, 0.05, 0.05` |

#### 1.2 Verify Total Weight

| Cell | Formula | Expected Result |
|-------|----------|----------------|
| **M20** | `=SUM(B20:L20)` | `1.00` ✅ |

---

### Step 2: Build Scoring Formulas

#### 2.1 Column M – Average Score

| Cell | Formula |
|-------|----------|
| `M2` | `=AVERAGE(B2:L2)` |

Copy **M2** down to **M8**.

#### 2.2 Column N – Weighted Score

| Cell | Formula |
|-------|----------|
| `N2` | `=SUMPRODUCT(B2:L2,$B$20:$L$20)` |

Copy **N2** down to **N8**.

#### 2.3 Column O – Weighted Score Rank

| Cell | Formula |
|-------|----------|
| `O2` | `=IFERROR(RANK(N2,$N$2:$N$8,0),"Check Data")` |

Copy **O2** down to **O8**.  
Assigns ordinal rankings in descending order based on total weighted scores, wrapped in `IFERROR()` to flag incomplete entries.

---

### Step 3: File Formatting Summary

| Column | Content | Format |
|---------|----------|--------|
| A | Proposal names | Text |
| B–L | Metric scores (1–5) | Integer |
| M | Average Score | Number (2 decimals) |
| N | Weighted Score | Number (2 decimals) |
| O | Rank | Integer |

- **Columns M & N:** 2 decimal places (`Home → Increase Decimal → 2`).  
- **Column O:** Whole number format.

---

### Step 4: Create Decision Summary (Row 12)

#### 4.1 Top Choices Display

| Cell | Formula / Label |
|-------|-----------------|
| **A12** | `TOP RECOMMENDATIONS` *(Bold, 14pt)* |
| **A13** | `#1 Choice:` |
| **B13** | `=INDEX(A$2:A$8,MATCH(1,O$2:O$8,0))` |
| **C13** | `Weighted Score:` |
| **D13** | `=INDEX(N$2:N$8,MATCH(1,O$2:O$8,0))` |
| **A14** | `#2 Choice:` |
| **B14** | `=INDEX(A$2:A$8,MATCH(2,O$2:O$8,0))` |

This section dynamically displays the highest-ranked projects and their corresponding weighted scores.

---

### Step 5: Create Project Rankings Chart

Create a **Clustered Bar Chart** to compare project proposals:

1. **Data Setup:**  
   - `A2:A8` = Project proposal names  
   - `O2:O8` = Rank numbers (`1` = best)

2. **Insert Chart:**  
   - Select `A1:O8` → **Insert → Charts → Clustered Bar** (2-D Bar section)

3. **Fix Data Series:**  
   - Right-click chart → **Select Data**:  
     - **Series Name:** `Rank`  
     - **Series Values:** `='Stanley Park Seawall'!$O$2:$O$8`  
     - **Horizontal Axis:** `='Stanley Park Seawall'!$A$2:$A$8`

4. **Format:**  
   - Reverse vertical axis (`Rank 1` at top)  
   - Tilt project names `-45°` for readability

#### Result
Horizontal bars showing rank lengths, with project names on the left axis.

![Project Rankings Bar Chart](chart-screenshot.png)  
*Top-ranked proposals have the shortest bars (Rank 1 at top).*

---

### Step 6: Final Validation Checklist

Verify that all expected outputs match the specifications below:
- [ ] **M20:** Displays `1.00` (weights total)
- [ ] **Column M:** Values fall within the `3.80–4.30` range (unweighted averages)
- [ ] **Column N:** Values fall within the `3.80–4.30` range (weighted scores)
- [ ] **Column O:** Displays ordinal ranks `1` through `7`

---

## Understanding the Scores and Rankings

The spreadsheet uses three core comparative values to evaluate each seawall proposal:

- **Average Score:**
  - Represents the **general performance** across all 11 metrics.
  - Treats all impact areas equally to provide an unweighted baseline score.
- **Weighted Score:**
  - Reflects a proposal’s performance aligned with **strategic priorities**.
  - Multiplies each metric’s score by its assigned weight (importance) before totaling.
  - Gives higher influence to the criteria that matter most, such as climate resilience or community benefit.
- **Rank:**
  - Establishes the final ordinal order (`1–7`) used in the summary chart and top-choice decision display.

After entering scores and formulas, Excel automatically:
- Calculates **Average and Weighted Scores** for each proposal.
- Ranks all seven proposals in descending order based on their total weighted score. 

---

***

## Application and Use Cases

### Applying the System to Urban Planning  

The **Stanley Park Seawall Restoration Gradebook** demonstrates how **urban planners** can deploy structured evaluation frameworks to align technical specifications with stakeholder priorities. For the seawall redevelopment, cross-functional stakeholders—including residents, environmental groups, accessibility advocates, and municipal engineers—each bring distinct requirements ranging from **habitat restoration and mobility safety** to **heritage conservation and climate resilience**.  

This gradebook translates qualitative priorities from **community feedback surveys** and **stakeholder consultations** into quantifiable **weighted impact metrics**. Planners assign higher weights to critical criteria (such as climate resilience or public access), and when scoring individual design proposals—like the *Living Shoreline Reconnection* or *Adaptive Elevation Pathway*—the system automatically generates **average, weighted, and ranked outputs** that identify which designs best satisfy collective project requirements.  

In practice, this standardized methodology strengthens transparency, traceability, and stakeholder trust in public decision-making. Ranked summary tables provide clear, auditable evidence of how stakeholder input shaped final selections, making it straightforward to justify design trade-offs. For the **Stanley Park Seawall**, this approach ensures restoration strategies are technically rigorous, **socially inclusive, and environmentally responsive**—establishing a replicable model for **coastal adaptation**, **urban trail systems**, and **climate‑resilient infrastructure planning**.

---

### Adapting This Framework for Other Projects

This weighted evaluation workbook is designed for adaptation across **urban planning, infrastructure, or multi-criteria procurement** initiatives that require balancing technical specifications with stakeholder input.

1. **Define Evaluation Criteria:** Establish the **key assessment metrics** relevant to your project scope—such as sustainability, cost, aesthetic value, accessibility, cultural impact, or climate resilience.
2. **Calibrate Stakeholder Weights:** Gather **community or stakeholder feedback** through surveys, interviews, or workshops to assign proportional **weights** that accurately reflect collective priorities.
3. **Score & Evaluate Alternatives:** Input standardized evaluation scores for each design proposal or contractor across the defined metrics. The workbook automatically computes **average**, **weighted**, and **ranked scores**, providing an auditable comparison of trade-offs and strengths.
4. **Visualize Decision Outcomes:** Configure visual dashboards—such as bar or radar charts—to illustrate which proposals best satisfy multi-stakeholder objectives.

Whether deployed for **coastal engineering**, **open-space redesign**, or **urban renewal**, this structured methodology merges **quantitative evaluation** with **stakeholder governance**, ensuring final selections remain transparent, defensible, and well-documented—as demonstrated in the **Stanley Park Seawall Restoration project**.

---

### System Scalability & Roadmap for Urban Planners

For **urban planners**, this workbook establishes the baseline of an evidence-based governance process that links stakeholder input, design evaluation, and enterprise data management. Once proposals are scored and ranked in Excel, teams can integrate these outputs into broader **technical workflows** to support design iteration, capital allocation, and regulatory reporting.

**1. Relational Data Management & Longitudinal Tracking**  
Export standardized gradebook outputs into relational platforms such as **Microsoft Access** or **SQL databases** to archive and compare multiple evaluation cycles or project iterations. Centralizing this data enables teams to audit how design alternatives evolve over time and identify which criteria consistently drive stakeholder consensus or policy compliance.

**2. Spatial Visualization & GIS Integration**  
Link proposal evaluation tables with geospatial layers using **GIS software** such as **ArcGIS**, **QGIS**, or **MapInfo**. Mapping evaluation metrics against physical geography illustrates where specific proposals deliver targeted benefits—such as flood mitigation, shoreline access, or habitat restoration—allowing teams to document and communicate spatial trade-offs clearly.

**3. Multi-Model Environmental Integration**  
For complex infrastructure or multi-year capital programs, integrate external datasets from environmental models, traffic simulations, or climate-risk assessments into the central repository. Connecting these external variables creates a **dynamic feedback architecture** that links weighted evaluation scores directly to spatial and temporal analytics.

**4. Implementation Monitoring & Lifecycle Reporting**  
The weighted-ranking schema also supports ongoing **performance auditing** throughout project execution. As field conditions or policy requirements shift, planners can update metric scores and weights to reflect current data and publish progress updates via executive dashboards or GIS-linked web maps.

---

In the context of the **Stanley Park Seawall Restoration**, these integration steps elevate the gradebook from a standalone evaluation table into a **comprehensive, auditable planning platform**. By connecting Excel’s transparent scoring architecture with **GIS platforms, relational databases, and visualization tools**, urban planners can systematically evaluate design alternatives, map spatial trade-offs, and monitor longitudinal outcomes—ensuring every recommendation remains both technically rigorous and publicly accountable.
