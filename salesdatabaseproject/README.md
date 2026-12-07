# Tokkia Matcha House Operations & Procurement Database

**The Tokkia Matcha House Operations & Procurement Database** is a multi-sheet relational workbook and system documentation suite expanding on the freeCodeCamp curriculum. Built around a hospitality renovation and retail rollout case study, it centralizes budget tracking, contractor labor agreements, and supply-chain procurement into an auditable Excel system. By linking cross-sheet dependencies with automated validation and visual KPI reporting, this architecture transforms fragmented operational records into real-time decision support.

## Project Overview

The **Tokkia Matcha House Operations & Procurement Database** is a structured Excel system engineered to unify cost governance, contractor lifecycle management, procurement tracking, and executive reporting. It demonstrates applied spreadsheet automation—integrating nested conditional logic, cross-sheet `INDEX-MATCH` lookups, strict data validation rules, and dynamic visual dashboards.

### Objectives
- Consolidate multi-departmental operational data into a single, relational workbook.  
- Establish real-time financial visibility for budget governance and variance tracking.  
- Automate supplier and contractor dependency tracking through cross-sheet lookup formulas.  
- Deliver self-updating executive metrics and visual status indicators for stakeholder reporting.

## Table of Contents

1. [Project Overview](#project-overview)
2. [Project Database Setup (Step-by-Step)](#project-database-setup-step-by-step)
   - [Sheet 1: Cost & Budget Tracking](#sheet-1-cost--budget-tracking)
   - [Sheet 2: Contractor & Labor Management](#sheet-2-contractor--labor-management)
   - [Sheet 3: Procurement & Deliveries](#sheet-3-procurement--deliveries)
   - [Sheet 4: Dashboard](#sheet-4-dashboard)
3. [Applying the System to Architecture](#applying-the-system-to-architecture)
4. [How to Use This Table for Your Own Projects](#how-to-use-this-table-for-your-own-projects)

##  Project Database Setup (Step-by-Step)

**Final Workbook Structure (4 Sheets):**
- **Cost & Budget Tracking** → Expenses & payment monitoring  
- **Contractor & Labor Management** → Team, contracts, and materials linkages  
- **Procurement & Deliveries** → Materials tracking and delivery insights  
- **Dashboard** → Executive summaries and charts  

---

## SHEET 1: COST & BUDGET TRACKING

### Step 1: Headers (Row 1)

A: Category | B: Item Description | C: Supplier | D: Quantity | E: Unit Cost (£)
F: Total Cost (£) | G: Budgeted Amount (£) | H: Variance (£) | I: Payment Status | J: Notes

---

### Step 2: Example Row

A2: Design
B2: Architectural Design Fees
C2: Stephenson-Edwards Studio
D2: 1
E2: 25000
F2: =D2*E2
G2: 28000
H2: =G2-F2
I2: Paid
J2: Final burrow layout approved Apr 5

**Copy `F2` and `H2` formulas** down the table to auto-calculate totals and variances.

---

### Step 3: Data Validation

Range: I2:I100
Go to: Data → Data Validation → List
Options: "Paid, Pending, Partial (50%), Overdue"

---

### Step 4: Conditional Formatting

- **For Variance (H):** Format cells where value `< 0` → Red fill  

## SHEET 2: CONTRACTOR & LABOR MANAGEMENT

### Step 1: Headers

A: Contractor | B: Role | C: Task | D: Start Date | E: End Date |
F: Contract Value (£) | G: Amount Paid (£) | H: Remaining (£) |
I: Status | J: Required Materials | K: Key Delivery Date | L: Delivery Status

---

### Step 2: Core Formulas

```excel
H2: =F2-G2

J2: =IF(A2="Lumina Studio","Pendant Lamps, Matcha Counter Lighting",
IF(A2="EcoBuild Ltd","Bamboo Floor Planks","General Materials"))

K2: =IF(ISNUMBER(SEARCH("Bamboo",J2)),
INDEX('Procurement and Deliveries'!D:D,
MATCH("Bamboo Floor Planks",'Procurement and Deliveries'!A:A,0)),"")

L2: =IF(J2="General Materials","",
IFERROR(INDEX('Procurement and Deliveries'!G:G,
MATCH(LEFT(TRIM(J2),FIND(",",TRIM(J2)&",")-1),
'Procurement and Deliveries'!A:A,0)),"No Match"))
```

---

## SHEET 3: PROCUREMENT & DELIVERIES

### Step 1: Headers & Dropdowns

A: Item | B: Supplier | C: Order Date | D: Expected Delivery |
E: Received Date | F: Quantity | G: Status | H: Invoice #

**Create Status Dropdown:**
`G2:G100 → Data → Data Validation → List: "Pending, Delivered, Delivered (Late), Cancelled"`

---

### Step 2: Dashboard Summary (A23:B26)

A23: Total Items Ordered B23: =COUNTA(A2:A22)
A24: Pending Deliveries B24: =COUNTIF(G2:G22,"Pending")
A25: Delivered (Late) B25: =COUNTIF(G2:G22,"Delivered (Late)")
A26: % Delivered (on time) B26: =COUNTIF(G2:G22,"Delivered")/COUNTA(A2:A22)

---

### Step 3: Delivery Status Pie Chart

A28: Delivered B28: =COUNTIF(G2:G22,"Delivered")
A29: Pending B29: =COUNTIF(G2:G22,"Pending")
A30: Delivered Late B30: =COUNTIF(G2:G22,"Delivered (Late)")

text

**Insert:** Pie → 2-D Pie → Position near D23  
**Colors:**  
✅ Green = Delivered  
🟧 Yellow = Pending  
🔴 Red = Delivered Late  

---

## SHEET 4: DASHBOARD

### Step 1: Key Metrics (A1:B8)

A1: 🏗️ TOKKIA MATCHA HOUSE DASHBOARD (merge A1:F1)
A3: Total Budget B3: =SUM('Cost and Budget Tracking'!G:G)
A4: Total Spent B4: =SUM('Cost and Budget Tracking'!F:F)
A5: Remaining Budget B5: =B3-B4
A6: % Budget Spent B6: =B4/B3
A7: Over/Under Budget B7: =SUM('Cost and Budget Tracking'!H:H)
A8: Items Paid B8: =COUNTIF('Cost and Budget Tracking'!I:I,"Paid")

---

### Step 2: Top 5 Expenses

A11: TOP 5 EXPENSE CATEGORIES (merge A11:C11)
A12: Design B12: =SUMIF('Cost and Budget Tracking'!A:A,A12,'Cost and Budget Tracking'!F:F)
C12: =B12/$B$3 (copy down, format as %)

---

### Step 3: Budget Doughnut Chart

E20: Budget Remaining F20: =B3-B4
E21: Total Spent F21: =B4

text

Insert → **Doughnut Chart** → Colors:  
🟢 Green = Remaining  
🔴 Red = Spent  

---

### Step 4: Top-5 Bar Chart
Select `A12:B16` → Insert → Column Chart → Clustered Column  
Set title: **“Top 5 Expense Categories”**  
Enable **Data Labels → Outside End**

---

### Step 5: Procurement Summary

A20: Procurement Status
A21: Pending Deliveries B21: =COUNTIF('Procurement and Deliveries'!G:G,"Pending")
A22: Delivered On Time B22: =COUNTIF('Procurement and Deliveries'!G:G,"Delivered")
A23: Delivered Late B23: =COUNTIF('Procurement and Deliveries'!G:G,"Delivered (Late)")

---

## Formatting & Branding
- **Currency:** Home → Format Cells → Currency (£)  
- **Percentages:** 0 decimal points  
- **Dashboard:** View → Freeze Top Row  
- **Conditional Formatting:**  
  - Variance < 0 → 🔴 Red fill  
  - Pending → 🟧 Orange fill  
  - Delivered → 🟩 Green fill  
- **Charts:** Use *earthy green & brown tones* for a Tokkia brand aesthetic  

---

## ✅ Final Deliverable
You’ll have a **4-tab integrated Excel workbook** with:  
- Auto-updating totals and variances  
- Linked contractor and procurement data  
- Real-time dashboard metrics  
- Executive-ready visual summaries  

## Applying the System to Architecture

Although the **Tokkia Matcha House Operations & Procurement Database** was developed for a hospitality rollout, its relational structure directly supports how architecture and design firms plan, manage, and deliver complex capital projects. Architectural practices routinely balance multiple cost centers—consultant fees, materials procurement, labor contracts, and client billing—making this system a scalable, data-driven project governance framework. Consolidating these cross-functional operations into a single linked workbook establishes an auditable, real-time record of budgets, schedules, and supplier performance.

The workbook functions as a lightweight operational management hub, ideal for studios executing hospitality, retail, or interior architecture projects where precision and cross-team coordination are critical. Each linked sheet mirrors how architectural workflows progress: from conceptual design budgets and contractor tenders to material sourcing and delivery verification. Consequently, project leads gain immediate visibility into expenditure trends, supply-chain bottlenecks, and payment variances—enabling proactive risk mitigation rather than reactive troubleshooting.

For creative and boutique studios, this architecture bridges the gap between design execution and operational governance, embedding financial traceability directly into the project lifecycle. The system elevates standard spreadsheet tools into a centralized operational dashboard—aligning design intent, cost control, and project delivery within a single, accessible platform.

---

## Adapting This System for Your Own Projects

To configure this relational workbook for your own operational workflow, replace the sample records in each tab with your project-specific categories, deliverables, and vendors:

- **Sheet 1 (`Cost & Budget Tracking`):** Define your primary cost centers—such as design, materials, or fabrication—and input associated unit costs, quantities, and approved budget baselines.
- **Sheet 2 (`Contractor & Labor Management`):** Populate your active consultants, contractors, and scope deliverables, linking their required materials and contracted start/end dates.
- **Sheet 3 (`Procurement & Deliveries`):** Connect ordered materials with vendor records and expected delivery dates to automate supply-chain tracking.
- **Sheet 4 (`Dashboard`):** Review the auto-updating charts and KPI summaries to monitor budget variance and procurement reliability in real time.

Teams can deploy this framework not merely as a static budget ledger, but as an auditable operational tracking tool—translating granular line items into a clear, verifiable record of resource allocation, workflow efficiency, and vendor accountability across the entire project lifecycle.

---

### Conclusion

The **Tokkia Matcha House Operations & Procurement Database** demonstrates how a modular, well-documented spreadsheet architecture can empower architecture and design firms to operate with greater precision. By integrating financial baselines, contractor deliverables, and procurement metrics, the platform supports evidence-based project management—enabling teams to balance creative execution with strict operational accountability. Whether deployed for urban renovations, residential interiors, or multi-phase commercial builds, this model promotes data integrity, transparency, and repeatability across every stage of delivery.
