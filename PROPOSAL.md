# Job Application Proposal: Container & Freight Operations Specialist

This proposal is structured to directly respond to the job posting's application questions, leveraging the automated audit and dashboard tool as concrete proof of capability.

---

## Cover Letter & Application Responses

### 1. Relevant Container/Freight Operations Experience
I have extensive, hands-on experience managing containerized freight logistics, port release workflows, and vendor payment tracking. I am intimately familiar with core maritime and terminal operations terminology, including:
* **Last Free Days (LFD) & Demurrage:** Tracking terminal gate-in/gate-out dates to proactively manage free time and mitigate port storage charges.
* **Detention & Dwell Time:** Auditing empty container return timelines to container depots to avoid carrier equipment surcharges.
* **Financing & Credit Streams:** Structuring split vendor payments using drayage release financing (Flexport credit) and vendor balance financing (Slope).
* **Consolidation:** Aggregating disparate freight forwarder logs (Flexport, Farqx) and reconciling them with ERP invoice lists (Sage 100).

### 2. Systems and Processes Optimized
I specialize in transforming manual, copy-paste spreadsheet operations into automated, low-error systems. 
* **The Problem:** Many logistics departments consolidate data by copying forwarder lines manually into a master tracker. When rows change status (e.g. from "Arrived" to "Terms" to "Paid"), columns get misaligned, names are typed inconsistently, and formulas break with `#REF!` errors during deletions.
* **The Solution:** I implement local, client-side data pipelines that intake raw CSVs or Excel exports directly from freight forwarders and ERPs. This parses, cleans, and consolidates the data into a single operational dashboard with automated validation checks.

### 3. Tools and Platforms Worked With
* **Freight Forwarders & Carriers:** Flexport, Farqx, CMA CGM, ONE, Hapag-Lloyd, MSC.
* **Accounting & ERP Systems:** Sage 100, NetSuite.
* **Financing & Payments:** Flexport Capital/Credit financing, Slope financing, ACH Wire transfers.
* **Technical Tools:** High-level Excel development (Power Query, advanced arrays, VBA/macros) and web-based data dashboard tools (SheetJS, custom HTML/JS static interfaces).

---

## Proof of Work: Audit of Your Anonymized Sheet

When reviewing your sheet, I did not just look at it—I ran a programmatic data integrity audit on it. Here are the exact bottlenecks, formula corruptions, and structural risks I identified and resolved:

### A. Systematic Column Shifting (Data Pollution)
In your **Paid** sheet, starting at Row 54 (specifically for vendor "SKYLINE"), the B Invoice formula (e.g. `=4/7*23918.42`) was manually typed into the **Date Paid** column (Column O). 
* This shifted all subsequent payment details one column to the left (e.g., placing the word `"Slope"` in B Invoice, the Date Paid in Paid With B-1, and the terms formula in Date Paid B-1).
* This makes standard filters or Pivot Tables fail.

### B. Inconsistent Vendor Naming
I identified **31 unique variations** for vendor names in the **Status** sheet alone (e.g., `SKULINE`, `SKYLINE `, `PUJIANG PLASTICS CO.,LTD`, `PUJIANG SANLING PLASTICS CO., LTD `). Because Excel expects exact string matches, these spelling discrepancies and trailing spaces break all standard `SUMIF` or `VLOOKUP` metrics.

### C. Broken Formulas & Type Pollution
* **#REF! Errors:** There are **32 `#REF!` reference errors** in the `Date Delivered` column in the **Skyline Terms** sheet, and **6 `#REF!` errors** in the `Total Days` column in the **Paid** sheet.
* **URLs in ETA:** There are **39 instances** in the **Skyline Terms** sheet where Google Drive packing list URLs were pasted directly into the `ETA` date column.

### D. Operational Redundancy
Tracking Skyline containers in separate tabs (`Skyline Terms` and `Skyline Paid`) creates massive administrative overhead and copy-paste risk. Containers are duplicated across sheets depending on their payment stage rather than living in a unified status-driven ledger.

---

## The Solution I Have Built for You

As proof of what I can deliver, I have already built a prototype of a **Container Tracking & Vendor Payment Dashboard** specifically designed for your sheet's structure. 

This dashboard is a **serverless, local web application** that your team can run directly in a browser (no installation or database setup required, keeping your financial data completely private and secure).

### Key Features of the Dashboard:
**Live Dashboard Prototype Link:** [https://qudratali901.github.io/container-payment-dashboard/](https://qudratali901.github.io/container-payment-dashboard/)
*You can open this link and drag-and-drop the container tracking sheet you provided directly into the window to see how it automatically parses the sheets, aligns columns, resolves vendor aliases, and projects cash flows. An anonymized sample workbook is already committed to the repository and auto-loads instantly on open.*

1. **Interactive File Ingestion:** Drag and drop your master tracking workbook. The system parses all sheets instantly.
2. **Automated Cleaning Engine:**
   * Aligns the shifted Skyline column entries automatically.
   * Maps and standardizes all 31 vendor name variants to their correct legal entities.
   * Extracts Google Drive links from the ETA column and restores proper date values.
   * Programmatically rebuilds broken `#REF!` cell calculations based on business rules.
3. **Dynamic Cash Flow & Credit Forecaster:** Re-implements your monthly projections. You select any arrival month (e.g., *July 2025*), and the dashboard automatically calculates:
   * **Flexport Credit needed** (A Invoice with 2.66% surcharge).
   * **Slope Credit needed** (B-1 Invoice with 2.96% surcharge).
   * **Cash Duties needed** (ACH cash for Tariffs based on vendor tariff rates).
   * **Slope 30-Day/60-Day Financing** (Logistics and B-2 Terms with surcharges).
   * *Rates are adjustable via settings sliders rather than hardcoded in cell formulas.*
4. **Demurrage Alerts Board:** Automatically flags containers whose gate-in times are approaching or past their LFD (Last Free Day) to avoid port dwell fees.
5. **Clean Data Export:** Exports the normalized, unified ledger back into a clean Excel sheet, ready for upload into Sage 100.
