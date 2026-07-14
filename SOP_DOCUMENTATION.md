# Standard Operating Procedure (SOP) & Training Guide: Container Tracking & Vendor Payment Dashboard

**Document Reference:** SOP-OPS-001  
**Version:** 1.0  
**Effective Date:** July 15, 2026  
**Owner:** Freight & Logistics Operations Team  

---

## 1. Document Purpose & Scope

This Standard Operating Procedure (SOP) outlines the guidelines, rules, and technical workflows for consolidating container tracking logs, managing split vendor invoices, projecting monthly cash/credit requirements, and auditing data integrity. 

This procedure applies to the logistics operations, accounting, and finance teams responsible for managing import shipments, port releasing, and financing credit lines.

---

## 2. Key Bottlenecks Audited (The "Why")

Before implementing this dashboard, container data was managed through manual Excel input sheets. A programmatic audit of the raw data revealed the following issues, which this dashboard automatically resolves:

1. **Systematic Column Shifting (Paid Sheet):** For vendor "SKYLINE" (starting at Row 54), manual entry placed the B Invoice amount formula (e.g. `=4/7*...`) into the **Date Paid** column (Column O). This shifted subsequent entries to the left:
   * **B Invoice** (Column P) contained the text `"Slope"`.
   * **Paid With (B-1)** (Column Q) contained Date Paid.
   * **Date Paid (B-1)** (Column R) contained the Terms Invoice formula.
   * **NPC Invoice with Terms** (Column S) contained the Due Date.
   * **Paid With (B-2)** (Column U) contained the Date Paid.
   * This shifted structure broke automated data aggregation.
2. **Vendor Name Variations:** The tracker contained **31 unique variants** of vendor names in the **Status** sheet alone (e.g., `SKULINE`, `SKYLINE `, `PUJIANG PLASTICS`, etc.). These spelling differences prevent standard Excel formulas (like `SUMIF` or `VLOOKUP`) from functioning.
3. **Broken Formulas (#REF!):** Row deletion and manual copying created **32 `#REF!` errors** in the `Date Delivered` column in **Skyline Terms** and **6 `#REF!` errors** in the `Total Days` column in **Paid**.
4. **Data Type Pollution:** Packing List links were pasted into the `ETA` column for **39 rows** in **Skyline Terms**. In the **Paid** sheet, actual dates were written in the `Total Days` duration column.
5. **Multi-Tab Redundancy:** Keeping separate sheets for `Skyline Terms` and `Skyline Paid` forced operations to duplicate records and manually copy-paste rows as payment statuses changed, leading to records falling out of sync.

---

## 3. The Cleansing Engine & Business Rules

The dashboard's automated cleaning engine processes uploaded files and normalizes them in memory using these rules:

### A. Vendor Alias Standardizing
Any raw vendor name is checked against a dictionary and normalized to its official legal name:
* `SKYLINE`, `SKULINE`, `SKYLINE ` $\rightarrow$ **Shenzhen Skyline Packaging Co., Ltd**
* `SIMPLY`, `SIMPLY `, `Simply` $\rightarrow$ **Simply Packaging Sdn. Bhd.**
* `SANLING`, `PUJIANG SANLING` $\rightarrow$ **Pujiang Sanling Plastics Co., Ltd**
* `ZHEJIANG SANLING` $\rightarrow$ **Zhejiang Sanling New Material Co., Ltd**
* `BOYEEZON`, `ZHUHAI BOYEEZON` $\rightarrow$ **Zhuhai Boyeezon Technology Co., Ltd**

### B. Shift Recovery Rule
If a container row for "Shenzhen Skyline Packaging Co., Ltd" has the text `"Slope"` in Column P (Normally B Invoice) and a formula in Column O (Normally Date Paid), the parser shifts columns O through U back into alignment:
* **Date Paid (A)** (Col O) $\rightarrow$ Set to `None`
* **B-1 Invoice (4/7)** (Col P) $\rightarrow$ Takes the value from Col O (the 4/7 formula)
* **Paid With (B-1)** (Col Q) $\rightarrow$ Takes the value from Col P (the payment method, e.g., `"Slope"`)
* **Date Paid (B-1)** (Col R) $\rightarrow$ Takes the value from Col Q (the Date Paid)
* **B-2 Terms Invoice (3/7)** (Col S) $\rightarrow$ Takes the value from Col R (the 3/7 formula)
* **Notes** (Col T) $\rightarrow$ Reset to blank
* **Paid With (B-2)** (Col U) $\rightarrow$ Takes the value from Col T (the payment method, e.g., `"Slope"`)
* **Date Paid (B-2)** (Col V) $\rightarrow$ Takes the value from Col U (the Date Paid)

### C. URL Recovery Rule
If a cell in the `ETA` column contains the text `drive.google.com`, the engine moves this URL to the `Packing List` column. If the `LFD` (Last Free Day) is populated, it estimates the ETA as `LFD - 4 days` (the typical free dwell window).

### D. Formula Repair Rule
All `#REF!` cells are replaced with clean programmatic calculations:
* **Last Free Day (LFD):** Set to `ETA + 4 days` for Skyline, or kept as raw date for other vendors.
* **Total Days (Dwell Time):** If `LFD` and `Empty Return` are available, calculates `Empty Return - LFD` (must be $\ge 0$). Otherwise, returns `0` days.
* **Skyline Payment Splits:** If pricing is available but split invoice numbers are missing or hardcoded incorrectly, the engine calculates:
  * **B-1 Invoice (4/7 amount):** `(Total Dollar Value - A Invoice) * 4 / 7`
  * **B-2 Terms (3/7 amount):** `(Total Dollar Value - A Invoice) * 3 / 7`

---

## 4. Cash Flow & Credit Forecasting

The **Cash Flow Forecast** tab consolidates arriving containers and forecasts financial requirements.

### Payment Surcharges
Import logistics credit facilities charge dynamic surcharges that must be accounted for in budgeting:
1. **Flexport Credit (A Invoice):** Used to finance drayage and terminal releases. A **2.66% transaction fee** is added (e.g. `Flexport Credit Needed = A Invoice * 1.0266`).
2. **Slope Credit (B-1 Invoice):** Used to pay vendor balance upon container release. A **2.96% transaction fee** is added (e.g. `Slope Credit Needed = B-1 * 1.0296`).
3. **Cash Tariffs (Cash Needed):** Tariffs must be paid in cash through ACH. Calculated as:
   $$\text{Tariffs Cash Needed} = \text{A Invoice} \times \text{Vendor Tariff Rate}$$
   *Standard Tariff Rates:*
   * Shenzhen Skyline: **35.5%**
   * Simply Packaging: **13.0%**
   * Pujiang Sanling: **35.5%**
4. **Logistics Surcharge:** Est. local logistics fees are financed through Slope 30-day lines, adding a **2.66% surcharge**.
5. **Slope Credit (B-2 Terms Invoice):** Paid 60 days after release. A **2.96% transaction fee** is added.

---

## 5. Step-by-Step Operator Guide

Follow these steps weekly to update files and review demurrage alerts:

### Step 1: Export Raw Files
Export the weekly shipping status log from Flexport/Farqx and the latest unpaid PO reports from Sage 100.

### Step 2: Open the Dashboard
Open `index.html` in Google Chrome or any modern web browser.
* *Note:* If the dashboard is hosted on a local directory server, it will automatically attempt to fetch and parse the local spreadsheet file `Container Payment List  (8).xlsx` instantly upon load.

### Step 3: Upload the Tracker
If not auto-loaded, drag and drop the `Container Payment List  (8).xlsx` tracking workbook into the dotted upload zone, or click **Upload Excel** in the header.
* The loading spinner will run for 1–2 seconds as the parsing engine corrects names, shifts columns, and cleans URLs.

### Step 4: Review Demurrage Risks
Navigate to the **Overview** tab. Review the **Demurrage Risk List**.
* Red alerts indicate containers that are past their Last Free Day and are currently accumulating port demurrage charges. Call the drayage company immediately for an update.
* Orange alerts indicate containers whose Last Free Day is arriving in the next 48 hours.

### Step 5: Check Cash Projections
Navigate to the **Cash Flow Forecast** tab:
1. Select the ETA Month you wish to forecast from the dropdown menu.
2. Adjust the **Flexport** and **Slope** fee percentage sliders in the sidebar if financing rates have changed.
3. Click **Recalculate Cash Flow** to update projections.
4. Review the totals summary card to allocate credit line limits and ACH cash for duties.

### Step 6: Verify Audits
Navigate to the **Data Clean & Audit** tab. Review the action list to see exactly what rows, spelling errors, and dates were corrected in the Excel sheet.

### Step 7: Save Clean Data
Click **Export Clean Sheet** in the header to save a consolidated, normalized Excel spreadsheet back to your local computer. Use this clean file to update records in Sage 100.
