# STANDARD OPERATING PROCEDURE (SOP)
## JSW DHARAMTAR PORT — BID LEDGER APPLICATION
### Digital Procurement Workspace — Commercial Evaluation & Comparison System

---

## DOCUMENT CONTROL INFORMATION

| Parameter | Details |
| :--- | :--- |
| **Document Title** | Standard Operating Procedure: JSW Dharamtar Port Bid Ledger Application |
| **Document Identifier** | SOP-JSW-DP-PROC-001 |
| **Application Name** | JSW Dharamtar Port — Bid Ledger (Digital Procurement Workspace) |
| **Version** | 2.4 (Production Release) |
| **Effective Date** | November 2026 |
| **Review Frequency** | Annual / On System Update |
| **Document Custodian** | Commercial & Sourcing Department, JSW Dharamtar Port |
| **Target Audience** | Procurement Officers, Commercial Analysts, Sourcing Managers, Technical Evaluators, Heads of Procurement, System Administrators |
| **Security Classification** | Internal Use Only — Commercial In Confidence |

---

## 1. PURPOSE & OBJECTIVES

### 1.1 Purpose
The purpose of this Standard Operating Procedure (SOP) is to establish a mandatory, uniform, and auditable process for operating the **JSW Dharamtar Port Bid Ledger Application**. This system automates the ingestion, normalization, side-by-side commercial evaluation, L1 vendor determination, and report generation for goods and services procurement tenders at JSW Dharamtar Port.

### 1.2 Key Objectives
* **Commercial Transparency**: Standardize commercial comparisons between Initial (First) and Negotiated (Last) vendor quotations.
* **Accuracy in L1 Detection**: Automatically detect L1 (lowest qualified rate) on an item-by-item and aggregate basis while strictly eliminating technically rejected/disqualified vendors.
* **Savings Tracking**: Calculate actual cost savings against Purchase Requisition (PR) valuation rates and historical Last Purchase Order (LPO) benchmarks.
* **Format Standardization**: Generate board-ready, pre-formatted, and styled Microsoft Excel comparison workbooks conforming to JSW corporate procurement guidelines.
* **Data Integrity & Confidentiality**: Guarantee that all procurement files are processed locally in-memory within the organization's execution boundary, with zero external third-party cloud data transmission.

---

## 2. SCOPE & OPERATIONAL MODES

This SOP applies to all procurement activities conducted by JSW Dharamtar Port across two dedicated operation modes:

```
                            +------------------------------------+
                            |    JSW DHARAMTAR PORT BID LEDGER   |
                            +------------------------------------+
                                              |
                   +--------------------------+--------------------------+
                   |                                                     |
                   v                                                     v
       +-----------------------+                             +-----------------------+
       |  SUPPLIER COMPARISON  |                             |   SERVICE COMPARISON  |
       +-----------------------+                             +-----------------------+
       | * Goods, Spares &     |                             | * Service Contracts   |
       |   Consumables         |                             | * AMC, Repairs & Port |
       | * Matched via complete|                             |   Operations          |
       |   Material Code       |                             | * Matched via Service |
       | * Lead time in days   |                             |   Code / Activity No. |
       +-----------------------+                             +-----------------------+
```

### 2.1 Supplier Comparison Mode
* **Scope**: Procurement of physical materials, plant equipment, conveyor spares, marine berth equipment, and bulk consumables.
* **Matching Key**: Matches Bid History records with PR records using the complete **Material Code** (preserving alphanumeric codes and sanitizing scientific notation).
* **Delivery Metric**: Analyzes delivery lead time specified in days/weeks.

### 2.2 Service Comparison Mode
* **Scope**: Hiring of service contractors, maintenance contracts (AMC), stevedoring, tugboat services, civil maintenance, and equipment overhaul.
* **Matching Key**: Matches Bid History records with PR records using **Service Code / Activity Number**.
* **Delivery Metric**: Analyzes operational execution schedule (in weeks).

---

## 3. SYSTEM ARCHITECTURE & PREREQUISITES

### 3.1 Software Architecture & Tech Stack
* **Runtime**: Python 3.9+ (64-bit).
* **Core Framework**: Streamlit (>= 1.36) for responsive UI and reactive computation.
* **Data Manipulation**: Pandas (>= 2.1) for vectorization, grouping, and chronological sorting.
* **Spreadsheet Engine**: OpenPyXL (>= 3.1) and Xlrd (>= 2.0.1) for high-fidelity styled Excel generation and ingestion.
* **Branding Assets**: Port emblem and corporate logos located at `Images/jsw.png` or `Logo.png`.

### 3.2 Directory Structure
```
C:\Users\Admin\Downloads\BID\
│
├── app.py                     # Main application logic & processing engine
├── requirements.txt           # Python library dependencies
├── Logo.png                   # JSW corporate brand logo
├── Images\
│   └── jsw.png                # Port UI brand icon
└── SOP_JSW_Dharamtar_Port_Bid_Ledger.md   # This Standard Operating Procedure
```

### 3.3 Security & Data Privacy
The application runs as a local web server process. All uploaded files (bids, PRs, technical ratings) reside purely in active RAM during the session. No data is stored in external databases or sent to external cloud APIs.

---

## 4. INPUT FILE SPECIFICATIONS & REQUIREMENTS

The application requires up to three input Excel workbooks. Each file must adhere to standard schemas exported from JSW procurement portals (e.g., SAP, Ariba, or custom e-bidding tools).

### 4.1 File 1: Bid History Workbook (Mandatory)
Contains the raw quotation audit trail across bidding rounds.

| Mandatory Field | Functional Description | Expected Variations / Fallbacks |
| :--- | :--- | :--- |
| **Supplier** | Name of the bidding vendor | Must identify the vendor entity |
| **Item Order** | Line item sequence number | Numerical sequence (1, 2, 3...) |
| **RFQ item number** | Line reference in RFQ | `RFQ Item Number`, `SR.NO.`, `Line` |
| **Material Code / Service Code** | Identification code | Material Code for goods, Activity Number for services |
| **Item Name / Description** | Short title of material or service | `Item Name`, `Description` |
| **Item Text / Long Text** | Detailed technical specification | `Item Text`, `Service Long Text` |
| **Quantity & UOM** | Procurement volume and metric unit | `Qty`, `Quantity`, `UOM`, `Unit` |
| **Event Bid Version** | Bidding round identifier | `1`, `2`, `3` ... used for round chronological sorting |
| **Submit Date & Time** | Timestamp of bid submission | Used for sub-version tie-breaking (`DD/MM/YYYY`, `HH:MM:SS`) |
| **Unit Quotation / Price** | Quoted base price per unit | `Quotation`, `Price`, `Rate` |
| **LPO Number** | Last PO reference number | Extracted from composite strings e.g. `0930007365,INR,20230331` |
| **LPO Vendor Code** | Prior vendor code reference | Direct vendor code string |
| **LPO Price / LPO Rs** | Prior purchase unit rate | Numerical prior rate |

### 4.2 File 2: Purchase Requisition (PR) Workbook (Recommended)
Contains sanctioned engineering budget estimates and approved baseline prices.

* **Supplier Mode Matching**:
  * Mandatory Column: `Material` (Material Code).
  * Rate Columns: `Valuation Price` (PR Unit Rate).
  * Total Columns: `Total Value` (PR Total Sanctioned Amount).
* **Service Mode Matching**:
  * Mandatory Column: `Activity number`, `Activity`, `Service Number`, or `Service Code`.
  * Rate Columns: `Gross Price`, `Valuation Price`, `Rate`, or `Unit Price`.
  * Total Columns: `Net Value`, `Total Value`, or `Total Amount`.
  * Secondary Metadata: `Quantity`, `Base Unit of Measure`, `Short Text`.

### 4.3 File 3: Questions & Commercial Terms Workbook (Recommended)
Supplies commercial parameters, deviations, and technical evaluation outcomes.

* **Layout Structure**: Multi-column matrix where columns represent vendor names (often marked with an `Answer` row) and rows represent evaluation criteria.
* **Captured Commercial Fields**:
  * **Incoterms & Location**: e.g., Ex-Works, FOR Dharamtar Port, CIF Nhava Sheva.
  * **Delivery Schedule**: Stated lead time (in days or weeks).
  * **Price Validity**: Number of calendar days quotes remain binding.
  * **Standard Payment Terms**: Milestone payment terms and credit periods.
  * **Warranty / Guarantee**: Warranty duration for equipment or workmanship.
  * **Liquidated Damages (LD)**: LD applicability, LD clause percentage, cumulative caps.
  * **Scope of Work / Supply**: Vendor statement of compliance with scope.
  * **Freight Charges**: Lump-sum or percentage freight additions.
  * **Contact Details**: Contact Person Mobile Number and Email Address.
  * **Technical Rating / Recommendation**: Technical compliance status (e.g., `Technically Qualified`, `Disqualified`, `Technically Rejected`).

---

## 5. STEP-BY-STEP OPERATING PROCEDURE

```
+---------------------------------------------------------------------------------+
|                                OPERATIONAL WORKFLOW                             |
+---------------------------------------------------------------------------------+
|  STEP 1: Launch Application Terminal -> 'streamlit run app.py'                  |
|                                   |                                             |
|  STEP 2: Select Operational Mode (Supplier Comparison vs Service Comparison)    |
|                                   |                                             |
|  STEP 3: Upload Source Workbooks (Bid History + PR File + Terms File)           |
|                                   |                                             |
|  STEP 4: Confirm Ingestion Status Indicators & Multi-Sheet Navigation           |
|                                   |                                             |
|  STEP 5: Automated Processing (Version Sorting, L1 Detection, Savings Parsing)  |
|                                   |                                             |
|  STEP 6: Perform On-Screen Visual Audit & Line-Item Filtering                   |
|                                   |                                             |
|  STEP 7: Export Formatted Excel Workbook for Management Approval                |
+---------------------------------------------------------------------------------+
```

### STEP 1: Application Launch & Initialization
1. Open PowerShell or Command Prompt on the designated host workstation.
2. Navigate to the project root directory:
   ```powershell
   cd C:\Users\Admin\Downloads\BID
   ```
3. Verify that virtual environment or required libraries are available:
   ```powershell
   pip install -r requirements.txt
   ```
4. Launch the application:
   ```powershell
   streamlit run app.py
   ```
5. The default web browser will automatically open to `http://localhost:8501`. If not, open Google Chrome or Microsoft Edge and navigate to `http://localhost:8501`.

---

### STEP 2: Mode Selection
On the entry screen, select the procurement channel relevant to the tender:

1. **Click "Open Supplier Comparison →"**:
   * Use for raw materials, machinery components, spares, steel items, electrical parts.
2. **Click "Open Service Comparison →"**:
   * Use for port operational services, maintenance contracts, equipment hire, stevedoring.

> [!NOTE]
> If an operator needs to switch modes mid-session, click the **"⌂ Change Type"** button in the Actions panel. This clears cached session buffers and returns to the initial selection screen.

---

### STEP 3: File Upload & Ingestion
In the **Upload & Prepare** dashboard, ingest the three tender workbooks:

1. **Panel 1 — 📊 Bid History**:
   * Click **Browse files** or drag-and-drop the exported Bid History workbook (`.xlsx`, `.xls`, or `.csv`).
   * Verify that the status chip displays: `✓ Bid History — <Filename>`.
2. **Panel 2 — 📋 Purchase Requisition (PR)**:
   * Upload the authorized SAP/ERP PR export.
   * Verify status displays: `✓ PR File — <Filename>`.
3. **Panel 3 — 📑 Questions & Terms**:
   * Upload the technical evaluation and commercial questionnaire export.
   * Verify status displays: `✓ Questions & Terms — <Filename>`.

---

### STEP 4: Ingestion Verification & Multi-Sheet Selection
1. Inspect the **Current Status Panel**:
   * All three items must ideally display green checkmarks (`✓`).
   * If a multi-sheet Bid History workbook was uploaded, an **Advanced → Sheet** dropdown will appear. Ensure the active bidding sheet (e.g., `Bid History`, `Sheet1`, or `Quotation`) is selected.
2. Check that the metric cards update:
   * **Items / Services**: Reflects total unique line items in the tender.
   * **Vendors**: Reflects count of unique bidding suppliers detected.

---

### STEP 5: Automated Business Logic Execution
The processing engine automatically executes the following calculations:

#### 5.1 Chronological Bid Separation (Initially Quoted vs Negotiated)
* **First Bid (Initially Quoted)**: Evaluated from the earliest `Event Bid Version`. If multiple identical versions exist, ties are resolved using the earliest `Submit Date` and `Submit Time`.
* **Last Bid (Negotiated / Final)**: Evaluated from the highest `Event Bid Version` and latest submission timestamp.

#### 5.2 Technical Rejection & Disqualification Filter
The engine scans each vendor's `Technical Rating` field for disqualification keywords:
`"technically rejected"`, `"rejected"`, `"disqualified"`, `"not recommended"`, `"not qualified"`, `"non-compliant"`, `"unacceptable"`.

```
If Vendor Technical Rating contains disqualification keyword:
   -> Vendor Status: DISQUALIFIED
   -> Column Header Styling: Red Fill (#E31E24)
   -> Unit Quotation: EXCLUDED from L1 calculation
   -> Total Value: EXCLUDED from L1 Grand Total
```

#### 5.3 L1 Determination Formula
For each line item:
$$\text{L1 Unit Price} = \min_{s \in \text{Qualified Vendors}} (\text{Quotation}_{s, \text{Last}})$$
$$\text{L1 Value} = \text{L1 Unit Price} \times \text{Item Quantity}$$

$$\text{L1 Grand Total} = \sum_{\text{all items}} (\text{L1 Unit Price}_i \times \text{Quantity}_i)$$

#### 5.4 Savings Calculation
* **Item Actual Savings**:
  $$\text{Actual Savings} = \text{PR Total Value} - \text{L1 Value}$$
* **Item Savings Percentage**:
  $$\text{Savings \%} = \left(\frac{\text{Actual Savings}}{\text{PR Total Value}}\right) \times 100$$
* If no vendor has quoted an item, PR-based savings remain blank to prevent artificial skew.

---

### STEP 6: Interactive On-Screen Audit
1. **Search & Filter**:
   * Use the **"Filter rows in preview"** input bar to isolate specific equipment (e.g., `motor`, `bearing`, `conveyor`, or line item codes).
2. **Review Highlighting Rules**:
   * **Yellow Cells**: Represent unquoted items (blank quotations) for specific vendors. Yellow highlights appear **strictly on item rows** to prevent data entry omissions.
   * **White / Neutral Cells**: Applied to Taxes, Duties, Freight, and JSW Terms rows (blank terms are never marked yellow).
   * **Header Flags**: Disqualified vendors are clearly marked with red headers.
3. **Commercial Terms Review**:
   * Scroll down the preview table to review **Taxes, Duties & Freight Charges** (P&F, Freight, GST, Tax Codes, Total A+B).
   * Review **JSW Terms & Conditions** (Incoterms, Delivery Schedule, Payment Terms, LD, GTC Acceptance).

---

### STEP 7: Export Converted Excel Report
1. Scroll to the bottom export section.
2. Click the primary button:
   * **"⇩ Export converted Excel"**
3. The system generates and downloads:
   * `supplier-comparison-converted.xlsx` (in Supplier Mode), or
   * `service-comparison-converted.xlsx` (in Service Mode).
4. Save the exported workbook into the official commercial file archive for management routing.

---

## 6. STRUCTURE OF EXPORTED WORKBOOK

The generated Excel file adheres to an executive presentation layout:

```
+----------------------------------------------------------------------------------------------------+
| ROW 1: JSW Dharamtar Port — Supplier / Service Comparison [Requisition ID: 10000XXXX]              |
+----------------------------------------------------------------------------------------------------+
| COLS A-G        | COLS H-K (Vendor 1)    | COLS M-P (Vendor 2)    | COL R          | COLS T-U      |
| Item Details    | Initially vs Negotiated| Initially vs Negotiated| Actual Savings | PR Benchmarks |
| Line, RFQ, Code,| Unit Val | Total Val   | Unit Val | Total Val   | (Value & %)    | Rate & Total  |
| Text, Qty, UOM  |          |             |          |             |                |               |
+----------------------------------------------------------------------------------------------------+
| ROW: Total Line Items                                                                              |
+----------------------------------------------------------------------------------------------------+
| SECTION: Taxes, Duties & Freight Charges (P&F, Freight, GST, Subtotal B, Total A+B, LCITC)         |
+----------------------------------------------------------------------------------------------------+
| SECTION: JSW Terms & Conditions (Incoterms, Delivery, Payment Terms, Warranty, LD, Scope)         |
+----------------------------------------------------------------------------------------------------+
```

### Detailed Column Mapping
1. **Columns A - G (Left Line Item Details)**:
   * Col A: Details (Item order sequence number)
   * Col B: RFQ item number
   * Col C: Material Code (Supplier) / Service Code (Service)
   * Col D: Item / Service Name
   * Col E: Item Text / Service Long Text (auto-wrapped)
   * Col F: Quantity
   * Col G: Unit of Measure (UOM)
2. **Vendor Comparison Blocks (4 Data Columns + 1 Spacer per Vendor)**:
   * Sub-Col 1: Initially Quoted Unit Value
   * Sub-Col 2: Initially Quoted Total Value
   * Sub-Col 3: Negotiated Unit Value
   * Sub-Col 4: Negotiated Total Value
   * Spacer Col: Clean white boundary column separating vendor cards
3. **Benchmark & Evaluation Columns**:
   * **Actual Savings**: Evaluated as PR Total minus L1 Value with % below
   * **PR Benchmarks**: PR Unit Rate and PR Total Sanctioned Value
   * **LPO & Historical References**: Last PO Price, Last PO Total Value, LPO Number, LPO Vendor Code, Currency
   * **L1 Identification**: L1 Unit Price and L1 Value

---

## 7. ERROR HANDLING & TROUBLESHOOTING PLAYBOOK

| Error Symptom | Probable Root Cause | Corrective Action |
| :--- | :--- | :--- |
| **"The uploaded file must contain 'Supplier' and 'Item Order' columns."** | Uploaded file is not a valid Bid History export or headers are shifted. | Verify that row headers exist in the top 15 rows. Ensure column names `Supplier` and `Item Order` are present. |
| **"Required PR columns not found"** | The PR file lacks `Material` / `Valuation Price` / `Total Value`. | Verify PR format. For Services, confirm columns contain `Activity number`, `Gross Price`, and `Net Value`. |
| **No Vendor Answers found in Terms file** | Terms workbook header does not match vendor names or missing `Answer` tag. | Check row 2 of the Questions & Terms sheet. It should contain `Answer` markers or vendor names in column headers. |
| **Vendor shows 0 or blank bids despite uploading** | Data type mismatch or composite vendor name variation (e.g. `ABC Ltd (ACM_123)`). | The normalization engine automatically strips `(ACM_...)`. Check that vendor spelling matches between Bid History and Terms. |
| **Material Code converted to scientific notation (`1.23E+07`)** | Excel auto-formatted large numeric material codes. | The application contains built-in scientific text expansion (`expand_scientific_text`). Ensure raw cells are formatted as Text if issues persist. |
| **Technically rejected vendor still marked as L1** | Technical evaluation remarks do not contain standard rejection keywords. | Update the Terms workbook to explicitly specify `"Technically Rejected"` or `"Disqualified"` in the Technical Rating column. |
| **Port UI / Styling missing** | Missing logo file in `Images/` directory. | Ensure `Images/jsw.png` exists. If missing, save the corporate logo in the `Images` subfolder. |

---

## 8. QUALITY CONTROL & AUDIT CHECKLIST

Before submitting the exported Bid Ledger workbook to the Head of Procurement or Tender Committee, verify the following:

- [ ] **Mode Verification**: Was the correct mode (Supplier vs Service) chosen?
- [ ] **Vendor Count**: Does the vendor count on the dashboard match the physical bidding attendance?
- [ ] **Line Items Count**: Are all items from the RFQ represented without dropped rows?
- [ ] **PR Matching Integrity**: Are PR Rates and PR Total Values populated for all items that have vendor quotes?
- [ ] **LPO Traceability**: Are prior LPO numbers and vendor codes visible for recurring items?
- [ ] **Technical Clearance Audit**: Are disqualified vendors highlighted in red with their rates excluded from L1 totals?
- [ ] **Commercial Deviations**: Are payment terms, freight costs, and LD clauses fully extracted and visible in the bottom sections?
- [ ] **Mathematical Verification**: Does `Total (A+B)` match the sum of item totals plus tax/freight provisions?

---

## 9. MAINTENANCE & SUPPORT CONTACTS

| Role | Responsibility | Contact Channel |
| :--- | :--- | :--- |
| **Commercial Custodian** | Procurement policy, pricing rules, terms mapping | procurement.dharamtar@jsw.in |
| **Application Lead** | Python codebase, formula updates, feature requests | it.dharamtar@jsw.in |
| **System Administrator** | Server runtime, Python environment, workstation support | desktopsupport.port@jsw.in |

---
*End of Standard Operating Procedure (SOP-JSW-DP-PROC-001)*
