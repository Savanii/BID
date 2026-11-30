# JSW Dharamtar Port — Bid Ledger (Digital Procurement Workspace)

A streamlined Streamlit application designed for commercial bid evaluations, price comparisons, L1 detection, negotiation tracking, and commercial terms analysis for JSW Dharamtar Port.

---

## Features

- **Dual Operating Modes**:
  - **Supplier Comparison**: For materials, plant equipment, conveyor spares, marine berth equipment, and bulk consumables (matched via complete Material Code).
  - **Service Comparison**: For service contractors, maintenance contracts (AMC), stevedoring, and civil overhauls (matched via Service Code / Activity Number).
- **Automated Round Segregation**:
  - Tracks **Initially Quoted (First Bid)** vs. **Negotiated (Last Bid)** chronologically using `Event Bid Version` and submission timestamps.
- **Technical Disqualification Filtering**:
  - Automatically flags disqualified/technically rejected vendors and excludes their rates from L1 determination.
- **L1 Detection & Cost Savings**:
  - Automatically identifies the lowest qualified quote (L1) per item and overall L1 Value.
  - Computes actual cost savings against Purchase Requisition (PR) valuation rates.
- **Management-Ready Excel Export**:
  - One-click export to a formatted, styled Microsoft Excel comparison workbook adhering to corporate presentation standards.
- **Data Security**:
  - Fully local, in-memory processing with zero external data transmission.

---

## Tech Stack

- **Python 3.9+**
- **Streamlit** (>= 1.36)
- **Pandas** (>= 2.1)
- **OpenPyXL** (>= 3.1)
- **Xlrd** (>= 2.0.1)

---

## Installation & Running

1. **Clone the repository**:
   ```bash
   git clone https://github.com/Savanii/BID.git
   cd BID
   ```

2. **Install dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

3. **Launch the application**:
   ```bash
   streamlit run app.py
   ```

4. Open `http://localhost:8501` in your web browser.

---

## Documentation

For the complete Standard Operating Procedure (SOP), refer to [SOP_JSW_Dharamtar_Port_Bid_Ledger.md](SOP_JSW_Dharamtar_Port_Bid_Ledger.md).
