# ✈️ Commission Adjustment Tool — Agoda FOS

## Overview
Automates the weekly AirTrip INT commission reconciliation workflow for the FOS team.

---

## How to Run

### 1. Install dependencies
```bash
pip install -r requirements.txt
```

### 2. Launch the app
```bash
streamlit run app.py
```

---

## Workflow (4 Steps)

| Step | Action |
|------|--------|
| 1 | Upload **Supplier File** (AirTrip weekly .xlsx) + **Working File** (template .xlsx) |
| 2 | Review auto-generated **PNR list** and copy the **SQL query** → run in Metabase → download CSV |
| 3 | Upload the **Metabase CSV** result |
| 4 | Download the complete **Commission Adjust File.xlsx** |

---

## Processing Logic

1. `Commission per row = GROSS × COMM`
2. Group by PNR → sum commission
3. Filter out PNRs with commission = 0
4. CDS filter: keep `sub_supplier_name` containing "Airtrip INT" only
5. CDS filter: remove `source_type = PAYMENT` rows
6. XLookup: match PNR → Booking ID via `service_provider_reference`
7. Build output: Booking ID | Supplier Currency | Base Fare (negative) | Total Fare (negative)
8. Write all 5 sheets into the working file template → save as "Commission adjust file.xlsx"

---

## Output File Sheets

| Sheet | Content |
|-------|---------|
| Detail | Unchanged background notes |
| Commission | PNR list with commission amounts + Booking IDs |
| To upload | Final CDS adjustment rows (negative values) |
| CDS | Filtered query result (Airtrip INT + BREAKDOWN only) |
| Supplier file | Full supplier data with per-row commission |

---

## Warning: Unmatched PNRs
If any PNR has commission > 0 but no matching Booking ID in the Metabase result,
the app will display a warning table listing all unmatched PNRs for investigation.
