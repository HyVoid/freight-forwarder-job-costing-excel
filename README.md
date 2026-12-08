# Freight Forwarder Job Costing Excel Template: Shipment Profit & Loss (P&L) Calculator, Container Cost Allocation & Margin Tracker

<img width="2880" height="1228" alt="image" src="https://github.com/user-attachments/assets/f89c1a0f-f576-43af-b26a-02bae4a47348" />

[![License: Apache 2.0](https://img.shields.io/badge/License-Apache%202.0-blue.svg)](LICENSE) [![Platform](https://img.shields.io/badge/Platform-Microsoft%20Excel%20(.xlsx)%20%2B%20Browser%20Trial-217346.svg)](#) [![Tool Type](https://img.shields.io/badge/Tool%20Type-Freight%20Job%20Costing%20Workbook-2251FF.svg)](#)

**A ready-to-use Freight Forwarder Job Costing Excel Template (`.xlsx`) built for freight forwarders, NVOCCs, customs brokers, and 3PL operators who need to calculate net profit per shipment without building complex spreadsheet formulas from scratch.** Track **Bill of Lading (B/L) and Air Waybill (AWB) gross margins**, automate **multi-currency FX conversions (USD, EUR, CNY, GBP)**, split **FCL/LCL shared container costs**, and reconcile **customer AR invoices against ocean carrier, drayage, customs brokerage, and bank wire AP bills** in one structured 11-sheet logistics profit and loss workbook.

Paste your billing rows from QuickBooks, Xero, CargoWise, Magaya, or operational dispatch sheets into pre-configured tables to calculate profit per booking, container, and freight charge code while flagging broken links or missing FX rates before they distort your P&L.

> **Try the workflow:** [Open the interactive browser trial](https://hyvoid.github.io/freight-forwarder-job-costing-excel/) — Explore a representative shipment job costing workflow in your browser. This trial demonstrates the core problem-solving process; it does not include the full 11-sheet analysis, multi-booking reconciliation, or reusable local capabilities of the Excel workbook.
>
> **Use the Excel workbook:** [Get the Freight Forwarder Job Costing Excel Template (.xlsx)](https://www.theseusworkshop.com/l/uyukd?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=freight-booking-job-costing) — Download the unlocked Microsoft Excel workbook with auto-updating formulas for full booking-level P&L, container cost allocation, service profitability, and recurring monthly accounting workflows.

---

## Browser Trial vs. Excel Workbook at a Glance

The **Browser Trial (GitHub Pages)** and the **Excel Workbook (`.xlsx`)** address the same shipment job costing problem, but they serve different roles. Use the browser trial to see how the costing logic works through a representative scenario, and use the unlocked Excel workbook as your complete local operating model for real shipment records across billing cycles.

| Capability / Component | Browser Trial (GitHub Pages) | Excel Workbook (`.xlsx`) |
| :--- | :---: | :---: |
| **Best For** | Exploring a representative freight job costing workflow | Running ongoing shipment P&L, container costing, and margin audits on real billing data |
| **Privacy / Offline Use** | Runs in a web browser (do not enter confidential production data without reviewing current demo terms) | Runs locally and offline in Microsoft Excel; operational and billing files remain on your device |
| **Save & Reuse Across Billing Cycles** | Single-session interactive walkthrough | Save locally, append monthly QuickBooks/Xero/TMS exports, and track open shipments across months |
| **Full 11-Sheet Workbook Architecture** | Simplified web walkthrough | Included (`Instructions`, `Setup_Params`, `Booking_Master`, `Container_Master`, `Service_Master`, `Raw_Transactions`, `Job_Costing_Engine`, `Booking_PL`, `Container_Analysis`, `Service_Profitability`, `Executive_Dashboard`) |
| **Centralized Multi-Currency FX & Manual Override** | Representative demo preview | Full `Setup_Params` FX table + row-level manual FX override + safe `0` fallback for unconfigured currencies |
| **Row-Level Data-Health Quarantine** | Illustrative walkthrough | Automated `Data Health Status` checks (`ERR: INVALID_BOOKING`, `ERR: INVALID_SERVICE`, `ERR: UNKNOWN_CURRENCY`) excluding invalid rows from P&L math |
| **FCL Shared-Cost Container Allocation** | Representative split example | Configurable `EQUAL_SHARE` / `NO_ALLOCATE` policy across all active containers in `Container_Analysis` |
| **Cross-Booking, Service & Executive Drill-Down** | — | Full `Booking_PL`, `Service_Profitability`, and `Executive_Dashboard` with global error monitoring |
| **Unlocked Formulas & Customization** | — | Unlocked `.xlsx` dynamic-array formulas (`LET`, `MAP`, `LAMBDA`, `XLOOKUP`, `SUMIFS`) |

- **Explore the workflow online:** [Open the Browser Trial](https://hyvoid.github.io/freight-forwarder-job-costing-excel/)
- **Download the complete workbook:** [Get the Unlocked Excel Workbook (.xlsx)](https://www.theseusworkshop.com/l/uyukd?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=freight-booking-job-costing)

---

## What It Helps You Track

Waiting for month-end accounting reports hides which individual shipments actually made or lost money. The Excel workbook addresses five recurring operational accounting blind spots in ocean freight, air cargo, and multimodal forwarding:

| High-Frequency Tracking Goal | Daily Freight Accounting Pain Point (Why Margin Leaks) | How the Excel Workbook Handles & Tracks It |
| :--- | :--- | :--- |
| **Profit Per Shipment & Booking-Level P&L (`B/L` & `AWB` Margin)** | QuickBooks and Xero group invoices by calendar month, hiding money-losing shipments, underpriced quotes, and unprofitable trade lanes. | Matches **Customer AR Revenue, Vendor AP Bills, and Bank Wire Fees** to each individual `Booking_ID` in `Job_Costing_Engine` to report **Net Profit ($) and Gross Margin (%) per shipment**. |
| **Freight Charge Code & Accessorial Profitability** | You know the total invoice amount, but cannot tell if you lost money on **Ocean Freight, Local Drayage, THC, Customs Clearance, Demurrage, or Cargo Insurance**. | Rolls up revenue vs. vendor cost across standardized **Service Codes** (`Ocean Freight`, `THC`, `Origin Inspection`, `Drayage`, `Customs`, `Documentation`) in `Service_Profitability` to expose hidden cost overruns. |
| **FCL Multi-Container Shared Cost Allocation (`TEU` / `FEU` Split)** | When one Master Bill of Lading (MBL) covers multiple containers, flat booking fees (such as customs entry or B/L documentation) get double-counted or omitted from per-container pricing. | Separates **direct per-container costs** from **shared booking-level fees**, automatically dividing shared costs evenly across active containers under the configured allocation policy. |
| **Multi-Currency Freight Invoice Conversion (`USD`, `EUR`, `CNY`, `GBP`)** | Paying ocean carriers in USD, origin agents in CNY or EUR, and billing clients in local currency with ad-hoc manual conversion causes unexplained exchange-rate drift. | Converts every mixed-currency AR and AP row into a **single Base Reporting Currency** via `Setup_Params` (with optional transaction-specific manual FX override) and flags unconfigured currencies immediately. |
| **Missing Vendor Bills & Spreadsheet Typo Detection** | A single typo in a Booking ID inside a manual `SUMIFS` or `VLOOKUP` sheet silently drops a $2,000 carrier bill to `$0`, inflating profit and overpaying sales commissions. | Runs an automated **Data-Health Check** (`ERR: UNKNOWN_CURRENCY`, `ERR: INVALID_BOOKING`, `ERR: INVALID_SERVICE`) that isolates broken rows in plain sight while keeping numeric aggregation intact. |

---

## Quick Start Workflow

Follow these four steps in the Excel workbook to turn raw invoice exports and carrier bills into an audit-ready, booking-by-booking Profit & Loss statement:

### Step 1: Configure Base Currency, FX Rates & Allocation Policy (`Setup_Params`)
Open `Setup_Params` to establish your company's central accounting rules:
- Set your **Base Reporting Currency** (such as `USD`, `EUR`, or `GBP`) and enter reference **Foreign Exchange (FX) Rates**.
- Review the **Transaction Type to Financial Treatment** mappings (`Revenue`, `COGS`, `Bank Fee`, and `Deposit`).
- Choose your **Shared-Cost Allocation Policy** (`EQUAL_SHARE` or `NO_ALLOCATE`) for multi-container FCL shipments.

### Step 2: Populate Master Lists & Paste Raw AR/AP Rows (`Booking_Master`, `Container_Master`, `Service_Master`, `Raw_Transactions`)
Maintain your reference lists once, then paste financial records into `Raw_Transactions`:
- Register shipments in `Booking_Master`, attach FCL containers in `Container_Master`, and maintain standard charge codes in `Service_Master`.
- Paste billing lines exported from QuickBooks, Xero, CargoWise, Magaya, carrier freight bills, or customs broker statements into `Raw_Transactions`.
- No manual formula dragging is required—the workbook's dynamic-array calculation layer updates automatically as rows are added.

### Step 3: Audit Data Health & Resolve Exceptions (`Raw_Transactions`)
Before trusting any shipment margin, inspect the `Data Health Status` column:
- Clean records return `OK` and flow automatically into the P&L engine.
- Misspelled Booking IDs (`ERR: INVALID_BOOKING`), unrecognized charge codes (`ERR: INVALID_SERVICE`), or missing exchange rates (`ERR: UNKNOWN_CURRENCY`) are visibly flagged and excluded from totals so unlinked vendor bills never silently vanish.
- Fix the underlying master data or transaction row until the booking shows `CLEAN`.

### Step 4: Review Shipment, Container & Service Profitability (`Job_Costing_Engine`, `Booking_PL`, `Container_Analysis`, `Service_Profitability`, `Executive_Dashboard`)
Drill from portfolio-level performance down to individual cost lines:
- Check booking-by-booking Revenue, COGS, Bank Fees, Net Profit, Margin %, and Deposits in `Job_Costing_Engine`.
- Inspect service-level margin leakage in `Booking_PL` and `Service_Profitability`.
- Review direct plus allocated per-container unit costs in `Container_Analysis` and monitor global KPIs and data-health warnings in `Executive_Dashboard`.

> **Browser trial note:** If you want to preview how inputs, currency conversion, and booking profitability interact before downloading the workbook, you can walk through a representative flow in the [Browser Trial](https://hyvoid.github.io/freight-forwarder-job-costing-excel/). Full 11-sheet master data management, multi-booking reconciliation, cross-booking service analytics, and local monthly reuse require the [Excel Workbook (.xlsx)](https://www.theseusworkshop.com/l/uyukd?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=freight-booking-job-costing).

---

## The Business Logic & Methodology

### The Industry Logic Behind Freight Job Costing (and 4 Costly Blind Spots)

> **Core operating principle:** Freight forwarding economics happen at the **Booking and Container level**, whereas general accounting closes by **calendar month**. Whenever transaction timing, shared overheads, foreign currencies, or broken ID links are evaluated without explicit controls, missing vendor costs masquerade as high margin.

Most forwarding margin leaks stem from four recurring structural blind spots:

#### 1. Calendar-Month Distortion (Booking-Level Matching vs. Monthly Totals)
- **What happens in practice:** A forwarder invoices a shipper $8,000 in October, while the ocean carrier and drayage trucker send $7,500 in vendor bills during November.
- **Why the common approach fails:** Generic accounting platforms like QuickBooks and Xero summarize P&L by calendar month rather than by `Booking_ID`, splitting revenue and cost across reporting periods.
- **The consequence:** October looks artificially profitable and November shows an artificial loss, making it difficult to know which shipments actually made money before renewing rate cards or paying commissions.
- **How this workbook addresses it:** `Job_Costing_Engine` aggregates Revenue, Vendor COGS, Bank Wire Fees, and Deposits strictly by `Booking_ID` regardless of billing month.

#### 2. Flat-Fee vs. Container-Cost Confusion (Automatic FCL Shared-Cost Allocation)
- **What happens in practice:** One multi-container ocean booking incurs booking-wide flat fees (such as a $150 customs entry or B/L documentation charge) alongside container-specific charges (such as $450 THC or local drayage per 40'HC container).
- **Why the common approach fails:** Manual spreadsheets either apply the $150 booking fee to every container (inflating unit cost estimates) or omit shared fees from container profitability altogether.
- **The consequence:** Forwarders either overquote and lose bids or underquote per-container margins on multi-box FCL shipments.
- **How this workbook addresses it:** The model explicitly separates direct container costs from shared booking costs and applies a centralized allocation rule (`EQUAL_SHARE` or `NO_ALLOCATE`):

```text
Single Container Total Cost = Direct Container Cost + (Shared Booking Costs / Total Containers in Booking)
```

#### 3. The Silent Typo Illusion (Health-Gated Aggregation vs. Broken `SUMIFS`)
- **What happens in practice:** A dispatcher enters a $1,500 drayage vendor bill with a single typo in the Booking ID.
- **Why the common approach fails:** In a typical `SUMIFS` spreadsheet, the misspelled row silently fails to match the Booking ID and contributes `$0` to cost. Conversely, an unhandled `VLOOKUP` error breaks downstream totals with `#N/A`.
- **The consequence (illustrative example):**

```text
Reported Booking Revenue:   $8,500
Reported Vendor Costs:      $5,200  <-- ($1,500 drayage bill skipped due to a Booking ID typo)
Apparent Net Profit:        $3,300  <-- (Overstated by $1,500)
Apparent Profit Margin:      38.8%  <-- (Misleading margin; actual margin is 21.1%)
```

- **How this workbook addresses it:** Every transaction passes through an independent `Data Health Status` check. Broken rows are flagged (`ERR: INVALID_BOOKING`, `ERR: INVALID_SERVICE`, `ERR: UNKNOWN_CURRENCY`), excluded from `OK`-gated P&L sums, and surfaced via booking-level and executive-level error counters so provisional margins are never mistaken for clean results.

#### 4. FX Drift & Deposit Commingling (Row-Level FX Normalization & Deposit Isolation)
- **What happens in practice:** Cross-border shipments routinely mix USD ocean freight, CNY or EUR origin agent invoices, intermediary bank wire charges, and upfront customer deposits.
- **Why the common approach fails:** Converting totals manually at month-end introduces exchange-rate inconsistencies, defaulting a missing FX rate to `1.0` turns foreign currency figures into huge USD distortions, and treating customer deposits as earned revenue inflates gross margin prematurely.
- **The consequence:** Management confuses cash held on deposit with earned profit and misses foreign-exchange leakage on overseas agent bills.
- **How this workbook addresses it:** Every transaction converts at the row level using `Setup_Params` (with an optional manual FX override), unknown currencies default safely to `0` plus an error flag rather than `1.0`, and `Deposit` rows are tracked in their own column separate from `Revenue`, `COGS`, and `Bank Fee`.

---

### Why Understanding Shipment Job Costing Is Easy — But Applying It Yourself Breaks Down

On paper, shipment profitability looks straightforward: subtract vendor bills from customer invoices for each booking. In day-to-day forwarding operations, however, keeping a DIY spreadsheet reliable breaks down because six operational variables must stay synchronized across hundreds of rows:

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Cross-Month AR/AP Timing & Booking Linkage** | Copying invoices into monthly tabs disconnects late carrier, detention, or drayage bills from the original shipment. | Consolidates all rows in `Raw_Transactions`, validates every `Booking_ID` against `Booking_Master`, and aggregates dynamically in `Job_Costing_Engine`. |
| **Mixed Currencies & Missing FX Rates** | Ad-hoc desk conversions vary by staff member, and an unconfigured currency defaulted to `1.0` turns `50,000` in foreign currency into `$50,000`. | Centralizes reference FX rates in `Setup_Params`, allows transaction-level manual FX overrides, and sets unknown currencies to `0` with `ERR: UNKNOWN_CURRENCY`. |
| **Diagnostic Errors Inside Numeric Columns** | Writing `"Error"` or returning `#N/A` inside amount columns breaks `SUMIFS` dashboards, while silently coercing errors to zero hides missing costs. | Separates numeric `USD Equivalent` from text-based `Data Health Status`, gating all P&L `SUMIFS` calculations to `"OK"` rows while counting exceptions on the dashboard. |
| **Shared Booking Overheads vs. Direct Container Costs** | Flat customs or documentation fees get double-counted per container, or bookings with zero listed containers trigger `#DIV/0!`. | Tracks 1:N relationships in `Container_Master` with a safe denominator (`IF(cnt=0,1,cnt)`), controlled by the `EQUAL_SHARE` / `NO_ALLOCATE` toggle in `Setup_Params!B6`. |
| **Inconsistent Charge Names & Unmapped Types** | Free-text descriptions (`Ocean`, `O/F`, `Sea Frt`) prevent charge-code rollup, and unrecognized transaction types can accidentally inflate profit. | Validates `Service Code` against `Service_Master` (`ERR: INVALID_SERVICE`) and applies a conservative `"COGS"` fallback for unrecognized transaction types. |
| **Customer Deposits & Bank Wire Fees** | Upfront deposits get blended into sales revenue, and intermediary wire charges get buried in general overhead instead of shipment margin. | Maps every transaction type explicitly into `Revenue`, `COGS`, `Bank Fee`, or `Deposit` so net profit deducts wire fees while isolating recoverable deposits. |

---

### Everyday DIY Spreadsheets & Generic Accounting vs. This Workbook

| Real-World Challenge | Common DIY Spreadsheet / Generic Accounting Approach | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Per-Shipment Margin Visibility (`MBL` / `HBL` / `AWB`)** | General ledger tools group activity by calendar month; ad-hoc spreadsheets require manual filtering and pivot refreshes for each shipment. | Automatically builds a dynamic **Booking-by-Booking P&L** in `Job_Costing_Engine` showing Revenue, COGS, Bank Fees, Net Profit ($), Margin (%), and Deposits. |
| **Multi-Currency Reconciliation (`USD`, `EUR`, `CNY`, `GBP`)** | Staff apply inconsistent conversion rates manually or maintain disconnected rate cells across multiple tabs. | Uses one centralized **FX Lookup Table** in `Setup_Params` with optional row-level manual FX overrides and immediate warnings when a currency rate is missing. |
| **FCL Multi-Container Unit Costing (`20'GP` / `40'HC`)** | Shared booking fees are manually divided on scratchpads, duplicated across containers, or excluded from container P&L. | Separates **Direct Container Costs** from **Shared Booking Overheads** in `Container_Analysis`, allocating shared fees automatically by active container count. |
| **Accessorial & Charge-Code Margin Audits (`THC`, `Drayage`, `Customs`)** | Total invoice billing is visible, but charge-level losses on drayage, customs, inspection, or insurance require manual line-by-line sorting. | Rolls up revenue vs. cost across standardized **Service Codes** in `Booking_PL` and `Service_Profitability`. |
| **Ongoing Maintenance & Typo Visibility** | Adding rows often requires dragging `VLOOKUP`/`SUMIFS` formulas manually, and misspelled IDs silently drop vendor bills from totals. | Uses pre-built **dynamic-array formulas** (`MAP`, `LAMBDA`, `BYROW`, `LET`) that expand automatically and quarantine broken rows (`ERR:*`) with dashboard warnings. |

---

## Who This Is For & Supported Scenarios

### Intended Users
This workbook is designed for **small-to-midsize freight forwarders, OTI/NVOCC operators, customs brokers, 3PL teams, and freight agents** who need structured shipment-level profit visibility directly in Microsoft Excel:

- **Freight Forwarding Owners & NVOCC Managing Directors:** Audit net profit per shipment (after bank wire fees and shared booking overheads) before approving shipper rate cards or calculating sales rep commissions.
- **Freight Operations Coordinators & Dispatchers:** Track multi-container FCL and LCL job costs during peak shipping seasons by pasting vendor bills and customer charges into standardized tables without writing formulas.
- **Logistics Bookkeepers & Freight Accounting Clerks:** Bridge the gap between QuickBooks, Xero, or NetSuite exports and operational shipment logs—catching unbilled accessorials or unlinked carrier bills before month-end close.
- **Freight Pricing Analysts & Trade-Lane Managers:** Evaluate whether Ocean Freight, Air Cargo, Customs Brokerage, Cargo Insurance, or Local Drayage is driving or eroding margins across specific lanes.
- **Fractional CFOs & Logistics Consultants:** Load client billing exports into a repeatable workbook to audit underpriced accounts, foreign-exchange gaps, and unrecovered accessorial costs.

### Common Freight Costing Scenarios
- **Booking-Level Profit & Margin Audits:** Tag customer AR lines and vendor AP lines by `Booking_ID` in `Raw_Transactions` to calculate Net Profit and Gross Margin % automatically.
- **Multi-Container FCL Shared-Cost Splitting:** Assign container-specific charges (such as drayage or THC) to individual `Container_ID` records and booking-wide charges (such as customs clearance or B/L documentation) to the `Booking_ID` level for automatic per-container allocation.
- **Delayed Carrier & Accessorial Bill Reconciliation:** Keep bookings open across calendar months so late arrival notices, detention/demurrage bills, or chassis split charges deduct from the right shipment when posted.
- **Multi-Currency Forwarding Workflows:** Normalize overseas origin agent invoices, ocean freight bills, and local delivery charges across `USD`, `EUR`, `CNY`, `GBP`, and other configured currencies into one reporting currency.
- **Sales Rep Commission Verification:** Confirm that every shipment has a `CLEAN` data-health status—with all vendor bills, origin fees, and bank wire charges linked—before paying gross-profit commissions.

### Scope & Boundaries
This workbook is an **analytical job-costing and profitability layer** designed to complement—not replace—your operational TMS (such as CargoWise, Magaya, or GoFreight) or statutory accounting software (such as QuickBooks, Xero, or NetSuite). It is not designed for multi-user concurrent ERP transactions, automated carrier EDI/API invoice ingestion, automated bank feed reconciliation, or database-level role permissions.

---

## Technical Details

<details>
<summary>For technical reviewers, Excel practitioners, and collaborators</summary>

> **Architecture scope note:** The 11-sheet architecture, dynamic-array formulas, and validation rules documented below apply to the full **Microsoft Excel Workbook (`.xlsx`)**. The GitHub Pages browser trial demonstrates a representative problem-solving flow and does not replicate the complete 11-sheet Excel calculation engine.

### Workbook Architecture

The workbook is organized around four functional layers: **rules and parameters -> master data -> transaction input -> calculation and analytical output**.

The design contains 11 Sheets:

| Layer | Sheet | Role |
| :--- | :--- | :--- |
| Rules & Parameters | `Instructions` | Operating instructions, data-entry rules, and business definitions |
| Rules & Parameters | `Setup_Params` | Base currency, FX rates, transaction mappings, and shared-cost allocation policy |
| Master Data | `Booking_Master` | Booking index, customer, status, and container count |
| Master Data | `Container_Master` | Booking-to-container 1:N relationship |
| Master Data | `Service_Master` | Standard Service Code, service name, and category |
| Transaction Input | `Raw_Transactions` | Unified financial transaction ledger plus data-health diagnostics |
| Calculation Engine | `Job_Costing_Engine` | Booking-level Revenue, COGS, Bank Fees, Profit, Margin, and Deposit aggregation |
| Analysis | `Booking_PL` | Single-Booking P&L and service-level drill-down |
| Analysis | `Container_Analysis` | Container-level direct and allocated shared costs |
| Analysis | `Service_Profitability` | Cross-Booking profitability by service |
| Executive Output | `Executive_Dashboard` | Global KPIs, profitability rankings, and data-health warnings |

The core flow is:

```text
Setup_Params
      │
      ├──────────────┐
      ▼              ▼
Booking_Master   Service_Master
      │              │
      └──────┬───────┘
             ▼
     Raw_Transactions
             │
     Linkage + FX + Financial
        Treatment Diagnosis
             │
             ▼
    Job_Costing_Engine
             │
    ┌────────┼───────────┐
    ▼        ▼           ▼
Booking_PL  Container_  Service_
            Analysis    Profitability
             │
             └──────┬──────┘
                    ▼
          Executive_Dashboard
```

The source architecture identifies three important multi-hop lookup chains: a four-hop currency/financial-treatment chain, a four-hop shared-cost/container drill-down chain, and a three-hop service-classification chain.

The critical design rule is that **calculation values and diagnostic states remain separate**. `USD Equivalent` stays numeric, while `Data Health Status` carries errors such as `ERR: UNKNOWN_CURRENCY`. This preserves `SUMIFS` compatibility while preventing broken transactions from being included in the P&L engine.

### Three Traps That Catch Even Experienced Freight-Forwarding Operators

#### Trap 1 — Treating a Missing FX Rate as a Valid Amount

**1. Decision:** A Booking appears to have a certain cost and margin.

**2. Hidden flaw:** A vendor transaction is denominated in a currency that is not configured in the reference FX table.

**3. Decision impact:** If the missing rate is incorrectly treated as `1.0`, a foreign amount such as `50,000` can become `$50,000 USD`, radically distorting the Booking result.

**4. Why it is wrong:** A missing exchange rate is a data-integrity failure, not an economic exchange rate.

**5. Correct approach:** Return a numeric neutral value of `0` for the calculation field while separately reporting `ERR: UNKNOWN_CURRENCY`.

**6. Corrected decision:** The Booking is flagged for data completion instead of being assigned a false profit or loss.

```text
Wrong:
Unknown Currency -> FX = 1.0 -> USD Equivalent -> P&L

Correct:
Unknown Currency -> FX = 0
                 -> USD Equivalent = 0
                 -> Data Health = ERR: UNKNOWN_CURRENCY
                 -> P&L excludes invalid transaction
                 -> Management fixes source data
```

<details>
<summary>Formula logic</summary>

```excel
=MAP(K2:K10000,L2:L10000,
 LAMBDA(curr,m_rate,
   IF(curr="",
      0,
      IF(m_rate>0,
         m_rate,
         XLOOKUP(
           curr,
           Setup_Params!$A$10:$A$20,
           Setup_Params!$B$10:$B$20,
           0
         )
      )
   )
 ))
```

The important rule is **never default an unknown currency to 1.0**.

</details>

#### Trap 2 — Reading a Booking P&L Before Checking Data Health

**1. Decision:** A Booking with `$8,500` revenue and `$5,200` COGS is considered a `$3,300` profit.

**2. Hidden flaw:** One or more source transactions have invalid Booking or Service links, or an unresolved currency.

**3. Decision impact:** The apparent margin may be overstated because a cost line has silently failed to enter the aggregation.

**4. Why it is wrong:** A mathematically correct `SUMIFS` result can still be economically wrong if the source rows are incomplete.

**5. Correct approach:** The engine aggregates only transactions whose `Data Health Status = "OK"` and reports the number of invalid rows separately.

**6. Corrected decision:** The Booking is treated as **provisional** until the data exceptions are resolved.

```text
Wrong:
Transactions -> SUMIFS -> Profit -> Decision

Correct:
Transactions -> Linkage / FX validation
             -> Healthy rows only
             -> Profit + Health Warning
             -> Decision
```

<details>
<summary>Formula logic</summary>

```excel
rev =
SUMIFS(
  Raw_Transactions!O2:O10000,
  Raw_Transactions!B2:B10000,bk,
  Raw_Transactions!N2:N10000,"Revenue",
  Raw_Transactions!P2:P10000,"OK"
)
```

The same health filter is applied to COGS, Bank Fees, and Deposits.

</details>

#### Trap 3 — Assigning Booking-Level Shared Cost Directly to Every Container

**1. Decision:** A two-container Booking needs a container-level profitability view.

**2. Hidden flaw:** A Booking-level COGS line belongs to the shipment as a whole rather than to a specific container.

**3. Decision impact:** Assigning the full shared cost to both containers doubles the apparent cost.

**4. Why it is wrong:** The cost's economic ownership is Booking-level, while the analysis requires a controlled allocation rule.

**5. Correct approach:** Use the configured `EQUAL_SHARE` policy and divide shared COGS by the Booking's container count.

**6. Corrected decision:** Each container receives its direct costs plus its allocated share of the common cost, preserving the Booking-level total.

```text
Booking shared COGS = $1,000
Container count     = 2

Allocated shared cost per container
= $1,000 / 2
= $500
```

The workbook explicitly separates direct container costs from Booking-level shared costs and uses a safe container-count denominator.

<details>
<summary>Formula logic</summary>

```excel
alloc_cogs =
IF(
  alloc_policy="EQUAL_SHARE",
  direct_cogs + (shared_cogs / cntr_count),
  direct_cogs
)
```

`Setup_Params!B6` controls whether the shared cost is allocated using `EQUAL_SHARE` or left unallocated with `NO_ALLOCATE`.

</details>

### Example Scenario

Consider a freight-forwarding Booking with the following valid transactions:

| Item | Type | Original Amount | Currency | USD Equivalent |
| :--- | :--- | ---: | :--- | ---: |
| Customer invoice | Revenue | 8,500 | USD | $8,500 |
| Ocean freight vendor cost | COGS | 3,000 | USD | $3,000 |
| Origin inspection | COGS | 900 | USD | $900 |
| Cargo insurance | Revenue | 400 | USD | $400 |
| Bank charge | Bank Fee | 75 | USD | $75 |
| Recoverable deposit | Deposit | 500 | USD | $500 |

The valid P&L is:

```text
Revenue
= 8,500 + 400
= $8,900

COGS
= 3,000 + 900
= $3,900

Bank Fees
= $75

Net Profit
= $8,900 - $3,900 - $75
= $4,925

Profit Margin
= $4,925 / $8,900
= 55.34%
```

The `$500` recoverable deposit is tracked separately rather than treated as operating revenue or COGS.

Now assume one additional vendor transaction is entered in an unconfigured currency. The system does **not** silently add the transaction to COGS. Its applied FX rate becomes `0`, its USD calculation remains numeric, and the diagnostic field reports `ERR: UNKNOWN_CURRENCY`. The Booking receives a health warning instead of being presented as clean.

The operational recommendation changes accordingly:

> **Do not use the 55.34% margin as a final profitability figure until the unresolved transaction is corrected.**

This is the key distinction between a profitability calculator and a controlled job-costing workflow: the result is accompanied by evidence about whether the underlying data is sufficiently complete to trust.

### Formula Reference

<details>
<summary>Booking Master — Container Count</summary>

**Purpose:** Determine the number of containers attached to each Booking and prevent division-by-zero failures.

```excel
=MAP(
  A2:A10000,
  LAMBDA(
    bk,
    IF(
      bk="",
      "",
      LET(
        cnt,
        COUNTIF(Container_Master!A2:A10000,bk),
        IF(cnt=0,1,cnt)
      )
    )
  )
)
```

If no container has yet been entered, the denominator falls back to `1`. This is a calculation safeguard, while the missing-container condition should still be treated as a data-quality issue operationally.

</details>

<details>
<summary>Raw Transactions — Applied FX Rate</summary>

**Purpose:** Prioritize a manual FX rate and otherwise retrieve the configured currency rate.

```excel
=MAP(
  K2:K10000,
  L2:L10000,
  LAMBDA(
    curr,m_rate,
    IF(
      curr="",
      0,
      IF(
        m_rate>0,
        m_rate,
        XLOOKUP(
          curr,
          Setup_Params!$A$10:$A$20,
          Setup_Params!$B$10:$B$20,
          0
        )
      )
    )
  )
)
```

An unknown currency returns `0`, not `1.0`.

</details>

<details>
<summary>Raw Transactions — Financial Treatment</summary>

**Purpose:** Map operational transaction types to financial categories.

```excel
=MAP(
  H2:H10000,
  LAMBDA(
    type,
    IF(
      type="",
      "",
      XLOOKUP(
        type,
        Setup_Params!$E$10:$E$20,
        Setup_Params!$F$10:$F$20,
        "COGS"
      )
    )
  )
)
```

The source design uses `COGS` as the conservative fallback for an unrecognized transaction type, reducing the risk of overstating profit.

</details>

<details>
<summary>Raw Transactions — USD Equivalent</summary>

**Purpose:** Convert each original transaction amount into the workbook's USD base currency while retaining a numeric result.

```excel
=MAP(
  J2:J10000,
  M2:M10000,
  LAMBDA(
    amt,rate,
    IF(
      amt="",
      0,
      amt*rate
    )
  )
)
```

Keeping this column numeric is important because downstream `SUMIFS` calculations should never receive diagnostic text such as `"INVALID"` in place of a number.

</details>

<details>
<summary>Raw Transactions — Data Health Status</summary>

**Purpose:** Validate Booking, Service, and FX linkage independently from financial calculation columns.

```excel
=MAP(
  B2:B10000,
  F2:F10000,
  K2:K10000,
  M2:M10000,
  LAMBDA(
    bk,srv,curr,rate,
    IF(
      bk="",
      "",
      IF(
        ISNA(XLOOKUP(
          bk,
          Booking_Master!A2:A10000,
          Booking_Master!A2:A10000
        )),
        "ERR: INVALID_BOOKING",
        IF(
          ISNA(XLOOKUP(
            srv,
            Service_Master!A2:A500,
            Service_Master!A2:A500
          )),
          "ERR: INVALID_SERVICE",
          IF(rate=0,
             "ERR: UNKNOWN_CURRENCY",
             "OK"
          )
        )
      )
    )
  )
)
```

The diagnostic layer is intentionally separate from numeric calculation fields.

</details>

<details>
<summary>Job Costing Engine — Booking-Level P&L</summary>

**Purpose:** Generate a dynamic Booking list and aggregate only healthy transactions.

```excel
=LET(
  bk_list,
  UNIQUE(
    FILTER(
      Booking_Master!A2:A10000,
      Booking_Master!A2:A10000<>""
    )
  ),
  BYROW(
    bk_list,
    LAMBDA(
      bk,
      LET(
        cust,
        XLOOKUP(
          bk,
          Booking_Master!A2:A10000,
          Booking_Master!C2:C10000,
          "Unknown"
        ),
        rev,
        SUMIFS(
          Raw_Transactions!O2:O10000,
          Raw_Transactions!B2:B10000,bk,
          Raw_Transactions!N2:N10000,"Revenue",
          Raw_Transactions!P2:P10000,"OK"
        ),
        cogs,
        SUMIFS(
          Raw_Transactions!O2:O10000,
          Raw_Transactions!B2:B10000,bk,
          Raw_Transactions!N2:N10000,"COGS",
          Raw_Transactions!P2:P10000,"OK"
        ),
        fees,
        SUMIFS(
          Raw_Transactions!O2:O10000,
          Raw_Transactions!B2:B10000,bk,
          Raw_Transactions!N2:N10000,"Bank Fee",
          Raw_Transactions!P2:P10000,"OK"
        ),
        profit,
        rev-cogs-fees,
        margin,
        IF(rev=0,0,profit/rev),
        bad_rows,
        COUNTIFS(
          Raw_Transactions!B2:B10000,bk,
          Raw_Transactions!P2:P10000,"<>OK"
        ),
        warn_msg,
        IF(
          bad_rows>0,
          "⚠️ "&bad_rows&" TXN DATA ERRORS",
          "CLEAN"
        ),
        HSTACK(
          bk,cust,rev,cogs,fees,
          profit,margin,
          dep,warn_msg
        )
      )
    )
  )
)
```

The essential control is the repeated `Data Health Status = "OK"` criterion (applied consistently across Revenue, COGS, Bank Fees, and Deposits).

</details>

### Validation Rules

| Field / Condition | Rule | Error Behavior |
| :--- | :--- | :--- |
| `Booking ID` | Must exist in `Booking_Master` | `ERR: INVALID_BOOKING`; transaction excluded from P&L |
| `Service Code` | Must exist in `Service_Master` | `ERR: INVALID_SERVICE`; transaction excluded from P&L |
| `Currency` | Must have a valid configured FX rate or positive manual FX rate | Applied FX becomes `0`; diagnostic reports `ERR: UNKNOWN_CURRENCY` |
| `Manual FX Rate` | Positive value overrides the reference FX rate | Invalid/non-positive value falls back to configured FX |
| `Transaction Type` | Should match `Setup_Params` mapping | Unknown type conservatively falls back to `COGS` |
| `USD Equivalent` | Must remain numeric | Diagnostic text must never be written into the numeric aggregation field |
| `Data Health Status` | Must be `OK` for financial aggregation | Non-OK rows are excluded from Booking P&L |
| `Container Count` | Must not become zero when used as allocation denominator | Falls back to `1` to prevent `#DIV/0!` |
| Shared-cost allocation | Controlled by `Setup_Params!B6` | `EQUAL_SHARE` allocates by container count; `NO_ALLOCATE` leaves direct costs only |
| Booking profitability | Revenue of zero must not produce a division error | Margin returns `0` |
| Executive data health | Any non-empty status other than `OK` is counted | Dashboard displays a warning instead of presenting an unqualified clean state |

The source cross-validation confirms coverage of the core Booking, Container, Service, and transaction inputs, plus USD Equivalent, Net Profit, Margin, and allocated cost outputs. It also specifically validates the separation between diagnostic text and numeric `SUMIFS` fields.

### Cross-Validation and Deployment Readiness

The workbook architecture is designed to validate the analytical chain **before** management relies on the resulting P&L.

| Validation Dimension | What Is Checked | Expected Result |
| :--- | :--- | :--- |
| **Booking linkage** | Every transaction `Booking ID` exists in `Booking_Master` | Invalid rows receive an error state |
| **Service linkage** | Every transaction `Service Code` exists in `Service_Master` | Invalid rows are excluded from P&L |
| **FX coverage** | Every transaction has either a valid manual FX rate or configured reference rate | Unknown currencies trigger a health warning |
| **Financial classification** | Transaction Type maps to Revenue / COGS / Bank Fee / Deposit | Unknown types use the conservative COGS fallback |
| **Numeric aggregation** | `USD Equivalent` remains numeric under all conditions | `SUMIFS` does not encounter diagnostic text |
| **Health-gated aggregation** | P&L only includes `Data Health Status = "OK"` | Broken source rows cannot silently enter reported profit |
| **Container allocation** | Booking-level shared costs use the configured allocation policy | No repeated full-cost assignment across containers |
| **Zero-revenue protection** | Profit margin calculation handles Revenue = 0 | No `#DIV/0!` |
| **Executive monitoring** | Global transaction errors are counted separately | Dashboard signals unresolved source-data issues |

### Operational SOP

```text
1. Establish Master Data
        ↓
2. Record Financial Transactions
        ↓
3. Check Data Health Status
        ↓
4. Review Booking / Service / Container Profitability
        ↓
5. Resolve Exceptions
        ↓
6. Use Clean Results for Management Decisions
```

#### 1. Establish Master Data
Create the Booking in `Booking_Master`. If containers are relevant, create their Booking-to-Container relationships in `Container_Master`. Maintain the standardized service catalog in `Service_Master`. Do not begin financial analysis by typing free-form service names or Booking identifiers directly into reporting sheets.

#### 2. Record Financial Transactions
Enter revenue, vendor costs, bank fees, deposits, and other relevant financial activity into `Raw_Transactions`, populating `Booking ID`, `Container ID` (when applicable), `Service Code`, `Transaction Type`, `Allocation Level`, `Original Amount`, `Currency`, and `Manual FX Rate` (when a transaction-specific rate is required). Do not manually edit the calculation engine.

#### 3. Check Data Health
Review `Raw_Transactions[Data Health Status]`. Clean rows return `OK`. Exceptions identify broken links (`ERR: INVALID_BOOKING`, `ERR: INVALID_SERVICE`, `ERR: UNKNOWN_CURRENCY`) while keeping numeric columns safe.

#### 4. Review Profitability
Use `Job_Costing_Engine` for Booking-level profitability, `Booking_PL` for one Booking's service-by-service breakdown, `Container_Analysis` for multi-container bookings, `Service_Profitability` for cross-Booking service economics, and `Executive_Dashboard` for management-level monitoring.

### Data Maintenance Rules

1. **Do not overwrite formula-generated fields.**
2. **Do not manually type Service Names where a Service Code should be used.**
3. **Do not introduce a new currency without first adding its FX rate to `Setup_Params`.**
4. **Do not use `1.0` as a missing-FX fallback.**
5. **Do not write error text into numeric aggregation columns.**
6. **Do not manually edit the `Job_Costing_Engine` output.**
7. **Resolve non-OK transaction rows before treating a Booking margin as final.**
8. **Keep the shared-cost allocation policy centralized in `Setup_Params`.**

### Troubleshooting

#### `⚠️ X TXN DATA ERRORS` appears on the dashboard
**Likely causes:** Missing currency in the FX table, Booking ID not present in `Booking_Master`, or Service Code not present in `Service_Master`.

**Resolution:** Filter `Data Health Status` in `Raw_Transactions` to show values other than `OK` and resolve each underlying source-data issue rather than editing the P&L output.

```excel
=LET(
    total_errs,
    COUNTIFS(
        Raw_Transactions!P2:P10000,
        "<>OK",
        Raw_Transactions!P2:P10000,
        "<>"
    ),
    IF(
        total_errs=0,
        "✅ ALL DATA HEALTHY",
        "⚠️ ATTENTION: " &
        total_errs &
        " ERRORS IN RAW TRANSACTIONS"
    )
)
```

#### Dynamic-array formulas return `#SPILL!`
Clear obstructing cells directly below or to the right of the formula, including manually entered values or residual copied content, so the dynamic array can expand.

#### Profitability appears unexpectedly high
Check `Raw_Transactions[Data Health Status]` before modifying any formula. A cost transaction that failed linkage or FX lookup is excluded from `OK`-gated P&L sums and flagged as an exception.

#### Container profitability appears overstated or understated
Verify (1) the selected `Booking ID`, (2) the selected `Container ID`, and (3) whether `Setup_Params!B6` is set to `EQUAL_SHARE` or `NO_ALLOCATE`.

### Implementation Boundaries & Analytical Control Principle

The central design principle is:

```text
Never let a broken data relationship
look like a valid financial result.
```

| Failure | Protective Mechanism |
| :--- | :--- |
| Unknown currency | FX defaults to `0`, while a separate diagnostic state reports the missing rate |
| Unknown transaction type | Conservative `COGS` fallback prevents accidental profit inflation |
| Invalid Booking | `ERR: INVALID_BOOKING` |
| Invalid Service Code | `ERR: INVALID_SERVICE` |
| Broken transaction chain | Non-`OK` rows are excluded from P&L aggregation |
| Shared cost duplicated across containers | Explicit allocation policy and container-count denominator |
| Zero revenue | Margin calculation returns `0` instead of `#DIV/0!` |
| Diagnostic text contaminating financial calculations | Numeric calculation columns and diagnostic columns remain separate |

### Recommended Deployment Sequence

```text
Phase 1: Setup_Params (Base Currency, FX Rates, Transaction Mappings, Allocation Policy)
   ↓
Phase 2: Booking_Master / Container_Master / Service_Master (Reference Data)
   ↓
Phase 3: Raw_Transactions (Load Historical / Current Financial Data)
   ↓
Phase 4: Data Health Review (Resolve Invalid Bookings, Services, Unknown Currencies)
   ↓
Phase 5: Job_Costing_Engine (Validate Revenue / COGS / Fees / Profit)
   ↓
Phase 6: Booking_PL / Container_Analysis / Service_Profitability / Executive_Dashboard
```

### Final Architecture Notes

The analytical hierarchy centers on a single Booking-level engine:

```text
Booking
 ├── Customer
 ├── Containers
 │    └── Container-level direct + allocated costs
 └── Transactions
      ├── Revenue
      ├── COGS
      ├── Bank Fees
      └── Deposits
           ↓
      Service-level profitability
           ↓
      Booking-level P&L
           ↓
      Executive-level profitability & data health
```

Three multi-hop lookup chains are validated across the workbook:
1. **Transaction -> Financial Treatment -> FX -> USD Equivalent -> Booking P&L**
2. **Booking -> Container Count -> Shared Cost Policy -> Shared Cost Allocation -> Container Analysis**
3. **Service Code -> Service Master -> Service Category -> Service Profitability**

A **clean Booking** requires:

```text
Valid Booking
+ Valid Service
+ Valid Currency / FX
+ Valid Transaction Classification
+ Healthy Transaction Chain
= Profitability Result That Can Be Reviewed
```

</details>

---

## Questions, Feedback & Ongoing Product Updates

This repository supports **Freight Forwarder Job Costing & Shipment P&L**. It is maintained and improved through practical use and user feedback. Use the links below to ask questions, suggest improvements, report reproducible defects, or follow product updates:

- **Questions & workflow fit:** [Ask a question](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
- **Ideas & improvements:** [Suggest an improvement](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
- **Report a bug or issue:** [Open a Freight Forwarder Job Costing & Shipment P&L bug report](https://github.com/HyVoid/freight-forwarder-job-costing-excel/issues/new?template=bug-report.yml)
- **Product updates & changelog:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

_Privacy reminder: Share synthetic or anonymized examples only. Do not post real shipper or consignee names, Bill of Lading (B/L) or Air Waybill (AWB) numbers, container numbers, carrier contract rates, unredacted QuickBooks/Xero/TMS exports, bank wire statements, invoices, or confidential operational datasets in public GitHub Issues or Discussions. For the browser trial experience, do not enter production data unless you have independently reviewed its current privacy and data-handling terms; this README does not claim that browser inputs are processed solely on your device or never transmitted or retained._

---

## About Theseus Workshop

**Practical industry frameworks, simplified into everyday Excel tools.**

Theseus Workshop turns established business and operational logic into practical, lightweight decision tools. Our focus is to make useful analysis accessible through familiar spreadsheets, with clear workflows and without unnecessary software complexity.

- **Get this tool:** [Freight Forwarder Job Costing Excel Template (.xlsx)](https://www.theseusworkshop.com/l/uyukd?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=freight-booking-job-costing)
- **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)

### Companion Tools

Explore adjacent Excel decision-support tools for logistics, cross-border trade, cost allocation, and cash-flow control:

- **[cross-entity-logistics-console](https://github.com/HyVoid/cross-entity-logistics-console)** — Consolidates customs clearance and fleet execution data into a single container-level profitability view across logistics entities.
- **[Multi-Currency-Trade-Financial-Analyzer](https://github.com/HyVoid/Multi-Currency-Trade-Financial-Analyzer)** — Measures multi-currency trade profitability across cross-border operations after currency effects.
- **[b2b-pricing-landed-cost-excel-model](https://github.com/HyVoid/b2b-pricing-landed-cost-excel-model)** — Calculates SKU-level landed costs, freight, duties, FX, and pocket-margin price waterfalls for cross-border wholesale pricing.
- **[landed-cost-calculator-retail-deduction-excel](https://github.com/HyVoid/landed-cost-calculator-retail-deduction-excel)** — Reconciles estimated versus actual freight, duty, FX, and drayage landed costs alongside retailer remittance deductions.
- **[multi-entity-expense-allocation](https://github.com/HyVoid/multi-entity-expense-allocation)** — Distributes shared supplier invoices across multiple legal entities and operating assets using configurable allocation methodologies.
- **[rolling-cashflow-forecast](https://github.com/HyVoid/rolling-cashflow-forecast)** — Forecasts short-term liquidity when customer AR collections and carrier or vendor AP payment cycles diverge.

---

## License

The documentation and repository files published in this GitHub repository are released under the **[Apache License 2.0](LICENSE)**. You may use, modify, distribute, and build upon those repository materials in accordance with the terms of the Apache License 2.0.

Commercial Microsoft Excel workbook packages (`.xlsx`) distributed through Theseus Workshop are governed by the license and purchase terms provided at the point of download.

---

## Stay Connected with Theseus Workshop

This workbook is part of a wider collection of practical tools for recurring business decisions. **Theseus Workshop** turns established business and industry logic into straightforward Excel tools that everyday operators can use—without unnecessary software complexity.

If you would like to hear about new tools, practical workflow ideas, and updates from our work, you are welcome to follow along *(completely optional)*:

1. **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)
2. **Read the Journal:** [learn the magic here](https://blog.theseusworkshop.com/)
3. **subscribe to our latest updates:** [let's see what's cool next](https://theseusworkshop.com/subscribe)

Thank you again for being part of **Theseus Workshop**. We hope this workbook makes your shipment costing and margin analysis clearer, smoother, and more rewarding.
