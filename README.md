# E-commerce Profit Margin Calculator & Financial Reconciliation Excel Template: Order-Level SKU Profitability & Payout Tracker

<img width="1379" height="790" alt="E-commerce Profit Margin Calculator and Financial Reconciliation Excel Dashboard" src="https://github.com/user-attachments/assets/4e150c8b-7711-4d92-83fb-9bafae27f171" />

<p align="left">
  <strong>Order-Level Net Profit Spreadsheet, Payout-to-Bank Reconciliation Workbook, and 3PL Shipping Cost Allocator for Shopify, Amazon, and Cross-Border Sellers — Built for Standard CSV Exports in Microsoft Excel.</strong>
</p>

![License](https://img.shields.io/badge/Repository%20License-Apache%202.0-blue.svg)
![Format](https://img.shields.io/badge/Format-Microsoft%20Excel%20(.xlsx)%20%2B%20Browser%20Trial-success)
![Category](https://img.shields.io/badge/Category-E--commerce%20Profit%20%26%20Payout%20Reconciliation-orange)
![Workflow](https://img.shields.io/badge/Workflow-Copy%20%26%20Paste%20CSV%20%7C%20No%20VBA-brightgreen)

**E-commerce Profit & Reconciliation Excel Toolkit** is an offline Microsoft Excel workbook (`.xlsx`) designed for Shopify merchants, Amazon sellers, cross-border D2C operators, and e-commerce finance teams who need accurate **order-level unit economics** and **payout-to-bank reconciliation** without expensive monthly SaaS subscriptions or custom ERP builds.

Using standard CSV exports from sales channels (Shopify, Amazon Seller Central, bol.com, WooCommerce), payment gateways (Stripe, PayPal, Adyen), and 3PL carriers, the workbook calculates true **net profit per order and per SKU**. It strips out VAT/Sales Tax, payment processing fees, marketplace commissions, point-in-time Cost of Goods Sold (COGS), multi-currency exchange rates, bundle component costs, actual 3PL freight, and post-sale refunds—using structured Excel tables and dynamic formulas (`LET`, `MAP`, `LAMBDA`, `XLOOKUP`, `FILTER`, `SUMIFS`) with no VBA macros or manual formula dragging.

> **Try the workflow:** [Open the interactive workflow demo](https://hyvoid.github.io/E-commerce-Profit-Margin/) — Explore a representative order-level profit and reconciliation flow in your browser. This experience demonstrates how the calculation logic works; it does not include the full multi-sheet analysis, historical rate locking, or bank reconciliation capabilities of the Excel workbook.
>
> **Use the Excel workbook:** [Get the E-commerce Profit & Reconciliation Excel Toolkit (.xlsx)](https://www.theseusworkshop.com/l/xsbprl?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=ecommerce-profit-intelligence) — Download the complete offline Microsoft Excel system for repeatable weekly profit tracking and month-end financial close (backed by a 30-day money-back guarantee).

---

## Browser Demo vs. Excel Workbook at a Glance

The interactive browser demo lets you experience how order-level profit attribution works before downloading anything. The **Excel Workbook (`.xlsx`)** is the full operational tool where you paste real multi-channel CSV exports, maintain historical COGS and FX tables, allocate 3PL invoices across bundles, and reconcile marketplace payouts against bank deposits.

| Capability / Component | Browser Demo (GitHub Pages) | Excel Workbook (`.xlsx`) |
| :--- | :---: | :---: |
| **Best For** | Exploring a representative order-profit workflow in the browser | Running recurring multi-channel profit tracking and month-end reconciliation |
| **Privacy / Offline Use** | Browser trial experience; use synthetic/sample data only *(see Privacy notice below)* | Runs locally offline in Microsoft Excel; operational data stays on your device |
| **Save & Reuse Work** | Session-based walkthrough; not a persistent financial database | Save locally and reuse across weekly reviews and monthly closes |
| **Raw Operational Input Modules** | Guided sample inputs | Full multi-sheet CSV input tables (`RAW_Orders`, `RAW_Payouts`, `RAW_3PL_Invoices`, `RAW_Refunds`, `RAW_AdSpend`) |
| **Order-Level Profit Engine (`ENG_Profit_Engine`)** | Representative web demonstration of core calculation flow | Full dynamic Excel calculation engine with no manual formula dragging |
| **Historical COGS, Fee & FX Locking (`SYS_Rate_History`)** | Simplified / representative view | Full point-in-time lookup by effective date ranges across currencies and channels |
| **Bundle Decomposition & Tiered 3PL Shipping (`MAP_Bundle_Rules`, `AUD_Shipping_Tier`)** | Limited demonstration | Full component COGS allocation + 4-tier shipping confidence hierarchy |
| **Payout-to-Bank Reconciliation (`REC_Reconciliation`)** | — | Full Order-ID reconciliation against payouts, 3PL invoices, refunds, and configurable tolerance alerts |
| **Executive Profit Dashboard (`DASH_Executive_Board`)** | Basic preview output | Complete channel, country, and SKU-level profitability dashboard |
| **Access / Availability** | Free browser trial on GitHub Pages | One-time purchase `.xlsx` on Theseus Workshop (30-day money-back guarantee) |

- **Preview the process:** [Launch the Interactive Workflow Demo](https://hyvoid.github.io/E-commerce-Profit-Margin/)
- **Get the full analysis workbook:** [Download the E-commerce Profit & Reconciliation Excel Toolkit (.xlsx)](https://www.theseusworkshop.com/l/xsbprl?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=ecommerce-profit-intelligence)

---

## What It Helps You Track

Storefront dashboards emphasize gross revenue while scattering deductions across carrier bills, gateway statements, and late refund logs. The Excel workbook consolidates your operational CSV exports into auditable unit economics and reconciliation controls.

| High-Frequency Tracking Module | Common E-commerce Accounting Pain Point | How the Excel Workbook Handles It | Actionable Profit & Cash-Flow Outputs |
| :--- | :--- | :--- | :--- |
| **Order-Level Net Profit & Unit Economics** | Store dashboards report high gross sales while hidden fees silently turn individual orders unprofitable. | Deducts VAT/Sales Tax, Stripe/PayPal processing fees, marketplace commissions, date-matched COGS, and actual 3PL freight per order. | Net Profit per Order, Net Margin (%), Contribution Margin by SKU. |
| **Historical COGS & Multi-Currency FX Locking** | Updating supplier costs or exchange rates today overwrites last month's spreadsheet and corrupts historical P&L trends. | Matches each order to effective-date procurement costs, fee schedules, and point-in-time FX rates stored in `SYS_Rate_History`. | Date-Matched COGS, FX Normalization Impact, Reproducible Period-Over-Period Margins. |
| **3PL Shipping Invoice & Bundle Cost Allocation** | Flat-rate shipping estimates distort margins on multi-item orders, free-gift promos, and heavy SKUs. | Reconciles actual 3PL carrier invoices first, falls back to bundle/weight rules with confidence labels, and decomposes bundle SKU COGS. | True Landed Fulfillment Cost per SKU, Bundle Margin Breakdown, Shipping Confidence Flags. |
| **Marketplace Payout to Bank Deposit Reconciliation** | Shopify, Amazon, or Stripe payouts rarely match expected sales due to reserves, refunds, fees, and timing gaps. | Links individual Order IDs to payout batches, 3PL invoices, refunds, and fee deductions against configurable tolerance thresholds. | Reconciled vs. Discrepancy Status, Unexplained Variance Amount, Pending Reserve Visibility. |
| **Refunds, Returns & Chargeback Attribution** | High post-holiday returns in January artificially distort January's margin instead of correcting December's campaign performance. | Anchors refunds, return fees, and credit notes back to the originating Order ID and original sale period. | Adjusted Post-Return Net Margin, Refund Bleed Rate (%) by SKU, Accurate Campaign Profitability. |
| **Omnichannel & Cross-Border Performance** | Hard to tell which country, currency, marketplace, or 3PL lane is generating cash versus eroding margin. | Consolidates multi-store, multi-country CSV exports into one structured workbook and executive dashboard without adding fragile tabs. | Net Margin by Channel and Country, Tax Burden Visibility, Profitable vs. Losing SKU Rankings. |

---

## Quick Start Workflow

Although accrual-like order matching, multi-currency FX conversion, and tiered freight allocation involve detailed financial rules, the workbook separates configuration and calculation from routine data updates. All Order-ID lookups and dynamic array calculations are pre-built—you do not need to write formulas or drag cells down when pasting new rows.

### Step 1: Configure Baseline Parameters & Historical Rates (One-Time Setup)
Open `SYS_Parameters`, `SYS_Rate_History`, and `MAP_Bundle_Rules` to enter your base reporting currency, country VAT/Sales Tax rates, reconciliation tolerance thresholds, payment gateway fee schedules, historical supplier COGS/FX tables, and bundle SKU mappings.
- **Routine maintenance:** Set up once; append new effective-dated rows only when supplier prices, fee tiers, FX rates, or bundle definitions change.

### Step 2: Copy & Paste Raw Operational CSV Exports
Export standard CSV reports from Shopify, Amazon Seller Central, bol.com, Stripe, or your 3PL provider and paste them into the matching input tables: `RAW_Orders`, `RAW_Payouts`, `RAW_3PL_Invoices`, `RAW_Refunds`, and `RAW_AdSpend`.
- **Workflow benefit:** Raw inputs stay isolated from formulas, keeping updates fast during high-volume sales periods such as Q4 / BFCM or Prime Day.

### Step 3: Review Automated Calculations, Shipping Confidence & Reconciliation Alerts
Open `ENG_Profit_Engine`, `AUD_Shipping_Tier`, and `REC_Reconciliation` to inspect order-level calculations and exception indicators:
- Net profit and margin percentage for every order and SKU.
- Shipping confidence labels showing whether freight is backed by an actual 3PL invoice or an allocation estimate.
- Discrepancy flags highlighting unpaid orders, unexplained payout gaps, or unexpected shipping variances.

### Step 4: Interpret Executive KPIs & Repeat for Weekly or Month-End Close
Open `DASH_Executive_Board` to review channel-by-channel profitability, SKU rankings, and margin trends. Save the workbook locally to maintain a repeatable, auditable record across weekly reviews and month-end closes.

> **Note on Browser Trial Scope:** If you want to test how order-level profit inputs and deductions interact before working with CSV files, try Steps 1 and 3 in simplified form using the [Interactive Workflow Demo](https://hyvoid.github.io/E-commerce-Profit-Margin/). Full CSV ingestion, effective-date history tables, bundle decomposition, shipping audit tiers, and payout reconciliation require the Excel workbook.

---

## The Business Logic & Methodology

### The Industry Logic Behind Order-Level E-commerce Profit (and 4 Costly Blind Spots)

> **Core Principle:** *Storefront revenue is a cash-inflow headline, not a profitability metric. Reliable e-commerce decisions require accrual-like, point-in-time order unit economics—where every tax, fee, historical cost, actual freight charge, and late refund is anchored back to the originating order.*

Default store reports and simple monthly spreadsheets typically treat cash timing as profitability. That shortcut creates four recurring blind spots:

1. **The Cash-Basis Timing Trap (Distorted Monthly Margins)**
   - **What happens in practice:** A customer places a \$100 order during Black Friday in late November, the payment gateway payout lands in December, the 3PL freight bill arrives mid-December, and the item is refunded in January.
   - **Why the common approach fails:** Recording events by settlement or invoice date makes November look artificially profitable while January looks severely unprofitable.
   - **The consequence:** Teams scale ad spend on November promotions that actually lost money once late returns and delayed carrier bills arrived.
   - **How this workbook addresses it:** Deterministic Order-ID matching anchors payouts, 3PL charges, and refunds back to the originating Order ID and sale period.

2. **Hidden Fee & Tax Bleed (Overestimating Break-Even ROAS)**
   - **What happens in practice:** As an illustrative example, an operator calculates margin on a \$100 sale with \$30 product cost as \$70 gross profit, assuming up to \$65 can be spent on customer acquisition.
   - **Why the common approach fails:** That shortcut omits deductions that come off the top—for example, 20% VAT (\$16.67), payment gateway fees of 2.9% + \$0.30 (\$3.20), 15% marketplace referral fees (\$15.00), cross-border FX spreads, and actual fulfillment freight.
   - **The consequence:** True contribution before ad spend in this illustrative case is closer to ~\$25 rather than \$70, causing break-even ROAS targets to be set far too low.
   - **How this workbook addresses it:** `ENG_Profit_Engine` applies a step-by-step cost waterfall—Gross Sales minus VAT/Sales Tax, gateway fees, marketplace commissions, date-matched COGS, and allocated freight—to surface true net margin.

3. **The Hero-Product Shipping Subsidy Trap (Misallocated Bundle & Freight Costs)**
   - **What happens in practice:** A customer orders a lightweight high-margin accessory alongside a heavy low-margin item, or purchases a promotional bundle containing a "free gift."
   - **Why the common approach fails:** Flat-rate shipping averages split freight equally across items, and simple order exports treat virtual bundle SKUs as a single unit while overlooking free-gift procurement costs.
   - **The consequence:** High-margin hero products silently subsidize heavy or heavily discounted items, distorting pricing and free-shipping thresholds.
   - **How this workbook addresses it:** `MAP_Bundle_Rules` breaks virtual bundles into underlying physical component COGS, while `AUD_Shipping_Tier` prioritizes actual 3PL carrier invoices before falling back to structured bundle or weight rules.

4. **Retroactive Cost & FX Overwrites (Corrupted Historical Reports)**
   - **What happens in practice:** A supplier raises a SKU's unit cost from \$10 to \$12 in June, or EUR/USD exchange rates shift materially across quarters.
   - **Why the common approach fails:** Standard spreadsheets store one "current price" cell per SKU; updating that cell immediately recalculates January through May orders using June's cost.
   - **The consequence:** Historical profit reports shift every time supplier costs or exchange rates change, making trend analysis unreliable and causing teams to misdiagnose margin dips.
   - **How this workbook addresses it:** `SYS_Rate_History` stores effective date intervals so each transaction pulls only the COGS, fee tier, and FX rate valid on its original order date.

---

### Why Understanding Order-Level Profit Is Easy — But Applying It Yourself Breaks Down

In theory, calculating order profit looks straightforward: take revenue, subtract product cost, subtract shipping, and subtract fees. In an active omnichannel store, however, six operational variables interact simultaneously—which is where ad-hoc spreadsheets become fragile and hard to maintain.

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Changing Supplier COGS & Daily FX Rates** | Simple `VLOOKUP` tables pull only the latest price or exchange rate, silently rewriting past months' margins whenever rates are updated. | Matches every order key against effective date ranges in `SYS_Rate_History` to lock point-in-time COGS and currency normalization. |
| **Multi-SKU Orders & Promotional Bundles** | Virtual bundle SKUs and complimentary gifts lack direct factory costs in order exports, requiring manual lookup overrides. | `MAP_Bundle_Rules` automatically decomposes bundle orders into physical component SKUs and allocates true procurement costs. |
| **Delayed or Unmatched 3PL Carrier Invoices** | Carrier bills arrive weeks later with dimensional surcharges; mixing estimated and billed freight without tracking obscures data quality. | `AUD_Shipping_Tier` applies a 4-tier hierarchy (Actual 3PL Invoice → Bundle Rate → Weight Estimate → Channel Average) with explicit confidence labels. |
| **Cross-Period Refunds & Partial Returns** | Refunds appear in separate monthly exports and get deducted from current-month sales, corrupting both historical and current ROAS. | `RAW_Refunds` links every refund and adjustment back to its original Order ID inside `ENG_Profit_Engine`. |
| **Aggregated Marketplace Payouts & Reserves** | One bank deposit bundles hundreds of orders, rolling reserves, ad deductions, and adjustments, forcing hours of manual tie-out. | `REC_Reconciliation` compares calculated order economics against `RAW_Payouts` and `RAW_3PL_Invoices`, flagging discrepancies outside configured tolerances. |
| **High-Volume CSV Updates Across Channels** | Copying new rows into manual spreadsheets frequently breaks formula ranges, produces `#REF!` errors, or requires dragging thousands of cells. | Separates `RAW_*` input tabs from dynamic array calculations (`LET`, `MAP`, `LAMBDA`, `XLOOKUP`) so pasted data flows automatically into KPIs. |

---

### Everyday DIY Spreadsheets vs. This Workbook

| Real-World Challenge | Common DIY / Manual Spreadsheet Approach | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Order-to-Payout Bank Reconciliation** | Manual spot-checking between Shopify/Amazon exports and bank statements; small fee leaks and reserve discrepancies are easily missed. | Links Customer Order IDs, payout batches, 3PL bills, and refund records in `REC_Reconciliation` with standardized `Matched / Discrepancy` exception flags. |
| **Multi-SKU & Bundle Shipping Allocation** | Flat-rate shipping averages applied across line items, masking fulfillment losses on heavy items and free-shipping bundles. | Applies a structured 4-tier allocation hierarchy that prioritizes actual 3PL invoices and tags each order's shipping confidence level. |
| **Updating Supplier Costs & Exchange Rates** | Overwriting a master price cell retroactively alters past P&L tabs unless historical reports are manually copy-pasted as static values. | Uses effective-date history tables (`SYS_Rate_History`) so historical profitability stays reproducible without manual value-pasting. |
| **Tracking Post-Season Refunds & Returns** | Refunds reduce the month in which the return is processed, distorting post-holiday margin and ad-efficiency reviews. | Attributes refunds and credit notes back to the originating Order ID and sale period automatically. |
| **Promotional Bundles & Free Gifts** | Component costs for multi-packs and bonus gifts are often omitted or adjusted manually at month-end. | `MAP_Bundle_Rules` maps bundle SKUs to physical component costs automatically during profit calculation. |
| **Recurring Weekly & Month-End Workflow** | Fragile formulas require manual dragging, formatting fixes, and debugging whenever new CSV rows are appended. | Layered architecture isolates raw CSV pastes from pre-built dynamic formulas, updating dashboards as soon as new exports are pasted. |

---

## Who This Is For & Supported Operational Scenarios

### Target Roles & Teams
- **Shopify & D2C Store Owners:** Calculate true net profit per order after shipping, payment fees, VAT, and returns to set realistic break-even ROAS targets for Meta, TikTok, and Google Ads.
- **Amazon FBA/FBM & Multi-Channel Sellers:** Consolidate settlement reports, referral fees, fulfillment deductions, and reserve holds across Amazon Seller Central, Shopify, bol.com, and WooCommerce in one workbook.
- **Fractional CFOs & E-commerce Bookkeepers:** Bridge raw marketplace CSV exports and formal accounting platforms (QuickBooks, Xero, NetSuite) with an Order-ID-matched reconciliation trail.
- **Performance Marketing Agencies & Media Buyers:** Evaluate true bottom-line campaign contribution after promotional bundle discounts, free-gift COGS, and post-purchase refund rates.
- **Omnichannel Operations Managers:** Audit 3PL carrier invoices against estimated fulfillment charges and inspect true landed shipping costs across multi-SKU orders.

### Best-Fit Operational Scenarios
1. **Investigating the "High Revenue, Tight Cash" Gap:** When store dashboards report strong monthly sales (e.g., \$50,000+) while bank balances lag, and you need to trace exactly where margin leaks into 3PL surcharges, payment fees, taxes, and returns.
2. **Peak-Season Decision Control (Q4 / BFCM / Prime Day):** When rapid promotional volume leaves no time to debug broken formulas, and you need quick visibility into which discounted bundles are profitable vs. losing money.
3. **Cross-Border & Multi-Currency Operations:** When inventory is purchased in USD or RMB, sold in EUR or GBP, and fulfilled by local 3PL warehouses requiring point-in-time FX normalization.
4. **Non-Accountant Financial Visibility:** When founders or operators need structured accrual-like profit tracking and reconciliation checks without hiring a full-time analyst or adopting a complex ERP.

### Scope & Boundaries
- **Supported:** Operational order-level profitability analysis, SKU/bundle unit economics, multi-currency margin normalization, 3PL shipping invoice auditing, and payout-to-order reconciliation via standard CSV exports.
- **Out of Scope:** This workbook is an operational profit intelligence and reconciliation tool. It is **not** intended to replace statutory double-entry bookkeeping, formal tax filing software, or live barcode-scanning warehouse management systems (WMS).

---

## Technical Details

<details>
<summary><strong>Expand technical architecture, formula references, example walkthrough, and validation rules</strong></summary>

### Workbook Architecture

The Excel workbook follows a layered architecture that separates raw operational CSV data from business rules, calculation logic, shipping validation, financial reconciliation, and executive reporting.

```text
Raw Data
│
├── RAW_Orders
├── RAW_Payouts
├── RAW_3PL_Invoices
├── RAW_Refunds
└── RAW_AdSpend
        │
        ▼
Business Rules
│
├── SYS_Parameters
├── SYS_Rate_History
└── MAP_Bundle_Rules
        │
        ▼
Calculation Engine
│
├── ENG_Profit_Engine
├── AUD_Shipping_Tier
└── REC_Reconciliation
        │
        ▼
Executive Reporting
│
└── DASH_Executive_Board
```

### Workbook Layers

| Layer | Sheets | Purpose |
| :--- | :--- | :--- |
| **Data Input** | `RAW_Orders`, `RAW_Payouts`, `RAW_3PL_Invoices`, `RAW_Refunds`, `RAW_AdSpend` | Import operational CSV data as exported from sales channels, payment gateways, and 3PL providers. |
| **Parameters** | `SYS_Parameters`, `SYS_Rate_History` | Maintain global assumptions, effective-dated supplier costs, exchange rates, fee schedules, and reconciliation tolerances. |
| **Mapping** | `MAP_Bundle_Rules` | Decompose virtual bundle SKUs and allocate procurement costs to underlying physical inventory items. |
| **Calculation Engine** | `ENG_Profit_Engine` | Produce order-level profitability using point-in-time financial snapshots. |
| **Validation** | `AUD_Shipping_Tier` | Classify shipping confidence levels and distinguish estimated versus billed logistics costs. |
| **Reconciliation** | `REC_Reconciliation` | Compare calculated order economics against payout records, logistics invoices, and refund logs. |
| **Dashboard** | `DASH_Executive_Board` | Present executive KPIs, channel/country breakdowns, and operational trends. |

### Data Flow

```text
Operational Data
        │
        ▼
Historical Cost Matching
        │
        ▼
Currency Normalization
        │
        ▼
Bundle Cost Allocation
        │
        ▼
Shipping Allocation
        │
        ▼
Payment & Marketplace Fees
        │
        ▼
Refund Attribution
        │
        ▼
Order Profit
        │
        ▼
Financial Reconciliation
        │
        ▼
Management Dashboard
```

Every downstream calculation depends only on validated upstream inputs. Historical records are intentionally isolated from future parameter changes through point-in-time matching.

> **Browser Demo Technical Boundary:** The GitHub Pages trial (`https://hyvoid.github.io/E-commerce-Profit-Margin/`) is a lightweight front-end walkthrough built to illustrate core order-level profit concepts. It does not replicate the 12-sheet Excel architecture, dynamic array tables, or full reconciliation engine documented above.

---

### Three Traps That Catch Even Experienced E-commerce Finance Teams

#### Trap 1 — Averaging Shipping Costs Across Every Product

A pricing decision is made after reviewing average shipping cost per SKU, assuming shipping scales linearly with item quantity. In practice, carriers charge per shipment, weight bracket, dimensional weight, destination, or package combination.

| Incorrect Approach | Correct Approach |
| :--- | :--- |
| Shipping divided equally across every line item. | Shipping allocated using actual logistics invoices whenever available. |
| One average shipping value across orders. | Tiered allocation based on shipment, bundle composition, weight, and validated fallback rules. |
| Product margin rankings become unreliable. | Product profitability reflects actual fulfillment economics. |

**Illustrative Decision Outcome**

Before:

```text
Product A Margin      34%
Bundle Margin         29%
```

After:

```text
Product A Margin      27%
Bundle Margin         18%
```

<details>
<summary>Formula Logic — Hierarchical Shipping Allocation</summary>

```text
Actual 3PL Invoice
        ↓
Bundle Combination Rate
        ↓
Weight-Based Estimate
        ↓
Channel Average
```

Confidence labels are assigned according to the allocation source.

</details>

---

#### Trap 2 — Using Today's Costs to Measure Yesterday's Orders

A purchasing review concludes that margins deteriorated over six months because every historical order was evaluated using the latest supplier cost and exchange rate.

| Incorrect Approach | Correct Approach |
| :--- | :--- |
| Recalculate all historical orders using current COGS and FX rates. | Match every transaction with the cost and exchange rate effective on the original order date. |
| Historical reports shift whenever procurement prices change. | Historical reports remain reproducible and comparable across months and years. |
| Margin deterioration may be artificial. | Margin trends reflect genuine operational performance. |

**Illustrative Decision Outcome**

Before:

```text
Q1 Margin        21.4%
Q2 Margin        17.8%
Conclusion: Supplier performance deteriorated.
```

After:

```text
Q1 Margin        21.5%
Q2 Margin        21.1%
Conclusion: Supplier performance remained stable; marketing spend increased instead.
```

<details>
<summary>Formula Logic — Effective-Date Historical Lookup</summary>

```text
Order Date
      │
      ▼
Historical FX Table
      │
Historical COGS Table
      │
Marketplace Fee History
      │
Point-in-Time Profit
```

Every lookup matches both the business key and the effective date interval rather than returning the latest value.

</details>

---

#### Trap 3 — Assuming Marketplace Payout Equals Business Profit

Finance receives a marketplace payout that looks close to expected sales and accepts the difference as platform fees. However, payouts aggregate commissions, payment fees, refunds, shipping adjustments, reserves, and timing differences.

| Incorrect Approach | Correct Approach |
| :--- | :--- |
| Treat payout amount as the final profit indicator. | Reconstruct every cost component before reconciliation. |
| Investigate discrepancies manually after month-end. | Reconcile orders, payouts, logistics invoices, and calculated profit continuously. |
| Financial errors remain hidden until accounting closes. | Exceptions are flagged at the individual order level. |

**Illustrative Decision Outcome**

Before:

```text
Revenue            $50,000
Marketplace Payout $44,100
Difference accepted as platform fees.
```

After:

```text
Revenue                    $50,000
Marketplace Fees            $3,800
Payment Fees                  $940
Shipping Adjustments           $510
Unexpected Difference          $650
```

<details>
<summary>Formula Logic — Order-Level Reconciliation</summary>

```text
Orders
   │
   ├── Payment Records
   ├── Shipping Invoices
   ├── Refund Records
   └── Marketplace Fees
            │
            ▼
Financial Reconciliation
            │
            ▼
Matched / Discrepancy
```

Tolerance thresholds are maintained centrally in `SYS_Parameters` so reconciliation rules remain consistent across the workbook.

</details>

---

### Illustrative Example Scenario

A multi-channel retailer sells a bundle consisting of a coffee machine, two accessory kits, and a complimentary filter pack through Shopify in Germany. The order value is **\$249.00**. Shipping is fulfilled by a 3PL provider, procurement costs are maintained in USD, reporting is performed in EUR, and the customer requests a partial refund two weeks later.

In a conventional spreadsheet—using an estimated commission, equal shipping split across line items, and the latest supplier price—the order shows an approximate **24%** margin, encouraging the team to expand ad spend on similar bundles.

When reconstructed in this workbook, the engine retrieves the supplier COGS valid on the original order date, normalizes all figures using historical FX rates, allocates physical component COGS via `MAP_Bundle_Rules`, overrides estimated freight with the actual 3PL invoice, and attributes the partial refund back to the originating order. The resulting net margin is closer to **15%** rather than **24%**. Nothing about the order changed—only the financial assumptions became historically accurate.

---

### Formula Reference

#### Calculation Engine (`ENG_Profit_Engine`)

| Function | Purpose |
| :--- | :--- |
| `LET()` | Defines readable intermediate variables inside multi-step financial formulas. |
| `MAP()` | Applies order-level calculations dynamically across transaction arrays. |
| `LAMBDA()` | Encapsulates reusable calculation logic without VBA macros. |
| `XLOOKUP()` | Retrieves historical rates, supplier costs, FX rates, and parameter settings. |
| `FILTER()` | Extracts order-specific transaction records dynamically. |
| `SUMIFS()` | Aggregates revenue, refunds, and logistics costs by Order ID. |

#### Historical Rate Management
Point-in-time accounting matches each transaction against effective date ranges for procurement costs, exchange rates, marketplace fee schedules, and shipping rate versions so future edits do not alter historical profitability.

#### Shipping Allocation Engine (`AUD_Shipping_Tier`)
Uses a deterministic 4-tier hierarchy: **Tier 1 (Actual 3PL Invoice) → Tier 2 (Bundle Combination Rate) → Tier 3 (Weight-Based Estimate) → Tier 4 (Channel Average)**, assigning a confidence classification to every order.

#### Financial Reconciliation (`REC_Reconciliation`)
Compares orders, marketplace payouts, logistics invoices, refunds, and payment fees to output reconciliation status, monetary variance, and exception flags against configured tolerance limits.

---

### Validation Rules

| Field | Validation Rule | Error Behavior |
| :--- | :--- | :--- |
| **Order ID** | Must be unique and non-empty. | Duplicate orders are flagged for review. |
| **Order Date** | Must exist within historical rate coverage. | Missing historical rates trigger lookup exceptions. |
| **Currency** | Must exist in the exchange-rate table. | Currency normalization is prevented until resolved. |
| **SKU** | Must exist in product or bundle mapping tables. | Procurement cost cannot be assigned. |
| **Historical Cost** | Effective date ranges cannot overlap for the same SKU. | Conflicting historical values are highlighted. |
| **Shipping Invoice** | Multiple invoices must reconcile to the same shipment. | Shipping confidence is downgraded. |
| **Refund Reference** | Original order must exist. | Refund cannot be attributed automatically. |
| **Marketplace Fee** | Historical fee schedule required. | Default fallback rate is used when permitted. |
| **Reconciliation Difference** | Must remain within configured tolerance. | Status changes to **DISCREPANCY**. |
| **Dashboard KPIs** | Depend only on validated calculation outputs. | Invalid upstream data propagates visible warning indicators. |

</details>

---

## Questions, Feedback & Ongoing Product Updates

This product is maintained and improved through practical use and user feedback. If you use **E-commerce Profit & Reconciliation Excel Toolkit**, you can ask questions, suggest improvements, report issues, or follow product updates through the channels below.

- **Questions & workflow fit:** [Ask a question in the Theseus Workshop community Q&A](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
- **Ideas & improvements:** [Share an idea or use case](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
- **Report a bug or technical issue:** [Open a bug report for E-commerce Profit & Reconciliation Toolkit](https://github.com/HyVoid/ecommerce-profit-calculator-excel/issues/new?template=bug-report.yml) *(please include the affected workflow, Excel version/environment, and reproduction steps)*
- **Product updates & changelog:** [Follow Product Updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

### Privacy & Safe Examples

Do not publish customer, supplier, marketplace account, transaction, payout, or other confidential business information in public GitHub Issues or Discussions. Do not attach unredacted Shopify/Amazon exports, bank statements, 3PL invoices, tax records, credentials, or complete operational datasets. Use synthetic or redacted sample rows—column names, fabricated values, approximate row counts, exact error messages, and expected-versus-actual outputs are usually sufficient to reproduce an issue.

For the browser-based workflow demo, do not enter or upload production store data until you have independently reviewed the demo's current privacy and data-handling information and confirmed that its use is appropriate. This README does not claim that browser demo data is processed solely on your device or is never transmitted or retained.

---

## About Theseus Workshop

**Practical industry frameworks, simplified into everyday Excel tools.**

Theseus Workshop turns established business and operational logic into practical, lightweight decision tools. Our focus is to make useful analysis accessible through familiar spreadsheets, with clear workflows and without unnecessary software complexity.

- **Get this tool:** [E-commerce Profit & Reconciliation Excel Toolkit Product Page](https://www.theseusworkshop.com/l/xsbprl?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=ecommerce-profit-intelligence)
- **Browse all toolkits:** [Theseus Workshop](https://www.theseusworkshop.com?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=about-section-main-store)

### Companion Tools

Explore adjacent Excel decision tools for e-commerce reconciliation, cross-border landed costs, and cash flow planning:

- **[shopify-pnl-reconciliation-excel](https://github.com/HyVoid/shopify-pnl-reconciliation-excel)** — Reconcile multi-store Shopify sales exports against SKU-level COGS, allocated multi-currency OPEX, and bank statements to produce a reliable monthly P&L.
- **[shopify-cash-flow-forecast-excel-toolkit](https://github.com/HyVoid/shopify-cash-flow-forecast-excel-toolkit)** — Connect Shopify sales, bank transactions, advertising spend, and inventory purchasing into a unified 12-week cash flow forecast.
- **[amazon-wbr-sqp-analytics-template](https://github.com/HyVoid/amazon-wbr-sqp-analytics-template)** — Transform Amazon Seller Central SQP and Sellerboard exports into standardized weekly executive business reviews.
- **[landed-cost-calculator-retail-deduction-excel](https://github.com/HyVoid/landed-cost-calculator-retail-deduction-excel)** — Reconcile PO-estimated landed costs against actual freight, duty, FX, and retailer remittance deductions to expose true SKU-level net margin.
- **[Multi-Currency-Trade-Financial-Analyzer](https://github.com/HyVoid/Multi-Currency-Trade-Financial-Analyzer)** — Measure cross-border trade profitability across multi-currency revenues, procurement costs, and FX conversion effects.
- **[b2b-pricing-landed-cost-excel-model](https://github.com/HyVoid/b2b-pricing-landed-cost-excel-model)** — Calculate SKU-level landed costs, cost-to-serve, and pocket-margin waterfalls for cross-border wholesale pricing decisions.
- **[rolling-cashflow-forecast](https://github.com/HyVoid/rolling-cashflow-forecast)** — Forecast rolling liquidity under changing sales, supplier payment, and operating expense assumptions.

---

## License

The contents of this GitHub repository (including documentation, examples, and any open-source code published in this repository) are licensed under the **Apache License 2.0**. See the `LICENSE` file for the complete license text.

The downloadable commercial Microsoft Excel workbook (`.xlsx`) distributed via Theseus Workshop is governed by the purchase and usage terms stated on its product page.

---

## Stay Connected with Theseus Workshop

This workbook is part of a wider collection of practical tools for recurring business decisions. **Theseus Workshop** turns established business and industry logic into straightforward Excel tools that everyday operators can use—without unnecessary software complexity.

If you would like to hear about new tools, practical workflow ideas, and updates from our work, you are welcome to follow along *(completely optional)*:

1. **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)
2. **Read the Journal:** [learn the magic here](https://blog.theseusworkshop.com/)
3. **subscribe to our latest updates:** [let's see what's cool next](https://theseusworkshop.com/subscribe)

Thank you again for being part of **Theseus Workshop**. We hope this workbook makes your e-commerce financial tracking and profitability decisions clearer, smoother, and more rewarding.
