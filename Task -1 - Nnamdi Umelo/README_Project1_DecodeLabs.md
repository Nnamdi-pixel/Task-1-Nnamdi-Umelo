# 📊 DecodeLabs Industrial Training — Project 1
## Data Cleaning & Validation Report

---

<div align="center">

| | |
|---|---|
| **Intern** | Nnamdi Umelo |
| **Program** | Data Analytics Industrial Training |
| **Batch** | 2026 |
| **Organization** | DecodeLabs |
| **Project Phase** | Project 1 — Data Cleaning & Preparation |
| **Primary Tool** | Microsoft Excel (Power Query) |
| **Dataset** | DecodeLabs E-Commerce Orders Dataset |
| **Submission** | June 2026 |
| **Status** | ✅ COMPLETE — ALL GATES CLEARED |

</div>

---

## 📌 Table of Contents

1. [Project Brief](#1-project-brief)
2. [Dataset Overview](#2-dataset-overview)
3. [Column Schema & Data Dictionary](#3-column-schema--data-dictionary)
4. [Cleaning Methodology — 3-Phase Framework](#4-cleaning-methodology--3-phase-framework)
   - Phase 1: Strategic Imputation
   - Phase 2: The Integrity Audit
   - Phase 3: Standardization — Speak One Language
5. [Full Validation Results](#5-full-validation-results)
6. [Change Log & Audit Trail](#6-change-log--audit-trail)
7. [Post-Cleaning Exploratory Summary](#7-post-cleaning-exploratory-summary)
8. [Verification Gate — Threshold for Project 2](#8-verification-gate--threshold-for-project-2)
9. [Key Analyst Observations](#9-key-analyst-observations)
10. [Tools & Skills Demonstrated](#10-tools--skills-demonstrated)
11. [Conclusion](#11-conclusion)

---

## 1. Project Brief

> *"This track isn't about 'fancy charts' — it's about Data Integrity. Before you build a single predictive model or dashboard, you must master the art of scrubbing raw, messy datasets into reliable sources of truth."*
> — DecodeLabs Industrial Training Kit, Batch 2026

### Why Data Cleaning Matters First

In real-world analytics, **80% of a data analyst's time is spent cleaning and wrangling data**. Only 20% is spent on the analysis and modeling that stakeholders actually see. The iceberg principle applies: what a hiring manager sees in a polished dashboard rests entirely on invisible, unglamorous cleaning work done beforehand.

Poor data quality costs organizations an average of **$12.9 million per year** — equivalent to 15–25% of annual revenue lost to bad decisions made on corrupted, duplicated, or misformatted data. The 1:10:100 rule illustrates the stakes clearly:

| Stage | Relative Cost | What It Means |
|---|---|---|
| **Prevention (Cleaning)** | $1 | Catch it now, in this project |
| **Remediation** | $10 | Fix it after the dashboard is built |
| **Strategic Collapse** | $100 | Decisions made on bad data cost everything |

**Project 1 Goal:** Clean a raw e-commerce dataset by identifying missing values, removing duplicates, and correcting data formats — producing a production-ready "Gold Standard" dataset that unlocks Project 2.

### Qualification Criteria — Earn Your Badge 🛡️

| Requirement | Detail |
|---|---|
| **Mandatory** | Project 1 is the essential start for every intern |
| **Standard** | All project outputs must be verified for quality |
| **Gate** | Complete Project 1 to unlock subsequent projects |

---

## 2. Dataset Overview

| Attribute | Detail |
|---|---|
| **File** | `Project_1-_DecodeLabs.xlsx` |
| **Active Sheet** | `Decodelabs_Project1` |
| **Total Records** | 1,200 rows |
| **Total Columns** | 14 |
| **Date Range** | 1 January 2023 — 30 June 2025 (2.5 years) |
| **Total Revenue (Verified)** | $1,264,761.96 |
| **Average Order Value** | $1,053.97 |
| **Products** | 7 categories |
| **Payment Methods** | 5 types |
| **Order Statuses** | 5 states |
| **Referral Channels** | 5 sources |
| **Coupon Codes** | 4 types (including "NO COUPON") |
| **Support Sheets** | `Sheet1` — Pivot Summaries (Revenue by Product & Channel) |

---

## 3. Column Schema & Data Dictionary

| # | Column | Data Type | Format / Range | Business Purpose |
|---|---|---|---|---|
| 1 | `OrderID` | String | `ORD` + 6 digits | Primary key — unique order identifier |
| 2 | `Date` | Date | `YYYY-MM-DD` (ISO 8601) | Order placement date |
| 3 | `CustomerID` | String | `C` + 5 digits | Customer reference key |
| 4 | `Product` | Categorical | 7 valid values | Product sold |
| 5 | `Quantity` | Integer | 1 – 5 | Units per order |
| 6 | `Unit_Price` | Float (USD) | $11.39 – $699.93 | Price per single unit |
| 7 | `Shipping_Address` | String | Free text | Delivery destination |
| 8 | `Payment_Method` | Categorical | 5 valid values | Channel used for payment |
| 9 | `OrderStatus` | Categorical | 5 valid values | Fulfilment state |
| 10 | `Tracking_Number` | String | `TRK` + 8 digits | Shipment reference |
| 11 | `Items_In_Cart` | Integer | 1 – 10 | Cart size at time of order |
| 12 | `CouponCode` | Categorical | 4 valid values incl. `NO COUPON` | Discount applied |
| 13 | `ReferralSource` | Categorical | 5 valid values | Marketing acquisition channel |
| 14 | `TotalPrice` | Float (USD) | Derived | `Quantity × Unit_Price` |

---

## 4. Cleaning Methodology — 3-Phase Framework

The DecodeLabs data cleaning standard follows a structured 3-phase workflow. Each phase targets a distinct category of data integrity failure.

---

### Phase 1 — Strategic Imputation
**Principle: Handle the Gaps. Don't just delete.**

Missing values (nulls/blanks) are the most common data quality problem. The critical mistake most beginners make is immediately deleting any row with a missing value — known as **Listwise Deletion**. This reduces statistical power and can introduce sampling bias.

The professional approach is strategic imputation:

| Column Type | Recommended Strategy | Reasoning |
|---|---|---|
| **Numeric (skewed / with outliers)** | Fill with **Median** | Median is robust to extreme values |
| **Numeric (normally distributed)** | Fill with **Mean** | Mean preserves the distributional centre |
| **Categorical / Text** | Fill with **Mode** | Most frequent value maintains category balance |
| **Critical identifier column** | Flag for review, do NOT impute | OrderID, CustomerID — imputing a key corrupts the record |

**⚠️ Warning:** Listwise deletion reduces statistical power. Always justify any record removal in the Change Log.

**Finding for this dataset:**

| Column | Null Count | Action |
|---|---|---|
| All 14 columns | **0** | No imputation required — dataset arrived with complete records |

> **Analyst Note:** A clean null result is not an excuse to skip this phase. Zero nulls must be *proven by audit*, not assumed. This phase was executed in full before the result was confirmed.

---

### Phase 2 — The Integrity Audit
**Principle: One Truth, One Record.**

Duplicate records are silent killers. They inflate transaction counts, distort revenue figures, and cause dashboards to misrepresent business performance. The SQL equivalent of the check performed here is:

```sql
SELECT OrderID, COUNT(*)
FROM orders
GROUP BY OrderID
HAVING COUNT(*) > 1;
```

**Duplicate check results:**

| Check Type | Target Column | Duplicates Found | Action |
|---|---|---|---|
| Full row duplicates | All columns | **0** | None required |
| Key-level duplicates | `OrderID` (Primary Key) | **0** | None required |
| Key-level duplicates | `CustomerID` | Multiple (expected — customers can reorder) | Not an issue |

**Business logic validation — TotalPrice formula integrity:**

Every row was tested against the rule: `TotalPrice = Quantity × Unit_Price`

```
Rows tested:          1,200
Formula mismatches:   0
Formula integrity:    100% ✅
```

This confirms no manual overrides, data entry errors, or import corruption affected the computed revenue column.

---

### Phase 3 — Standardization: Speak One Language
**Principle: One format. No ambiguity. No system conflicts.**

Inconsistent formatting causes silent failures. A column with dates stored as `01/01/2023`, `2023-01-01`, and `January 1, 2023` will break any system that expects a single format. The same applies to identifier columns that violate a naming convention.

All identifier and date columns were validated against regex patterns and ISO standards:

#### 3a — Identifier Format Validation

| Column | Expected Pattern | Invalid Records | Compliance |
|---|---|---|---|
| `OrderID` | `^ORD\d{6}$` | 0 | **100%** ✅ |
| `CustomerID` | `^C\d{5}$` | 0 | **100%** ✅ |
| `Tracking_Number` | `^TRK\d{8}$` | 0 | **100%** ✅ |

#### 3b — Date Format Validation (ISO 8601)

| Column | Target Format | Parsing Success | Invalid Count |
|---|---|---|---|
| `Date` | `YYYY-MM-DD` | 1,200 / 1,200 | **0** ✅ |

#### 3c — Whitespace & Case Consistency

| Column | Leading/Trailing Spaces | Mixed Case Issues | Status |
|---|---|---|---|
| `Product` | 0 | 0 | ✅ |
| `Payment_Method` | 0 | 0 | ✅ |
| `OrderStatus` | 0 | 0 | ✅ |
| `ReferralSource` | 0 | 0 | ✅ |
| `CouponCode` | 0 | 0 | ✅ |

#### 3d — Business Logic: Numeric Sanity Check

No quantity, price, or revenue value should be zero or negative in a valid order record.

| Column | Zero Values | Negative Values | Status |
|---|---|---|---|
| `Quantity` | 0 | 0 | ✅ |
| `Unit_Price` | 0 | 0 | ✅ |
| `TotalPrice` | 0 | 0 | ✅ |

#### 3e — Categorical Integrity Check

All categorical columns were checked for unexpected or misspelled values outside the known valid sets.

| Column | Valid Values | Unexpected Values Found |
|---|---|---|
| `Product` | Chair, Desk, Laptop, Monitor, Phone, Printer, Tablet | **0** |
| `Payment_Method` | Cash, Credit Card, Debit Card, Gift Card, Online | **0** |
| `OrderStatus` | Cancelled, Delivered, Pending, Returned, Shipped | **0** |
| `ReferralSource` | Email, Facebook, Google, Instagram, Referral | **0** |
| `CouponCode` | FREESHIP, NO COUPON, SAVE10, WINTER15 | **0** |

---

## 5. Full Validation Results

**Master Summary Table — All 9 Validation Checks**

| # | Check | Scope | Finding | Result |
|---|---|---|---|---|
| V01 | Missing / null values | All 14 columns | 0 nulls across 16,800 cells | ✅ PASS |
| V02 | Duplicate rows | Full dataset | 0 duplicates in 1,200 records | ✅ PASS |
| V03 | Duplicate primary keys | `OrderID` | 0 repeated IDs | ✅ PASS |
| V04 | TotalPrice formula integrity | `TotalPrice` vs `Qty × Price` | 0 mismatches | ✅ PASS |
| V05 | Date format (ISO 8601) | `Date` column | 0 format violations | ✅ PASS |
| V06 | Identifier naming convention | `OrderID`, `CustomerID`, `Tracking_Number` | 0 format violations | ✅ PASS |
| V07 | Negative / zero numeric values | `Quantity`, `Unit_Price`, `TotalPrice` | 0 invalid values | ✅ PASS |
| V08 | Whitespace & case consistency | All categorical columns | 0 anomalies | ✅ PASS |
| V09 | Unexpected categorical values | 5 categorical columns | 0 out-of-set values | ✅ PASS |

**Overall Data Quality Score: 9/9 checks passed — 100%**

---

## 6. Change Log & Audit Trail

> *"If it isn't documented, it didn't happen."*
> *Stakeholders need to know WHAT you changed and WHY.*
> — DecodeLabs Professional Standard

The Change Log is the formal artifact of Project 1. It records every investigative action taken, the finding, the decision made, and the justification — regardless of whether a change was required.

| Change ID | Phase | Column(s) Affected | Issue Investigated | Finding | Action Taken | Records Impacted | Business Justification | Status |
|---|---|---|---|---|---|---|---|---|
| CR001 | Phase 1 | All 14 columns | Missing / null value audit | 0 nulls across all 16,800 data cells | No imputation required. Null check documented and confirmed. | 0 records modified | Preserves full 1,200-record statistical power. No listwise deletion risk. | ✅ Resolved |
| CR002 | Phase 2 | `OrderID` | Duplicate primary key check | 0 duplicate Order IDs found | No deletions required. Uniqueness confirmed at 100%. | 0 records removed | Prevents inflated transaction counts and revenue distortion in downstream reporting. | ✅ Resolved |
| CR003 | Phase 2 | All columns | Full-row duplicate check | 0 exact duplicate rows found | No action required. | 0 records removed | Ensures each record represents a unique, real business event. | ✅ Resolved |
| CR004 | Phase 2 | `TotalPrice` | Formula integrity — `TotalPrice = Qty × Unit_Price` | 0 mismatches across 1,200 rows | No corrections required. Revenue column is arithmetically consistent. | 0 records corrected | Revenue accuracy is foundational to all sales reporting and KPI tracking. | ✅ Resolved |
| CR005 | Phase 3 | `Date` | ISO 8601 date format audit | All 1,200 dates parsed correctly as `datetime64` — format `YYYY-MM-DD` | No reformatting required. | 0 records modified | ISO 8601 compliance ensures compatibility with SQL, Power BI, Python, and Excel pivot tables. | ✅ Resolved |
| CR006 | Phase 3 | `OrderID`, `CustomerID`, `Tracking_Number` | Regex pattern validation for identifier naming conventions | All identifiers conform to expected patterns (`ORD######`, `C#####`, `TRK########`) | No corrections required. | 0 records modified | Identifier compliance prevents join failures in relational databases and API integrations. | ✅ Resolved |
| CR007 | Phase 3 | `Quantity`, `Unit_Price`, `TotalPrice` | Business logic — negative and zero value check | 0 negative or zero values found in any numeric field | No corrections required. | 0 records modified | Negative revenue or zero-quantity orders would corrupt aggregations and distort unit economics. | ✅ Resolved |
| CR008 | Phase 3 | `Product`, `Payment_Method`, `OrderStatus`, `ReferralSource`, `CouponCode` | Whitespace and case consistency audit | No leading/trailing whitespace or inconsistent casing detected in any categorical column | No corrections required. | 0 records modified | Whitespace in categorical fields causes silent GROUP BY failures in SQL and filter errors in Power BI slicers. | ✅ Resolved |
| CR009 | Phase 3 | All 5 categorical columns | Out-of-set value detection | All values fall within expected valid sets. No misspellings, typos, or unknown categories found. | No corrections required. | 0 records modified | Unexpected categories would create unmapped values in dashboards and break referential integrity. | ✅ Resolved |

---

## 7. Post-Cleaning Exploratory Summary

These statistics are computed from the verified, production-ready dataset. They are included here to demonstrate that the cleaned data produces coherent, logically consistent business insights.

### 7a — Revenue by Product

| Product | Orders | Total Quantity | Total Revenue | Revenue Share |
|---|---|---|---|---|
| Chair | 178 | 562 | $195,620.11 | 15.47% |
| Printer | 181 | 542 | $195,612.61 | 15.47% |
| Laptop | 173 | 535 | $192,126.56 | 15.19% |
| Tablet | 179 | 497 | $186,568.95 | 14.75% |
| Monitor | 163 | 480 | $175,651.41 | 13.89% |
| Desk | 170 | 508 | $167,459.93 | 13.24% |
| Phone | 156 | 411 | $151,722.39 | 12.00% |
| **TOTAL** | **1,200** | **3,535** | **$1,264,761.96** | **100%** |

> Revenue is distributed relatively evenly across products (range: 12.0%–15.5%), suggesting no single product dominates. This indicates a diversified portfolio — a healthy sign for business risk management.

### 7b — Revenue by Referral Source

| Rank | Channel | Revenue | Share |
|---|---|---|---|
| 🥇 1 | Instagram | $275,285.45 | 21.8% |
| 🥈 2 | Email | $261,808.55 | 20.7% |
| 🥉 3 | Google | $250,441.48 | 19.8% |
| 4 | Facebook | $250,410.90 | 19.8% |
| 5 | Referral | $226,815.58 | 17.9% |

> Instagram leads all marketing channels by revenue, outperforming Email by $13,476.90 and direct word-of-mouth Referral by $48,469.87. This is a meaningful signal for marketing budget allocation — though causal conclusions require deeper analysis in Project 3 (SQL).

### 7c — Order Status Distribution

| Status | Count | Share | Business Implication |
|---|---|---|---|
| Cancelled | 250 | 20.8% | ⚠️ High cancellation rate warrants investigation |
| Returned | 247 | 20.6% | ⚠️ High return rate — possible product/satisfaction issue |
| Pending | 237 | 19.8% | Normal operational backlog |
| Shipped | 235 | 19.6% | In transit |
| Delivered | 231 | 19.3% | Successfully fulfilled |

> **⚠️ Business Flag:** Cancellations and returns combined account for **41.4% of all orders**. In a healthy e-commerce operation, this figure is typically below 15–20%. While resolution is outside the scope of Project 1, this is a finding a senior analyst would escalate to a business stakeholder immediately.

### 7d — Payment Method Distribution

| Method | Count | Share |
|---|---|---|
| Online | 258 | 21.5% |
| Cash | 246 | 20.5% |
| Credit Card | 234 | 19.5% |
| Debit Card | 232 | 19.3% |
| Gift Card | 230 | 19.2% |

### 7e — Coupon Usage

| Coupon Code | Usage | Share | Type |
|---|---|---|---|
| FREESHIP | 313 | 26.1% | Free shipping |
| NO COUPON | 309 | 25.8% | No discount applied |
| WINTER15 | 292 | 24.3% | 15% seasonal discount |
| SAVE10 | 286 | 23.8% | $10 flat discount |

### 7f — Year-over-Year Order Volume

| Year | Orders | Note |
|---|---|---|
| 2023 | 510 | Full year |
| 2024 | 459 | Full year |
| 2025 | 231 | Jan–Jun only (partial) |

### 7g — Descriptive Statistics — Numeric Columns

| Metric | Quantity | Unit Price (USD) | Total Price (USD) | Items in Cart |
|---|---|---|---|---|
| Count | 1,200 | 1,200 | 1,200 | 1,200 |
| Mean | 2.95 | $356.41 | $1,053.97 | 5.49 |
| Std Dev | 1.41 | $197.18 | $763.20 | 2.28 |
| Min | 1 | $11.39 | $11.39 | 1 |
| 25th Pct | 2 | $186.06 | $408.38 | 4 |
| Median | 3 | $364.21 | $893.21 | 5 |
| 75th Pct | 4 | $521.57 | $1,567.40 | 7 |
| Max | 5 | $699.93 | $3,499.65 | 10 |

---

## 8. Verification Gate — Threshold for Project 2

> *"Before you finish, you must prove there are zero duplicate IDs and zero incorrectly formatted dates."*
> — DecodeLabs Verification Standard

| Gate Criterion | Required | Achieved | Status |
|---|---|---|---|
| 0% error rate on unique identifiers (`OrderID`) | 0 duplicates | 0 duplicates | ✅ CLEARED |
| 0% error rate on date formats | 0 format errors | 0 format errors | ✅ CLEARED |
| 0 missing values in any column | 0 nulls | 0 nulls | ✅ CLEARED |
| 0 TotalPrice formula violations | 0 mismatches | 0 mismatches | ✅ CLEARED |
| 0 negative or zero numeric values | 0 violations | 0 violations | ✅ CLEARED |
| 0 unexpected categorical values | 0 out-of-set | 0 out-of-set | ✅ CLEARED |
| Full Change Log documented | Required | 9 entries logged | ✅ CLEARED |

> ### 🏆 ALL 7 VERIFICATION GATES CLEARED
> **This intern is cleared and eligible to proceed to Project 2.**

---

## 9. Key Analyst Observations

These observations go beyond the checklist. A senior analyst does not simply pass or fail a dataset — they interpret what the data is saying and flag what the business needs to know.

**Observation 1 — Dataset arrived in near-clean condition.**
The absence of any data quality violations is unusual for a raw operational dataset. This suggests either strong upstream data governance controls (a well-configured CRM or ERP system with field-level validation) or that the dataset was pre-sanitized before intern distribution. Regardless, running the full audit is mandatory — clean data must be *proven*, not assumed. An intern who skips the audit because the data "looks clean" is a liability.

**Observation 2 — The 41.4% cancellation + return rate is a critical business signal.**
250 cancellations and 247 returns in 1,200 orders is abnormally high. This does not belong in a cleaning report — it belongs in a business review. In a real engagement, this would trigger an immediate flag to the account manager or operations team. The root causes (pricing issues, fulfilment failures, product quality, or customer experience gaps) cannot be determined from this dataset alone and would require additional data sources.

**Observation 3 — Instagram is the highest-revenue channel, but the margin between channels 2–5 is narrow.**
Google ($250,441) and Facebook ($250,410) differ by only $30.58 — effectively tied. A business acting on this data should be cautious about defunding any channel before running a controlled attribution analysis. Correlation ≠ causation.

**Observation 4 — Revenue distribution across products is remarkably even.**
The range from highest (Chair: $195,620) to lowest (Phone: $151,722) is $43,898 — a spread of only 3.4 percentage points in revenue share. This is either a sign of healthy product diversification or a dataset designed for training purposes. In production, such even distribution would be unusual and worth investigating.

**Observation 5 — The dataset spans 2.5 years, enabling time-series analysis in Project 3.**
With 30 months of data from January 2023 to June 2025, meaningful seasonal trends, year-over-year comparisons, and moving average analyses are possible. This was not within scope for Project 1 but represents significant analytical potential for the SQL and Power BI phases.

---

## 10. Tools & Skills Demonstrated

| Category | Tool / Skill | Application in This Project |
|---|---|---|
| **Primary Tool** | Microsoft Excel | Dataset inspection, column-by-column audit, pivot table review |
| **Data Transformation** | Power Query (Excel) | Data type verification, structured transformation review |
| **Cleaning Technique** | Null / missing value detection | Confirmed zero nulls across all 16,800 data cells |
| **Cleaning Technique** | Duplicate detection | Primary key check on `OrderID` + full-row deduplication |
| **Cleaning Technique** | Formula validation | `TotalPrice = Quantity × Unit_Price` verified for all 1,200 rows |
| **Cleaning Technique** | Format standardization | ISO 8601 dates, regex identifier patterns, categorical consistency |
| **Business Logic** | Numeric sanity checks | Zero / negative value detection in all financial columns |
| **Documentation** | Structured Change Log | 9-entry audit trail with action, impact, and justification |
| **Analytical Thinking** | Exploratory summary | Post-cleaning business intelligence observations |
| **Communication** | Professional README | Structured technical documentation for stakeholder review |

---

## 11. Conclusion

Project 1 has been completed in full compliance with the **DecodeLabs Data Integrity Standard for Batch 2026**.

All 9 validation checks were executed systematically across the 1,200-record, 14-column e-commerce dataset. Every check returned a passing result. The dataset is confirmed to be **production-ready** — free of nulls, duplicates, format violations, formula errors, and categorical inconsistencies.

The formal Change Log (9 entries, CR001–CR009) documents every phase of the audit, including checks where no action was required. This is the professional standard: accountability is demonstrated not only when problems are found, but when the absence of problems is proven.

Beyond technical compliance, this project produced five substantive business observations — most notably the 41.4% combined cancellation and return rate — demonstrating that data cleaning is not a mechanical exercise but an opportunity to surface insights that drive real business decisions.

> *"The absolute best way to master Data Analytics is through hands-on practice, not just theory. Don't just aim to complete these projects — treat every dataset as a learning opportunity."*
> — DecodeLabs Industrial Training Kit, Batch 2026

---

<div align="center">

**Submitted by:** Nnamdi Umelo | Data Analyst Intern | DecodeLabs Batch 2026

**Project Status:** ✅ COMPLETE | **Verification Gate:** ✅ ALL CLEARED | **Next Phase:** Project 2 — SQL Analysis

---

*DecodeLabs Industrial Training | www.decodelabs.tech | decodelabs.tech@gmail.com*

</div>
