# FUTURE_DS_02
# 📊 Customer Retention & Churn Analysis
### SaaS Subscription Analytics | Jan 2023 – Dec 2024

---

## 📁 Project Overview

This project performs a full end-to-end **Customer Retention & Churn Analysis** for a fictional SaaS subscription business. It simulates real-world analyst work done in product, growth, and customer success teams — covering data generation, cleaning, metric computation, cohort analysis, and strategic recommendations — all delivered inside a professional Excel workbook.

---

## 🎯 Business Objectives

| Question | Addressed |
|---|---|
| Why are customers leaving? | ✅ Churn reason breakdown |
| Which segments churn the most? | ✅ Plan & region analysis |
| How long do customers typically stay? | ✅ Lifetime months & LTV metrics |
| What actions can improve retention? | ✅ 6 prioritized recommendations |

---

## 📂 File Structure

```
customer-churn-analysis/
│
├── Customer_Churn_Analysis.xlsx     ← Main deliverable (Excel workbook)
├── README.md                        ← This file
│
├── build_churn_analysis.py          ← Data generation & metric computation
├── build_excel.py                   ← Excel workbook builder (openpyxl)
│
└── data/  (intermediate CSVs)
    ├── raw_data.csv                 ← 500-row synthetic customer dataset
    ├── plan_summary.csv             ← Churn metrics by subscription plan
    ├── region_summary.csv           ← Churn metrics by region
    ├── reason_df.csv                ← Churn reason frequency
    ├── cohorts.csv                  ← Monthly cohort retention
    ├── monthly_churn.csv            ← Month-by-month churn volume
    └── nps_churn.csv                ← Engagement comparison (active vs churned)
```

---

## 📋 Dataset Description

The dataset contains **500 synthetic SaaS customers** with realistic distributions. All data was programmatically generated using Python (`numpy`, `pandas`, `random`) with controlled randomness (seed = 42) for reproducibility.

### Customer Table Schema

| Column | Type | Description |
|---|---|---|
| `customer_id` | String | Unique ID (CUST-0001 … CUST-0500) |
| `signup_date` | Date | Date customer subscribed |
| `churn_date` | Date / Null | Date customer cancelled (null = active) |
| `plan` | Categorical | Starter / Growth / Pro / Enterprise |
| `region` | Categorical | North America / Europe / Asia-Pacific / Latin America |
| `acquisition_source` | Categorical | Organic / Paid Search / Referral / Social Media / Direct |
| `churned` | Binary (0/1) | 1 = churned, 0 = still active |
| `churn_reason` | String / Null | Primary reason for cancellation |
| `monthly_fee` | Integer | MRR per customer ($29–$499) |
| `lifetime_value` | Float | Total revenue earned from customer |
| `lifetime_months` | Float | Duration of subscription in months |
| `support_tickets` | Integer | Number of support tickets opened |
| `avg_logins_per_month` | Float | Monthly product engagement proxy |
| `nps_score` | Integer (1–10) | Net Promoter Score |
| `signup_month` | String | YYYY-MM format of signup date |

### Distribution Assumptions

| Plan | Share | Monthly Fee | Churn Probability |
|---|---|---|---|
| Starter | 37% | $29 | 38% |
| Growth | 30% | $79 | 22% |
| Pro | 25% | $199 | 14% |
| Enterprise | 10% | $499 | 7% |

| Region | Share |
|---|---|
| North America | 40% |
| Europe | 30% |
| Asia-Pacific | 20% |
| Latin America | 10% |

---

## 📊 Excel Workbook — Sheet Guide

### Sheet 1: 📊 Executive Dashboard
The top-level summary for business stakeholders. Contains:
- **4 KPI cards** — Churn Rate, Active MRR, MRR Lost, Avg LTV
- **Churn by Plan table** — color-coded churn rates (red/amber/green)
- **Churn Reasons table** — ranked frequency of why customers left
- **Engagement comparison** — NPS, logins, support tickets: active vs churned

### Sheet 2: 📋 Customer Data
Full 500-row cleaned dataset. Formatted with alternating row shading, date formatting, and color-coded churned/active flags. Frozen header row for easy scrolling.

### Sheet 3: 🔄 Cohort Analysis
Monthly cohort retention table showing:
- Cohort size, retained customers, retention rate, churn rate
- Estimated retained MRR per cohort
- Status flags (High retention / Monitor / At risk)
- **Line chart** — retention rate trend across signup months

### Sheet 4: 📦 Plan & Region Analysis
- Plan performance table with Active MRR, Avg LTV, Avg Lifetime
- **Bar chart** — Churn rate by plan (visual comparison)
- Regional breakdown with per-region churn rates and LTV

### Sheet 5: 📉 Monthly Trends
- Month-by-month churn volume and MRR lost
- Cumulative churn and MRR columns
- **Line chart** — monthly churn volume trend (Jan 2023 – Dec 2024)

### Sheet 6: 💡 Recommendations
Six prioritized strategic recommendations formatted as an action table with: finding, insight, recommended action, impact level, timeline, and expected outcome.

---

## 📈 Key Metrics Summary

| Metric | Value |
|---|---|
| Total Customers | 500 |
| Active Customers | 386 |
| Churned Customers | 114 |
| **Overall Churn Rate** | **22.8%** |
| Active MRR | $57,364 |
| MRR Lost to Churn | $7,746 |
| Avg Customer LTV | $1,421 |
| Avg Lifetime (Churned) | ~11 months |
| Avg Lifetime (Active) | ~12.5 months |

---

## 🔍 Analysis Findings

### 1. Churn by Plan

| Plan | Customers | Churn Rate | Avg LTV |
|---|---|---|---|
| Starter | 185 | **35.7%** 🔴 | $324 |
| Growth | 147 | **24.5%** 🟠 | $806 |
| Pro | 119 | **8.4%** 🟡 | $2,287 |
| Enterprise | 49 | **4.1%** 🟢 | $6,306 |

**Insight:** Starter plan churns at nearly 9× the rate of Enterprise, yet is the largest customer segment. Retention investment here yields the highest volume impact.

### 2. Primary Churn Reasons

| Rank | Reason | % of Churners |
|---|---|---|
| 1 | Switched to competitor | 21.9% |
| 2 | Lack of features | 20.2% |
| 3 | Price too high | 20.2% |
| 4 | No longer needed | 15.8% |
| 5 | Poor support | 14.0% |
| 6 | Budget cuts | 7.9% |

**Insight:** The top 3 reasons are all addressable through product, pricing, and competitive strategy — none are structural (e.g. company shutdowns).

### 3. Engagement as a Leading Indicator

| Metric | Active Customers | Churned Customers | Gap |
|---|---|---|---|
| Avg NPS Score | ~6.5 | ~5.2 | −1.3 |
| Avg Logins / Month | ~18 | ~8 | **−10** ⚠️ |
| Avg Support Tickets | ~2.0 | ~2.3 | +0.3 |

**Insight:** Login frequency is the strongest predictor of churn. A customer dropping below 10 logins/month is a high-risk signal — an ideal trigger for automated CSM outreach.

### 4. Regional Churn
North America (largest segment at ~40%) drives the most absolute churn volume. Latin America shows the highest churn rate proportionally, likely due to pricing sensitivity in lower-GDP markets.

---

## 💡 Strategic Recommendations

### 🔴 Critical Priority

**1. Address Price Sensitivity**
- Introduce annual billing with a 15–20% discount
- Launch a "Lite" tier at ~$15/month to reduce downgrade-to-cancel behavior
- Offer startup discounts with proof of funding stage
- *Target: Reduce price-churn from ~20% of churners to <12%*

**2. Accelerate Feature Roadmap**
- Conduct quarterly product surveys tied to churn cohorts
- Prioritize top 3 requested features per plan tier
- Gate key features at Growth+ to incentivize upgrades
- *Target: Reduce feature-churn by ~25% within 2 quarters*

### 🟠 High Priority

**3. Counter Competitive Displacement**
- Build competitive battle cards and share with sales/CS
- Launch a "Save" discount (10% off, 3 months) for at-risk accounts
- Deploy a win-back email sequence 30–60 days post-churn
- *Target: Recover 10–15% of competitively displaced customers*

**4. Build an Engagement Early-Warning System**
- Flag accounts with <10 logins/month in month 1–3
- Trigger automated in-app nudge + CSM email at day 45
- Score accounts weekly using: logins, ticket volume, NPS proxy
- *Target: Reduce early-stage churn (months 1–3) by 20%*

### 🟡 Medium Priority

**5. Overhaul Starter Onboarding**
- Build a 5-email 30-day onboarding journey
- Offer a free 30-minute setup call for all new Starter customers
- Add interactive product tours for core use-cases
- *Target: Bring Starter churn from 35.7% down to ~25%*

**6. Double Down on Enterprise**
- Enterprise churns at only 4.1% with 14× the LTV of Starter
- Assign dedicated Customer Success Managers per account
- Run quarterly business reviews (QBRs) with executive sponsors
- *Target: Grow Enterprise base by 25% YoY while maintaining <5% churn*

---

## 🛠 Tools & Technologies

| Tool | Purpose |
|---|---|
| Python 3.x | Data generation, metric computation, analysis |
| pandas | Data manipulation and aggregation |
| numpy | Statistical distributions and simulation |
| openpyxl | Excel workbook creation and formatting |
| Microsoft Excel | Final dashboard consumption and chart rendering |

### Python Libraries Required
```bash
pip install pandas numpy openpyxl
```

---

## 🚀 How to Reproduce

```bash
# Step 1: Generate synthetic data and compute metrics
python build_churn_analysis.py

# Step 2: Build the formatted Excel workbook
python build_excel.py

# Output: Customer_Churn_Analysis.xlsx
```

To change the dataset size, edit line 1 of `build_churn_analysis.py`:
```python
N = 500   # Change to any value (e.g. 1000, 2000)
```

---

## 📌 Assumptions & Limitations

- All data is **synthetic** — generated to be statistically realistic but not derived from any real company
- Churn probabilities are fixed per plan and do not vary over time (no seasonality modeled)
- MRR is constant per customer (no expansion revenue or upsells modeled)
- NPS scores are randomly sampled — in reality they would correlate more strongly with behavior
- Regional pricing differences are not modeled (same price across all regions)

---

## 👤 Author Notes

This project was built to demonstrate real-world SaaS retention analysis skills including:
- Cohort construction and retention rate calculation
- Churn segmentation by product, geography, and behavior
- Translating data findings into executive-ready recommendations
- Professional Excel dashboard design with conditional formatting

---

*Analysis period: January 2023 – December 2024 | Dataset: 500 synthetic customers | Tools: Python + Excel*
