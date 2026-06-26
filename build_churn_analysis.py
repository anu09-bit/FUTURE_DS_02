import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import (Font, PatternFill, Alignment, Border, Side,
                              GradientFill)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import DataPoint
import random
from datetime import datetime, timedelta, date
import warnings
warnings.filterwarnings('ignore')

np.random.seed(42)
random.seed(42)

# ── 1. SYNTHETIC DATA ──────────────────────────────────────────────────────────
N = 500
plans   = ['Starter', 'Growth', 'Pro', 'Enterprise']
regions = ['North America', 'Europe', 'Asia-Pacific', 'Latin America']
sources = ['Organic', 'Paid Search', 'Referral', 'Social Media', 'Direct']
reasons = ['Price too high', 'Switched to competitor', 'Lack of features',
           'Poor support', 'No longer needed', 'Budget cuts', None]

plan_w  = [0.35, 0.30, 0.25, 0.10]
region_w= [0.40, 0.30, 0.20, 0.10]

# Churn probabilities per plan
churn_p = {'Starter': 0.38, 'Growth': 0.22, 'Pro': 0.14, 'Enterprise': 0.07}
monthly_fee = {'Starter': 29, 'Growth': 79, 'Pro': 199, 'Enterprise': 499}

start_date = date(2023, 1, 1)
end_date   = date(2024, 12, 31)
total_days = (end_date - start_date).days

customers = []
for i in range(1, N+1):
    plan   = np.random.choice(plans, p=plan_w)
    region = np.random.choice(regions, p=region_w)
    source = np.random.choice(sources)
    days_since_start = random.randint(0, total_days - 30)
    signup = start_date + timedelta(days=days_since_start)

    # Support tickets: higher for churners
    support_tickets = np.random.poisson(2)

    churned = random.random() < churn_p[plan]
    if churned:
        min_days = 30
        max_days = (end_date - signup).days
        if max_days < min_days:
            churned = False
            churn_date = None
            churn_reason = None
            ltv_months = (end_date - signup).days / 30
        else:
            days_active = random.randint(min_days, max_days)
            churn_date = signup + timedelta(days=days_active)
            churn_reason = random.choices(
                reasons[:6],
                weights=[0.25, 0.22, 0.18, 0.15, 0.12, 0.08])[0]
            ltv_months = days_active / 30
    else:
        churn_date = None
        churn_reason = None
        ltv_months = (end_date - signup).days / 30

    mrr = monthly_fee[plan]
    ltv = round(mrr * ltv_months, 2)
    nps_score = random.randint(1, 10)
    logins_pm = max(0, round(np.random.normal(18, 8) if not churned else
                              np.random.normal(8, 5), 1))

    customers.append({
        'customer_id': f'CUST-{i:04d}',
        'signup_date': signup,
        'churn_date': churn_date,
        'plan': plan,
        'region': region,
        'acquisition_source': source,
        'churned': 1 if churned else 0,
        'churn_reason': churn_reason,
        'monthly_fee': mrr,
        'lifetime_value': ltv,
        'lifetime_months': round(ltv_months, 1),
        'support_tickets': support_tickets,
        'avg_logins_per_month': logins_pm,
        'nps_score': nps_score,
        'signup_month': signup.strftime('%Y-%m'),
    })

df = pd.DataFrame(customers)

# ── 2. SUMMARY METRICS ────────────────────────────────────────────────────────
total      = len(df)
churned    = df['churned'].sum()
active     = total - churned
churn_rate = churned / total

avg_ltv_churned = df[df.churned==1]['lifetime_value'].mean()
avg_ltv_active  = df[df.churned==0]['lifetime_value'].mean()
avg_ltm_churned = df[df.churned==1]['lifetime_months'].mean()
avg_ltm_active  = df[df.churned==0]['lifetime_months'].mean()
total_mrr       = df[df.churned==0]['monthly_fee'].sum()
lost_mrr        = df[df.churned==1]['monthly_fee'].sum()

print("=== SUMMARY ===")
print(f"Total customers: {total}, Churned: {churned}, Active: {active}")
print(f"Overall churn rate: {churn_rate:.1%}")
print(f"Total MRR (active): ${total_mrr:,}")
print(f"Lost MRR (churned): ${lost_mrr:,}")

# ── 3. CHURN BY PLAN ─────────────────────────────────────────────────────────
plan_summary = df.groupby('plan').agg(
    Total=('customer_id','count'),
    Churned=('churned','sum'),
    Active_MRR=('monthly_fee', lambda x: x[df.loc[x.index,'churned']==0].sum()),
    Avg_LTV=('lifetime_value','mean'),
    Avg_LTM=('lifetime_months','mean')
).reset_index()
plan_summary['Churn_Rate'] = plan_summary['Churned'] / plan_summary['Total']
plan_order = ['Starter','Growth','Pro','Enterprise']
plan_summary['plan'] = pd.Categorical(plan_summary['plan'], plan_order, ordered=True)
plan_summary = plan_summary.sort_values('plan')

# ── 4. CHURN BY REGION ───────────────────────────────────────────────────────
region_summary = df.groupby('region').agg(
    Total=('customer_id','count'),
    Churned=('churned','sum'),
    Avg_LTV=('lifetime_value','mean')
).reset_index()
region_summary['Churn_Rate'] = region_summary['Churned'] / region_summary['Total']

# ── 5. CHURN REASONS ─────────────────────────────────────────────────────────
reason_df = df[df['churn_reason'].notna()].groupby('churn_reason').size().reset_index(name='Count')
reason_df['Pct'] = reason_df['Count'] / reason_df['Count'].sum()
reason_df = reason_df.sort_values('Count', ascending=False)

# ── 6. MONTHLY COHORT RETENTION ──────────────────────────────────────────────
df['signup_month_dt'] = pd.to_datetime(df['signup_month'])
cohorts = df.groupby('signup_month').agg(
    cohort_size=('customer_id','count'),
    retained=('churned', lambda x: (x==0).sum())
).reset_index()
cohorts['retention_rate'] = cohorts['retained'] / cohorts['cohort_size']
cohorts = cohorts.sort_values('signup_month').head(24)  # 2 years

# ── 7. MONTHLY CHURN TREND ───────────────────────────────────────────────────
df_c = df[df['churned']==1].copy()
df_c['churn_month'] = pd.to_datetime(df_c['churn_date']).dt.strftime('%Y-%m')
monthly_churn = df_c.groupby('churn_month').agg(
    Churned=('customer_id','count'),
    Lost_MRR=('monthly_fee','sum')
).reset_index().sort_values('churn_month')

# ── 8. NPS & ENGAGEMENT ──────────────────────────────────────────────────────
nps_churn = df.groupby('churned').agg(
    Avg_NPS=('nps_score','mean'),
    Avg_Logins=('avg_logins_per_month','mean'),
    Avg_Tickets=('support_tickets','mean')
).reset_index()

print("\nAll metrics computed. Building Excel workbook...")
# Save DataFrames for Excel building
df.to_csv('/home/claude/raw_data.csv', index=False)
plan_summary.to_csv('/home/claude/plan_summary.csv', index=False)
region_summary.to_csv('/home/claude/region_summary.csv', index=False)
reason_df.to_csv('/home/claude/reason_df.csv', index=False)
cohorts.to_csv('/home/claude/cohorts.csv', index=False)
monthly_churn.to_csv('/home/claude/monthly_churn.csv', index=False)
nps_churn.to_csv('/home/claude/nps_churn.csv', index=False)

print("CSVs saved.")
print(f"\nPlan summary:\n{plan_summary.to_string()}")
print(f"\nChurn reasons:\n{reason_df.to_string()}")
