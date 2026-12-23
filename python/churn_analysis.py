"""
Customer Churn + Revenue Dashboard — portfolio project builder
==============================================================
Author project for: Amaan Shaikh (Data Analyst / BI Analyst portfolio)

What this script does, step by step (beginner-friendly):
1. Generates a realistic synthetic telecom customer dataset (6,000+ rows)
   with a few intentional "dirty data" problems.
2. Cleans the data with pandas and saves the cleaned CSV.
3. Runs the SQL analysis queries on the cleaned data (SQLite) and saves results.
4. Trains two churn prediction models (Logistic Regression + Random Forest).
5. Builds a dark, premium Power BI-style dashboard image (PNG + PDF).
6. Builds an Excel dashboard workbook with KPI cards and charts.
7. Builds the project report PDF, README, interview script,
   CV bullet points and LinkedIn caption.

Tools used: Python (pandas, scikit-learn, matplotlib, openpyxl), SQL, Excel.
Note: The dataset is synthetic (created for this portfolio project).
It is not real company data, and no personal work experience is claimed.
"""

import json
import sqlite3
import textwrap
import zipfile
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from matplotlib.patches import FancyBboxPatch

BASE = Path(__file__).resolve().parent
RNG = np.random.default_rng(42)

# ----------------------------------------------------------------------------
# STEP 1: Generate a realistic synthetic telecom dataset
# ----------------------------------------------------------------------------
def generate_raw_data(n=6000):
    cities = ["Mumbai", "Delhi", "Bengaluru", "Pune", "Hyderabad",
              "Chennai", "Kolkata", "Ahmedabad"]
    city_p = [0.20, 0.18, 0.17, 0.12, 0.11, 0.09, 0.07, 0.06]
    plans = ["Basic", "Standard", "Premium", "Family"]
    plan_p = [0.34, 0.36, 0.20, 0.10]
    plan_charge = {"Basic": (299, 60), "Standard": (599, 90),
                   "Premium": (999, 140), "Family": (1499, 200)}

    city = RNG.choice(cities, n, p=city_p)
    plan = RNG.choice(plans, n, p=plan_p)
    age = np.clip(RNG.normal(36, 11, n), 18, 72).round().astype(int)
    tenure = np.clip(RNG.gamma(2.2, 11, n), 1, 72).round().astype(int)
    monthly_charge = np.array([
        max(199, RNG.normal(plan_charge[p][0], plan_charge[p][1])) for p in plan
    ]).round(0)
    data_usage = np.clip(RNG.normal(28, 16, n) + (plan == "Premium") * 22
                         + (plan == "Family") * 30 - (plan == "Basic") * 10,
                         0.5, 140).round(1)
    call_minutes = np.clip(RNG.normal(420, 260, n), 0, 2400).round(0)
    support_calls = np.clip(RNG.poisson(1.4, n), 0, 9)
    payment_delay = np.clip(RNG.gamma(1.4, 4, n), 0, 45).round(0)
    contract = RNG.choice(["Month-to-Month", "1 Year", "2 Year"], n,
                          p=[0.52, 0.31, 0.17])

    # Churn probability: new customers, many support calls, late payment,
    # high price for low usage and month-to-month contracts churn more.
    value_gap = monthly_charge / (data_usage + 5)          # price vs usage
    logit = (-2.75
             - 0.055 * tenure
             + 0.50 * support_calls
             + 0.050 * payment_delay
             + 0.060 * value_gap
             + 0.95 * (contract == "Month-to-Month")
             - 0.75 * (contract == "2 Year")
             + 0.60 * (plan == "Basic")
             - 0.20 * (plan == "Premium")
             - 0.50 * (plan == "Family")
             - 0.012 * (age - 36))
    prob = 1 / (1 + np.exp(-logit))
    churn = (RNG.random(n) < prob)

    reasons = []
    for i in range(n):
        if not churn[i]:
            reasons.append("Not churned")
        elif support_calls[i] >= 4:
            reasons.append(RNG.choice(["Frequent support issues", "Poor service quality"],
                                      p=[0.65, 0.35]))
        elif value_gap[i] > 28:
            reasons.append(RNG.choice(["High price", "Better competitor offer"],
                                      p=[0.6, 0.4]))
        elif payment_delay[i] >= 14:
            reasons.append(RNG.choice(["Payment issues", "High price"], p=[0.6, 0.4]))
        elif data_usage[i] < 8:
            reasons.append(RNG.choice(["Low usage - plan not needed",
                                       "Better competitor offer"], p=[0.6, 0.4]))
        else:
            reasons.append(RNG.choice(
                ["Better competitor offer", "Poor service quality", "High price",
                 "Moved to another city"], p=[0.4, 0.25, 0.2, 0.15]))

    # Join dates spread over the last 4 years; churn month in the last 12 months
    join_dates = pd.to_datetime("2026-12-01") - pd.to_timedelta(
        RNG.integers(30, 1460, n), unit="D")
    churn_month = pd.Series(pd.NaT, index=range(n), dtype="datetime64[ns]")
    churn_idx = np.where(churn)[0]
    churn_month.iloc[churn_idx] = pd.to_datetime("2026-12-01") - pd.to_timedelta(
        RNG.integers(0, 365, len(churn_idx)), unit="D")

    df = pd.DataFrame({
        "customer_id": [f"CUST{10001 + i}" for i in range(n)],
        "age": age,
        "city": city,
        "plan": plan,
        "contract_type": contract,
        "monthly_charge": monthly_charge,
        "tenure_months": tenure,
        "data_usage_gb": data_usage,
        "call_minutes": call_minutes,
        "support_calls": support_calls,
        "payment_delay_days": payment_delay,
        "join_date": join_dates.strftime("%Y-%m-%d"),
        "churn_month": churn_month.dt.strftime("%Y-%m"),
        "churn_reason": reasons,
        "churn": np.where(churn, "Yes", "No"),
    })
    df["revenue"] = (df["monthly_charge"] * df["tenure_months"]).round(0)

    # --- Intentional dirty data, so the cleaning step is real ---
    dirty = df.copy()
    dirty.loc[RNG.choice(n, 45, replace=False), "age"] = np.nan
    dirty.loc[RNG.choice(n, 60, replace=False), "data_usage_gb"] = np.nan
    idx = RNG.choice(n, 120, replace=False)
    dirty.loc[idx, "city"] = dirty.loc[idx, "city"].str.lower()
    idx = RNG.choice(n, 90, replace=False)
    dirty.loc[idx, "plan"] = " " + dirty.loc[idx, "plan"].str.upper() + " "
    idx = RNG.choice(n, 70, replace=False)
    dirty.loc[idx, "churn"] = dirty.loc[idx, "churn"].map({"Yes": "Y", "No": "N"})
    dirty.loc[RNG.choice(n, 12, replace=False), "monthly_charge"] = -499  # errors
    dirty = pd.concat([dirty, dirty.sample(40, random_state=7)], ignore_index=True)
    return dirty.sample(frac=1, random_state=3).reset_index(drop=True)


# ----------------------------------------------------------------------------
# STEP 2: Clean the data with pandas
# ----------------------------------------------------------------------------
def clean_data(raw):
    df = raw.copy()
    before = len(df)
    df = df.drop_duplicates(subset="customer_id")                    # duplicates
    df["city"] = df["city"].astype(str).str.strip().str.title()     # "mumbai" -> Mumbai
    df["plan"] = df["plan"].astype(str).str.strip().str.title()     # " BASIC " -> Basic
    df["churn"] = (df["churn"].astype(str).str.strip().str.upper()
                   .map({"YES": "Yes", "Y": "Yes", "NO": "No", "N": "No"}))
    df.loc[df["monthly_charge"] <= 0, "monthly_charge"] = np.nan   # invalid prices
    df["monthly_charge"] = df.groupby("plan")["monthly_charge"].transform(
        lambda s: s.fillna(s.median()))                             # fill with plan median
    df["age"] = df["age"].fillna(df["age"].median())                # fill missing age
    df["data_usage_gb"] = df.groupby("plan")["data_usage_gb"].transform(
        lambda s: s.fillna(s.median()))                             # fill missing usage
    df["revenue"] = (df["monthly_charge"] * df["tenure_months"]).round(0)
    df = df.sort_values("customer_id").reset_index(drop=True)
    print(f"Cleaning: {before} raw rows -> {len(df)} clean rows")
    return df


# ----------------------------------------------------------------------------
# STEP 3: SQL analysis (queries saved to churn_analysis.sql, run in SQLite)
# ----------------------------------------------------------------------------
SQL_QUERIES = {
    "1. Overall churn rate":
        """SELECT COUNT(*) AS total_customers,
                  SUM(CASE WHEN churn = 'Yes' THEN 1 ELSE 0 END) AS churned_customers,
                  ROUND(100.0 * AVG(CASE WHEN churn = 'Yes' THEN 1 ELSE 0 END), 2) AS churn_rate_pct
           FROM customers;""",
    "2. Churn rate by plan":
        """SELECT plan, COUNT(*) AS customers,
                  ROUND(100.0 * AVG(CASE WHEN churn = 'Yes' THEN 1 ELSE 0 END), 2) AS churn_rate_pct,
                  ROUND(SUM(monthly_charge), 0) AS monthly_revenue
           FROM customers GROUP BY plan ORDER BY churn_rate_pct DESC;""",
    "3. Churn rate by city":
        """SELECT city, COUNT(*) AS customers,
                  ROUND(100.0 * AVG(CASE WHEN churn = 'Yes' THEN 1 ELSE 0 END), 2) AS churn_rate_pct
           FROM customers GROUP BY city ORDER BY churn_rate_pct DESC;""",
    "4. Monthly revenue lost due to churn":
        """SELECT ROUND(SUM(monthly_charge), 0) AS monthly_revenue_lost,
                  ROUND(SUM(monthly_charge) * 12, 0) AS annual_revenue_lost,
                  COUNT(*) AS churned_customers
           FROM customers WHERE churn = 'Yes';""",
    "5. High-value customers at risk (active, high charge, warning signs)":
        """SELECT customer_id, city, plan, monthly_charge, tenure_months,
                  support_calls, payment_delay_days
           FROM customers
           WHERE churn = 'No' AND monthly_charge >= 900
             AND (support_calls >= 3 OR payment_delay_days >= 10)
           ORDER BY monthly_charge DESC LIMIT 20;""",
    "6. Top churn reasons":
        """SELECT churn_reason, COUNT(*) AS customers,
                  ROUND(100.0 * COUNT(*) / (SELECT COUNT(*) FROM customers WHERE churn = 'Yes'), 1) AS pct_of_churn
           FROM customers WHERE churn = 'Yes'
           GROUP BY churn_reason ORDER BY customers DESC;""",
    "7. Churn by contract type":
        """SELECT contract_type, COUNT(*) AS customers,
                  ROUND(100.0 * AVG(CASE WHEN churn = 'Yes' THEN 1 ELSE 0 END), 2) AS churn_rate_pct
           FROM customers GROUP BY contract_type ORDER BY churn_rate_pct DESC;""",
    "8. Churn by tenure group":
        """SELECT CASE WHEN tenure_months <= 6 THEN '0-6 months'
                       WHEN tenure_months <= 12 THEN '7-12 months'
                       WHEN tenure_months <= 24 THEN '13-24 months'
                       ELSE '24+ months' END AS tenure_group,
                  COUNT(*) AS customers,
                  ROUND(100.0 * AVG(CASE WHEN churn = 'Yes' THEN 1 ELSE 0 END), 2) AS churn_rate_pct
           FROM customers GROUP BY tenure_group ORDER BY churn_rate_pct DESC;""",
}


def run_sql(df):
    conn = sqlite3.connect(":memory:")
    df.to_sql("customers", conn, index=False)
    results = {}
    for title, query in SQL_QUERIES.items():
        results[title] = pd.read_sql_query(query, conn)
        print(f"\n-- {title}\n{results[title].to_string(index=False)}")
    conn.close()
    return results


# ----------------------------------------------------------------------------
# STEP 4: Churn prediction model (Logistic Regression + Random Forest)
# ----------------------------------------------------------------------------
def train_models(df):
    from sklearn.ensemble import RandomForestClassifier
    from sklearn.linear_model import LogisticRegression
    from sklearn.metrics import accuracy_score, precision_score, recall_score, roc_auc_score
    from sklearn.model_selection import train_test_split
    from sklearn.pipeline import make_pipeline
    from sklearn.preprocessing import StandardScaler

    features = ["age", "monthly_charge", "tenure_months", "data_usage_gb",
                "call_minutes", "support_calls", "payment_delay_days",
                "city", "plan", "contract_type"]
    X = pd.get_dummies(df[features], columns=["city", "plan", "contract_type"],
                       drop_first=True)
    y = (df["churn"] == "Yes").astype(int)
    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=0.25, random_state=42, stratify=y)

    models = {
        "Logistic Regression": make_pipeline(
            StandardScaler(), LogisticRegression(max_iter=1000, class_weight='balanced')),
        "Random Forest": RandomForestClassifier(
            n_estimators=300, max_depth=10, random_state=42, n_jobs=-1,
            class_weight='balanced_subsample'),
    }
    scores, fitted = {}, {}
    for name, model in models.items():
        model.fit(X_train, y_train)
        pred, proba = model.predict(X_test), model.predict_proba(X_test)[:, 1]
        scores[name] = {
            "accuracy": round(float(accuracy_score(y_test, pred)), 4),
            "precision": round(float(precision_score(y_test, pred)), 4),
            "recall": round(float(recall_score(y_test, pred)), 4),
            "roc_auc": round(float(roc_auc_score(y_test, proba)), 4),
        }
        fitted[name] = model
        print(name, scores[name])

    rf = fitted["Random Forest"]
    importance = (pd.Series(rf.feature_importances_, index=X.columns)
                  .sort_values(ascending=False))
    # Friendly names for the dashboard / report
    friendly = {"tenure_months": "Tenure (months)", "support_calls": "Support calls",
                "monthly_charge": "Monthly charge", "payment_delay_days": "Payment delay",
                "data_usage_gb": "Data usage", "age": "Age",
                "call_minutes": "Call minutes",
                "contract_type_Month-to-Month": "Month-to-month contract"}
    top_factors = [{"factor": friendly.get(k, k.replace("_", " ").title()),
                    "importance": round(float(v), 4)}
                   for k, v in importance.head(6).items()]

    # Risk score for every active customer (used for "revenue at risk")
    df = df.copy()
    df["churn_probability"] = rf.predict_proba(X)[:, 1].round(3)
    df["risk_segment"] = pd.cut(df["churn_probability"], [-0.01, 0.2, 0.45, 1.0],
                                labels=["Low risk", "Medium risk", "High risk"])
    return df, scores, top_factors


# ----------------------------------------------------------------------------
# Shared numbers for dashboard, Excel and report (single source of truth)
# ----------------------------------------------------------------------------
def compute_metrics(df, scores, top_factors):
    churned = df[df["churn"] == "Yes"]
    active = df[df["churn"] == "No"]
    high_risk = active[active["risk_segment"] == "High risk"]

    by_plan = (df.groupby("plan")
               .agg(customers=("customer_id", "count"),
                    churn_rate=("churn", lambda s: (s == "Yes").mean() * 100),
                    monthly_revenue=("monthly_charge", "sum"))
               .reindex(["Basic", "Standard", "Premium", "Family"]).round(2))
    by_city = (df.groupby("city")
               .agg(customers=("customer_id", "count"),
                    churn_rate=("churn", lambda s: (s == "Yes").mean() * 100))
               .sort_values("churn_rate", ascending=False).round(2))
    reasons = (churned["churn_reason"].value_counts(normalize=True) * 100).round(1)
    by_contract = (df.groupby("contract_type")["churn"]
                   .apply(lambda s: (s == "Yes").mean() * 100).round(2))
    tenure_group = pd.cut(df["tenure_months"], [0, 6, 12, 24, 100],
                          labels=["0-6 months", "7-12 months", "13-24 months", "24+ months"])
    by_tenure = (df.groupby(tenure_group, observed=True)["churn"]
                 .apply(lambda s: (s == "Yes").mean() * 100).round(2))
    risk = (active.groupby("risk_segment", observed=True)
            .agg(customers=("customer_id", "count"),
                 monthly_revenue=("monthly_charge", "sum")).round(0))

    # Monthly revenue trend for the last 12 months, from join / churn dates
    months = pd.period_range("2026-01", "2026-12", freq="M")
    join_m = pd.to_datetime(df["join_date"]).dt.to_period("M")
    churn_m = pd.PeriodIndex(df["churn_month"].fillna("2099-01"), freq="M")
    trend = []
    for m in months:
        alive = (join_m <= m) & (churn_m >= m)
        trend.append({"month": str(m), "revenue": float(df.loc[alive, "monthly_charge"].sum())})

    m = {
        "total_customers": int(len(df)),
        "churned_customers": int(len(churned)),
        "active_customers": int(len(active)),
        "churn_rate_pct": round(float((df["churn"] == "Yes").mean() * 100), 2),
        "avg_monthly_revenue_per_customer": round(float(df["monthly_charge"].mean()), 0),
        "active_monthly_revenue": round(float(active["monthly_charge"].sum()), 0),
        "monthly_revenue_lost": round(float(churned["monthly_charge"].sum()), 0),
        "annual_revenue_lost": round(float(churned["monthly_charge"].sum() * 12), 0),
        "high_risk_customers": int(len(high_risk)),
        "revenue_at_risk_monthly": round(float(high_risk["monthly_charge"].sum()), 0),
        "model_scores": scores,
        "top_factors": top_factors,
        "churn_by_plan": by_plan.reset_index().to_dict("records"),
        "churn_by_city": by_city.reset_index().to_dict("records"),
        "churn_reasons_pct": reasons.to_dict(),
        "churn_by_contract": by_contract.to_dict(),
        "churn_by_tenure": by_tenure.to_dict(),
        "risk_segments": risk.reset_index().astype({"risk_segment": str}).to_dict("records"),
        "revenue_trend": trend,
    }
    return m


def inr(x):
    """Format rupees the Indian way, e.g. 12,34,567 -> short lakh form for KPIs."""
    if abs(x) >= 100000:
        return f"₹{x/100000:.2f} L"
    return f"₹{x:,.0f}"


# ----------------------------------------------------------------------------
# STEP 5: Dark premium dashboard image (Power BI style)
# ----------------------------------------------------------------------------
BG, CARD, INK, MUTED = "#0B1220", "#141E33", "#F4F7FF", "#93A4C3"
COLORS = ["#38BDF8", "#818CF8", "#F472B6", "#34D399", "#FBBF24", "#FB7185", "#2DD4BF", "#A78BFA"]


def style_ax(ax, title):
    ax.set_facecolor(CARD)
    ax.set_title(title, color=INK, fontsize=13, fontweight="bold", loc="left", pad=12)
    ax.tick_params(colors=MUTED, labelsize=10)
    for s in ax.spines.values():
        s.set_visible(False)
    ax.grid(axis="x", color="#22304F", linewidth=0.7)
    ax.set_axisbelow(True)


def build_dashboard(m):
    fig = plt.figure(figsize=(16, 9), dpi=200)
    fig.patch.set_facecolor(BG)
    # Title block
    fig.text(0.035, 0.945, "Customer Churn + Revenue Dashboard", color=INK,
             fontsize=27, fontweight="bold")
    fig.text(0.035, 0.912, "Telecom customer analytics  •  6,000 customers  •  "
             "Power BI-style portfolio dashboard by Amaan Shaikh",
             color=MUTED, fontsize=12.5)
    # Filter / slicer chips (visual mockup of Power BI slicers)
    for i, chip in enumerate(["City: All", "Plan: All", "Contract: All", "Period: 2026"]):
        x = 0.66 + i * 0.082
        box = FancyBboxPatch((x, 0.918), 0.075, 0.034, boxstyle="round,pad=0.004",
                             facecolor="#1B2A47", edgecolor="#2E4470",
                             transform=fig.transFigure, figure=fig)
        fig.patches.append(box)
        fig.text(x + 0.0375, 0.935, chip, color=INK, fontsize=10,
                 ha="center", va="center")

    kpis = [
        ("TOTAL CUSTOMERS", f"{m['total_customers']:,}",
         f"{m['active_customers']:,} active today", COLORS[0]),
        ("CHURN RATE", f"{m['churn_rate_pct']}%",
         f"{m['churned_customers']:,} customers left", COLORS[5]),
        ("REVENUE AT RISK / MONTH", inr(m["revenue_at_risk_monthly"]),
         f"{m['high_risk_customers']:,} high-risk customers", COLORS[4]),
        ("AVG MONTHLY REVENUE", f"₹{m['avg_monthly_revenue_per_customer']:,.0f}",
         "per customer, all plans", COLORS[3]),
    ]
    for i, (label, value, sub, color) in enumerate(kpis):
        x = 0.035 + i * 0.238
        card = FancyBboxPatch((x, 0.775), 0.222, 0.112, boxstyle="round,pad=0.006",
                              facecolor=CARD, edgecolor="#24365C",
                              transform=fig.transFigure, figure=fig)
        fig.patches.append(card)
        fig.patches.append(FancyBboxPatch((x, 0.775), 0.008, 0.112,
                                          boxstyle="round,pad=0.002", facecolor=color,
                                          edgecolor=color, transform=fig.transFigure,
                                          figure=fig))
        fig.text(x + 0.02, 0.858, label, color=MUTED, fontsize=10.5, fontweight="bold")
        fig.text(x + 0.02, 0.812, value, color=INK, fontsize=26, fontweight="bold")
        fig.text(x + 0.02, 0.788, sub, color=MUTED, fontsize=10.5)

    gs = fig.add_gridspec(2, 3, left=0.045, right=0.97, top=0.735, bottom=0.10,
                          hspace=0.55, wspace=0.32)

    # Churn by plan
    ax = fig.add_subplot(gs[0, 0]); style_ax(ax, "Churn rate by plan (%)")
    plans = [r["plan"] for r in m["churn_by_plan"]]
    vals = [r["churn_rate"] for r in m["churn_by_plan"]]
    bars = ax.bar(plans, vals, color=COLORS[:4], width=0.62)
    ax.bar_label(bars, fmt="%.1f%%", color=INK, fontsize=10, padding=3)
    ax.set_ylim(0, max(vals) * 1.25); ax.grid(axis="y", color="#22304F", linewidth=0.7)

    # Churn by city
    ax = fig.add_subplot(gs[0, 1]); style_ax(ax, "Churn rate by city (%)")
    cities = [r["city"] for r in m["churn_by_city"]][::-1]
    vals = [r["churn_rate"] for r in m["churn_by_city"]][::-1]
    bars = ax.barh(cities, vals, color=COLORS[1], height=0.62)
    ax.bar_label(bars, fmt="%.1f%%", color=INK, fontsize=9, padding=3)
    ax.set_xlim(0, max(vals) * 1.22)

    # Revenue trend
    ax = fig.add_subplot(gs[0, 2]); style_ax(ax, "Monthly revenue trend, 2026 (₹ lakh)")
    months = [t["month"][5:] for t in m["revenue_trend"]]
    rev = [t["revenue"] / 100000 for t in m["revenue_trend"]]
    ax.plot(months, rev, color=COLORS[3], linewidth=3, marker="o", markersize=5)
    ax.fill_between(range(len(rev)), rev, min(rev) * 0.92, color=COLORS[3], alpha=0.18)
    ax.grid(axis="y", color="#22304F", linewidth=0.7)
    ax.tick_params(axis="x", rotation=45)

    # At-risk segments
    ax = fig.add_subplot(gs[1, 0]); style_ax(ax, "Active customers by risk segment")
    segs = m["risk_segments"]
    vals = [r["customers"] for r in segs]
    wedges, _ = ax.pie(vals, colors=[COLORS[3], COLORS[4], COLORS[5]],
                       startangle=90, wedgeprops=dict(width=0.42, edgecolor=BG, linewidth=2))
    ax.legend(wedges, [f"{r['risk_segment']}: {r['customers']:,}" for r in segs],
              loc="center", bbox_to_anchor=(0.5, -0.10), frameon=False,
              labelcolor=MUTED, fontsize=10)

    # Top churn reasons
    ax = fig.add_subplot(gs[1, 1]); style_ax(ax, "Top churn reasons (% of churned)")
    reasons = list(m["churn_reasons_pct"].items())[:6][::-1]
    bars = ax.barh([r[0] for r in reasons], [r[1] for r in reasons],
                   color=COLORS[2], height=0.6)
    ax.bar_label(bars, fmt="%.1f%%", color=INK, fontsize=9, padding=3)
    ax.set_xlim(0, max(r[1] for r in reasons) * 1.25)
    ax.tick_params(labelsize=9)

    # Top churn drivers from the model
    ax = fig.add_subplot(gs[1, 2]); style_ax(ax, "What drives churn? (model factors)")
    factors = m["top_factors"][::-1]
    bars = ax.barh([f["factor"] for f in factors],
                   [f["importance"] * 100 for f in factors], color=COLORS[0], height=0.6)
    ax.bar_label(bars, fmt="%.0f%%", color=INK, fontsize=9, padding=3)
    ax.set_xlim(0, max(f["importance"] for f in factors) * 125)
    ax.tick_params(labelsize=9)

    fig.text(0.035, 0.018, "Synthetic portfolio dataset (6,000 customers) • "
             "Built with Python, SQL, Excel & Power BI-style design • "
             f"Revenue already lost to churn: {inr(m['monthly_revenue_lost'])}/month",
             color=MUTED, fontsize=10)
    png = BASE / "dashboard.png"
    fig.savefig(png, facecolor=BG, bbox_inches="tight")
    fig.savefig(BASE / "dashboard.pdf", facecolor=BG, bbox_inches="tight")
    plt.close(fig)
    print("Dashboard saved:", png)
    return png


# ----------------------------------------------------------------------------
# STEP 6: Excel dashboard workbook
# ----------------------------------------------------------------------------
def build_excel(df, m):
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, LineChart, Reference
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    dark = PatternFill("solid", fgColor="0B1220")
    card = PatternFill("solid", fgColor="141E33")
    white = Font(color="F4F7FF", bold=True)
    muted = Font(color="93A4C3")

    ws = wb.active
    ws.title = "Dashboard"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", ws.PAPERSIZE_A3
    ws.page_setup.fitToWidth = ws.page_setup.fitToHeight = 1
    for col in range(1, 17):
        ws.column_dimensions[get_column_letter(col)].width = 11
    for row in range(1, 46):
        ws.row_dimensions[row].height = 19
        for col in range(1, 17):
            ws.cell(row=row, column=col).fill = dark

    ws.merge_cells("B2:P2")
    c = ws["B2"]; c.value = "Customer Churn + Revenue Dashboard"
    c.font = Font(color="F4F7FF", bold=True, size=22)
    ws.merge_cells("B3:P3")
    c = ws["B3"]
    c.value = ("Telecom customer analytics  •  6,000 customers  •  "
               "Filters (slicers in Power BI):  City: All   |   Plan: All   |   Contract: All")
    c.font = muted

    kpis = [("TOTAL CUSTOMERS", f"{m['total_customers']:,}", "38BDF8"),
            ("CHURN RATE", f"{m['churn_rate_pct']}%", "FB7185"),
            ("REVENUE AT RISK / MONTH", inr(m["revenue_at_risk_monthly"]), "FBBF24"),
            ("AVG MONTHLY REVENUE", f"₹{m['avg_monthly_revenue_per_customer']:,.0f}", "34D399")]
    for i, (label, value, color) in enumerate(kpis):
        col = 2 + i * 4
        for r in range(5, 9):
            for cc in range(col, col + 3):
                ws.cell(row=r, column=cc).fill = card
        lab = ws.cell(row=5, column=col, value=label)
        lab.font = Font(color=color, bold=True, size=10)
        val = ws.cell(row=6, column=col, value=value)
        val.font = Font(color="F4F7FF", bold=True, size=20)
        ws.merge_cells(start_row=5, start_column=col, end_row=5, end_column=col + 2)
        ws.merge_cells(start_row=6, start_column=col, end_row=7, end_column=col + 2)
        val.alignment = Alignment(vertical="center")

    # Summary tables (also the chart sources) on a Data_Summary sheet
    sm = wb.create_sheet("Data_Summary")
    tables = {
        "Churn by plan": pd.DataFrame(m["churn_by_plan"]),
        "Churn by city": pd.DataFrame(m["churn_by_city"]),
        "Revenue trend 2026": pd.DataFrame(m["revenue_trend"]),
        "Risk segments": pd.DataFrame(m["risk_segments"]),
        "Churn reasons %": pd.DataFrame(
            [{"reason": k, "pct_of_churn": v} for k, v in m["churn_reasons_pct"].items()]),
    }
    starts = {}
    row = 1
    for name, table in tables.items():
        sm.cell(row=row, column=1, value=name).font = Font(bold=True, size=12)
        starts[name] = row + 1
        for j, col_name in enumerate(table.columns, start=1):
            sm.cell(row=row + 1, column=j, value=col_name).font = Font(bold=True)
        for i, (_, r) in enumerate(table.iterrows()):
            for j, v in enumerate(r, start=1):
                sm.cell(row=row + 2 + i, column=j, value=v)
        row += len(table) + 4
    for col in "ABCDE":
        sm.column_dimensions[col].width = 24

    def add_chart(kind, title, table_name, value_col, anchor, color):
        table = tables[table_name]
        start = starts[table_name]
        chart = BarChart() if kind == "bar" else LineChart()
        chart.title, chart.style, chart.height, chart.width = title, 10, 7.2, 13.5
        chart.legend = None
        data = Reference(sm, min_col=value_col, min_row=start,
                         max_row=start + len(table))
        cats = Reference(sm, min_col=1, min_row=start + 1,
                         max_row=start + len(table))
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.shape = 4
        try:
            chart.series[0].graphicalProperties.solidFill = color
            chart.series[0].graphicalProperties.line.solidFill = color
        except Exception:
            pass
        ws.add_chart(chart, anchor)

    add_chart("bar", "Churn rate by plan (%)", "Churn by plan", 3, "B10", "38BDF8")
    add_chart("bar", "Churn rate by city (%)", "Churn by city", 3, "I10", "818CF8")
    add_chart("line", "Monthly revenue trend 2026 (₹)", "Revenue trend 2026", 2, "B26", "34D399")
    add_chart("bar", "Active customers by risk segment", "Risk segments", 2, "I26", "FBBF24")

    ws.merge_cells("B42:P43")
    c = ws["B42"]
    c.value = (f"Key message: {m['churn_rate_pct']}% of customers churned, losing "
               f"{inr(m['monthly_revenue_lost'])}/month. Another "
               f"{inr(m['revenue_at_risk_monthly'])}/month is at risk from "
               f"{m['high_risk_customers']:,} high-risk active customers. "
               "Synthetic portfolio dataset — see README.")
    c.font = Font(color="F4F7FF", size=12)
    c.alignment = Alignment(wrap_text=True, vertical="center")

    data_ws = wb.create_sheet("Cleaned_Data")
    for j, col_name in enumerate(df.columns, start=1):
        cell = data_ws.cell(row=1, column=j, value=col_name)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1B2A47")
    for i, row_vals in enumerate(df.itertuples(index=False), start=2):
        for j, v in enumerate(row_vals, start=1):
            data_ws.cell(row=i, column=j, value=v)
    data_ws.freeze_panes = "A2"
    data_ws.auto_filter.ref = data_ws.dimensions
    for col in range(1, len(df.columns) + 1):
        data_ws.column_dimensions[get_column_letter(col)].width = 16

    out = BASE / "churn_dashboard.xlsx"
    wb.save(out)
    print("Excel saved:", out)
    return out


# ----------------------------------------------------------------------------
# STEP 7: Report PDF + README + interview script + CV / LinkedIn text
# ----------------------------------------------------------------------------
def findings_and_recommendations(m):
    plan = {r["plan"]: r["churn_rate"] for r in m["churn_by_plan"]}
    city = m["churn_by_city"][0]
    contract = m["churn_by_contract"]
    tenure = m["churn_by_tenure"]
    top_reason = max(m["churn_reasons_pct"], key=m["churn_reasons_pct"].get)
    findings = [
        f"Overall churn is {m['churn_rate_pct']}% ({m['churned_customers']:,} of "
        f"{m['total_customers']:,} customers), losing {inr(m['monthly_revenue_lost'])} "
        f"every month — about {inr(m['annual_revenue_lost'])} a year.",
        f"Basic plan customers churn the most ({plan['Basic']}%), while Family plan "
        f"customers stay the longest ({plan['Family']}% churn). Low-price plans need "
        "more value, not just lower prices.",
        f"Month-to-month customers churn at {contract.get('Month-to-Month')}%, far above "
        f"2-year contract customers ({contract.get('2 Year')}%). Contract length is a "
        "strong loyalty signal.",
        f"New customers are the biggest risk: churn is {tenure.get('0-6 months')}% in the "
        f"first 6 months, compared with {tenure.get('24+ months')}% after 2 years. "
        "The first 6 months decide loyalty.",
        f"\"{top_reason}\" is the number one churn reason "
        f"({m['churn_reasons_pct'][top_reason]}% of churned customers), and "
        f"{city['city']} has the highest city churn rate ({city['churn_rate']}%). "
        f"Another {inr(m['revenue_at_risk_monthly'])}/month sits with "
        f"{m['high_risk_customers']:,} high-risk active customers.",
    ]
    recommendations = [
        "Create a 90-day onboarding programme for new customers (welcome call, usage "
        "tips, first-bill explanation) to cut early churn, where risk is highest.",
        "Move month-to-month customers to 1-year plans with a small discount or free "
        "add-on; even a 10% shift protects a large share of monthly revenue.",
        "Fix the top churn reason first: proactive support follow-up after every "
        "complaint, and a service-quality check in the highest-churn city.",
        "Use the churn model every month: call or message high-risk customers with a "
        "personalised offer before they leave. Saving even 20% of at-risk revenue is "
        f"worth about {inr(m['revenue_at_risk_monthly'] * 0.2)}/month.",
        "Add a value bundle for Basic plan users (extra data on weekends, loyalty "
        "points) so price-sensitive customers see value instead of switching.",
    ]
    return findings, recommendations


def build_report(m, dashboard_png):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import (Image, ListFlowable, ListItem, PageBreak,
                                    Paragraph, SimpleDocTemplate, Spacer, Table,
                                    TableStyle)

    findings, recommendations = findings_and_recommendations(m)
    styles = getSampleStyleSheet()
    h1 = ParagraphStyle("h1", parent=styles["Title"], fontSize=26, leading=31,
                        textColor=colors.HexColor("#0B1220"))
    h2 = ParagraphStyle("h2", parent=styles["Heading2"], fontSize=16, leading=20,
                        textColor=colors.HexColor("#14406B"), spaceBefore=14)
    body = ParagraphStyle("body", parent=styles["BodyText"], fontSize=11.5,
                          leading=16.5)
    story = [
        Spacer(1, 28 * mm),
        Paragraph("Customer Churn + Revenue Dashboard", h1),
        Paragraph("A Data Analyst / BI Analyst portfolio project", styles["Heading3"]),
        Spacer(1, 8 * mm),
        Paragraph("By <b>Amaan Shaikh</b> — BSc Data Science, Marketing Analyst", body),
        Paragraph("Tools: Python (pandas, scikit-learn) • SQL • Excel • Power BI-style dashboard", body),
        Spacer(1, 10 * mm),
        Paragraph(
            "The business problem, in simple words: customers are leaving, and every "
            "customer who leaves takes monthly revenue with them. This project answers "
            "three questions — <b>who is leaving, why are they leaving, and how much "
            "money is at risk?</b> — and predicts which current customers may leave next, "
            "so the business can act before it is too late.", body),
        Spacer(1, 6 * mm),
        Paragraph(
            f"<b>Headline result:</b> churn is {m['churn_rate_pct']}%, losing "
            f"{inr(m['monthly_revenue_lost'])} per month. Another "
            f"{inr(m['revenue_at_risk_monthly'])} per month is at risk from "
            f"{m['high_risk_customers']:,} high-risk customers the model identified.", body),
        Paragraph(
            "<i>Note: this project uses a synthetic (computer-generated) telecom dataset "
            "of 6,000 customers created for portfolio purposes. It does not use real "
            "company or customer data.</i>", body),
        PageBreak(),
        Paragraph("The dashboard", h2),
        Image(str(dashboard_png), width=175 * mm, height=98 * mm),
        Paragraph(
            "How to read it: KPI cards on top give the headline numbers. The charts "
            "then show where churn is worst (plan, city), how revenue is trending, "
            "how many customers sit in each risk segment, why customers leave, and "
            "which factors the prediction model found most important. In Power BI, "
            "the City / Plan / Contract slicers at the top would filter every chart.", body),
        Paragraph("What I did, step by step", h2),
        ListFlowable([
            ListItem(Paragraph("<b>Data:</b> generated a realistic telecom dataset — "
                               "6,000 customers with age, city, plan, monthly charge, "
                               "tenure, usage, support calls and churn (Yes/No).", body)),
            ListItem(Paragraph("<b>Cleaning (Python/pandas):</b> removed duplicates, fixed "
                               "city/plan spellings and cases, standardised Yes/No, "
                               "replaced invalid negative charges and filled missing "
                               "values with plan medians.", body)),
            ListItem(Paragraph("<b>SQL analysis:</b> 8 queries — churn by plan and city, "
                               "revenue lost, high-value customers at risk, top churn "
                               "reasons, churn by contract and tenure.", body)),
            ListItem(Paragraph("<b>Prediction model:</b> Logistic Regression and Random "
                               "Forest in scikit-learn to predict churn and score every "
                               "active customer by risk.", body)),
            ListItem(Paragraph("<b>Dashboard:</b> Power BI-style dark dashboard (image, PDF "
                               "and Excel version) with KPI cards, charts and filters.", body)),
        ], bulletType="1"),
        Paragraph("Key numbers", h2),
    ]
    rows = [["Metric", "Value"],
            ["Total customers", f"{m['total_customers']:,}"],
            ["Churned customers", f"{m['churned_customers']:,} ({m['churn_rate_pct']}%)"],
            ["Average monthly revenue per customer",
             f"₹{m['avg_monthly_revenue_per_customer']:,.0f}"],
            ["Monthly revenue lost to churn", inr(m["monthly_revenue_lost"])],
            ["Annual revenue lost to churn", inr(m["annual_revenue_lost"])],
            ["High-risk active customers", f"{m['high_risk_customers']:,}"],
            ["Monthly revenue at risk", inr(m["revenue_at_risk_monthly"])]]
    table = Table(rows, colWidths=[95 * mm, 60 * mm])
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#14406B")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1),
         [colors.white, colors.HexColor("#EAF1FB")]),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#B9CBE4")),
        ("TOPPADDING", (0, 0), (-1, -1), 6), ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("LEFTPADDING", (0, 0), (-1, -1), 8),
    ]))
    story += [table, Paragraph("5 key findings", h2),
              ListFlowable([ListItem(Paragraph(f, body)) for f in findings],
                           bulletType="1"),
              Paragraph("5 recommendations to reduce churn and save revenue", h2),
              ListFlowable([ListItem(Paragraph(r, body)) for r in recommendations],
                           bulletType="1"),
              Paragraph("Prediction model results", h2)]
    lr, rf = m["model_scores"]["Logistic Regression"], m["model_scores"]["Random Forest"]
    story += [
        Paragraph(
            f"Two models were trained on 75% of customers and tested on the remaining "
            f"25%. Logistic Regression reached {lr['accuracy']*100:.1f}% accuracy "
            f"(ROC-AUC {lr['roc_auc']}); Random Forest reached {rf['accuracy']*100:.1f}% "
            f"accuracy (ROC-AUC {rf['roc_auc']}, recall {rf['recall']*100:.0f}%). "
            "In simple words: the model ranks customers by churn risk well "
            "(ROC-AUC close to 0.80), so the retention team can focus first on the "
            "customers most likely to leave.", body),
        Paragraph("Top churn factors: " + ", ".join(
            f["factor"] for f in m["top_factors"]) + ".", body),
        Paragraph("How to rebuild this in Power BI", h2),
        ListFlowable([
            ListItem(Paragraph("Import <b>customers_cleaned.csv</b> into Power BI Desktop "
                               "(Get Data → Text/CSV).", body)),
            ListItem(Paragraph("Create measures: Total Customers = COUNTROWS(customers); "
                               "Churn % = DIVIDE(CALCULATE(COUNTROWS(customers), "
                               "customers[churn]=\"Yes\"), [Total Customers]); "
                               "Revenue at Risk = CALCULATE(SUM(customers[monthly_charge]), "
                               "customers[risk_segment]=\"High risk\", customers[churn]=\"No\").", body)),
            ListItem(Paragraph("Add KPI cards, bar charts (plan, city, reasons), a line "
                               "chart (revenue trend) and a donut (risk segments).", body)),
            ListItem(Paragraph("Add slicers for City, Plan and Contract Type, apply a dark "
                               "theme, and publish or export to PDF for sharing.", body)),
        ], bulletType="1"),
        Paragraph("Conclusion", h2),
        Paragraph(
            "Churn is not random — it concentrates in new, month-to-month, low-plan "
            "customers with support or payment problems. With a dashboard to see the "
            "problem and a model to spot risky customers early, the business can focus "
            "retention effort where the money is, instead of discounting for everyone.", body),
    ]
    out = BASE / "project_report.pdf"
    SimpleDocTemplate(str(out), pagesize=A4, topMargin=18 * mm, bottomMargin=18 * mm,
                      leftMargin=18 * mm, rightMargin=18 * mm,
                      title="Customer Churn + Revenue Dashboard — Amaan Shaikh",
                      author="Amaan Shaikh").build(story)
    print("Report saved:", out)
    return findings, recommendations


def build_text_files(m, findings, recommendations):
    lr, rf = m["model_scores"]["Logistic Regression"], m["model_scores"]["Random Forest"]
    readme = f"""# Customer Churn + Revenue Dashboard

A Data Analyst / BI Analyst portfolio project by **Amaan Shaikh**
(BSc Data Science, Marketing Analyst).

> **Business problem:** Customers are leaving, and every customer who leaves takes
> monthly revenue with them. This project answers three questions — *who is leaving,
> why are they leaving, and how much money is at risk?* — and predicts which current
> customers may leave next.

![Dashboard](dashboard.png)

## Headline results
- **{m['total_customers']:,} customers** analysed; churn rate **{m['churn_rate_pct']}%**
- **{inr(m['monthly_revenue_lost'])}/month** already lost to churn
  (≈ {inr(m['annual_revenue_lost'])}/year)
- **{inr(m['revenue_at_risk_monthly'])}/month** at risk from
  **{m['high_risk_customers']:,} high-risk** active customers identified by the model
- Random Forest churn model: **{rf['accuracy']*100:.1f}% accuracy**, ROC-AUC {rf['roc_auc']}

## Tools
Python (pandas, scikit-learn, matplotlib) • SQL • Excel • Power BI-style dashboard design

## Project steps
1. **Data** — synthetic telecom dataset, 6,000 customers (age, city, plan, monthly
   charge, tenure, usage, support calls, churn). Synthetic data created for this
   portfolio project; no real company or customer data is used.
2. **Cleaning (pandas)** — duplicates removed, spellings/cases fixed, Yes/No
   standardised, invalid charges and missing values handled with plan medians.
3. **SQL analysis** — 8 queries in `churn_analysis.sql`: churn by plan/city/contract/
   tenure, revenue lost, high-value customers at risk, top churn reasons.
4. **Prediction model** — Logistic Regression vs Random Forest; every active customer
   scored into Low / Medium / High risk.
5. **Dashboard** — dark Power BI-style dashboard with KPI cards, charts and slicers
   (`dashboard.png`, `dashboard.pdf`, Excel version in `churn_dashboard.xlsx`).

## Key findings
""" + "\n".join(f"{i}. {f}" for i, f in enumerate(findings, 1)) + """

## Recommendations
""" + "\n".join(f"{i}. {r}" for i, r in enumerate(recommendations, 1)) + f"""

## Files in this project
| File | What it is |
|---|---|
| `dashboard.png` / `dashboard.pdf` | Dashboard image for LinkedIn / interviews |
| `project_report.pdf` | Full project report with findings and recommendations |
| `churn_dashboard.xlsx` | Excel dashboard + cleaned data + summary tables |
| `customers_cleaned.csv` | Cleaned dataset (with churn probability and risk segment) |
| `customers_raw.csv` | Raw dataset before cleaning |
| `churn_analysis.sql` | All SQL queries |
| `churn_analysis.py` | Python code: data generation, cleaning, SQL, model, dashboard |
| `churn_analysis.ipynb` | Jupyter notebook version |
| `interview_script.md` | 1-minute interview explanation |
| `cv_and_linkedin.md` | CV bullet points and LinkedIn post caption |

## How to run
```bash
pip install pandas numpy scikit-learn matplotlib openpyxl reportlab
python churn_analysis.py
```

## Model performance
| Model | Accuracy | Precision | Recall | ROC-AUC |
|---|---|---|---|---|
| Logistic Regression | {lr['accuracy']} | {lr['precision']} | {lr['recall']} | {lr['roc_auc']} |
| Random Forest | {rf['accuracy']} | {rf['precision']} | {rf['recall']} | {rf['roc_auc']} |

Top churn factors: {", ".join(f["factor"] for f in m["top_factors"])}.
"""
    (BASE / "README.md").write_text(readme, encoding="utf-8")

    script = f"""# 1-Minute Interview Explanation — Customer Churn + Revenue Dashboard

Say this slowly. It takes about 60 seconds:

> "I built a Customer Churn and Revenue Dashboard to solve a simple business problem:
> customers were leaving, and the company was losing monthly revenue.
>
> I worked with a telecom dataset of 6,000 customers. First, I cleaned the data in
> Python using pandas — fixing duplicates, spellings and missing values. Then I wrote
> SQL queries to find churn by plan, city and contract type, and to calculate how much
> revenue was lost. I found churn was {m['churn_rate_pct']}%, losing about
> {inr(m['monthly_revenue_lost'])} every month, mainly from new, month-to-month
> customers with support or payment problems.
>
> After that, I built a churn prediction model using Logistic Regression and Random
> Forest. The Random Forest model reached {rf['accuracy']*100:.0f}% accuracy and
> identified {m['high_risk_customers']:,} high-risk customers, with
> {inr(m['revenue_at_risk_monthly'])} of monthly revenue at risk.
>
> Finally, I designed a Power BI-style dashboard with KPI cards and charts, and gave
> five recommendations — like a 90-day onboarding programme and targeted offers for
> high-risk customers. This project shows I can clean data, analyse it with SQL,
> build a model, and present business insights clearly."

## If they ask follow-up questions
- **Why Random Forest?** It handles mixed data well and shows which factors matter most.
- **What was the hardest part?** Cleaning inconsistent data and choosing a risk
  threshold that balances catching churners with not over-discounting happy customers.
- **What would you do next?** Connect the dashboard to live data, refresh the model
  monthly, and track whether retention offers actually save the at-risk revenue.
- **Is the data real?** It is a realistic synthetic dataset I generated for this
  portfolio project, modelled on telecom customer behaviour.
"""
    (BASE / "interview_script.md").write_text(script, encoding="utf-8")

    cv = f"""# CV Bullet Points (copy-paste ready)

**Customer Churn + Revenue Dashboard — Portfolio Project** (Python, SQL, Excel, Power BI)
- Analysed 6,000 telecom customers with Python (pandas) and SQL to measure churn
  ({m['churn_rate_pct']}%) and quantify revenue loss ({inr(m['monthly_revenue_lost'])}/month),
  identifying plan, contract and tenure as key churn drivers.
- Built Logistic Regression and Random Forest churn models (scikit-learn) reaching
  {rf['accuracy']*100:.0f}% accuracy, scoring active customers into risk segments and
  flagging {inr(m['revenue_at_risk_monthly'])}/month of revenue at risk.
- Designed a Power BI-style executive dashboard (KPI cards, churn by plan/city, revenue
  trend, risk segments) with 5 data-backed recommendations to reduce churn.

---

# LinkedIn Post Caption (copy-paste ready)

📊 I built a Customer Churn + Revenue Dashboard — and the numbers tell a story.

Analysing 6,000 telecom customers, I found:
📉 {m['churn_rate_pct']}% churn, losing {inr(m['monthly_revenue_lost'])} every month
⚠️ {inr(m['revenue_at_risk_monthly'])}/month more at risk from {m['high_risk_customers']:,}
high-risk customers my model identified
🔍 New, month-to-month customers with support issues churn the most

What I did:
✅ Cleaned and prepared the data in Python (pandas)
✅ Wrote SQL queries for churn by plan, city, contract and tenure
✅ Trained Logistic Regression + Random Forest models ({rf['accuracy']*100:.0f}% accuracy)
✅ Designed a Power BI-style dashboard with KPI cards and business recommendations

The biggest lesson: churn is not random. It follows patterns — and patterns can be
predicted early enough to act.

Tools: Python • SQL • Excel • Power BI

I'm a BSc Data Science graduate and Marketing Analyst, currently looking for Data
Analyst / BI Analyst opportunities (remote, international). Feedback and connections
are very welcome! 🙏

#DataAnalytics #BusinessIntelligence #PowerBI #Python #SQL #DataAnalyst #ChurnAnalysis
"""
    (BASE / "cv_and_linkedin.md").write_text(cv, encoding="utf-8")
    print("README, interview script, CV/LinkedIn text saved.")


def build_sql_and_notebook():
    sql_text = ("-- Customer Churn + Revenue Dashboard — SQL analysis\n"
                "-- Table: customers (from customers_cleaned.csv)\n"
                "-- Written in standard SQL; tested in SQLite.\n\n")
    for title, query in SQL_QUERIES.items():
        sql_text += f"-- {title}\n{query}\n\n"
    (BASE / "churn_analysis.sql").write_text(sql_text, encoding="utf-8")

    cells = [
        ("markdown", "# Customer Churn + Revenue Dashboard\n"
                     "Portfolio project by Amaan Shaikh. Dataset: synthetic telecom "
                     "customers (6,000 rows). Tools: Python, SQL, Excel, Power BI-style "
                     "dashboard. Run `churn_analysis.py` for the full pipeline; this "
                     "notebook shows the analysis steps."),
        ("code", "import pandas as pd\n"
                 "df = pd.read_csv('customers_cleaned.csv')\n"
                 "df.head()"),
        ("code", "# Overall churn rate\n"
                 "(df['churn'] == 'Yes').mean() * 100"),
        ("code", "# Churn rate by plan and city\n"
                 "df.groupby('plan')['churn'].apply(lambda s: (s == 'Yes').mean() * 100)\n"
                 "df.groupby('city')['churn'].apply(lambda s: (s == 'Yes').mean() * 100)"),
        ("code", "# Monthly revenue lost due to churn\n"
                 "df.loc[df['churn'] == 'Yes', 'monthly_charge'].sum()"),
        ("code", "# Churn prediction model (Random Forest)\n"
                 "from sklearn.ensemble import RandomForestClassifier\n"
                 "from sklearn.model_selection import train_test_split\n"
                 "from sklearn.metrics import accuracy_score\n\n"
                 "features = ['age', 'monthly_charge', 'tenure_months', 'data_usage_gb',\n"
                 "            'call_minutes', 'support_calls', 'payment_delay_days',\n"
                 "            'city', 'plan', 'contract_type']\n"
                 "X = pd.get_dummies(df[features], columns=['city', 'plan', 'contract_type'],\n"
                 "                   drop_first=True)\n"
                 "y = (df['churn'] == 'Yes').astype(int)\n"
                 "X_train, X_test, y_train, y_test = train_test_split(\n"
                 "    X, y, test_size=0.25, random_state=42, stratify=y)\n"
                 "model = RandomForestClassifier(n_estimators=300, max_depth=10,\n"
                 "                               random_state=42)\n"
                 "model.fit(X_train, y_train)\n"
                 "print('Accuracy:', accuracy_score(y_test, model.predict(X_test)))"),
        ("markdown", "## Key findings\nSee `project_report.pdf` and `README.md` for the "
                     "5 findings, 5 recommendations and the dashboard."),
    ]
    notebook = {"cells": [], "metadata": {"kernelspec": {
        "display_name": "Python 3", "language": "python", "name": "python3"}},
        "nbformat": 4, "nbformat_minor": 5}
    for kind, source in cells:
        cell = {"cell_type": kind, "metadata": {},
                "source": source.splitlines(keepends=True)}
        if kind == "code":
            cell.update({"execution_count": None, "outputs": []})
        notebook["cells"].append(cell)
    (BASE / "churn_analysis.ipynb").write_text(
        json.dumps(notebook, indent=1), encoding="utf-8")
    print("SQL file and notebook saved.")


# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------
def main():
    raw = generate_raw_data()
    raw.to_csv(BASE / "customers_raw.csv", index=False)
    df = clean_data(raw)
    run_sql(df)
    df, scores, top_factors = train_models(df)
    df.to_csv(BASE / "customers_cleaned.csv", index=False)
    m = compute_metrics(df, scores, top_factors)
    (BASE / "metrics.json").write_text(json.dumps(m, indent=2), encoding="utf-8")
    dashboard_png = build_dashboard(m)
    build_excel(df, m)
    findings, recommendations = build_report(m, dashboard_png)
    build_text_files(m, findings, recommendations)
    build_sql_and_notebook()
    # The deliverable Python code is this file, under the portfolio name
    code = Path(__file__).read_text(encoding="utf-8")
    (BASE / "churn_analysis.py").write_text(code, encoding="utf-8")

    zip_path = BASE.parent / "customer-churn-revenue-dashboard.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        for f in sorted(BASE.iterdir()):
            if f.is_file() and f.name != "build_project.py":
                z.write(f, arcname=f"customer-churn-revenue-dashboard/{f.name}")
    print("\nDONE. Metrics:")
    print(json.dumps({k: m[k] for k in [
        "total_customers", "churn_rate_pct", "monthly_revenue_lost",
        "revenue_at_risk_monthly", "high_risk_customers"]}, indent=2))
    print("Zip:", zip_path)


if __name__ == "__main__":
    main()
