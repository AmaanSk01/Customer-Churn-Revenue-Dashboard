# Customer Churn + Revenue Dashboard

A Data Analyst / BI Analyst portfolio project by **Amaan Shaikh**
(BSc Data Science, Marketing Analyst).

> **Business problem:** Customers are leaving, and every customer who leaves takes
> monthly revenue with them. This project answers three questions — *who is leaving,
> why are they leaving, and how much money is at risk?* — and predicts which current
> customers may leave next.

![Dashboard](dashboard/dashboard.png)

## Headline results
- **6,000 customers** analysed; churn rate **29.2%**
- **₹10.86 L/month** already lost to churn
  (≈ ₹130.31 L/year)
- **₹4.39 L/month** at risk from
  **841 high-risk** active customers identified by the model
- Random Forest churn model: **75.5% accuracy**, ROC-AUC 0.7825

## Tools
Python (pandas, scikit-learn, matplotlib) • SQL • Excel • Power BI-style dashboard design

## Project steps
1. **Data** — synthetic telecom dataset, 6,000 customers (age, city, plan, monthly
   charge, tenure, usage, support calls, churn). Synthetic data created for this
   portfolio project; no real company or customer data is used.
2. **Cleaning (pandas)** — duplicates removed, spellings/cases fixed, Yes/No
   standardised, invalid charges and missing values handled with plan medians.
3. **SQL analysis** — 8 queries in `sql/churn_analysis.sql`: churn by plan/city/contract/
   tenure, revenue lost, high-value customers at risk, top churn reasons.
4. **Prediction model** — Logistic Regression vs Random Forest; every active customer
   scored into Low / Medium / High risk.
5. **Dashboard** — dark Power BI-style dashboard with KPI cards, charts and slicers
   (`dashboard/dashboard.png`, `dashboard/dashboard.pdf`, Excel version in `dashboard/churn_dashboard.xlsx`).

## Key findings
1. Overall churn is 29.2% (1,752 of 6,000 customers), losing ₹10.86 L every month — about ₹130.31 L a year.
2. Basic plan customers churn the most (34.13%), while Family plan customers stay the longest (19.19% churn). Low-price plans need more value, not just lower prices.
3. Month-to-month customers churn at 37.48%, far above 2-year contract customers (14.67%). Contract length is a strong loyalty signal.
4. New customers are the biggest risk: churn is 43.01% in the first 6 months, compared with 18.74% after 2 years. The first 6 months decide loyalty.
5. "High price" is the number one churn reason (33.6% of churned customers), and Pune has the highest city churn rate (31.87%). Another ₹4.39 L/month sits with 841 high-risk active customers.

## Recommendations
1. Create a 90-day onboarding programme for new customers (welcome call, usage tips, first-bill explanation) to cut early churn, where risk is highest.
2. Move month-to-month customers to 1-year plans with a small discount or free add-on; even a 10% shift protects a large share of monthly revenue.
3. Fix the top churn reason first: proactive support follow-up after every complaint, and a service-quality check in the highest-churn city.
4. Use the churn model every month: call or message high-risk customers with a personalised offer before they leave. Saving even 20% of at-risk revenue is worth about ₹87,785/month.
5. Add a value bundle for Basic plan users (extra data on weekends, loyalty points) so price-sensitive customers see value instead of switching.

## Files in this project
| File | What it is |
|---|---|
| `dashboard/dashboard.png` / `dashboard/dashboard.pdf` | Dashboard image for LinkedIn / interviews |
| `report/project_report.pdf` | Full project report with findings and recommendations |
| `dashboard/churn_dashboard.xlsx` | Excel dashboard + cleaned data + summary tables |
| `data/customers_cleaned.csv` | Cleaned dataset (with churn probability and risk segment) |
| `data/customers_raw.csv` | Raw dataset before cleaning |
| `sql/churn_analysis.sql` | All SQL queries |
| `python/churn_analysis.py` | Python code: data generation, cleaning, SQL, model, dashboard |
| `python/churn_analysis.ipynb` | Jupyter notebook version |
| `docs/interview_script.md` | 1-minute interview explanation |
| `docs/cv_and_linkedin.md` | CV bullet points and LinkedIn post caption |

## How to run
```bash
pip install pandas numpy scikit-learn matplotlib openpyxl reportlab
python python/churn_analysis.py
```

## Model performance
| Model | Accuracy | Precision | Recall | ROC-AUC |
|---|---|---|---|---|
| Logistic Regression | 0.7147 | 0.5078 | 0.7443 | 0.7933 |
| Random Forest | 0.7547 | 0.5788 | 0.5868 | 0.7825 |

Top churn factors: Data usage, Tenure (months), Monthly charge, Call minutes, Month-to-month contract, Support calls.
