# 1-Minute Interview Explanation — Customer Churn + Revenue Dashboard

Say this slowly. It takes about 60 seconds:

> "I built a Customer Churn and Revenue Dashboard to solve a simple business problem:
> customers were leaving, and the company was losing monthly revenue.
>
> I worked with a telecom dataset of 6,000 customers. First, I cleaned the data in
> Python using pandas — fixing duplicates, spellings and missing values. Then I wrote
> SQL queries to find churn by plan, city and contract type, and to calculate how much
> revenue was lost. I found churn was 29.2%, losing about
> ₹10.86 L every month, mainly from new, month-to-month
> customers with support or payment problems.
>
> After that, I built a churn prediction model using Logistic Regression and Random
> Forest. The Random Forest model reached 75% accuracy and
> identified 841 high-risk customers, with
> ₹4.39 L of monthly revenue at risk.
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
