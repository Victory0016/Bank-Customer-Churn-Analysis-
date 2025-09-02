# Bank-Customer-Churn-Analysis-

## 📑 Table of Contents
- [Introduction](#introduction)
- [Dashboard Overview](#dashboard-overview)
- [Business Problem](#business-problem)
- [Objectives](#objectives)
- [Tools & Technologies Used](#tools--technologies-used)
- [Data Preparation & Cleaning](#data-preparation--cleaning)
- [Pivot Table Screenshots](#pivot-table-screenshots)
- [KPI Calculations (with Table & Column References)](#kpi-calculations-with-table--column-references)
- [Detailed Insights](#detailed-insights)
- [Recommendations](#recommendations)
- [Conclusion](#conclusion)  

  ## Introduction

One of the biggest challenges banks face is customer churn when customers decide to leave the bank and close their accounts. Churn directly affects revenue and growth because keeping existing customers is always cheaper than acquiring new ones.

In this project, I analyzed a customer churn dataset using Advanced Excel. The goal was to identify the factors that make customers leave, uncover patterns in their behavior, and recommend strategies to reduce churn.

---

## Dashboard Overview
<img width="1514" height="731" alt="Screenshot 2025-08-26 164118" src="https://github.com/user-attachments/assets/b425bd12-ad8d-4a5f-b88c-1ff35c2669f4" />
<img width="1514" height="709" alt="Screenshot 2025-08-26 092425" src="https://github.com/user-attachments/assets/e78b50b2-f7d7-49fe-8a26-67ac192dfe63" />


---

## Business Problem

Recently, the bank noticed that many customers were closing their accounts. Management wanted answers to three big questions:

- Who are the customers leaving?
- Why are they leaving?
- What can the bank do to keep them?

This project looks at customer demographics, account balances, satisfaction levels, and complaints to explain the reasons behind churn.

---

## Objectives

The objectives of this project were to:

- Identify the profile of churned customers (age, gender, geography, credit score, balance, etc.).
- Explore how satisfaction scores, complaints, and product usage affect churn.
- Measure the impact of tenure and salary on retention.
- Build useful KPIs (e.g., churn rate, retention rate, average balance).
- Recommend strategies the bank can use to retain customers.

---

## Tools & Technologies Used 
**Microsoft Excel** → Data cleaning, PivotTables, KPI calculations, dashboards.  

---

## Data Preparation & Cleaning

- Dataset contained 10,000 customer records.
- Removed duplicates and handled missing values.
- Standardized categorical data (gender, geography) for consistency.
- Added two new columns:
  - **Churned** → `IF(Exited=1,"Yes","No")`
  - **Complained** → `IF(Complain=1,"Yes","No")`
- Built PivotTables for customer segmentation.
- Applied Advanced Excel Functions: `IF`, `COUNTAX`, `CALCULATE`, `DIVIDE`, `AVERAGE`, `REPT`, `CORRELATION`, `INDEX-MATCH`, `XLOOKUP`,`CONDITIONAL FORMULATING`

---

. Pivot Table Screenshots
<img width="1919" height="979" alt="Screenshot 2025-08-29 212420" src="https://github.com/user-attachments/assets/3482c7b3-0108-4931-a595-1c5d5a065f31" />
<img width="1919" height="976" alt="Screenshot 2025-08-29 212640" src="https://github.com/user-attachments/assets/75597c1c-cf59-493a-9286-e4599c676dae" />
<img width="1919" height="973" alt="Screenshot 2025-08-29 212720" src="https://github.com/user-attachments/assets/fa6d2762-bae1-4b11-bd2b-9964714a1505" />

---

## KPI Calculations (with Table & Column References)

All KPIs were calculated using PivotTables with the `BankChurn` dataset table.

| KPI | Formula / Function Used | Purpose |
|-----|-------------------------|---------|
| Total Customers | `=COUNTAX(BankChurn, BankChurn[Customer ID])` | Total customer base |
| Churned Customers | `=CALCULATE(COUNTAX(BankChurn, BankChurn[Customer ID]), BankChurn[Exited]=1)` | Customers who exited |
| Retained Customers | `=CALCULATE(COUNTAX(BankChurn, BankChurn[Customer ID]), BankChurn[Exited]=0)` | Customers who stayed |
| Churn Rate (%) | `=DIVIDE([Churned Customers], [Total Customers])` | % of customers who exited |
| Retention Rate (%) | `=DIVIDE([Retained Customers], [Total Customers])` | % of customers retained |
| Average Satisfaction Score | `=CALCULATE(AVERAGE(BankChurn[Satisfaction Score]))` | Mean satisfaction rating |
| Satisfaction (Stars) | `=REPT("★", INT(BankChurn[Satisfaction Score])) & IF(BankChurn[Satisfaction Score]-INT(BankChurn[Satisfaction Score])>=0.5,"☆","") & REPT("☆", 5-INT(BankChurn[Satisfaction Score])-IF(BankChurn[Satisfaction Score]-INT(BankChurn[Satisfaction Score])>=0.5,1,0))` | Converts satisfaction score to stars (e.g., ★★★★☆) |
| Average Age | `=AVERAGE(BankChurn[Age])` | Mean age of customers |
| Average Tenure | `=AVERAGE(BankChurn[Tenure])` | Mean tenure (years) |
| Average Balance (Churned) | `=CALCULATE(AVERAGE(BankChurn[Balance]), BankChurn[Exited]=1)` | Avg. balance of churned |
| Average Balance (Retained) | `=CALCULATE(AVERAGE(BankChurn[Balance]), BankChurn[Exited]=0)` | Avg. balance of retained |
| Retention/Churn Bars | `=REPT("█", ROUND([Retention Rate]*20,0)) & REPT("░", 20-ROUND([Retention Rate]*20,0))` | Progress bar-style visualization |

---

## Detailed Insights

**Churn by Age**  
Older customers are more likely to leave compared to younger ones.  
As customers age, they tend to switch banks more often.

**Churn by Geography**  
Customers in Germany leave the bank more frequently than those in France and Spain.  
This points to regional-specific challenges such as competition or dissatisfaction.

**Churn by Average Balance**  
Customers with higher balances are more likely to leave.  
The bank risks losing its most valuable customers.

**Churn by Number of Products**  
Customers with 1–2 products are more stable.  
Those with 3–4 products churn more, possibly due to unmet service expectations.

**Churn by Tenure**  
The longer a customer stays with the bank, the less likely they are to leave.  
Rewarding loyalty can strengthen retention.

**Churn by Satisfaction**  
Low satisfaction scores are directly linked to churn.  
Customers rating the bank 2 or 4 out of 5 are most at risk.

**Churn by Gender**  
Female customers churn more (25%) compared to male customers (16%).  
This may signal unmet expectations for women.

**Churn by Credit Card Ownership**  
Credit card holders churn slightly more (25% vs 22%).  
They may be comparing services with other banks.

**Churn by Credit Score**  
Low credit scores → higher churn.  
High credit scores → stronger loyalty.  
Interaction: Customers with high balances but low credit scores are at the highest risk.

**Churn by Complaints**  
Customers who complained are much more likely to leave.  
Poor complaint handling drives churn.

---

## Recommendations

- Investigate Germany: Study local competitors and customer needs
- Protect High-Value Customers: Provide loyalty rewards and better support for customers with large balances
- Simplify Products: Customers with too many products churn more  simplify offerings
- Improve Complaint Handling: Build a faster, more effective resolution system
- Raise Satisfaction: Focus on customers who rated 2 or 4 out of 5
- Target Female Customers: Create tailored engagement for women
- Reward Loyal Customers: Offer discounts, perks, or bonuses to long-term clients

---

## Conclusion

This analysis shows that churn follows clear patterns: age, geography, balance, satisfaction, gender, and complaints all influence whether a customer stays or leaves.

The biggest concern is that high-value customers with large balances are leaving, which directly threatens profitability.

By improving satisfaction, handling complaints better, simplifying products, and focusing on at-risk groups like German customers and female clients, the bank can reduce churn and increase loyalty.

In simple terms: happy customers stay, unhappy customers leave, this analysis shows where happiness is missing.

---
               
