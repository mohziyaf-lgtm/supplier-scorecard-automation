# Supplier Scorecard Automation

**Portfolio Project — N M Ziyaf**  
Supply Chain Business Analyst | CargoWise One Certified | Six Sigma Black Belt

---

## Overview

Automated supplier performance KPI framework replicating the scorecard system built and deployed during my role as Supply Chain Business Analyst at EFL Global — a WiseTech Global-partnered freight forwarding group operating across 50+ countries.

The original system eliminated manual monthly scorecard builds across 5+ operational teams and enabled proactive supplier escalation management. This portfolio version uses anonymised dummy data to demonstrate the framework logic, scoring methodology, and reporting outputs.

---

## Business Problem

Freight forwarding operations depend on consistent supplier performance across multiple KPIs — on-time delivery, freight accuracy, service level compliance, lead times, and documentation accuracy. Without a structured, automated scorecard:

- Performance data was tracked inconsistently across teams
- Supplier escalations were reactive rather than proactive
- Monthly reporting required significant manual effort to compile
- Leadership lacked a single source of truth for supplier performance

---

## Solution

An automated Python-based KPI framework that:

1. Ingests supplier performance data across 6 months
2. Applies a weighted scoring model across 5 KPIs
3. Classifies suppliers into Preferred / Monitor / Escalate tiers
4. Generates a formatted multi-sheet Excel scorecard with conditional formatting
5. Produces an interactive HTML dashboard with charts and escalation summary

---

## KPI Framework

| Metric | Weight | Rationale |
|--------|--------|-----------|
| On-Time Delivery (%) | 35% | Primary driver of customer satisfaction |
| Freight Accuracy (%) | 25% | Direct cost impact from incorrect charges |
| Service Level Compliance (%) | 20% | SLA adherence across contracted services |
| Average Lead Time (Days) | 10% | Operational planning and inventory impact |
| Documentation Accuracy (%) | 10% | Compliance and customs clearance risk |

**Scoring tiers:**

| Status | Score | Action |
|--------|-------|--------|
| Preferred | ≥ 90% | Maintain relationship, consider volume increase |
| Monitor | 75–89% | Monthly review, flag for improvement plan |
| Escalate | < 75% | Immediate management review, corrective action required |

---

## Outputs

### Excel Scorecard (`supplier_scorecard_H1_2025.xlsx`)
- **Sheet 1 — Supplier Scorecard:** Ranked summary with colour-coded status indicators
- **Sheet 2 — Monthly Detail:** Full 6-month performance breakdown per supplier
- **Sheet 3 — Escalation Report:** Suppliers requiring immediate management action

### HTML Dashboard (`supplier_scorecard_dashboard.html`)
- KPI summary metrics (Preferred / Monitor / Escalate counts)
- Weighted score bar chart across all suppliers
- Status distribution doughnut chart
- Monthly score trend for top 3 suppliers
- Full supplier ranking table with status badges

---

## Tech Stack

- **Python 3.x** — data generation, scoring logic, file output
- **pandas** — data manipulation and aggregation
- **numpy** — randomised dummy data generation with seeded reproducibility
- **openpyxl** — Excel file creation with formatting and conditional styling
- **Chart.js** — HTML dashboard visualisation (CDN, no build step required)

---

## How to Run

```bash
# Install dependencies
pip install pandas numpy openpyxl

# Run the scorecard generator
python generate_scorecard.py
```

Outputs will be saved to the same directory as the script:
- `supplier_scorecard_H1_2025.xlsx`
- `supplier_scorecard_dashboard.html`

Open the HTML file in any browser — no server required.

---

## Project Context

This project replicates the supplier performance framework I designed and implemented at **EFL Global** (2022–2026), where the system was adopted across 5+ cross-functional teams as the primary supplier accountability tool. The framework reduced manual reporting effort by approximately 40% and enabled data-driven escalation management at the monthly operations review level.

Data in this portfolio version is entirely synthetic — generated to reflect realistic freight forwarding supplier performance distributions. No proprietary or confidential data from EFL Global has been used.

---

## Related Skills Demonstrated

- Supply chain KPI framework design
- Supplier performance management
- Business requirements analysis and process design
- Data analytics and BI reporting (Python, Excel, dashboard)
- Six Sigma process improvement principles (weighted scoring, tiered classification)
- CargoWise One operational context (freight forwarding domain knowledge)

---

## Author

**N M Ziyaf**  
Supply Chain Business Analyst | Sydney, NSW  
[linkedin.com/in/ziyafmohamed](https://www.linkedin.com/in/ziyafmohamed)
