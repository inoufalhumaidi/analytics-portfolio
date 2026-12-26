# Analytics Portfolio

Five end-to-end analytics projects in field operations, receivables, procurement, programme delivery and predictive maintenance. Each one starts from a single business question and ends with a decision someone can act on, delivered as working tools: SQL models, Excel controls, Power BI reports, Python models and live web apps.

| # | Project | Business question | Tools | Live |
|---|---|---|---|---|
| 1 | [Ridgeline Field Services](project-1-ridgeline-field-services/) | Where is technician capacity being wasted, and which dispatch decisions should change this week? | SQL Server · Power BI · Excel · JavaScript | [Dashboard](https://inoufalhumaidi.github.io/analytics-portfolio/project-1-ridgeline-field-services/dashboard/) |
| 2 | [Vantage Wholesale Supply](project-2-vantage-receivables/) | Why is cash taking longer to arrive, and who should collections call first? | SQL Server · Excel · Power Query · Streamlit | [App](https://analytics-portfolio-vantage-receivables.streamlit.app/) |
| 3 | [Lumen Optics Manufacturing](project-3-lumen-optics-spend/) | Every price report is green, so why is material cost not falling with the market? | SQL Server · Power BI · Excel · Streamlit | [App](https://analytics-portfolio-lumen-optics-spend.streamlit.app/) |
| 4 | [Talon Robotics](project-4-talon-robotics/) | Is the new payload ready to ship, and what is still open? | SQL Server · Power BI · Excel · Streamlit | [App](https://analytics-portfolio-talon-readiness.streamlit.app/) |
| 5 | [Meridian UAV Services](project-5-meridian-uav/) | If the fleet is 99.73% compliant, why do parts keep failing? | Python · SQL Server · Excel · Streamlit | [App](https://meridian-uav-maintenance.streamlit.app/) |

> Every company here is fictional and all data is synthetic. No confidential or production data is used.

## Results at a glance

**1. Ridgeline: operational efficiency.** One region, South Metro, averages 47.2% utilization against a 75% target and never once overlaps another region in 24 months. East Valley's 97.9% service level hides 93.2% on urgent jobs. The output is a ranked list of technicians and what to do about each.
[Case study](project-1-ridgeline-field-services/case_study/Project1_Ridgeline_Case_Study.pdf) · [Excel](project-1-ridgeline-field-services/excel/Ridgeline_KPI_Dashboard.xlsx) · [Power BI](project-1-ridgeline-field-services/powerbi/Ridgeline_KPI_Dashboard.pbix)

**2. Vantage: receivables performance.** Days sales outstanding rose 7.22 days: 1.94 were granted through longer terms and 5.28 were taken by customers. Of what looks like late payment, 2.38 days is $419,392 the company had already banked but never matched to an invoice.
[Case study](project-2-vantage-receivables/case_study/Vantage_Receivables_Case_Study.pdf) · [Excel](project-2-vantage-receivables/excel/Vantage_AR_Control.xlsx)

**3. Lumen: photonics spend.** Component prices should fall every year. Suppliers who renew at a flat price keep the difference, and a price variance report cannot see it. The gap is worth $4,047,609 a year, 8.3% of direct-materials spend, and 43 supplier and part pairs cover two thirds of it.
[Case study](project-3-lumen-optics-spend/case_study/Lumen_Optics_Spend_Case_Study.pdf) · [Excel](project-3-lumen-optics-spend/excel/Lumen_Spend_Scorecard.xlsx) · [Power BI](project-3-lumen-optics-spend/powerbi/Lumen_Spend_Scorecard.pbix)

**4. Talon: release readiness.** The programme reports 93.86% of work complete, but only 51.96% of must-ship requirements are ready to ship. Most of the rest were tested below the required standard, or passed on a design that has since changed. Rig and aircraft time, not testing effort, sets the schedule.
[Case study](project-4-talon-robotics/case_study/Talon_Payload_Delivery_Case_Study.pdf) · [Excel](project-4-talon-robotics/excel/Talon_Readiness_Control.xlsx) · [Power BI](project-4-talon-robotics/powerbi/Talon_Readiness_Model.pbix)

**5. Meridian: predictive maintenance.** Compliance drops from 99.73% to 68.41% once wear is measured in stress instead of flight hours. The failure alarm is 81.56% precise, yet only 37.81% of the failures it predicts are caught in time to order the part. Changing two alarm thresholds raises that to 66.43%, for a small loss of precision.
[Case study](project-5-meridian-uav/case_study/Meridian_UAV_Predictive_Maintenance_Case_Study.pdf) · [Excel](project-5-meridian-uav/excel/Meridian_Fleet_Control.xlsx) · [Python model](project-5-meridian-uav/python/degradation_model.py)

## What each project contains

| Folder | Contents |
|---|---|
| `case_study/` | The analysis written for a decision-maker: findings, recommendations, limits |
| `excel/` | A formula-driven workbook used as an operational control, plus its build and check scripts |
| `powerbi/` | The report (`.pbix`), its scripted data model and the DAX measure library (projects 1, 3 and 4) |
| `sql/` | Numbered T-SQL scripts: schema, data generator, quality checks, KPI views, stored procedures, acceptance tests |
| `python/` | The degradation model and its outputs (project 5) |
| `streamlit/`, `dashboard/` | The source of the live app or dashboard |
| `erp_extracts/`, `data_exports/` | The data the workbooks, apps and dashboard run on |
| `docs/` | Data validation report and requirements traceability matrix |

## How the numbers are checked

- **Computed more than once.** Headline figures are calculated in SQL and again in Excel, DAX or Python, then reconciled.
- **Tested.** Each project has an acceptance suite in SQL (12 to 35 cases) that stops with an error when a case fails.
- **Limits stated.** Each validation report lists the data-quality results, the defects left in the data on purpose, and what the analysis cannot tell you.
