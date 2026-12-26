# Requirements Traceability Matrix — Ridgeline Field Services (Project 1)

**Business question:** Where is technician capacity being wasted, and which dispatch decisions should change this week?

This matrix also exists as a formatted sheet (`Traceability_UAT`) inside `excel/Ridgeline_KPI_Dashboard.xlsx`. This file is the source of truth; the Excel sheet mirrors it.

| Req ID | Business Requirement | Functional Requirement | KPI / Data Field | Implementation | Validation / Test | UAT Result |
|---|---|---|---|---|---|---|
| BR-01 | Identify regions/technicians with wasted (underutilized) capacity | Compute technician utilization % (worked minutes ÷ available capacity minutes) per technician per month | `UtilizationPct` | `dbo.vw_TechnicianUtilization`, `dbo.vw_RegionKPIMonthly`; Excel `KPI_Dashboard!UtilizationPct` cell | UAT-01: hand-calculated 2-job fixture (255 worked min / 11,040 available min = 2.31%) matches view output exactly. UAT-07a/07b cover weekend work, which UAT-01's weekday-only fixture cannot reach. UAT-07 uses a second technician with one weekday job and one weekend job and asserts the weekend minutes land in OvertimeMinutes, not in UtilizationPct | PASS |
| BR-02 | Flag technicians who are over capacity (burnout/SLA risk) | Compare `UtilizationPct` against `Ref_KPITargets.UtilizationCeilingPct` warning value | `FlagOverCapacity` | `dbo.vw_PriorityActionQueue`; Excel `Priority_Action_Queue` sheet | UAT-04 variant (inverse case): verified against technician-months above the ceiling in the generated dataset. | PASS |
| BR-03 | Quantify rework/quality risk by first-time-fix and callback rate | `FirstTimeFixPct`, `CallbackPct` computed from `FirstTimeFix`/`CallbackFlag` bit columns, Completed jobs only | `FirstTimeFixPct`, `CallbackPct` | `dbo.vw_TechnicianKPIMonthly`, `dbo.vw_RegionKPIMonthly` | UAT-02a/02b: 2-job fixture with 1 FTF success / 1 failure → 50.00% each, matches exactly | PASS |
| BR-04 | Quantify SLA (arrival-window) compliance and identify the driver (travel/dispatch delay) | `SLAMet` = 1 when `DelayMin <= ServiceType.SLAHours * 60` | `SLACompliancePct` | `dbo.vw_RegionKPIMonthly`; drill-down by `Dim_ServiceType.SLAHours` | Manually verified East Valley's 1-hour-SLA segment (93.2%) vs Central District (95.3%) reconciles to `AVG(SLAMet)` on the filtered raw extract | PASS |
| BR-05 | Produce a ranked, actionable worklist (not just a report) | Composite `RiskScore` = count of breached targets; plain-language `RecommendedAction` per breach type | `RiskScore`, `RecommendedAction` | `dbo.vw_PriorityActionQueue`; Excel `Priority_Action_Queue` ranked list (LARGE + INDEX/MATCH) | UAT-04: a technician engineered to breach only the utilization target appears with `FlagLowUtilization = 1` | PASS |
| BR-06 | Guarantee no confidential/production data is used | All dimension and fact data synthetically generated with documented generation logic | N/A (governance requirement) | `sql/02_generate_synthetic_data.sql` header disclosure; `docs/data_validation_report.md` | Manual review: no real company/technician/client names or real identifiers used anywhere in the schema or data | PASS |
| BR-07 | Detect data quality problems before they reach the dashboard | Row-level anomaly detection view + rollup + QA-gate procedure | `vw_DQ_JobAnomalies`, `vw_DQ_Summary` | `sql/03_data_quality_checks.sql`; Excel `Data_Quality` sheet (independent COUNTIFS re-implementation) | UAT-03: a deliberately broken row (`ActualEnd < ActualStart`) is caught by `TIMESTAMP_INVERSION`. The gate raises an error on breach, so `sqlcmd -b` stops the run | PASS |
| BR-08 | Every KPI must be reproducible outside the BI tool | KPI logic implemented as parameterized, reusable SQL views/procs, not embedded only in Power BI/Excel | `usp_GetRegionKPISummary`, `usp_GetPriorityActionQueue`, `usp_GetTechnicianScorecard` | `sql/05_stored_procedures.sql` | UAT-08: both procedures raise an error on an invalid month, and `usp_GetRegionKPISummary` on a reversed date range, instead of returning an empty result | PASS |
| BR-09 | Region-level rollups must reconcile to job-level detail | Aggregation integrity between `Fact_ServiceJobs` and `vw_RegionKPIMonthly` | `TotalJobs` | `dbo.vw_RegionKPIMonthly` | UAT-09: completed + cancelled + rescheduled = TotalJobs across all 120 region-months, and no revenue is booked on uncompleted work. UAT-05: monthly job counts agree with the fact rows | PASS |
| BR-10 | A technician's monthly KPIs must not leak data from other months | Month-scoped join between `Fact_ServiceJobs` and the target `Dim_Date` month, not a technician-wide join | `FirstTimeFixPct`, `SLACompliancePct`, `CallbackPct` at technician grain | `dbo.vw_TechnicianKPIMonthly` | UAT-06a/06b: a technician with jobs in two different months shows each month's isolated FTF% (66.67% Jan, 100.00% Feb), not a pooled figure (75.00%) | PASS |

`UAT-06a/06b` were added after Excel and SQL disagreed. `UAT-07a/07b` were added after a later review found an error on which the two had agreed. Sections 5 and 5b of the [validation report](data_validation_report.md) explain them.

## Out of scope

- Real-time/streaming dispatch data (this is a monthly-refresh analytical model, not a live dispatch system)
- Technician GPS/routing optimization (out of scope — SLA analysis flags *that* travel is a driver, not a routing engine)
- Multi-year forecasting (the 2-year window supports trend visibility, not a forecast model)

## UAT Execution

Run `sql/06_uat_test_cases.sql` against the database at any time — it inserts a fully isolated fixture inside a transaction, asserts the UAT cases referenced above, prints a PASS/FAIL report, and rolls back automatically. All 12 cases pass: UAT-01, 02a, 02b, 03, 04, 05, 06a, 06b, 07a, 07b, 08 and 09.
