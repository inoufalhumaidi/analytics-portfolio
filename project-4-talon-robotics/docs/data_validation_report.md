# Data Validation Report — Talon Robotics

## Payload Deployment Delivery

**Assessed at:** build 88 (first release candidate), 2026-09-30
**Dataset:** 540 requirements · 1,354 test cases · 3,011 test runs · 88 builds · 1,091 work items · 96 RAID items
**Status:** validated — 25/25 acceptance tests pass, 17/17 Excel and 30/30 Power BI checks reconcile

> **Data disclosure.** Talon Robotics is a fictional mechatronics company. Every row was generated
> by `sql/02_generate_synthetic_data.sql`. No confidential, proprietary or production data is used
> at any point, and no claim is made about any real programme.

---

## 1. How the project was validated

1. **Against the raw facts.** Every test that can recompute a figure does so from the underlying
   records, at a different level of detail from the code it checks.
2. **In two or three tools.** Headline figures are computed in T-SQL, in Excel formulas and in DAX,
   then reconciled.
3. **Against the planted conditions.** The generator builds known problems into the data, and the
   checks must find them.

Agreement between tools is necessary but not sufficient: two tools built from the same wrong
definition also agree. That is why the first item matters most.

---

## 2. Reproducibility

Every random draw comes from `dbo.fn_Rand(<stable text key>)`, which hashes the key with SHA2_256
and scales it into `[0,1)`. It is a pure function of the key: dropping and regenerating the database
reproduces the dataset byte for byte, so every figure quoted in the case study stays checkable by a
reader who runs the scripts.

`UAT-22` asserts the fingerprints. A rebuild that produced different data would fail the suite
rather than silently publishing different numbers under the same headings.

| Fingerprint | Value |
|---|---:|
| Test runs | `8806` |
| RAID register | `135` |
| Work items | `7942` |

**Volumes:** 540 requirements (519 baselined, 21 withdrawn), 1,354 test cases, 3,011 test runs,
88 builds, 196 build-subsystem changes, 107 requirement changes, 1,091 work items, 96 RAID items.

---

## 3. What was deliberately built into the data

### 3a. The behaviour the analysis is meant to surface

| | Mechanism | Signal it creates |
|---|---|---|
| **Late churn** | Release Mechanism and Flight Control change in most builds after 61; everything else largely stabilises | Their verifications go stale in bulk — 23% and 32% ready against 59–83% elsewhere |
| **Effort completes, evidence does not** | Work items close steadily to ~94% | The reported figure and the ship gate diverge by 42 points |
| **Policy breaches** | Some Safety requirements covered only at Integration level; some verified by their own owner | 113 requirements "verified" by evidence that does not count |
| **Rig contention** | HIL and Field tests are far less likely to make the release-candidate regression | The *cause* of staleness, not a separate finding |
| **RAID concentration** | Items on the churning subsystems stay open far more often | Exposure and overdue both cluster where the change is |
| **Cohort effect** | Safety and Regulatory requirements demand hardware evidence | They are the worst-covered group, while the aggregate looks tolerable |

### 3b. The causal spine, stated explicitly

The generator does **not** plant staleness directly. It plants a release-candidate regression, and
makes participation in that regression depend on test level:

| Test level | In the RC regression | Why |
|---|---:|---|
| Unit | 90% | Automated, free, runs every time |
| Integration | 88% | Automated, cheap |
| HIL | 74% | Rig-limited |
| Field | 54% | Airframe-limited |

…multiplied by **0.42** for Release Mechanism and Flight Control, whose teams spend the endgame
changing code rather than testing it.

Staleness then *emerges*: anything re-run on the release candidate is current by definition, and
what does not get re-run is whatever needed the scarce resource. This matters for the analysis, not
just the generator — it means rig contention and stale evidence are one problem, and it is why the
recommended action for most of the queue is "book rig time", not "write more tests".

### 3c. Planted data defects, found by behaviour

Each is created by behaviour, never by a marker in an identifier, so the data-quality layer has to
find it the way it would have to in real data.

| Defect | Planted | Found | Detector |
|---|---:|---:|---|
| Duplicate test runs | 22 | 22 | Same case, build, date and result — the business signature |
| Test run dated before its build | 14 | 14 | Run date earlier than build date |
| Work item closed before opened | 9 | 9 | Close date earlier than open date |
| RAID due before raised | 7 | 7 | Due date earlier than raised date |
| Runs against withdrawn requirements | 16 | 16 | Requirement status, not an ID prefix |

---

## 4. What validation changed

Each item below was found during validation or review and corrected at the source. Where it can recur, a test now guards it. The results published in this project are the corrected ones.

| Ref | Finding | Resolution | Guarded by |
|---|---|---|---|
| 4a | Work-item completion ignored the reporting date, so its trend was flat at 93.86% | Items not yet opened are excluded, and items closed later count as open. Completion now climbs from 87.6% at build 46 to 93.9% at build 88 | UAT-05 |
| 4b | A failing test run could report an unrelated database error instead of the failures | Failure details are read before the transaction is rolled back | Order of steps in the suite |
| 4c | One test depended on the shape of the generated data and could end up checking nothing | It creates its own build, on which only the rule under test can have an effect | UAT-06 |
| 4d | The workbook build reported success while one cell held an error | The workbook is reopened, recalculated and read back; key cells are named ranges | `Validate_Workbook.ps1` |
| 4e | The RAID register used today's status for past dates: 12 open at 2025-06-30, when 18 were open | Open and overdue are worked out from dates. Figures at the reporting date did not change | UAT-23 |
| 4f | Outstanding rig hours counted every existing test, including flights and items that only need a signature: 610 hours | Each item is costed by what its next step needs: 425 rig hours, with 272 aircraft hours reported separately | UAT-24, 25 |

---

## 5. Results at the release candidate (build 88)

### The comparison the project exists to make

| | |
|---|---:|
| Work items closed | **93.86%** |
| Requirements with evidence | 96.53% |
| **Ship readiness** | **51.96%** |
| The gap | **41.90 points** |

### Why the gap exists

| Verification state | Requirements | Of which must-ship |
|---|---:|---:|
| Current | 293 | 146 |
| Stale — subsystem changed | 88 | 54 |
| Stale — requirement changed | 7 | 3 |
| Insufficient evidence | 113 | 70 |
| No evidence | 18 | 8 |
| **Total baselined** | **519** | **281** |

### Where the gap is

| Subsystem | Criticality | Must-ship | Current | Readiness | Builds changed |
|---|---|---:|---:|---:|---:|
| Flight Control Interface | Safety | 47 | 11 | **23.40%** | 45 |
| Payload Release Mechanism | Safety | 62 | 20 | **32.26%** | 42 |
| Power Management | Mission | 37 | 22 | 59.46% | 15 |
| Command & Telemetry Link | Mission | 43 | 26 | 60.47% | 23 |
| Structural Interface | Safety | 19 | 13 | 68.42% | 15 |
| Ground Control Software | Support | 28 | 20 | 71.43% | 21 |
| Navigation & Sensor Fusion | Mission | 33 | 24 | 72.73% | 17 |
| Diagnostics & Logging | Support | 12 | 10 | 83.33% | 18 |

The two most-changed subsystems, both Safety, carry **39% of all must-ship requirements**. The
correlation is the finding: they are not behind on testing, they are still being designed.

### The schedule answer

226 requirements outstanding, **425 rig hours**, **2.4 rig-weeks** at 180 bookable hours, plus
**272 airframe hours** (34 flights) reported beside the rig figure and never divided by it. 69 are
schedulable in the first rig week.

One function, `fn_VerificationCost`, costs each item by what its action needs, and the queue, the
scorecard and the subsystem table all read it. UAT-24 recomputes every row from individual test
cases, and UAT-25 reconciles the published totals for each resource.

---

## 6. Data-quality results

The gate measures the share of **must-ship** requirements whose readiness answer rests on data a
check has flagged — not a count of rows. A count of defects says how untidy the data is; it does
not say whether to trust the answer.

**It passes at 1.779% against a 2.000% tolerance** — by a fifth of a percentage point. That is a
margin, not comfort, and this report says so rather than reporting a green light.

| Check | Found | Impact class | Counts toward the gate |
|---|---:|---|:--:|
| `UNDER_LEVELLED_VERIFICATION` | 110 | Policy | — |
| `SELF_VERIFIED_SAFETY` | 20 | Policy | — |
| `RUN_BEFORE_BUILD` | 14 | Timing | ✔ |
| `WORKITEM_CLOSED_BEFORE_OPEN` | 9 | Timing | — |
| `BLOCKED_AT_RELEASE_CANDIDATE` | 45 | Evidence | — |
| `DUPLICATE_TEST_RUN` | 22 | Evidence | — |
| `RUN_ON_WITHDRAWN_REQ` | 16 | Waste | — |
| `RAID_DUE_BEFORE_RAISED` | 7 | Timing | — |
| `ORPHAN_DIMENSION_KEY` | 0 | Integrity | ✔ |
| `REQ_WITHOUT_TESTCASE` | 0 | Coverage | ✔ |
| `TESTCASE_NEVER_RUN` | 0 | Coverage | — |

**Three checks found nothing, and they are listed anyway.** A summary that reports only what was
found cannot distinguish "we looked and it was clean" from "we never looked", and those are very
different things to put in front of a review board.

**Policy breaches are not data defects.** A Safety requirement verified by its own owner is
accurate data recording a practice that should not have happened. Its `ImpactClass` is `Policy` and
it is excluded from the gate; the KPI layer holds it to account instead. Conflating "the record is
wrong" with "the practice is wrong" makes both harder to fix, and lets the gate be dismissed as
noise.

---

## 7. Defects deliberately retained

**The 110 under-levelled verifications stay.** They are the second-largest finding in the
programme, and removing them would remove the evidence for it. They are reported, attributed and
excluded from readiness — which is what should happen to them.

**The seven RAID items due before they were raised stay.** They are overdue on the day they are
created, and they demonstrate why `IsOverdue` explicitly excludes them: counting them would inflate
the overdue rate with a typing error and blame the programme for it. `UAT-20` asserts both halves —
that they exist, and that they are not counted.

---

## 8. Known limitations

**One release candidate.** Readiness is assessed against build 88. The model is parameterised by
build and `usp_ReadinessTrend` walks it backwards, but there is no second candidate to compare
against, so "would build 74 have been a better ship point" is answerable and unanswered.

**Test levels are ordinal, not a lattice.** `Unit < Integration < HIL < Field` assumes a field test
subsumes a rig test. On a real programme some field evidence does not substitute for instrumented
rig data, and the policy table cannot currently express that.

**Staleness is binary.** A subsystem that changed once and one that changed eleven times both mark
a verification stale. `InterveningBuilds` is published and drives the queue ranking, but readiness
itself does not distinguish them. That is deliberate — a partial-credit readiness figure is not a
ship decision — but it is a simplification worth naming.

**No cost or effort model.** Rig hours bound the queue, but there is no budget, no labour cost and
no critical path. "Two point four rig-weeks" is a capacity statement, not a schedule forecast, and
the 272 airframe hours have no capacity in the data to divide by at all.

---
