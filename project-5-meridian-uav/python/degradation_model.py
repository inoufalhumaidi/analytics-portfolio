"""
================================================================================
Project 5 - Meridian UAV Services: Predictive Maintenance
Module:  degradation_model.py
Purpose: Find out whether the fleet's failure warnings arrive in time to act on,
         and if not, whether that is a limit of the data or of the alarm.

THE ARGUMENT THIS FILE MAKES

    The fleet's deployed alarm -- one fixed vibration threshold across every
    monitored component -- catches 98% of failures at 82% precision, and is
    still mostly useless: 176 of its 283 correct predictions arrive inside the
    time it takes to obtain the part.

    The obvious explanation is that the information simply does not exist early
    enough. THE DATA REFUTES THAT. A model over the SAME sensor channels
    recovers most of the lost lead time at the same precision, and so does a
    fixed threshold chosen per component rather than per fleet. The warning is
    there; the deployed rule throws it away.

    So the finding is not "prediction does not work here". It is that accuracy
    and usefulness are different axes, that the standard fixed-threshold alarm
    is tuned on the wrong one, and that the fix costs nothing but a number.

WHERE THE SIGNAL ACTUALLY IS

    Three models are fitted, not one, because "the model works" is not a finding
    and does not tell a maintenance manager what to fund:

      TELEMETRY  vibration, temperature, current, and their rolling forms
      EXPOSURE   accumulated stress and flight hours, and the airframe's
                 stress-per-flight-hour ratio -- Finding 1's variables
      BOTH

    If exposure alone matched the pair, the condition-monitoring programme would
    be buying nothing the stress model does not already provide. It does not,
    and establishing that is worth more than a headline AUC.

FOUR THINGS DONE DELIBERATELY, EACH EASY TO GET WRONG

 1. THE SPLIT IS BY COMPONENT AND BY TIME, NEVER BY ROW.
    Readings from one component instance are ~60 near-identical rows. A random
    row split puts some in train and some in test, the model memorises the
    instance, and the test AUC comes back near 1.0. It is the most common way a
    maintenance model is oversold.

 2. THE HORIZON MUST EXCEED THE PART LEAD TIME.
    The label is "fails within H flight hours". If H is smaller than the time it
    takes to get the part, the model is TRAINED to fire too late -- and will
    then be reported as accurate, because it is.

 3. NOTHING DERIVED FROM THE REMOVAL IS A FEATURE.
    FlightHoursToRemoval builds the label; it cannot also be an input. The
    exclusion list is asserted at run time rather than trusted.

 4. THE POPULATION IS COMPONENT LIVES, NOT READINGS.
    A component that produced no telemetry cannot be alerted on, so it is a
    guaranteed miss. Building the population from readings drops it and flatters
    recall. The SQL reconciliation at the foot of this script caught exactly
    that: pandas said 2 false negatives, T-SQL said 3.

DATA DISCLOSURE
    Meridian UAV Services is fictional and all data is synthetic. Degradation
    behaviour is modelled on publicly described characteristics of rotating
    machinery. No confidential data is used and no claim is made about any real
    aircraft, operator or manufacturer.
================================================================================
"""

from __future__ import annotations

import json
import re
from pathlib import Path

import matplotlib

matplotlib.use("Agg")  # no display in a build script
import matplotlib.pyplot as plt
from matplotlib import font_manager
from matplotlib.colors import to_rgba
from matplotlib.lines import Line2D
from matplotlib.patches import FancyBboxPatch
import numpy as np
import pandas as pd
from sklearn.ensemble import HistGradientBoostingClassifier
from sklearn.metrics import average_precision_score, roc_auc_score

import data_access

OUT = Path(__file__).resolve().parent / "outputs"
OUT.mkdir(exist_ok=True)

# The prediction horizon, in FLIGHT HOURS. See note 2 in the header: it must
# exceed the longest monitored part lead time (18 h for a rotor assembly).
HORIZON_FLIGHT_HOURS = 40.0

# Share of component instances, ordered by removal date, used for training.
TRAIN_FRACTION = 0.70

# The precision floor. Not an accuracy target -- a credibility one. Crews stop
# acting on alarms that are wrong too often, and an alarm nobody acts on has an
# effective recall of zero whatever the confusion matrix says.
MIN_PRECISION_PCT = 75.0

# The threshold SQL pins in Ref_Reporting, re-scored here so the two
# implementations of the same rule can be reconciled exactly.
SQL_VIB_THRESHOLD = 3.40

# Anything that knows how the story ended. Asserted, not assumed.
LEAKING_COLUMNS = [
    "FlightHoursToRemoval", "StressHoursToRemoval", "RemovalReason",
    "RemovedDate", "IsFailureInstall", "InstallKey", "ComponentSerial",
    "ReadingKey", "SortieKey",
]

TELEMETRY = [
    "VibrationRms", "TempRiseC", "CurrentDrawA",
    "VibRoll10", "TempRoll10", "CurrRoll10",
    "VibVsBaseline", "TempVsBaseline", "IsRotor",
]
EXPOSURE = [
    "FlightHoursSoFar", "StressHoursSoFar", "SortieSeq",
    "StressPerFlightHourSoFar", "IsRotor",
]
BOTH = sorted(set(TELEMETRY) | set(EXPOSURE))

NUMERIC = [
    "VibrationRms", "TempRiseC", "CurrentDrawA", "VibRoll10", "TempRoll10",
    "CurrRoll10", "VibVsBaseline", "TempVsBaseline", "FlightHoursSoFar",
    "StressHoursSoFar", "FlightHoursToRemoval", "StressHoursToRemoval",
]


# =============================================================================
# Data preparation
# =============================================================================
def prepare() -> tuple[pd.DataFrame, pd.DataFrame]:
    """Returns (readings, lives). See note 4 in the header for why both."""
    print("Loading:")
    readings = data_access.load("sensor_features")
    lives = data_access.load("component_life")
    types = data_access.load("component_type")

    # ROW ORDER IS FIXED HERE, because the result depends on it. The classifier's
    # early-stopping holdout is carved from the rows in the order they arrive, so
    # the same data in a different order trains a different model -- the extract's
    # order alone once moved actionable lead time by two points -- and SQL
    # promises no order at all without ORDER BY, so a rebuilt database could move
    # the headline. Sorting on the reading's own key makes the order a property of
    # the data, not of the source.
    readings = readings.sort_values(["InstallKey", "SortieSeq"], kind="mergesort").reset_index(drop=True)

    lead = dict(zip(types["ComponentCode"], types["LeadTimeFlightHours"].astype(float)))

    for col in NUMERIC:
        readings[col] = pd.to_numeric(readings[col], errors="coerce").astype(float)
    readings["SortieDate"] = pd.to_datetime(readings["SortieDate"])
    readings["RemovedDate"] = pd.to_datetime(readings["RemovedDate"])

    """
    Only COMPLETED lives are scored, and only those that ended in a failure or a
    scheduled replacement.

    A component still fitted has not had the chance to fail, so counting it as a
    negative rewards the model for not alerting on something whose outcome is
    unknown. A component removed because its airframe was retired is censored
    for a reason unrelated to its condition; keeping it as a negative teaches
    the model that a healthy-looking part is definitely healthy -- which happens
    to be true here, for the wrong reason.
    """
    before = len(readings)
    readings = readings[readings["RemovalReason"].isin(["Failure", "Scheduled"])].copy()
    print(
        f"\n  {before - len(readings):,} readings dropped: component still fitted, or "
        f"removed with a retired airframe. Outcome unknown, so not scoreable."
    )

    readings["StressPerFlightHourSoFar"] = np.where(
        readings["FlightHoursSoFar"] > 0,
        readings["StressHoursSoFar"] / readings["FlightHoursSoFar"],
        np.nan,
    )
    readings["IsRotor"] = (readings["ComponentCode"] == "ROTOR-ASSY").astype(int)
    readings["LeadTimeRequired"] = readings["ComponentCode"].map(lead).astype(float)
    readings["WillFail"] = (
        (readings["IsFailureInstall"].astype(int) == 1)
        & (readings["FlightHoursToRemoval"] <= HORIZON_FLIGHT_HOURS)
    ).astype(int)

    # --- the scoreable population, built from LIVES ---------------------------
    lives = lives[
        lives["ComponentCode"].isin(["ROTOR-ASSY", "MOTOR-ESC"])
        & lives["RemovalReason"].isin(["Failure", "Scheduled"])
    ].copy()
    # REQUIRED, not optional. This read `if "IsDateValid" in lives.columns:`, and
    # the CSV extract did not carry the column -- so without SQL Server the filter
    # was silently skipped, 5 invalid lives were scored, and the reconciliation
    # with T-SQL below failed. A column the logic depends on is not optional.
    if "IsDateValid" not in lives.columns:
        raise KeyError("component_life has no IsDateValid column -- re-run "
                       "data_exports/Export_Extracts.ps1 to refresh the extract.")
    invalid = int((lives["IsDateValid"].astype(int) == 0).sum())
    lives = lives[lives["IsDateValid"].astype(int) == 1]
    if invalid:
        print(f"  {invalid} lives excluded: removed before installed, so the life has no length.")
    lives["RemovedDate"] = pd.to_datetime(lives["RemovedDate"])
    lives["IsFailure"] = lives["IsFailure"].astype(int)
    lives["LeadTimeRequired"] = lives["ComponentCode"].map(lead).astype(float)

    blind = int((~lives["ComponentSerial"].isin(readings["ComponentSerial"])).sum())
    print(
        f"  {len(lives):,} component lives are scoreable, of which {blind} produced no "
        f"telemetry at all -- kept, because a component nobody can see is a guaranteed miss."
    )
    return readings, lives


def split_by_component_and_time(lives: pd.DataFrame) -> tuple[set, set]:
    """
    Split on the COMPONENT INSTANCE, ordered by when it came off.

    Both a grouped split and a temporal one, and it needs to be both. Grouping
    stops the model memorising an instance; ordering by removal date makes the
    test set the future rather than a random sample of the past, which is the
    only arrangement that resembles deployment.
    """
    ordered = lives.sort_values(["RemovedDate", "ComponentSerial"])
    cut = int(len(ordered) * TRAIN_FRACTION)
    train = set(ordered.iloc[:cut]["ComponentSerial"])
    test = set(ordered.iloc[cut:]["ComponentSerial"])
    assert not (train & test), "a component instance appeared in both splits"
    return train, test


# =============================================================================
# The evaluation that matters
# =============================================================================
def evaluate_alerts(lives: pd.DataFrame, scored: pd.DataFrame,
                    threshold: float, score_column: str) -> dict:
    """
    Score a decision rule the way an operator experiences it: ONE alert per
    component, the first time the rule fires, then how much flying was left.

    Scoring every reading independently would report a single failure as dozens
    of true positives and flatter any rule that keeps firing once it starts.

    `lives` is the population; `scored` carries the readings that exist for it.
    A life with no readings simply never alerts.
    """
    fired = scored[scored[score_column] >= threshold]
    first = (
        fired.sort_values(["ComponentSerial", "SortieSeq"])
        .groupby("ComponentSerial", as_index=False)
        .first()[["ComponentSerial", "FlightHoursToRemoval", "SortieDate"]]
        .rename(columns={"FlightHoursToRemoval": "LeadTimeGiven", "SortieDate": "AlertDate"})
    )

    lv = lives.merge(first, on="ComponentSerial", how="left")
    lv["Alerted"] = lv["LeadTimeGiven"].notna().astype(int)

    tp = int(((lv["Alerted"] == 1) & (lv["IsFailure"] == 1)).sum())
    fp = int(((lv["Alerted"] == 1) & (lv["IsFailure"] == 0)).sum())
    fn = int(((lv["Alerted"] == 0) & (lv["IsFailure"] == 1)).sum())
    tn = int(((lv["Alerted"] == 0) & (lv["IsFailure"] == 0)).sum())

    caught = lv[(lv["Alerted"] == 1) & (lv["IsFailure"] == 1)]
    actionable = int((caught["LeadTimeGiven"] >= caught["LeadTimeRequired"]).sum())

    def pct(num, den):
        return round(100.0 * num / den, 2) if den else None

    return {
        "threshold": round(float(threshold), 4),
        "population": int(len(lv)),
        "failures": int(lv["IsFailure"].sum()),
        "alerts": tp + fp,
        "tp": tp, "fp": fp, "fn": fn, "tn": tn,
        "actionable_tp": actionable,
        "late_tp": tp - actionable,
        "precision_pct": pct(tp, tp + fp),
        "recall_pct": pct(tp, tp + fn),
        # of the failures CAUGHT, the share caught early enough to act on
        "actionable_lead_time_pct": pct(actionable, tp),
        # of ALL failures, the share both caught and caught in time
        "preventable_failure_pct": pct(actionable, tp + fn),
        "median_lead_time_flight_hours": (
            round(float(caught["LeadTimeGiven"].median()), 2) if len(caught) else None
        ),
    }


def choose_operating_point(sweep: pd.DataFrame) -> pd.Series:
    """
    The LOWEST threshold that reaches the precision floor.

    Not the threshold that maximises F1 or AUC. Every step above the floor is
    precision the crew did not ask for, bought with lead time the planner did.
    """
    qualifying = sweep[sweep["precision_pct"].fillna(0) >= MIN_PRECISION_PCT]
    if qualifying.empty:
        raise RuntimeError(
            f"No threshold reaches {MIN_PRECISION_PCT}% precision, so the operating point "
            "cannot be chosen the way the case study describes and the published figures "
            "would not follow from the stated method."
        )
    return qualifying.iloc[0]


# =============================================================================
# Main
# =============================================================================
def main() -> None:
    print("=" * 78)
    print("Meridian UAV - component degradation model")
    print("=" * 78)
    print(f"Source: {data_access.describe_source()}\n")

    readings, lives = prepare()

    overlap = sorted(set(BOTH) & set(LEAKING_COLUMNS))
    if overlap:
        raise AssertionError(f"These columns know how the story ended: {overlap}")

    train_serials, test_serials = split_by_component_and_time(lives)
    train = readings[readings["ComponentSerial"].isin(train_serials)]
    test_readings = readings[readings["ComponentSerial"].isin(test_serials)].copy()
    test_lives = lives[lives["ComponentSerial"].isin(test_serials)].copy()

    print(
        f"\n  Train: {len(train):>7,} readings over {len(train_serials):>4} component lives"
        f"\n  Test : {len(test_readings):>7,} readings over {len(test_serials):>4} component lives"
        f"  ({int(test_lives['IsFailure'].sum())} of which failed)"
    )
    print(
        f"  Positive rate: train {train['WillFail'].mean():.3%}, "
        f"test {test_readings['WillFail'].mean():.3%}  (a reading is positive if its "
        f"component failed within {HORIZON_FLIGHT_HOURS:.0f} flight hours)"
    )

    # -------------------------------------------------------------------------
    # Three feature sets. Where is the signal?
    # -------------------------------------------------------------------------
    print("\n" + "-" * 78)
    print("WHERE THE SIGNAL IS -- the same target, three sets of inputs")
    print("-" * 78)
    print(f"  {'features':<12} {'AUC':>7} {'thr':>6} {'precision':>10} {'recall':>8} "
          f"{'actionable':>11} {'median lead':>12}")

    variants: dict[str, dict] = {}
    for name, feats in (("telemetry", TELEMETRY), ("exposure", EXPOSURE), ("both", BOTH)):
        model = HistGradientBoostingClassifier(
            max_iter=300, learning_rate=0.06, max_leaf_nodes=31,
            min_samples_leaf=40, l2_regularization=1.0,
            random_state=20260930,  # the whole project is reproducible or it is nothing
        )
        model.fit(train[feats], train["WillFail"])
        scored = test_readings.copy()
        scored["Score"] = model.predict_proba(test_readings[feats])[:, 1]

        auc = float(roc_auc_score(test_readings["WillFail"], scored["Score"]))
        ap = float(average_precision_score(test_readings["WillFail"], scored["Score"]))

        rows = []
        for t in np.round(np.arange(0.05, 0.96, 0.05), 2):
            r = evaluate_alerts(test_lives, scored, float(t), "Score")
            r["feature_set"] = name
            rows.append(r)
        sweep = pd.DataFrame(rows)

        try:
            op = choose_operating_point(sweep)
            print(f"  {name:<12} {auc:7.4f} {op['threshold']:6.2f} "
                  f"{op['precision_pct']:9.2f}% {op['recall_pct']:7.2f}% "
                  f"{op['actionable_lead_time_pct']:10.2f}% "
                  f"{op['median_lead_time_flight_hours']:11.2f}h")
        except RuntimeError:
            op = None
            print(f"  {name:<12} {auc:7.4f}   no threshold reaches "
                  f"{MIN_PRECISION_PCT:.0f}% precision")

        variants[name] = {
            "auc": round(auc, 4), "average_precision": round(ap, 4),
            "sweep": sweep, "scored": scored,
            "operating_point": (None if op is None else {k: v for k, v in op.items()
                                                         if k != "feature_set"}),
        }

    print(
        "\n  Exposure alone cannot reach the precision floor at any threshold. The "
        "condition-monitoring\n  telemetry is carrying the signal, and the stress model "
        "is not a substitute for it -- the two\n  findings in this project are about "
        "different things and both are needed."
    )

    # -------------------------------------------------------------------------
    # The deployed rule, on the SAME components
    # -------------------------------------------------------------------------
    print("\n" + "-" * 78)
    print(f"THE DEPLOYED ALARM, ON THE SAME TEST COMPONENTS (vibration >= {SQL_VIB_THRESHOLD}x baseline)")
    print("-" * 78)

    # The rule ignores the baseline window itself: inside it, a reading is being
    # compared against a mean that includes it.
    rule_scope = test_readings[test_readings["SortieSeq"] > 10]
    deployed = evaluate_alerts(test_lives, rule_scope, SQL_VIB_THRESHOLD, "VibVsBaseline")
    print(f"  Precision                    {deployed['precision_pct']:>6.2f}%")
    print(f"  Recall                       {deployed['recall_pct']:>6.2f}%")
    print(f"  Median warning               {deployed['median_lead_time_flight_hours']:>6.2f} flight hours")
    print(f"  ACTIONABLE LEAD TIME         {deployed['actionable_lead_time_pct']:>6.2f}%")

    best = variants["telemetry"]["operating_point"]
    if best:
        print(
            f"\n  The same sensor, read by a model instead of a fixed threshold: "
            f"{best['actionable_lead_time_pct']:.2f}% actionable against "
            f"{deployed['actionable_lead_time_pct']:.2f}%.\n"
            f"  The warning was always in the data. The deployed rule discards it."
        )

    # -------------------------------------------------------------------------
    # Reconciliation. Implemented twice, required to agree.
    # -------------------------------------------------------------------------
    print("\n" + "-" * 78)
    print("RECONCILIATION -- the same alarm rule, computed in pandas and in T-SQL")
    print("-" * 78)
    full_scope = readings[readings["SortieSeq"] > 10]
    pandas_full = evaluate_alerts(lives, full_scope, SQL_VIB_THRESHOLD, "VibVsBaseline")
    sql_eval = data_access.load("alert_evaluation")
    sql_counts = {
        "tp": int(sql_eval["TruePositive"].sum()),
        "fp": int(sql_eval["FalsePositive"].sum()),
        "fn": int(sql_eval["FalseNegative"].sum()),
        "actionable_tp": int(sql_eval["ActionableTruePositive"].sum()),
        "population": int(len(sql_eval)),
    }
    print(f"    {'':14} {'pandas':>8} {'T-SQL':>8}")
    agree = True
    for key in ("population", "tp", "fp", "fn", "actionable_tp"):
        ok = pandas_full[key] == sql_counts[key]
        agree &= ok
        print(f"    {key:<14} {pandas_full[key]:>8,} {sql_counts[key]:>8,}   {'ok' if ok else 'MISMATCH'}")
    if not agree:
        raise AssertionError(
            "The pandas and T-SQL implementations of the same alarm rule disagree. One of "
            "them is wrong and there is no way to tell which from inside either."
        )
    print("\n  Both implementations agree exactly.")

    # -------------------------------------------------------------------------
    # Outputs
    # -------------------------------------------------------------------------
    write_figures(readings, variants, test_lives, deployed)

    for name, v in variants.items():
        v["sweep"].to_csv(OUT / f"model_sweep_{name}.csv", index=False)
    best_scored = variants["both"]["scored"]
    best_scored[["ComponentSerial", "ComponentCode", "SortieSeq", "SortieDate", "Score",
                 "VibVsBaseline", "FlightHoursToRemoval", "LeadTimeRequired",
                 "IsFailureInstall", "WillFail"]].to_csv(OUT / "model_test_scores.csv", index=False)

    metrics = {
        "horizon_flight_hours": HORIZON_FLIGHT_HOURS,
        "train_fraction": TRAIN_FRACTION,
        "min_precision_pct": MIN_PRECISION_PCT,
        "feature_sets": {
            name: {"auc": v["auc"], "average_precision": v["average_precision"],
                   "operating_point": v["operating_point"]}
            for name, v in variants.items()
        },
        "deployed_fixed_threshold": deployed,
        "sql_reconciliation": {"pandas": pandas_full, "tsql": sql_counts, "agree": bool(agree)},
        "source": data_access.describe_source(),
    }
    (OUT / "model_metrics.json").write_text(json.dumps(metrics, indent=2, default=str), encoding="utf-8")

    print("\n" + "=" * 78)
    print(f"Written to {OUT}")
    for path in sorted(OUT.iterdir()):
        print(f"  {path.name}")
    print("=" * 78)


# =============================================================================
# Figure identity -- presentation only
# =============================================================================
# The figures wear the portfolio's design system (BLUSHEDFOREST), so they read
# as one family with the case study, the app and the workbook. Each figure is a
# "Forest island": an opaque green panel with a hairline cream edge, a cream
# serif headline, sage mono labels, and dusty rose spent on the one mark the
# figure is about. Nothing here touches a number. It is applied only inside
# write_figures(), through rc_context, and nothing in the model reads it.

BF = {  # the system's palette, and nothing outside it
    "green_night": "#1a2e18", "green_deep": "#243a21", "green": "#2e4a2a",
    "green_lite": "#3a5a36", "sage": "#c8d4b8", "olive": "#8a9a7c",
    "cream": "#efe7d4", "cream_2": "#e6dcc4", "ink": "#1a1a17",
    "pink": "#e89cb1", "pink_deep": "#d27e96",
    # solid equivalents over green-night, where a colour takes no alpha
    "panel": "#284225", "line": "#44593e", "line_strong": "#5c6d52",
}

# Data series in the system's fixed order: 1 focal, 2 comparison, 3, 4, 5 "other".
SERIES = (BF["pink"], BF["cream"], BF["sage"], BF["pink_deep"], BF["olive"])

FIGURE_DPI = 140

# Mono labels are uppercase, but a unit fixed to a number keeps its case
# ("18h", "3.40x"), and so does a sample size ("n=56").
_KEEP_CASE = re.compile(r"\d[\d.,]*[a-z]+\b|\bn=")


def _caps(text: str) -> str:
    out, last = [], 0
    for m in _KEEP_CASE.finditer(text):
        out += [text[last:m.start()].upper(), m.group()]
        last = m.end()
    return "".join(out) + text[last:].upper()


def _font_stack(*families: str) -> list[str]:
    """The design system's stack, minus what this machine lacks, so matplotlib
    never warns. The last entry ships with matplotlib and always exists."""
    have = {f.name for f in font_manager.fontManager.ttflist}
    return [f for f in families if f in have] or [families[-1]]


def _figure_rc() -> dict:
    return {
        # Serif talks (headlines), mono navigates (labels, ticks, legends).
        "font.family": "serif",
        "font.serif": _font_stack("Source Serif 4", "Source Serif Pro", "Georgia", "DejaVu Serif"),
        "font.monospace": _font_stack("JetBrains Mono", "Consolas", "Menlo", "DejaVu Sans Mono"),
        "text.color": BF["cream"],
        "figure.facecolor": "none", "savefig.facecolor": "none", "axes.facecolor": "none",
        "figure.titlesize": 13, "figure.titleweight": "normal",
        "axes.titlesize": 13, "axes.titlecolor": BF["cream"], "axes.titlelocation": "left",
        "axes.titlepad": 14,
        "axes.labelsize": 8.5, "axes.labelcolor": BF["sage"], "axes.labelpad": 9,
        # A baseline and horizontal hairlines; no box, no vertical gridlines.
        "axes.edgecolor": BF["line_strong"], "axes.linewidth": 0.8,
        "axes.spines.top": False, "axes.spines.right": False, "axes.spines.left": False,
        "axes.grid": True, "axes.grid.axis": "y", "axes.axisbelow": True,
        "grid.color": BF["line"], "grid.linewidth": 0.6, "grid.alpha": 1.0,
        "xtick.color": BF["line_strong"], "ytick.color": BF["line_strong"],
        "xtick.labelcolor": BF["sage"], "ytick.labelcolor": BF["sage"],
        "xtick.labelsize": 8.5, "ytick.labelsize": 8.5,
        "xtick.major.size": 3, "ytick.major.size": 0,
        "xtick.major.pad": 5, "ytick.major.pad": 6,
        "legend.frameon": False, "legend.labelcolor": BF["sage"],
        "lines.solid_capstyle": "round",
    }


_MONO = {"fontfamily": "monospace", "fontsize": 8}


def _label_axes(ax, xlabel: str, ylabel: str) -> None:
    ax.set_xlabel(_caps(xlabel), fontfamily="monospace")
    ax.set_ylabel(_caps(ylabel), fontfamily="monospace")
    ax.tick_params(labelfontfamily="monospace")


def _legend(ax, **kwargs) -> None:
    legend = ax.legend(prop={"family": "monospace", "size": 8.5}, **kwargs)
    for text in legend.get_texts():
        text.set_text(_caps(text.get_text()))


def _save_island(fig, path: Path, suptitle=None) -> None:
    """Lay the figure out, set it on a Forest island, and write it.

    The island is an opaque panel (surface-panel-solid) with an 8px-radius
    corner, a 1px cream edge at 14% and a 1px cream inner highlight at 7% along
    the top. The corners outside it are transparent, so the PNG sits as a card
    on an ivory page or a forest one.
    """
    pad = 2.4  # in font sizes: the island's padding
    fig.tight_layout(pad=pad)
    w, h = fig.get_size_inches()
    if suptitle is not None:
        # Aligned with the plots, and inset from the top by the same padding as
        # an axes title, so all three headlines sit alike.
        suptitle.set_x(min(ax.get_position().x0 for ax in fig.axes))
        suptitle.set_y(1 - pad * plt.rcParams["font.size"] / 72 / h)
    # The system's sizes are CSS pixels, 1/96 inch, so they scale with the figure.
    edge_pt = 72 / 96                  # the 1px edge
    inset = edge_pt / 72 / 2           # keep the whole stroke inside the PNG
    radius = 8 / 96                    # the 8px panel radius, in inches
    fig.add_artist(FancyBboxPatch(
        (inset, inset), w - 2 * inset, h - 2 * inset,
        boxstyle=f"round,pad=0,rounding_size={radius}", transform=fig.dpi_scale_trans,
        facecolor=BF["panel"], edgecolor=to_rgba(BF["cream"], 0.14),
        linewidth=edge_pt, zorder=-10,
    ))
    top = h - 3 * inset
    fig.add_artist(Line2D(
        [radius, w - radius], [top, top], transform=fig.dpi_scale_trans,
        color=to_rgba(BF["cream"], 0.07), linewidth=edge_pt, zorder=-9,
    ))
    fig.savefig(path, dpi=FIGURE_DPI)


def write_figures(readings: pd.DataFrame, variants: dict,
                  test_lives: pd.DataFrame, deployed: dict) -> None:
    """Three figures, each making one point."""
    with plt.rc_context(_figure_rc()):
        _draw_figures(readings, variants, test_lives, deployed)


def _draw_figures(readings: pd.DataFrame, variants: dict,
                  test_lives: pd.DataFrame, deployed: dict) -> None:
    # --- 1. why one threshold cannot serve two components --------------------
    # The traces are texture, in cream; the rose mark is the part lead time,
    # because the figure is about which side of it the threshold is crossed.
    fig, axes = plt.subplots(1, 2, figsize=(12, 4.6))
    for ax, code in zip(axes, ["ROTOR-ASSY", "MOTOR-ESC"]):
        part = readings[(readings["ComponentCode"] == code)
                        & (readings["RemovalReason"] == "Failure")]
        for serial in part["ComponentSerial"].drop_duplicates().head(40):
            one = part[part["ComponentSerial"] == serial].sort_values("SortieSeq")
            ax.plot(-one["FlightHoursToRemoval"], one["VibVsBaseline"],
                    alpha=0.22, linewidth=0.8, color=BF["cream"])
        need = float(part["LeadTimeRequired"].iloc[0])
        ax.axhline(3.40, color=BF["olive"], linestyle=":", linewidth=1.2)
        ax.axvline(-need, color=BF["pink"], linestyle="--", linewidth=1.5)
        # Left of the line, so the label stays inside the plot it belongs to.
        ax.annotate(_caps(f"{need:.0f}h to get the part"), (-need, ax.get_ylim()[1] * 0.96),
                    xytext=(-6, 0), textcoords="offset points", ha="right", va="top",
                    color=BF["cream"], **_MONO)
        ax.text(-155, 3.55, _caps("deployed threshold 3.40x"), color=BF["sage"], **_MONO)
        ax.set_title(f"{code}", fontfamily="monospace", fontsize=9, color=BF["sage"], pad=10)
        _label_axes(ax, "flight hours until removal  (0 = failure)", "vibration / own baseline")
        ax.set_xlim(-160, 2)
    headline = fig.suptitle(
        "One threshold, two degradation shapes. The rotor crosses 3.40x with hours to spare;\n"
        "the motor controller crosses it inside the time it takes to obtain the part.",
        ha="left", linespacing=1.08,
    )
    _save_island(fig, OUT / "fig_degradation_curves.png", suptitle=headline)
    plt.close(fig)

    # --- 2. the trade-off, per feature set -----------------------------------
    # The deployed alarm is the focal mark (rose). The curves it is compared
    # with follow the series order: the same sensor read by a model (2, cream),
    # both feature sets (3, sage), and exposure alone as "other" (5, olive) --
    # pink-deep would put a second rose mark beside the one that matters.
    # Cream and sage are close on green, so marker shape separates them too.
    fig, ax = plt.subplots(figsize=(9.5, 5))
    colours = {"telemetry": SERIES[1], "both": SERIES[2], "exposure": SERIES[4]}
    markers = {"telemetry": "o", "both": "s", "exposure": "D"}
    for name, v in variants.items():
        usable = v["sweep"].dropna(subset=["precision_pct", "actionable_lead_time_pct"])
        ax.plot(usable["precision_pct"], usable["actionable_lead_time_pct"],
                marker=markers[name], markersize=3.5, linewidth=1.5, label=f"model: {name}",
                color=colours[name])
    ax.scatter([deployed["precision_pct"]], [deployed["actionable_lead_time_pct"]],
               marker="X", s=170, color=BF["pink"], edgecolors=BF["green_deep"],
               linewidths=1.2, zorder=5, label="deployed fixed threshold 3.40x")
    ax.axhline(70, color=BF["olive"], linestyle=":", linewidth=1.1)
    ax.axvline(75, color=BF["olive"], linestyle=":", linewidth=1.1)
    # In the corner of the quadrant it names, clear of the telemetry curve,
    # which crosses the 70% line at about 86% precision.
    ax.text(0.985, 71.5, _caps("both targets met,\nabove and right"), ha="right", va="bottom",
            transform=ax.get_yaxis_transform(), color=BF["sage"], linespacing=1.1,
            bbox=dict(facecolor=BF["panel"], edgecolor="none", pad=2), **_MONO)
    _label_axes(ax, "precision %", "actionable lead time %")
    ax.set_title(
        "Accuracy and usefulness are different axes.\n"
        "The deployed alarm sits far below curves reachable from the same sensor.",
        linespacing=1.08,
    )
    _legend(ax, loc="lower center")
    _save_island(fig, OUT / "fig_precision_vs_leadtime.png")
    plt.close(fig)

    # --- 3. where the warnings land relative to the part lead time -----------
    op = variants["both"]["operating_point"]
    scored = variants["both"]["scored"]
    fired = scored[scored["Score"] >= op["threshold"]] if op else scored.iloc[0:0]
    first = (fired.sort_values(["ComponentSerial", "SortieSeq"])
                  .groupby("ComponentSerial", as_index=False).first())
    caught = first[first["IsFailureInstall"].astype(int) == 1]

    # Series 1 (rose) is a solid bar; series 2 (cream) is drawn over it as an
    # outline, so the overlap reads as two shapes rather than a blend of two
    # colours.
    hist_style = {
        "ROTOR-ASSY": {"color": SERIES[0], "alpha": 0.9,
                       "edgecolor": BF["panel"], "linewidth": 0.8},
        "MOTOR-ESC": {"histtype": "step", "color": SERIES[1], "linewidth": 1.3},
    }
    fig, ax = plt.subplots(figsize=(9.5, 5))
    for code, colour in [("ROTOR-ASSY", SERIES[0]), ("MOTOR-ESC", SERIES[1])]:
        part = caught[caught["ComponentCode"] == code]
        if part.empty:
            continue
        ax.hist(part["FlightHoursToRemoval"], bins=np.arange(0, 130, 5),
                label=f"{code} (n={len(part)})", **hist_style[code])
        need = float(part["LeadTimeRequired"].iloc[0])
        ax.axvline(need, color=colour, linestyle="--", linewidth=1.6)
        # Set along its own line: the two lines are six hours apart, so labels
        # set across the plot would run into each other.
        ax.annotate(_caps(f"{code} needs {need:.0f}h"), (need, ax.get_ylim()[1] * 0.98),
                    xytext=(4, 0), textcoords="offset points", rotation=90,
                    ha="left", va="top", color=BF["sage"], **_MONO)
    _label_axes(ax, "flight hours of warning given", "failures caught")
    ax.set_title(
        "With both feature sets, every caught failure lands to the right of\n"
        "its component's dashed line: in time to obtain the part.",
        linespacing=1.08,
    )
    _legend(ax)
    _save_island(fig, OUT / "fig_lead_time_distribution.png")
    plt.close(fig)


if __name__ == "__main__":
    main()
