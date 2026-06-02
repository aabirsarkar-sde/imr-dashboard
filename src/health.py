"""
Health / flagging logic for the IMR dataset.

Pure functions: take the tidy table + a thresholds dict, return a NEW dataframe
with boolean flag columns added. No side effects, no I/O.

Flags are RELATIVE by default — each module is compared to the median of its
own (month, plant, stage) group, because effluent-RO conductivity baselines are
high and plant-specific, so a single absolute number would be wrong for most
plants. Thresholds come from config.yaml (see load_config) and can be overridden
live in the dashboard.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pandas as pd
import yaml

DEFAULT_CONFIG: dict[str, Any] = {
    "conductivity": {
        "relative_multiple": 2.0,
        "worst_quartile": True,
        "absolute_ceiling": None,
    },
    "flow": {"relative_fraction": 0.6},
    "colour_breakthrough": True,
    "bypassed_is_flag": True,
    "age_watch_months": 60,
    "plant_status": {"amber_pct": 10, "red_pct": 25},
}

# Group that defines a module's "peers" for relative comparison.
PEER_KEYS = ["month", "plant_id", "stage"]


def load_config(path: str | Path = "config.yaml") -> dict:
    """Load thresholds from YAML, falling back to (and filling in) defaults."""
    cfg = {k: (dict(v) if isinstance(v, dict) else v)
           for k, v in DEFAULT_CONFIG.items()}
    p = Path(path)
    if p.exists():
        loaded = yaml.safe_load(p.read_text()) or {}
        for k, v in loaded.items():
            if isinstance(v, dict) and isinstance(cfg.get(k), dict):
                cfg[k].update(v)
            else:
                cfg[k] = v
    return cfg


def add_flags(df: pd.DataFrame, config: dict | None = None) -> pd.DataFrame:
    """
    Return a copy of `df` with boolean flag columns added:

        cond_median, flow_median       (per-peer-group medians)
        flag_high_cond                 high conductivity
        flag_low_flow                  low permeate flow
        flag_colour                    colour breakthrough ('C')
        flag_bypassed                  offline / isolated module
        flag_age_watch                 informational end-of-life badge
        flagged                        any "actionable" flag (cond/flow/colour/bypass)
        severity                       how far conductivity is over its group median
    """
    if config is None:
        config = load_config()
    if df.empty:
        out = df.copy()
        for c in ["flag_high_cond", "flag_low_flow", "flag_colour",
                  "flag_bypassed", "flag_age_watch", "flagged"]:
            out[c] = pd.Series(dtype=bool)
        out["severity"] = pd.Series(dtype=float)
        return out

    out = df.copy()
    grp = out.groupby(PEER_KEYS, dropna=False)

    # Peer-group medians (bypassed rows are NaN and excluded automatically).
    out["cond_median"] = grp["conductivity"].transform("median")
    out["flow_median"] = grp["flow_lph"].transform("median")
    # 75th percentile of conductivity within the peer group (worst-quartile cut).
    out["cond_q75"] = grp["conductivity"].transform(lambda s: s.quantile(0.75))

    cond_cfg = config["conductivity"]
    rel_mult = cond_cfg.get("relative_multiple", 2.0)
    use_quartile = cond_cfg.get("worst_quartile", True)
    ceiling = cond_cfg.get("absolute_ceiling", None)

    has_cond = out["conductivity"].notna()

    relative_hit = has_cond & (out["conductivity"] > rel_mult * out["cond_median"])
    if use_quartile:
        relative_hit = relative_hit & (out["conductivity"] >= out["cond_q75"])

    ceiling_hit = pd.Series(False, index=out.index)
    if ceiling is not None:
        ceiling_hit = has_cond & (out["conductivity"] >= float(ceiling))

    out["flag_high_cond"] = (relative_hit | ceiling_hit).fillna(False)

    # Low flow: below a fraction of the peer-group median flow.
    frac = config["flow"].get("relative_fraction", 0.6)
    has_flow = out["flow_lph"].notna()
    out["flag_low_flow"] = (has_flow &
                            (out["flow_lph"] < frac * out["flow_median"])).fillna(False)

    # Colour breakthrough.
    if config.get("colour_breakthrough", True):
        out["flag_colour"] = out["colour"].eq("C")
    else:
        out["flag_colour"] = False

    # Bypassed.
    out["flag_bypassed"] = out["bypassed"].astype(bool)

    # Age watch (informational only — not part of "flagged").
    age_watch = config.get("age_watch_months", 60)
    out["flag_age_watch"] = (out["age_months"].notna() &
                             (out["age_months"] >= age_watch)).fillna(False)

    # "flagged" = anything actionable. Bypass counts only if configured to.
    actionable = out["flag_high_cond"] | out["flag_low_flow"] | out["flag_colour"]
    if config.get("bypassed_is_flag", True):
        actionable = actionable | out["flag_bypassed"]
    out["flagged"] = actionable

    # Severity: how many times over its peer median (used for worst-first ranking).
    out["severity"] = (out["conductivity"] / out["cond_median"]).where(has_cond)

    return out


def plant_summary(df_flagged: pd.DataFrame, config: dict | None = None) -> pd.DataFrame:
    """
    Aggregate flagged module rows to one row per (month, plant) for the
    portfolio overview, with a traffic-light status.
    """
    if config is None:
        config = load_config()
    if df_flagged.empty:
        return df_flagged

    def agg(g: pd.DataFrame) -> pd.Series:
        n = len(g)
        n_high = int(g["flag_high_cond"].sum())
        n_low = int(g["flag_low_flow"].sum())
        n_colour = int(g["flag_colour"].sum())
        n_bypass = int(g["flag_bypassed"].sum())
        # "flagged share" drives the traffic light: high-cond OR low-flow.
        n_flagged_core = int((g["flag_high_cond"] | g["flag_low_flow"]).sum())
        pct = 100.0 * n_flagged_core / n if n else 0.0
        return pd.Series({
            "zone": g["zone"].dropna().iloc[0] if g["zone"].notna().any() else None,
            "modules": n,
            "n_high_cond": n_high,
            "n_low_flow": n_low,
            "n_colour": n_colour,
            "n_bypassed": n_bypass,
            "pct_flagged": round(pct, 1),
            "avg_conductivity": round(g["conductivity"].mean(), 0)
            if g["conductivity"].notna().any() else None,
            "avg_flow": round(g["flow_lph"].mean(), 0)
            if g["flow_lph"].notna().any() else None,
        })

    summary = (df_flagged
               .groupby(["month", "plant_id", "plant_name"], dropna=False)
               .apply(agg, include_groups=False)
               .reset_index())

    amber = config["plant_status"].get("amber_pct", 10)
    red = config["plant_status"].get("red_pct", 25)

    def light(pct: float) -> str:
        if pct >= red:
            return "red"
        if pct >= amber:
            return "amber"
        return "green"

    summary["status"] = summary["pct_flagged"].apply(light)
    return summary
