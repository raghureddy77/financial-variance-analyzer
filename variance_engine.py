"""variance_engine.py — pure business logic, no UI dependencies."""
import pandas as pd
from dataclasses import dataclass, field
from typing import Optional


FAVORABLE_THRESHOLD = 0.05   # >5% favourable  → green
ADVERSE_THRESHOLD   = -0.05  # <-5% adverse    → red


@dataclass
class VarianceSummary:
    total_budget:   float
    total_actuals:  float
    total_variance: float
    variance_pct:   float
    category_stats: dict       = field(default_factory=dict)
    top_adverse:    list       = field(default_factory=list)
    top_favorable:  list       = field(default_factory=list)
    df:             Optional[object] = field(default=None, repr=False)


def load_and_validate(file) -> pd.DataFrame:
    """
    Accept a file path (str) or file-like object.
    Returns a cleaned DataFrame with canonical column names.
    Extra columns (Year, Month, Department, ID) are preserved for filtering.
    Raises ValueError with a human-readable message on bad input.
    """
    try:
        df = pd.read_excel(file, engine="openpyxl")
    except Exception as e:
        raise ValueError(f"Could not read file: {e}")

    # normalise column names
    df.columns = [str(c).strip() for c in df.columns]

    required = {"Category", "Sub-Category", "Budget ($)", "Actuals ($)"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(
            f"Missing columns: {missing}. "
            "Expected: Category, Sub-Category, Budget ($), Actuals ($)"
        )

    df = df.dropna(subset=["Category", "Budget ($)", "Actuals ($)"])
    df["Budget ($)"]   = pd.to_numeric(df["Budget ($)"],   errors="coerce").fillna(0)
    df["Actuals ($)"]  = pd.to_numeric(df["Actuals ($)"],  errors="coerce").fillna(0)
    df = df[df["Budget ($)"] > 0]   # drop zero-budget rows
    df["Variance ($)"] = df["Actuals ($)"] - df["Budget ($)"]
    df["Variance (%)"] = df.apply(
        lambda r: r["Variance ($)"] / r["Budget ($)"] if r["Budget ($)"] != 0 else 0,
        axis=1,
    )
    df["Status"] = df["Variance (%)"].apply(_status_label)
    df = df.reset_index(drop=True)
    return df


def get_filter_options(df: pd.DataFrame) -> dict:
    """Return available filter values for sidebar dropdowns."""
    opts = {}
    for col in ["Year", "Month", "Department"]:
        if col in df.columns:
            opts[col] = sorted(df[col].dropna().unique().tolist())
    return opts


def apply_filters(df: pd.DataFrame, filters: dict) -> pd.DataFrame:
    """Filter dataframe based on selected sidebar values."""
    for col, values in filters.items():
        if col in df.columns and values:
            df = df[df[col].isin(values)]
    return df


def _status_label(pct: float) -> str:
    if pct >= FAVORABLE_THRESHOLD:
        return "Favorable"
    if pct <= ADVERSE_THRESHOLD:
        return "Adverse"
    return "On Track"


def compute_summary(df: pd.DataFrame) -> VarianceSummary:
    total_budget   = df["Budget ($)"].sum()
    total_actuals  = df["Actuals ($)"].sum()
    total_variance = total_actuals - total_budget
    variance_pct   = total_variance / total_budget if total_budget else 0

    # per-category rollup
    cat_stats = {}
    for cat, grp in df.groupby("Category"):
        cat_stats[cat] = {
            "budget":      grp["Budget ($)"].sum(),
            "actuals":     grp["Actuals ($)"].sum(),
            "variance":    grp["Variance ($)"].sum(),
            "variance_pct": (
                grp["Variance ($)"].sum() / grp["Budget ($)"].sum()
                if grp["Budget ($)"].sum() else 0
            ),
        }

    # top movers (by absolute variance %)
    sorted_df = df.copy().sort_values("Variance (%)")
    top_adverse   = sorted_df.head(3).to_dict("records")
    top_favorable = sorted_df.tail(3).iloc[::-1].to_dict("records")

    return VarianceSummary(
        total_budget=total_budget,
        total_actuals=total_actuals,
        total_variance=total_variance,
        variance_pct=variance_pct,
        category_stats=cat_stats,
        top_adverse=top_adverse,
        top_favorable=top_favorable,
        df=df,
    )


def status_color(status: str) -> str:
    """Return hex colour for a status label."""
    return {"Favorable": "#2e7d32", "Adverse": "#c62828", "On Track": "#1565c0"}.get(
        status, "#555"
    )
