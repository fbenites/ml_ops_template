"""Lightweight schema + sanity checks. In production: Great Expectations / pandera / Soda."""
from __future__ import annotations

import pandas as pd

EXPECTED_COLUMNS = {
    "age": "int64",
    "workclass": "object",
    "education": "object",
    "education_num": "int64",
    "marital_status": "object",
    "occupation": "object",
    "relationship": "object",
    "race": "object",
    "sex": "object",
    "capital_gain": "int64",
    "capital_loss": "int64",
    "hours_per_week": "int64",
    "native_country": "object",
    "income": "object",
}


def validate(df: pd.DataFrame) -> None:
    """Raise AssertionError on any contract violation."""
    missing = set(EXPECTED_COLUMNS) - set(df.columns)
    assert not missing, f"Missing columns: {missing}"

    # Type compatibility (loose: numeric vs object)
    for col, want in EXPECTED_COLUMNS.items():
        actual = str(df[col].dtype)
        if want == "object":
            assert actual == "object", f"{col}: expected object, got {actual}"
        else:
            assert actual.startswith(("int", "float")), (
                f"{col}: expected numeric, got {actual}"
            )

    # Domain checks
    assert df["age"].between(0, 120).all(), "age out of range"
    assert df["hours_per_week"].between(0, 168).all(), "hours_per_week out of range"
    assert df["income"].isin({"<=50K", ">50K"}).all(), "unexpected income labels"

    # Null tolerance
    null_rate = df.isna().mean()
    assert (null_rate < 0.05).all(), f"too many nulls: {null_rate[null_rate >= 0.05]}"


def basic_drift_report(reference: pd.DataFrame, current: pd.DataFrame) -> dict:
    """Population stability index (PSI) per numeric column. Quick-and-dirty."""
    import numpy as np

    report: dict[str, float] = {}
    for col in reference.select_dtypes(include="number").columns:
        ref, cur = reference[col], current[col]
        bins = np.linspace(ref.min(), ref.max(), 11)
        ref_pct = np.histogram(ref, bins)[0] / len(ref)
        cur_pct = np.histogram(cur, bins)[0] / len(cur)
        ref_pct = np.where(ref_pct == 0, 1e-6, ref_pct)
        cur_pct = np.where(cur_pct == 0, 1e-6, cur_pct)
        psi = float(np.sum((cur_pct - ref_pct) * np.log(cur_pct / ref_pct)))
        report[col] = psi
    return report
