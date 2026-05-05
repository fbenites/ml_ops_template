"""Data contract tests — run in CI before any DAG can deploy."""
import pandas as pd
import pytest

import sys, pathlib
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent.parent / "src"))

from data_validation import validate, EXPECTED_COLUMNS  # noqa: E402


def _good_row():
    return {
        "age": 30, "workclass": "Private", "education": "Bachelors",
        "education_num": 13, "marital_status": "Never-married",
        "occupation": "Tech-support", "relationship": "Not-in-family",
        "race": "White", "sex": "Male", "capital_gain": 0,
        "capital_loss": 0, "hours_per_week": 40,
        "native_country": "United-States", "income": "<=50K",
    }


def test_validate_passes_on_clean_data():
    df = pd.DataFrame([_good_row()] * 10)
    validate(df)  # should not raise


def test_validate_rejects_missing_column():
    df = pd.DataFrame([{k: v for k, v in _good_row().items() if k != "age"}] * 10)
    with pytest.raises(AssertionError, match="Missing columns"):
        validate(df)


def test_validate_rejects_bad_label():
    row = _good_row(); row["income"] = "rich"
    df = pd.DataFrame([row] * 10)
    with pytest.raises(AssertionError, match="income labels"):
        validate(df)
