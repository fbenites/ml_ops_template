"""Training smoke test on a synthetic mini-dataset (no network)."""
import sys, pathlib
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent.parent / "src"))

import numpy as np
import pandas as pd

from train import build_pipeline, NUM_COLS, CAT_COLS  # noqa: E402


def test_pipeline_fits_and_predicts():
    rng = np.random.default_rng(0)
    n = 200
    df = pd.DataFrame({c: rng.integers(0, 100, n) for c in NUM_COLS})
    for c in CAT_COLS:
        df[c] = rng.choice(list("ABCD"), n)
    y = rng.integers(0, 2, n)
    pipe = build_pipeline({"n_estimators": 10, "max_depth": 2,
                           "learning_rate": 0.1, "random_state": 0})
    pipe.fit(df, y)
    preds = pipe.predict(df)
    assert preds.shape == (n,)
    assert set(np.unique(preds)).issubset({0, 1})
