"""Smoke test for the PyTorch tabular MLP — skipped if torch is unavailable."""
import sys, pathlib
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent.parent / "src"))

import numpy as np
import pandas as pd
import pytest

torch = pytest.importorskip("torch")

from train_torch import TabularMLP, build_preprocessor  # noqa: E402
from train import NUM_COLS, CAT_COLS  # noqa: E402


def _synth(n=200, seed=0):
    rng = np.random.default_rng(seed)
    df = pd.DataFrame({c: rng.integers(0, 100, n) for c in NUM_COLS})
    for c in CAT_COLS:
        df[c] = rng.choice(list("ABCD"), n)
    y = rng.integers(0, 2, n)
    return df, y


def test_mlp_forward_and_backward_shape():
    df, y = _synth()
    pp = build_preprocessor()
    X = pp.fit_transform(df)
    if hasattr(X, "toarray"):
        X = X.toarray()
    X_t = torch.from_numpy(np.asarray(X)).float()
    y_t = torch.from_numpy(y).float()

    model = TabularMLP(input_dim=X_t.shape[1], hidden_dims=(32, 16), dropout=0.0)
    logits = model(X_t)
    assert logits.shape == (len(df),)

    loss = torch.nn.functional.binary_cross_entropy_with_logits(logits, y_t)
    loss.backward()
    assert all(p.grad is not None for p in model.parameters())


def test_mlp_predict_dtype():
    df, _ = _synth(n=20)
    pp = build_preprocessor()
    X = pp.fit_transform(df)
    if hasattr(X, "toarray"):
        X = X.toarray()
    X_t = torch.from_numpy(np.asarray(X)).float()

    model = TabularMLP(input_dim=X_t.shape[1], hidden_dims=(8,), dropout=0.0)
    model.eval()
    with torch.inference_mode():
        preds = (model(X_t) > 0).long().numpy()
    assert preds.shape == (20,)
    assert preds.dtype == np.int64
