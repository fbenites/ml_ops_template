"""PyTorch parallel of train.py — same task, same MLflow contract.

Why this file exists:
- Demonstrates that the *framework* is a leaf in the MLOps tree.
- The DAG (validate → train → evaluate → promote → reload → smoke) does not
  change. Only the training cell does.
- The preprocessor is sklearn (ColumnTransformer); the model is a small
  PyTorch MLP. Both are wrapped in one mlflow.pyfunc model so serve.py
  loads it through the same `models:/income-classifier@champion` URI as
  the sklearn version — no serving-side changes.

Run:
    python src/train_torch.py            # registers a new candidate version
"""
from __future__ import annotations

import argparse
import json
import os
import random
import tempfile
from pathlib import Path

import joblib
import mlflow
import mlflow.pyfunc
import numpy as np
import pandas as pd
import torch
import yaml
from mlflow.models.signature import infer_signature
from sklearn.compose import ColumnTransformer
from sklearn.impute import SimpleImputer
from sklearn.metrics import f1_score, precision_score, recall_score, roc_auc_score
from sklearn.model_selection import train_test_split
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import OneHotEncoder, StandardScaler
from torch import nn
from torch.utils.data import DataLoader, TensorDataset

from data_validation import validate
from train import COLUMNS, NUM_COLS, CAT_COLS, load_data, load_config

CONFIG_PATH = Path(__file__).resolve().parent.parent / "configs" / "params.yaml"


# ---------------------------------------------------------------------------
# Reproducibility — six lines instead of one (sklearn's random_state).
# ---------------------------------------------------------------------------
def seed_all(seed: int) -> None:
    random.seed(seed)
    np.random.seed(seed)
    torch.manual_seed(seed)
    torch.cuda.manual_seed_all(seed)
    torch.backends.cudnn.deterministic = True
    torch.backends.cudnn.benchmark = False


# ---------------------------------------------------------------------------
# Model
# ---------------------------------------------------------------------------
class TabularMLP(nn.Module):
    """Plain MLP for tabular binary classification (logit output)."""

    def __init__(self, input_dim: int, hidden_dims=(128, 64), dropout: float = 0.2):
        super().__init__()
        layers: list[nn.Module] = []
        prev = input_dim
        for h in hidden_dims:
            layers += [nn.Linear(prev, h), nn.ReLU(), nn.Dropout(dropout)]
            prev = h
        layers.append(nn.Linear(prev, 1))
        self.net = nn.Sequential(*layers)

    def forward(self, x: torch.Tensor) -> torch.Tensor:
        return self.net(x).squeeze(-1)


def build_preprocessor() -> ColumnTransformer:
    return ColumnTransformer([
        ("num", Pipeline([
            ("imp", SimpleImputer(strategy="median")),
            ("sc",  StandardScaler()),
        ]), NUM_COLS),
        ("cat", Pipeline([
            ("imp", SimpleImputer(strategy="most_frequent")),
            ("oh",  OneHotEncoder(handle_unknown="ignore", sparse_output=False)),
        ]), CAT_COLS),
    ])


# ---------------------------------------------------------------------------
# pyfunc wrapper — preprocessor + torch model in one Registry artifact.
# ---------------------------------------------------------------------------
class TabularPyFunc(mlflow.pyfunc.PythonModel):
    """Loaded by mlflow.pyfunc.load_model — used unchanged by serve.py."""

    def load_context(self, context):
        import json, joblib, torch
        self._preprocessor = joblib.load(context.artifacts["preprocessor"])
        meta = json.loads(Path(context.artifacts["meta"]).read_text())
        self._model = TabularMLP(
            input_dim=meta["input_dim"],
            hidden_dims=tuple(meta["hidden_dims"]),
            dropout=meta["dropout"],
        )
        sd = torch.load(context.artifacts["state_dict"], map_location="cpu")
        self._model.load_state_dict(sd)
        self._model.eval()
        self._torch = torch

    def predict(self, context, model_input):
        X = self._preprocessor.transform(model_input)
        if hasattr(X, "toarray"):  # safety: sparse fallback
            X = X.toarray()
        X_t = self._torch.from_numpy(np.asarray(X)).float()
        with self._torch.inference_mode():
            logits = self._model(X_t)
            preds = (logits > 0).long().cpu().numpy()
        return preds


# ---------------------------------------------------------------------------
# Training loop
# ---------------------------------------------------------------------------
def _train_loop(model, loader, optimizer, loss_fn, device, epoch, *,
                log_metrics: bool = True) -> float:
    model.train()
    total = 0.0
    n = 0
    for xb, yb in loader:
        xb, yb = xb.to(device), yb.to(device)
        optimizer.zero_grad()
        logits = model(xb)
        loss = loss_fn(logits, yb.float())
        loss.backward()
        optimizer.step()
        total += loss.item() * len(xb)
        n += len(xb)
    avg = total / max(n, 1)
    if log_metrics:
        mlflow.log_metric("train_loss", avg, step=epoch)
    return avg


@torch.inference_mode()
def _eval_metrics(model, X_t, y_np, device) -> dict:
    model.eval()
    logits = model(X_t.to(device)).cpu().numpy()
    proba = 1.0 / (1.0 + np.exp(-logits))
    pred = (logits > 0).astype(int)
    return {
        "f1":        float(f1_score(y_np, pred)),
        "precision": float(precision_score(y_np, pred)),
        "recall":    float(recall_score(y_np, pred)),
        "roc_auc":   float(roc_auc_score(y_np, proba)),
    }


def main(run_name: str | None = None) -> str:
    cfg = load_config()
    mlflow.set_tracking_uri(os.environ.get("MLFLOW_TRACKING_URI",
                                           cfg["mlflow"]["tracking_uri"]))
    mlflow.set_experiment(cfg["model"]["experiment"])

    # ---- hyperparameters (override params.yaml.model.params) ----
    torch_params = {
        "framework":   "pytorch",
        "hidden_dims": [128, 64],
        "dropout":     0.2,
        "lr":          1e-3,
        "weight_decay": 1e-5,
        "batch_size":  256,
        "epochs":      8,
        "seed":        cfg["data"]["random_state"],
    }
    seed_all(torch_params["seed"])
    device = torch.device("cuda" if torch.cuda.is_available() else "cpu")

    # ---- data ----
    df = load_data(cfg["data"]["url"])
    validate(df)
    y = (df["income"] == ">50K").astype(int)
    X = df.drop(columns=["income"])
    X_tr, X_te, y_tr, y_te = train_test_split(
        X, y,
        test_size=cfg["data"]["test_size"],
        random_state=cfg["data"]["random_state"],
        stratify=y,
    )

    # ---- preprocessing ----
    preprocessor = build_preprocessor()
    X_tr_p = preprocessor.fit_transform(X_tr)
    X_te_p = preprocessor.transform(X_te)
    if hasattr(X_tr_p, "toarray"):
        X_tr_p = X_tr_p.toarray()
        X_te_p = X_te_p.toarray()
    input_dim = X_tr_p.shape[1]

    # ---- tensors ----
    Xt_tr = torch.from_numpy(np.asarray(X_tr_p)).float()
    yt_tr = torch.from_numpy(y_tr.to_numpy()).long()
    Xt_te = torch.from_numpy(np.asarray(X_te_p)).float()
    g = torch.Generator(); g.manual_seed(torch_params["seed"])
    loader = DataLoader(TensorDataset(Xt_tr, yt_tr),
                        batch_size=torch_params["batch_size"],
                        shuffle=True, generator=g, num_workers=0)

    # ---- model ----
    model = TabularMLP(input_dim=input_dim,
                       hidden_dims=tuple(torch_params["hidden_dims"]),
                       dropout=torch_params["dropout"]).to(device)
    optim = torch.optim.AdamW(model.parameters(),
                              lr=torch_params["lr"],
                              weight_decay=torch_params["weight_decay"])
    loss_fn = nn.BCEWithLogitsLoss()

    with mlflow.start_run(run_name=run_name or "torch-mlp") as run:
        mlflow.log_params(torch_params)
        mlflow.log_param("algorithm", "tabular_mlp")
        mlflow.log_param("n_train", len(X_tr))
        mlflow.log_param("n_test", len(X_te))
        mlflow.log_param("input_dim", input_dim)
        mlflow.log_param("device", str(device))

        for epoch in range(torch_params["epochs"]):
            train_loss = _train_loop(model, loader, optim, loss_fn, device, epoch)
            print(f"[torch] epoch {epoch + 1}/{torch_params['epochs']} loss={train_loss:.4f}")

        metrics = _eval_metrics(model, Xt_te, y_te.to_numpy(), device)
        mlflow.log_metrics(metrics)
        print(f"[torch] test metrics: {metrics}")

        # ---- log as a single pyfunc artifact ----
        with tempfile.TemporaryDirectory() as d:
            pp_path = Path(d) / "preprocessor.pkl"
            sd_path = Path(d) / "state_dict.pt"
            md_path = Path(d) / "meta.json"
            joblib.dump(preprocessor, pp_path)
            torch.save(model.state_dict(), sd_path)
            md_path.write_text(json.dumps({
                "input_dim":   input_dim,
                "hidden_dims": torch_params["hidden_dims"],
                "dropout":     torch_params["dropout"],
            }))
            sig = infer_signature(X_tr.head(5),
                                  pd.Series([0, 1, 0, 1, 0]).to_numpy())
            mlflow.pyfunc.log_model(
                artifact_path="model",
                python_model=TabularPyFunc(),
                artifacts={
                    "preprocessor": str(pp_path),
                    "state_dict":   str(sd_path),
                    "meta":         str(md_path),
                },
                signature=sig,
                input_example=X_tr.head(2),
                registered_model_name=cfg["model"]["name"],
                pip_requirements=[
                    f"torch=={torch.__version__}",
                    "scikit-learn==1.5.0",
                    "joblib",
                    "pandas==2.2.2",
                    "numpy==1.26.4",
                ],
                code_path=[__file__],   # ship this file so TabularPyFunc reloads
            )
            print(f"[torch] run_id={run.info.run_id}")
            return run.info.run_id


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--run-name", default=None)
    args = parser.parse_args()
    main(args.run_name)
