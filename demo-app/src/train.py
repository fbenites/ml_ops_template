"""Train a tabular classifier and log everything to MLflow.

Run inside the Airflow worker (or locally with MLFLOW_TRACKING_URI set).
"""
from __future__ import annotations

import argparse
import os
from pathlib import Path

import mlflow
import mlflow.sklearn
import pandas as pd
import yaml
from mlflow.models.signature import infer_signature
from sklearn.compose import ColumnTransformer
from sklearn.ensemble import GradientBoostingClassifier
from sklearn.impute import SimpleImputer
from sklearn.metrics import f1_score, precision_score, recall_score, roc_auc_score
from sklearn.model_selection import train_test_split
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import OneHotEncoder, StandardScaler

from data_validation import validate

CONFIG_PATH = Path(__file__).resolve().parent.parent / "configs" / "params.yaml"

COLUMNS = [
    "age", "workclass", "fnlwgt", "education", "education_num",
    "marital_status", "occupation", "relationship", "race", "sex",
    "capital_gain", "capital_loss", "hours_per_week", "native_country", "income",
]
NUM_COLS = ["age", "education_num", "capital_gain", "capital_loss", "hours_per_week"]
CAT_COLS = ["workclass", "education", "marital_status", "occupation",
            "relationship", "race", "sex", "native_country"]


def load_config() -> dict:
    with open(CONFIG_PATH) as f:
        return yaml.safe_load(f)


def load_data(url: str) -> pd.DataFrame:
    df = pd.read_csv(url, header=None, names=COLUMNS, skipinitialspace=True,
                     na_values="?")
    df = df.drop(columns=["fnlwgt"]).dropna()
    df["income"] = df["income"].str.strip()
    return df


def build_pipeline(params: dict) -> Pipeline:
    pre = ColumnTransformer([
        ("num", Pipeline([
            ("imp", SimpleImputer(strategy="median")),
            ("sc", StandardScaler()),
        ]), NUM_COLS),
        ("cat", Pipeline([
            ("imp", SimpleImputer(strategy="most_frequent")),
            ("oh", OneHotEncoder(handle_unknown="ignore")),
        ]), CAT_COLS),
    ])
    clf = GradientBoostingClassifier(**params)
    return Pipeline([("preprocess", pre), ("clf", clf)])


def main(run_name: str | None = None) -> str:
    cfg = load_config()
    mlflow.set_tracking_uri(os.environ.get("MLFLOW_TRACKING_URI",
                                            cfg["mlflow"]["tracking_uri"]))
    mlflow.set_experiment(cfg["model"]["experiment"])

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

    pipe = build_pipeline(cfg["model"]["params"])

    with mlflow.start_run(run_name=run_name) as run:
        mlflow.log_params(cfg["model"]["params"])
        mlflow.log_param("algorithm", cfg["model"]["algorithm"])
        mlflow.log_param("n_train", len(X_tr))
        mlflow.log_param("n_test", len(X_te))

        pipe.fit(X_tr, y_tr)

        pred = pipe.predict(X_te)
        proba = pipe.predict_proba(X_te)[:, 1]
        metrics = {
            "f1": f1_score(y_te, pred),
            "precision": precision_score(y_te, pred),
            "recall": recall_score(y_te, pred),
            "roc_auc": roc_auc_score(y_te, proba),
        }
        mlflow.log_metrics(metrics)
        print(f"[train] metrics: {metrics}")

        signature = infer_signature(X_tr.head(5), pipe.predict(X_tr.head(5)))
        mlflow.sklearn.log_model(
            sk_model=pipe,
            artifact_path="model",
            signature=signature,
            input_example=X_tr.head(2),
            registered_model_name=cfg["model"]["name"],
        )
        print(f"[train] run_id={run.info.run_id}")
        return run.info.run_id


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--run-name", default=None)
    args = parser.parse_args()
    main(args.run_name)
