"""FastAPI predictor that loads the @champion alias from the MLflow Registry.

The model is loaded at startup. Hot-reload by hitting POST /reload after a new
champion is promoted (or restart the container — k8s rolling deploy).
Every /predict call is logged to Postgres for the dashboard.
"""
from __future__ import annotations

import os
import time
from pathlib import Path
from typing import Optional

import mlflow
import pandas as pd
import yaml
from fastapi import FastAPI, HTTPException
from pydantic import BaseModel, Field

from prediction_log import init_schema, log_prediction

CONFIG_PATH = Path(__file__).resolve().parent.parent / "configs" / "params.yaml"
with open(CONFIG_PATH) as f:
    CFG = yaml.safe_load(f)

MODEL_NAME = CFG["model"]["name"]
ALIAS = CFG["mlflow"]["registry_alias_champion"]
mlflow.set_tracking_uri(os.environ.get("MLFLOW_TRACKING_URI", CFG["mlflow"]["tracking_uri"]))

app = FastAPI(title="Income classifier", version="1.0")
_model = None
_model_version: Optional[str] = None


class IncomeRequest(BaseModel):
    age: int = Field(ge=0, le=120)
    workclass: str
    education: str
    education_num: int
    marital_status: str
    occupation: str
    relationship: str
    race: str
    sex: str
    capital_gain: int
    capital_loss: int
    hours_per_week: int = Field(ge=0, le=168)
    native_country: str


def _load_model() -> None:
    global _model, _model_version
    uri = f"models:/{MODEL_NAME}@{ALIAS}"
    _model = mlflow.pyfunc.load_model(uri)
    # Resolve version for /health
    from mlflow.tracking import MlflowClient
    mv = MlflowClient().get_model_version_by_alias(MODEL_NAME, ALIAS)
    _model_version = mv.version
    print(f"[serve] loaded {uri} (v{_model_version})")


@app.on_event("startup")
def startup() -> None:
    try:
        init_schema()
    except Exception as e:
        print(f"[serve] schema init failed (continuing): {e}")
    try:
        _load_model()
    except Exception as e:  # serve still starts; /health reports unready
        print(f"[serve] startup load failed: {e}")


@app.get("/health")
def health() -> dict:
    return {
        "status": "ok" if _model is not None else "no_model",
        "model": MODEL_NAME,
        "alias": ALIAS,
        "version": _model_version,
    }


@app.post("/reload")
def reload() -> dict:
    _load_model()
    return {"reloaded": True, "version": _model_version}


@app.post("/predict")
def predict(req: IncomeRequest) -> dict:
    if _model is None:
        raise HTTPException(status_code=503, detail="model not loaded")
    t0 = time.perf_counter()
    features = req.model_dump()
    df = pd.DataFrame([features])
    pred = int(_model.predict(df)[0])
    proba: float | None = None
    try:  # not all flavors expose predict_proba; ignore if missing
        impl = _model._model_impl  # pyfunc wrapper
        if hasattr(impl, "predict_proba"):
            proba = float(impl.predict_proba(df)[0, 1])
    except Exception:
        proba = None
    latency_ms = int((time.perf_counter() - t0) * 1000)
    try:
        log_prediction(
            model_name=MODEL_NAME, model_version=_model_version or "?",
            features=features, prediction=pred, proba=proba, latency_ms=latency_ms,
        )
    except Exception as e:
        print(f"[serve] log_prediction failed (continuing): {e}")
    return {
        "income_gt_50k": bool(pred), "proba": proba,
        "model_version": _model_version, "latency_ms": latency_ms,
    }
