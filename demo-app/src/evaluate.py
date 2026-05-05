"""Decide whether the latest run beats the current champion.

Reads the run_id, loads the latest registered model version, fetches the
champion's metric (if any), and emits a decision dict that `register.py`
consumes.
"""
from __future__ import annotations

import argparse
import json
import os
from pathlib import Path

import mlflow
import yaml
from mlflow.tracking import MlflowClient

CONFIG_PATH = Path(__file__).resolve().parent.parent / "configs" / "params.yaml"


def load_config() -> dict:
    with open(CONFIG_PATH) as f:
        return yaml.safe_load(f)


def evaluate(run_id: str) -> dict:
    cfg = load_config()
    mlflow.set_tracking_uri(os.environ.get("MLFLOW_TRACKING_URI",
                                            cfg["mlflow"]["tracking_uri"]))
    client = MlflowClient()

    metric = cfg["evaluation"]["primary_metric"]
    candidate_run = client.get_run(run_id)
    candidate_score = candidate_run.data.metrics[metric]

    # Find current champion (if any)
    name = cfg["model"]["name"]
    champion_alias = cfg["mlflow"]["registry_alias_champion"]
    try:
        champion = client.get_model_version_by_alias(name, champion_alias)
        champ_run = client.get_run(champion.run_id)
        champion_score = champ_run.data.metrics.get(metric, 0.0)
    except Exception:
        champion = None
        champion_score = 0.0

    min_acc = cfg["evaluation"]["min_acceptable"]
    margin = cfg["evaluation"]["beat_champion_by"]

    passes_floor = candidate_score >= min_acc
    beats_champion = candidate_score >= champion_score + margin

    decision = {
        "run_id": run_id,
        "metric": metric,
        "candidate_score": candidate_score,
        "champion_score": champion_score,
        "passes_floor": passes_floor,
        "beats_champion": beats_champion,
        "promote": passes_floor and beats_champion,
    }
    print(f"[evaluate] {decision}")
    return decision


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--run-id", required=True)
    parser.add_argument("--out", default="/tmp/decision.json")
    args = parser.parse_args()
    decision = evaluate(args.run_id)
    Path(args.out).write_text(json.dumps(decision))
