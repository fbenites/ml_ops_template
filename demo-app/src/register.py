"""Promote the latest registered version to the @champion alias if the gate passes.

Uses MLflow's alias-based promotion (the modern replacement for stages
like Staging/Production, which MLflow 2.x deprecated).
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


def latest_version_for_run(client: MlflowClient, name: str, run_id: str) -> str:
    versions = client.search_model_versions(f"name='{name}'")
    for v in sorted(versions, key=lambda v: int(v.version), reverse=True):
        if v.run_id == run_id:
            return v.version
    raise RuntimeError(f"No model version registered for run {run_id}")


def promote(decision: dict) -> None:
    cfg = load_config()
    mlflow.set_tracking_uri(os.environ.get("MLFLOW_TRACKING_URI",
                                            cfg["mlflow"]["tracking_uri"]))
    client = MlflowClient()

    name = cfg["model"]["name"]
    champ = cfg["mlflow"]["registry_alias_champion"]
    chal = cfg["mlflow"]["registry_alias_challenger"]

    version = latest_version_for_run(client, name, decision["run_id"])
    # Always tag the new version as challenger
    client.set_registered_model_alias(name, chal, version)
    print(f"[register] tagged v{version} as @{chal}")

    if decision["promote"]:
        client.set_registered_model_alias(name, champ, version)
        client.set_model_version_tag(name, version, "promoted_metric",
                                      str(decision["candidate_score"]))
        print(f"[register] promoted v{version} to @{champ}")
    else:
        print("[register] gate not passed; champion unchanged")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--decision", required=True,
                        help="Path to decision.json from evaluate.py")
    args = parser.parse_args()
    promote(json.loads(Path(args.decision).read_text()))
