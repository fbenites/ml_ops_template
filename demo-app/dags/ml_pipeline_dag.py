"""Airflow DAG: end-to-end continuous training + delivery for the income model.

Flow:  validate_data -> train -> evaluate -> promote (gated) -> smoke_test_serving

Triggers:
- @weekly schedule for retraining on fresh data
- Manual trigger after a code or data change
- (Production) external sensor on data-drift detection upstream
"""
from __future__ import annotations

import json
from datetime import datetime, timedelta

from airflow import DAG
from airflow.operators.python import PythonOperator
from airflow.operators.bash import BashOperator
from airflow.utils.trigger_rule import TriggerRule


DEFAULT_ARGS = {
    "owner": "ml-platform",
    "retries": 2,
    "retry_delay": timedelta(minutes=5),
    "email_on_failure": True,
}


def _validate(**ctx):
    """Pull fresh data and run schema/drift checks."""
    import pandas as pd
    import sys
    sys.path.insert(0, "/opt/airflow/src")
    from data_validation import validate
    from train import COLUMNS, load_data, load_config

    cfg = load_config()
    df = load_data(cfg["data"]["url"])
    validate(df)
    ctx["ti"].xcom_push(key="rows", value=len(df))


def _train(**ctx):
    import sys
    sys.path.insert(0, "/opt/airflow/src")
    from train import main
    run_id = main(run_name=f"airflow-{ctx['ts_nodash']}")
    ctx["ti"].xcom_push(key="run_id", value=run_id)


def _evaluate(**ctx):
    import sys
    sys.path.insert(0, "/opt/airflow/src")
    from evaluate import evaluate
    run_id = ctx["ti"].xcom_pull(task_ids="train", key="run_id")
    decision = evaluate(run_id)
    ctx["ti"].xcom_push(key="decision", value=json.dumps(decision))


def _promote(**ctx):
    import sys
    sys.path.insert(0, "/opt/airflow/src")
    from register import promote
    decision = json.loads(ctx["ti"].xcom_pull(task_ids="evaluate", key="decision"))
    promote(decision)
    ctx["ti"].xcom_push(key="promoted", value=decision["promote"])


def _reload_serving(**ctx):
    import requests
    promoted = ctx["ti"].xcom_pull(task_ids="promote", key="promoted")
    if not promoted:
        print("[reload] no promotion; skipping serving reload")
        return
    r = requests.post("http://predictor:8000/reload", timeout=10)
    r.raise_for_status()
    print(f"[reload] {r.json()}")


def _smoke_test(**ctx):
    import requests
    sample = {
        "age": 39, "workclass": "State-gov", "education": "Bachelors",
        "education_num": 13, "marital_status": "Never-married",
        "occupation": "Adm-clerical", "relationship": "Not-in-family",
        "race": "White", "sex": "Male", "capital_gain": 2174,
        "capital_loss": 0, "hours_per_week": 40,
        "native_country": "United-States",
    }
    r = requests.post("http://predictor:8000/predict", json=sample, timeout=10)
    r.raise_for_status()
    print(f"[smoke] {r.json()}")


with DAG(
    dag_id="ml_pipeline_income",
    description="MLflow + Airflow continuous training & delivery for income model",
    default_args=DEFAULT_ARGS,
    start_date=datetime(2026, 1, 1),
    schedule="@weekly",
    catchup=False,
    tags=["mlops", "mlflow", "demo"],
) as dag:

    validate_data = PythonOperator(task_id="validate_data", python_callable=_validate)
    train = PythonOperator(task_id="train", python_callable=_train)
    evaluate = PythonOperator(task_id="evaluate", python_callable=_evaluate)
    promote = PythonOperator(task_id="promote", python_callable=_promote)
    reload_serving = PythonOperator(
        task_id="reload_serving", python_callable=_reload_serving,
        trigger_rule=TriggerRule.NONE_FAILED,
    )
    smoke_test = PythonOperator(task_id="smoke_test", python_callable=_smoke_test)

    notify = BashOperator(
        task_id="notify",
        bash_command='echo "ML pipeline finished for {{ ds }}"',
        trigger_rule=TriggerRule.ALL_DONE,
    )

    validate_data >> train >> evaluate >> promote >> reload_serving >> smoke_test >> notify
