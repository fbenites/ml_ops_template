"""Streamlit dashboard for the income-classifier MLOps demo.

Pages:
  · Predictions    — recent /predict calls with filters and charts
  · Model history  — MLflow runs over time, metric drift, current @champion
  · Retrain        — one-click trigger of the Airflow DAG ml_pipeline_income

Run:  streamlit run src/dashboard.py --server.port 8501
"""
from __future__ import annotations

import os
from datetime import datetime, timedelta, timezone

import mlflow
import pandas as pd
import requests
import streamlit as st
from mlflow.tracking import MlflowClient

from prediction_log import aggregate_by_day, fetch_recent, init_schema

# ---- config -----------------------------------------------------------------
MLFLOW_URI    = os.environ.get("MLFLOW_TRACKING_URI", "http://mlflow:5000")
AIRFLOW_URL   = os.environ.get("AIRFLOW_URL", "http://airflow:8080")
AIRFLOW_USER  = os.environ.get("AIRFLOW_USER", "airflow")
AIRFLOW_PASS  = os.environ.get("AIRFLOW_PASS", "airflow")
DAG_ID        = os.environ.get("DAG_ID", "ml_pipeline_income")
MODEL_NAME    = os.environ.get("MODEL_NAME", "income-classifier")
EXP_NAME      = os.environ.get("EXP_NAME", "income-classification")

mlflow.set_tracking_uri(MLFLOW_URI)
client = MlflowClient()

# Make sure the predictions table exists even if the predictor hasn't started
# yet — otherwise the "Predictions" page errors on first load.
try:
    init_schema()
except Exception as e:
    print(f"[dashboard] init_schema warning (continuing): {e}")

st.set_page_config(page_title="Income classifier — MLOps dashboard",
                   page_icon="🧠", layout="wide")

# ---- top header -------------------------------------------------------------
hcol1, hcol2, hcol3 = st.columns([3, 2, 2])
with hcol1:
    st.title("Income classifier — MLOps dashboard")
    st.caption("Live view over MLflow + Postgres prediction log + Airflow")

# Champion banner
try:
    champ = client.get_model_version_by_alias(MODEL_NAME, "champion")
    champ_run = client.get_run(champ.run_id)
    champ_metric = champ_run.data.metrics.get("f1", float("nan"))
    with hcol2:
        st.metric(label=f"@champion ({MODEL_NAME})",
                  value=f"v{champ.version}",
                  delta=f"f1={champ_metric:.3f}")
except Exception as e:
    with hcol2:
        st.warning(f"No champion yet ({e!s})")

# Live request count
try:
    recent = fetch_recent(limit=10000)
    df_pred = pd.DataFrame(recent)
    today_count = 0
    if not df_pred.empty:
        df_pred["ts"] = pd.to_datetime(df_pred["ts"], utc=True)
        cutoff = pd.Timestamp.now(tz="UTC") - pd.Timedelta(hours=24)
        today_count = int((df_pred["ts"] >= cutoff).sum())
    with hcol3:
        st.metric(label="Predictions (last 24h)", value=today_count)
except Exception as e:
    df_pred = pd.DataFrame()
    with hcol3:
        st.warning(f"Prediction log unreachable: {e!s}")

st.divider()

# ---- pages ------------------------------------------------------------------
page = st.sidebar.radio("Section",
                        ["Predictions", "Model history", "Retrain"],
                        label_visibility="collapsed")

# ============================================================================
if page == "Predictions":
    st.subheader("Recent predictions")
    if df_pred.empty:
        st.info("No predictions logged yet — call POST /predict on :8000.")
    else:
        c1, c2, c3 = st.columns(3)
        with c1:
            versions = ["all"] + sorted(df_pred["model_version"].dropna().unique().tolist())
            v = st.selectbox("Model version", versions)
        with c2:
            window = st.select_slider("Time window",
                                      options=["1h", "6h", "24h", "7d", "30d", "all"],
                                      value="24h")
        with c3:
            sample = st.slider("Rows shown", 10, 500, 50, step=10)

        df = df_pred.copy()
        if v != "all":
            df = df[df["model_version"] == v]
        if window != "all":
            delta = pd.Timedelta(window)
            df = df[df["ts"] >= pd.Timestamp.now(tz="UTC") - delta]

        st.write(f"Matching: **{len(df)}**")
        # Charts
        ccol1, ccol2 = st.columns(2)
        with ccol1:
            st.markdown("**Predictions per hour**")
            if not df.empty:
                hourly = df.set_index("ts").resample("1H").size().rename("count")
                st.bar_chart(hourly)
        with ccol2:
            st.markdown("**Positive rate (income > 50k)**")
            if not df.empty:
                rate = df.set_index("ts")["prediction"].resample("1H").mean().rename("rate")
                st.line_chart(rate)

        st.markdown("**Sample**")
        cols = ["ts", "model_version", "prediction", "proba", "latency_ms"]
        st.dataframe(df.head(sample)[cols], use_container_width=True, hide_index=True)

# ============================================================================
elif page == "Model history":
    st.subheader("MLflow run history")

    try:
        exp = client.get_experiment_by_name(EXP_NAME)
        if exp is None:
            st.info(f"Experiment '{EXP_NAME}' not found yet.")
        else:
            runs = mlflow.search_runs(experiment_ids=[exp.experiment_id],
                                       order_by=["start_time ASC"])
            if runs.empty:
                st.info("No runs yet — trigger a training run from the Retrain tab.")
            else:
                runs["start_time"] = pd.to_datetime(runs["start_time"])
                st.markdown("**Metrics over time**")
                metric_cols = [c for c in runs.columns if c.startswith("metrics.")]
                pick = st.multiselect("Metrics to plot",
                                      metric_cols,
                                      default=[c for c in metric_cols
                                               if c.split(".")[-1] in {"f1", "roc_auc", "precision", "recall"}])
                if pick:
                    plot_df = runs.set_index("start_time")[pick]
                    plot_df.columns = [c.split(".")[-1] for c in pick]
                    st.line_chart(plot_df)

                st.markdown("**All runs**")
                show_cols = ["run_id", "start_time", "status",
                             "metrics.f1", "metrics.roc_auc",
                             "params.n_estimators", "params.max_depth"]
                show_cols = [c for c in show_cols if c in runs.columns]
                st.dataframe(runs[show_cols].sort_values("start_time", ascending=False),
                             use_container_width=True, hide_index=True)
    except Exception as e:
        st.error(f"MLflow unreachable: {e}")

    st.divider()
    st.subheader("Registered versions")
    try:
        versions = client.search_model_versions(f"name='{MODEL_NAME}'")
        rows = []
        for v in sorted(versions, key=lambda v: int(v.version), reverse=True):
            rows.append({
                "version":  v.version,
                "aliases":  ", ".join(v.aliases) if v.aliases else "—",
                "run_id":   v.run_id,
                "created":  datetime.fromtimestamp(v.creation_timestamp / 1000),
                "stage":    getattr(v, "current_stage", "") or "",
                "tags":     "; ".join(f"{k}={vv}" for k, vv in (v.tags or {}).items()),
            })
        if rows:
            st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
        else:
            st.info("No registered versions yet.")
    except Exception as e:
        st.error(f"Registry query failed: {e}")

    # Drift placeholder — production-grade drift would be a separate job
    st.divider()
    st.subheader("Data + concept drift")
    if not df_pred.empty and "proba" in df_pred.columns:
        df = df_pred.dropna(subset=["proba"]).copy()
        if not df.empty:
            df["day"] = df["ts"].dt.date
            agg = df.groupby(["day", "model_version"])["proba"].mean().reset_index()
            piv = agg.pivot(index="day", columns="model_version", values="proba")
            st.markdown("**Mean predicted probability per day, per model version**")
            st.line_chart(piv)
            st.caption("A sustained shift in the mean probability is a soft drift signal — "
                       "verify with a feature-level PSI before alerting.")
    else:
        st.caption("Drift charts will populate once predictions accumulate.")

# ============================================================================
elif page == "Retrain":
    st.subheader("Trigger a retrain")
    st.write("This calls Airflow's REST API to start a new run of "
             f"`{DAG_ID}`. The DAG will validate → train → evaluate → "
             "promote (gated) → reload serving → smoke test.")

    note = st.text_input("Note (becomes a tag on the MLflow run)",
                         value="manual from dashboard")
    if st.button("🔁 Trigger DAG run", type="primary"):
        try:
            r = requests.post(
                f"{AIRFLOW_URL}/api/v1/dags/{DAG_ID}/dagRuns",
                json={"conf": {"note": note}},
                auth=(AIRFLOW_USER, AIRFLOW_PASS),
                timeout=10,
            )
            if r.status_code in (200, 201):
                st.success(f"Triggered: {r.json().get('dag_run_id')}")
            else:
                st.error(f"Airflow returned {r.status_code}: {r.text[:300]}")
        except Exception as e:
            st.error(f"Could not reach Airflow: {e}")

    st.divider()
    st.subheader("Recent DAG runs")
    try:
        r = requests.get(
            f"{AIRFLOW_URL}/api/v1/dags/{DAG_ID}/dagRuns",
            params={"order_by": "-execution_date", "limit": 20},
            auth=(AIRFLOW_USER, AIRFLOW_PASS),
            timeout=10,
        )
        if r.ok:
            runs = r.json().get("dag_runs", [])
            if runs:
                show = [{"dag_run_id": x["dag_run_id"], "state": x["state"],
                         "start": x.get("start_date"), "end": x.get("end_date"),
                         "external_trigger": x.get("external_trigger")} for x in runs]
                st.dataframe(pd.DataFrame(show),
                             use_container_width=True, hide_index=True)
            else:
                st.info("No DAG runs yet.")
        else:
            st.error(f"Airflow API: {r.status_code}")
    except Exception as e:
        st.error(f"Airflow unreachable: {e}")
