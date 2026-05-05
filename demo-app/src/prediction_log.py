"""Prediction logging to Postgres.

Used by serve.py to record every /predict call, and by dashboard.py to read
the history. The schema is intentionally narrow — features as JSON to avoid
schema migrations when the model adds/removes inputs.
"""
from __future__ import annotations

import json
import os
from contextlib import contextmanager
from datetime import datetime, timezone
from typing import Any

import psycopg2
from psycopg2.extras import RealDictCursor

DB_DSN = os.environ.get(
    "PREDICTIONS_DSN",
    "postgresql://mlflow:mlflow@postgres/mlflow",
)

_INIT_SQL = """
CREATE TABLE IF NOT EXISTS predictions (
    id            BIGSERIAL PRIMARY KEY,
    ts            TIMESTAMPTZ NOT NULL DEFAULT now(),
    model_name    TEXT        NOT NULL,
    model_version TEXT        NOT NULL,
    features      JSONB       NOT NULL,
    prediction    INTEGER     NOT NULL,
    proba         DOUBLE PRECISION,
    latency_ms    INTEGER
);
CREATE INDEX IF NOT EXISTS predictions_ts_idx       ON predictions (ts);
CREATE INDEX IF NOT EXISTS predictions_version_idx  ON predictions (model_version);
"""


@contextmanager
def _conn():
    c = psycopg2.connect(DB_DSN)
    try:
        yield c
        c.commit()
    finally:
        c.close()


def init_schema() -> None:
    with _conn() as c, c.cursor() as cur:
        cur.execute(_INIT_SQL)


def log_prediction(
    *,
    model_name: str,
    model_version: str,
    features: dict[str, Any],
    prediction: int,
    proba: float | None = None,
    latency_ms: int | None = None,
) -> None:
    with _conn() as c, c.cursor() as cur:
        cur.execute(
            """
            INSERT INTO predictions
                (model_name, model_version, features, prediction, proba, latency_ms)
            VALUES (%s, %s, %s::jsonb, %s, %s, %s)
            """,
            (model_name, model_version, json.dumps(features), prediction, proba, latency_ms),
        )


def fetch_recent(limit: int = 200) -> list[dict[str, Any]]:
    with _conn() as c, c.cursor(cursor_factory=RealDictCursor) as cur:
        cur.execute(
            "SELECT * FROM predictions ORDER BY ts DESC LIMIT %s", (limit,)
        )
        return [dict(r) for r in cur.fetchall()]


def aggregate_by_day(days: int = 30) -> list[dict[str, Any]]:
    with _conn() as c, c.cursor(cursor_factory=RealDictCursor) as cur:
        cur.execute(
            """
            SELECT date_trunc('day', ts) AS day,
                   model_version,
                   COUNT(*)             AS n,
                   AVG(prediction::int) AS positive_rate,
                   AVG(proba)           AS avg_proba
            FROM predictions
            WHERE ts >= now() - INTERVAL '%s days'
            GROUP BY day, model_version
            ORDER BY day
            """ % int(days),
        )
        return [dict(r) for r in cur.fetchall()]
