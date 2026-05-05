# MLflow + Airflow MLOps Demo (sklearn end-to-end)

A minimal but production-shaped pipeline that demonstrates **continuous training and
deployment** for a tabular classification model (UCI Adult income dataset).
The same pattern scales: swap the model, keep the plumbing.

## What it shows

- **MLflow Tracking** — params, metrics, artifacts, signature, input example
- **MLflow Model Registry** — versioning + alias-based promotion (`@champion` / `@challenger`)
- **Airflow DAG** — `validate -> train -> evaluate -> promote -> smoke_test`
- **FastAPI** serving the latest `champion` from the Registry, with `/predict` + `/health`
- **Docker Compose** — MLflow server (Postgres backend, MinIO artifact store), Airflow,
  FastAPI predictor, all wired together
- **Tests** — data contract test, training smoke test (run in CI before the DAG)

## Quick start

```bash
# 1. Bring everything up
cd docker && docker compose up -d

# 2. Wait ~30s, then trigger the training DAG
#    Airflow UI:  http://localhost:8080  (airflow / airflow)
#    MLflow UI:   http://localhost:5000
#    MinIO:       http://localhost:9001  (minioadmin / minioadmin)
#    Predictor:   http://localhost:8000/docs
#    Dashboard:   http://localhost:8501  (Streamlit — predictions, model history, retrain)

# 3. Predict
curl -X POST http://localhost:8000/predict \
  -H 'Content-Type: application/json' \
  -d '{"age":39,"workclass":"State-gov","education":"Bachelors","education_num":13,
       "marital_status":"Never-married","occupation":"Adm-clerical",
       "relationship":"Not-in-family","race":"White","sex":"Male",
       "capital_gain":2174,"capital_loss":0,"hours_per_week":40,
       "native_country":"United-States"}'
```

## Troubleshooting

**Use `-d`.** Run `docker compose up -d`, not `docker compose up`. The
foreground form attaches a keyboard handler, and pressing **`w`** triggers
docker-compose's Watch feature — which has a known nil-pointer panic when
the compose file declares no `develop.watch` block. The panic only kills
the CLI; your containers keep running. Avoid by detaching.

**See what's actually up:**

```bash
docker compose ps                 # status of every service
docker compose logs -f mlflow     # follow one service's logs
docker compose logs --tail=50     # last 50 lines across all
```

**MLflow log shows `Listening at: 127.0.0.1:5000`?** That means gunicorn
bound only inside the container. The compose file forces `0.0.0.0` via
`GUNICORN_CMD_ARGS=--bind=0.0.0.0:5000`. If you removed it, add it back.

**Airflow login:** `airflow / airflow`. If you see a random password in
`/opt/airflow/standalone_admin_password.txt`, you're running an older
version of the compose file — the current one uses explicit
`scheduler` + `webserver` so the password stays known.

**Dashboard says "Airflow unreachable":** make sure you're on the current
compose file, which sets
`AIRFLOW__API__AUTH_BACKENDS=airflow.api.auth.backend.basic_auth,...`.
Without basic-auth in the backends list, the REST API rejects the
dashboard's `airflow/airflow` credentials.

**No champion yet:** the predictor and dashboard come up before any DAG has
run, so `models:/income-classifier@champion` doesn't resolve. Open Airflow
at :8080, find `ml_pipeline_income`, hit the play button. Then refresh the
dashboard.

**Reset everything:**

```bash
docker compose down -v   # -v also drops volumes (Postgres + MinIO data)
docker compose up -d
```

## Repository layout

```
demo-app/
├── src/
│   ├── train.py            # sklearn pipeline + MLflow logging + signature
│   ├── evaluate.py         # gating metric on a holdout set
│   ├── register.py         # promote to @champion if better than current
│   ├── data_validation.py  # schema + simple drift checks
│   ├── serve.py            # FastAPI loading from Registry
│   ├── prediction_log.py   # Postgres prediction log (used by serve + dashboard)
│   └── dashboard.py        # Streamlit dashboard (predictions, history, retrain)
├── dags/
│   └── ml_pipeline_dag.py  # Airflow DAG orchestrating CT/CD
├── docker/
│   ├── docker-compose.yml
│   ├── Dockerfile.train
│   ├── Dockerfile.serve
│   └── Dockerfile.dashboard
├── tests/
│   ├── test_data.py
│   └── test_train.py
├── configs/
│   └── params.yaml
└── architecture.mermaid    # render in mermaid.live or VS Code preview
```

## CD4ML view

| Stage | Tool | Trigger | Artifact |
|-------|------|---------|----------|
| CI    | pytest + great_expectations-style checks | git push | passing tests |
| CT (continuous training) | Airflow DAG | schedule / data drift / manual | MLflow run |
| CD (continuous delivery) | Registry alias `@champion` | metric gate passes | model URI |
| Serving | FastAPI hot-reload from Registry | new alias | live `/predict` |

## When to dockerize?

**Yes**, dockerize when:
- More than one developer / team uses the pipeline
- You serve the model behind a network boundary (microservice)
- The training environment differs from production (Python/CUDA/glibc versions)
- You need reproducibility for audit (regulated industries)
- You target Kubernetes / managed orchestration

**Not necessary** when:
- It's a single-user research notebook
- You already use a managed end-to-end platform (SageMaker, Vertex, Databricks)
  that handles environments for you
- Cold-start latency on serverless dwarfs container benefits

The decision matrix slide in the deck has the longer version.
