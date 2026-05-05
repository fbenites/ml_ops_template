-- Runs once on a fresh pgdata volume (Postgres only executes scripts in
-- /docker-entrypoint-initdb.d when the data directory is empty).
-- Gives airflow its own database so its alembic state doesn't collide
-- with mlflow's.
CREATE DATABASE airflow OWNER mlflow;
