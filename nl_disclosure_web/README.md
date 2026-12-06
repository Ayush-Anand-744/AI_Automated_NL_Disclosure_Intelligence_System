# NL Disclosure Intelligence (Flask)

Production-ready Flask + HTML/CSS/JS stack with PostgreSQL job storage. Suitable for Render or PythonAnywhere.
This replaces the earlier Streamlit UI as the primary interface.

## Quick Start (Local)
```bash
python -m venv .venv
.\.venv\Scripts\activate
pip install -r nl_disclosure_web/requirements.txt
set DATABASE_URL=postgresql+psycopg2://user:password@localhost:5432/nl_disclosure
alembic -c nl_disclosure_web/alembic.ini upgrade head
python nl_disclosure_web/app.py
```

Open http://127.0.0.1:5000

## Environment Variables
- `DATABASE_URL` (required for production)
- `SECRET_KEY`

Copy [.env.example](nl_disclosure_web/.env.example) to `.env` for local runs.

## Data Paths
The UI defaults to `downloaders-main/outputs` and can be overridden in the UI.

## Render Deployment
1) Create a new Render Web Service
2) Set build command: `pip install -r nl_disclosure_web/requirements.txt`
3) Set start command: `gunicorn nl_disclosure_web.app:app`
4) Add `DATABASE_URL` in Render environment variables

## PythonAnywhere Deployment
1) Create a new Flask web app
2) Set WSGI to `nl_disclosure_web.app:app`
3) Install requirements from `nl_disclosure_web/requirements.txt`
4) Configure `DATABASE_URL`

## Alembic Migrations
Initialize the database schema using Alembic:
```bash
alembic -c nl_disclosure_web/alembic.ini upgrade head
```

## Download Endpoint
Download a consolidated Excel directly from the API:
```
GET /api/job-items/<item_id>/download
```

## SQL Server Support (Optional)
Use `DATABASE_URL` with the mssql+pyodbc driver (install `pyodbc` and SQL Server ODBC drivers).
Example:
```
DATABASE_URL=mssql+pyodbc://user:pass@host:1433/db?driver=ODBC+Driver+18+for+SQL+Server
```
