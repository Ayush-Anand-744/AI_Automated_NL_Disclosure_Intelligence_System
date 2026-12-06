from __future__ import annotations

import json
import os
import signal
import sys
from pathlib import Path

from dotenv import load_dotenv
load_dotenv()

from flask import Flask, jsonify, render_template, request, send_file

from backup_downloaders import EXTRACTOR_REGISTRY
from config import DEFAULT_BASE_PATH, DEFAULT_OUTPUT_PATH, DEFAULT_FISCAL_YEARS, DEFAULT_QUARTERS, SECRET_KEY
from db import SessionLocal
from models import Job, JobItem
from nl_registry import ALL_NLS, NL_REGISTRY, SUPPORTED_NLS
from tasks import launch_backup_job, launch_extract_job


app = Flask(__name__)
app.config["SECRET_KEY"] = SECRET_KEY


def _scan_fy_folders(base_path: Path) -> list[str]:
    if not base_path.exists():
        return []
    folders = [p.name for p in base_path.iterdir() if p.is_dir() and p.name.upper().startswith("FY")]
    if not folders:
        return []
    return sorted(folders, reverse=True)


def _job_to_dict(job: Job) -> dict:
    return {
        "id": job.id,
        "kind": job.kind,
        "status": job.status,
        "fiscal_year": job.fiscal_year,
        "quarter": job.quarter,
        "scope": job.scope,
        "selected_nl": job.selected_nl,
        "base_path": job.base_path,
        "output_path": job.output_path,
        "error_message": job.error_message,
        "created_at": job.created_at.isoformat() if job.created_at else None,
        "updated_at": job.updated_at.isoformat() if job.updated_at else None,
    }


def _item_to_dict(item: JobItem) -> dict:
    return {
        "id": item.id,
        "nl_code": item.nl_code,
        "status": item.status,
        "output_path": item.output_path,
        "details_json": item.details_json,
        "error_message": item.error_message,
    }


@app.get("/")
def index():
    supported_labels = {nl: "ready" for nl in NL_REGISTRY.keys()}
    fy_options = _scan_fy_folders(DEFAULT_BASE_PATH) or DEFAULT_FISCAL_YEARS
    return render_template(
        "index.html",
        fiscal_years=fy_options,
        quarters=DEFAULT_QUARTERS,
        all_nls=ALL_NLS,
        supported_labels=supported_labels,
        default_base_path=str(DEFAULT_BASE_PATH),
        default_output_path=str(DEFAULT_OUTPUT_PATH),
        extractors=sorted(EXTRACTOR_REGISTRY.keys()),
    )


@app.post("/api/jobs")
def create_job():
    payload = request.get_json(force=True) or {}
    fy = payload.get("fiscal_year")
    quarter = payload.get("quarter")
    scope = payload.get("scope")
    selected_nl = payload.get("selected_nl")
    base_path = payload.get("base_path")
    output_path = payload.get("output_path")

    if not fy or not quarter or not scope:
        return jsonify({"error": "Missing required fields"}), 400

    with SessionLocal() as session:
        job = Job(
            kind="extract",
            status="queued",
            fiscal_year=fy,
            quarter=quarter,
            scope=scope,
            selected_nl=selected_nl,
            base_path=base_path,
            output_path=output_path,
        )
        session.add(job)
        session.commit()
        session.refresh(job)

    launch_extract_job(job.id)
    return jsonify({"job_id": job.id})


@app.post("/api/backup")
def backup_job():
    payload = request.get_json(force=True) or {}
    extractor_key = payload.get("extractor_key")
    year = payload.get("year")
    quarters = payload.get("quarters") or []
    output_root = payload.get("output_root")

    if not extractor_key or not year or not quarters:
        return jsonify({"error": "Missing required fields"}), 400

    output_root = Path(output_root or DEFAULT_OUTPUT_PATH / "_backup_downloads")

    with SessionLocal() as session:
        job = Job(
            kind="backup",
            status="queued",
            fiscal_year=year,
            quarter=",".join(quarters),
            scope="backup",
            selected_nl=extractor_key,
            base_path=str(DEFAULT_BASE_PATH),
            output_path=str(output_root),
        )
        session.add(job)
        session.commit()
        session.refresh(job)

    launch_backup_job(job.id, extractor_key, year, quarters, output_root)
    return jsonify({"job_id": job.id})


@app.get("/api/jobs/<int:job_id>")
def job_status(job_id: int):
    with SessionLocal() as session:
        job = session.get(Job, job_id)
        if not job:
            return jsonify({"error": "Not found"}), 404
        items = session.query(JobItem).filter(JobItem.job_id == job_id).all()

    return jsonify({
        "job": _job_to_dict(job),
        "items": [_item_to_dict(item) for item in items],
    })


@app.get("/api/job-items/<int:item_id>/download")
def download_job_item(item_id: int):
    with SessionLocal() as session:
        item = session.get(JobItem, item_id)
        if not item or not item.output_path:
            return jsonify({"error": "Not found"}), 404

    file_path = Path(item.output_path)
    if not file_path.exists() or not file_path.is_file():
        return jsonify({"error": "File not available"}), 404

    return send_file(file_path, as_attachment=True, download_name=file_path.name)


@app.get("/api/jobs")
def list_jobs():
    with SessionLocal() as session:
        jobs = session.query(Job).order_by(Job.id.desc()).limit(20).all()
    return jsonify([_job_to_dict(job) for job in jobs])


@app.get("/api/fy-options")
def fy_options():
    base_path = request.args.get("base_path")
    base = Path(base_path) if base_path else DEFAULT_BASE_PATH
    options = _scan_fy_folders(base)
    return jsonify({"options": options or DEFAULT_FISCAL_YEARS})


if __name__ == "__main__":
    import multiprocessing as mp

    def _handle_exit(_signum, _frame):
        raise SystemExit(0)

    signal.signal(signal.SIGINT, _handle_exit)
    signal.signal(signal.SIGTERM, _handle_exit)

    mp.freeze_support()
    debug = os.getenv("FLASK_DEBUG") == "1"
    app.run(debug=debug, use_reloader=False, host='0.0.0.0', port=5001)
