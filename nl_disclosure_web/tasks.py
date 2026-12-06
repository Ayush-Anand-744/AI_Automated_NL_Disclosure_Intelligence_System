from __future__ import annotations

import json
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path
from typing import Iterable

from sqlalchemy import select

from backup_downloaders import run_backup_download
from config import DEFAULT_BASE_PATH, DEFAULT_OUTPUT_PATH
from db import SessionLocal
from models import Job, JobItem
from nl_registry import NL_REGISTRY, SUPPORTED_NLS
from nl_runner import run_nl_job


def _update_job_status(job: Job, status: str, error: str | None = None) -> None:
    job.status = status
    job.updated_at = datetime.utcnow()
    if error:
        job.error_message = error


def _safe_path(path_value: str | None, fallback: Path) -> Path:
    if path_value:
        return Path(path_value)
    return Path(fallback)


def _iter_targets(scope: str, selected_nl: str | None) -> Iterable[str]:
    if scope == "ALL NLs":
        return SUPPORTED_NLS
    if selected_nl and selected_nl in NL_REGISTRY:
        return [selected_nl]
    return []


def run_extract_job(job_id: int) -> None:
    with SessionLocal() as session:
        job = session.get(Job, job_id)
        if not job:
            return
        _update_job_status(job, "running")
        session.commit()

    with SessionLocal() as session:
        job = session.get(Job, job_id)
        if not job:
            return

        targets = list(_iter_targets(job.scope, job.selected_nl))
        if not targets:
            _update_job_status(job, "failed", "No supported NLs selected")
            session.commit()
            return

        workspace_root = Path(__file__).resolve().parents[1]
        base_path = _safe_path(job.base_path, DEFAULT_BASE_PATH)
        output_path = _safe_path(job.output_path, DEFAULT_OUTPUT_PATH)

        item_map = {}
        for nl_code in targets:
            item = JobItem(job_id=job.id, nl_code=nl_code, status="running")
            session.add(item)
            session.commit()
            item_map[nl_code] = item.id

        def _runner(nl_code: str):
            return run_nl_job(
                nl_code=nl_code,
                fy=job.fiscal_year,
                quarter=job.quarter,
                base_path=base_path,
                output_root=output_path,
                workspace_root=workspace_root,
            )

        with ThreadPoolExecutor(max_workers=min(6, len(targets))) as pool:
            future_map = {pool.submit(_runner, nl): nl for nl in targets}
            for fut in as_completed(future_map):
                nl_code = future_map[fut]
                item_id = item_map[nl_code]
                item = session.get(JobItem, item_id)
                try:
                    result = fut.result()
                    item.status = "success" if result.get("status") == "OK" else "empty"
                    item.output_path = result.get("output_path")
                    item.details_json = json.dumps(result.get("details"), default=str)
                except Exception as exc:
                    item.status = "failed"
                    item.error_message = str(exc)
                session.commit()

        job_status = "completed"
        failed_items = session.execute(
            select(JobItem).where(JobItem.job_id == job.id, JobItem.status == "failed")
        ).scalars().first()
        if failed_items:
            job_status = "completed_with_errors"

        _update_job_status(job, job_status)
        session.commit()


def run_backup_job(job_id: int, extractor_key: str, year: str, quarters: list[str], output_root: Path) -> None:
    with SessionLocal() as session:
        job = session.get(Job, job_id)
        if not job:
            return
        _update_job_status(job, "running")
        session.commit()

    with SessionLocal() as session:
        job = session.get(Job, job_id)
        if not job:
            return

        workspace_root = Path(__file__).resolve().parents[1]
        item = JobItem(job_id=job.id, nl_code=f"backup:{extractor_key}", status="running")
        session.add(item)
        session.commit()

        try:
            result = run_backup_download(
                extractor_key=extractor_key,
                year=year,
                quarters=quarters,
                output_root=output_root,
                workspace_root=workspace_root,
                use_selenium=True,
            )
            item.status = "success"
            item.details_json = json.dumps(result, default=str)
        except Exception as exc:
            item.status = "failed"
            item.error_message = str(exc)
        session.commit()

        final_status = "completed"
        if item.status == "failed":
            final_status = "failed"
        _update_job_status(job, final_status)
        session.commit()


def launch_extract_job(job_id: int) -> None:
    thread = threading.Thread(target=run_extract_job, args=(job_id,), daemon=True)
    thread.start()


def launch_backup_job(job_id: int, extractor_key: str, year: str, quarters: list[str], output_root: Path) -> None:
    thread = threading.Thread(
        target=run_backup_job,
        args=(job_id, extractor_key, year, quarters, output_root),
        daemon=True,
    )
    thread.start()
