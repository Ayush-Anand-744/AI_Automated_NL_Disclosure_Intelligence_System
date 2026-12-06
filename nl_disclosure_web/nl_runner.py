from __future__ import annotations

import importlib.util
import io
import os
import shutil
from concurrent.futures import ProcessPoolExecutor, ThreadPoolExecutor, as_completed
from concurrent.futures.process import BrokenProcessPool
import glob
from pathlib import Path
from typing import Any
import pypdf

from nl_registry import NL_REGISTRY


def _load_module(module_path: Path, module_name: str):
    spec = importlib.util.spec_from_file_location(module_name, str(module_path))
    if not spec or not spec.loader:
        raise ImportError(f"Could not load module: {module_path}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def _safe_link(src: Path, dest: Path) -> None:
    if dest.exists():
        return
    dest.parent.mkdir(parents=True, exist_ok=True)
    try:
        os.link(str(src), str(dest))
    except Exception:
        shutil.copy2(str(src), str(dest))


def _link_pdfs(src_dir: Path, dest_dir: Path) -> int:
    if not src_dir.exists():
        return 0
    dest_dir.mkdir(parents=True, exist_ok=True)
    count = 0
    for pdf in sorted(src_dir.glob("*.pdf")):
        _safe_link(pdf, dest_dir / pdf.name)
        count += 1
    return count


def _slice_and_stage_pdf(src: Path, dest: Path, nl_code: str) -> None:
    if dest.exists():
        return
    dest.parent.mkdir(parents=True, exist_ok=True)
    try:
        num_part = "".join(filter(str.isdigit, nl_code))
        keywords = [
            nl_code.upper(),
            f"NL{num_part}",
            f"NL-{num_part}",
            f"SCHEDULE{num_part}",
            f"SCHEDULE-{num_part}"
        ]
        reader = pypdf.PdfReader(src)
        writer = pypdf.PdfWriter()
        matched_pages = []
        for idx, page in enumerate(reader.pages):
            text = page.extract_text() or ""
            text_clean = text.replace(" ", "").replace("-", "").upper()
            if any(kw.replace(" ", "").replace("-", "").upper() in text_clean for kw in keywords):
                matched_pages.append(idx)
        if not matched_pages:
            matched_pages = list(range(len(reader.pages)))
        for idx in matched_pages:
            writer.add_page(reader.pages[idx])
        with open(dest, "wb") as f:
            writer.write(f)
    except Exception:
        try:
            os.link(str(src), str(dest))
        except Exception:
            shutil.copy2(str(src), str(dest))


def _slice_and_link_pdfs(src_dir: Path, dest_dir: Path, nl_code: str) -> int:
    if not src_dir.exists():
        return 0
    dest_dir.mkdir(parents=True, exist_ok=True)
    count = 0
    for pdf in sorted(src_dir.glob("*.pdf")):
        _slice_and_stage_pdf(pdf, dest_dir / pdf.name, nl_code)
        count += 1
    return count


def _resolve_fy_folder(base_path: Path, fy: str) -> str:
    candidate = str(fy)
    if (base_path / candidate).exists():
        return candidate
    if candidate.upper().startswith("FY") and len(candidate) >= 6:
        short = f"FY{candidate[-2:]}"
        if (base_path / short).exists():
            return short
    return candidate


def ensure_staging(nl_code: str, fy: str, quarter: str, base_path: Path, staging_root: Path) -> Path:
    info = NL_REGISTRY[nl_code]
    direct_folder = info["direct_folder"]
    consolidated_folder = info["consolidated_folder"]

    source_fy = _resolve_fy_folder(base_path, fy)
    source_q_path = base_path / source_fy / quarter
    staging_base = staging_root / nl_code
    staging_q_path = staging_base / source_fy / quarter

    staging_q_path.mkdir(parents=True, exist_ok=True)

    _link_pdfs(source_q_path / direct_folder, staging_q_path / direct_folder)
    _slice_and_link_pdfs(source_q_path / "Consolidated", staging_q_path / consolidated_folder, nl_code)

    return staging_base


def _fy_to_year(fy: str) -> int:
    return int(str(fy).replace("FY", ""))


def _standard_output_path(output_root: Path, nl_code: str, fy: str, quarter: str) -> Path:
    return output_root / f"{nl_code}_Consolidated_{quarter}_{fy}.xlsx"


def _parallel_workers() -> int:
    configured = os.getenv("NL_WORKERS")
    if configured:
        try:
            value = int(configured)
            if value > 0:
                return value
        except Exception:
            pass
    count = (os.cpu_count() or 2) - 1
    if os.name == "nt" and USE_PROCESS_POOL:
        return max(1, min(count, 4))
    return max(1, min(count, 8))


def _direct_has_min_pdfs(direct_dir: Path, min_count: int = 34) -> bool:
    try:
        return direct_dir.exists() and len(list(direct_dir.glob("*.pdf"))) >= min_count
    except Exception:
        return False


FAST_MODE = os.getenv("NL_FAST_MODE", "0") == "1"
USE_PROCESS_POOL = os.getenv("NL_USE_PROCESS_POOL", "0" if os.name == "nt" else "1") == "1"


def _pool_executor():
    if os.name == "nt" and not USE_PROCESS_POOL:
        return ThreadPoolExecutor
    return ProcessPoolExecutor


def _latest_pdf_mtime(paths: list[Path]) -> float | None:
    mtimes = []
    for folder in paths:
        if not folder.exists():
            continue
        for pdf in folder.glob("*.pdf"):
            try:
                mtimes.append(pdf.stat().st_mtime)
            except OSError:
                continue
    return max(mtimes) if mtimes else None


def _is_output_fresh(output_path: Path, input_folders: list[Path]) -> bool:
    if not output_path.exists():
        return False
    latest_input = _latest_pdf_mtime(input_folders)
    if latest_input is None:
        return False
    return output_path.stat().st_mtime >= latest_input


def _nl12_worker(module_path: str, scan_dict: dict) -> dict:
    module = _load_module(Path(module_path), "nl12_worker")
    scan = module.NL12ScanResult(**scan_dict)
    pdf_bytes = Path(scan.pdf_path).read_bytes()
    current_date, prev_date, _ = module._build_dates_for_scan(scan)
    nl12_data = module.extract_nl12_from_pdf(pdf_bytes, current_date, prev_date, scan.company_key)
    record = module._result_to_pipeline_record(scan, nl12_data)
    return {"scan": scan_dict, "record": record}


def _nl16_worker(module_path: str, scan_dict: dict) -> dict:
    module = _load_module(Path(module_path), "nl16_worker")
    scan = module.NL16ScanResult(**scan_dict)
    pdf_bytes = Path(scan.pdf_path).read_bytes()
    current_date, prev_date, _ = module._build_dates_for_scan(scan)
    nl16_data = module.extract_nl16_from_pdf(
        pdf_bytes, current_date, prev_date, scan.company_key, Path(scan.pdf_path).name
    )
    record = module._result_to_pipeline_record(scan, nl16_data)
    return {"scan": scan_dict, "record": record}


def _run_nl12_parallel(module, module_path: Path, config: dict, output_path: Path, force: bool = False) -> dict[str, Any]:
    scan_results = module.scan_nl12_pipeline(config)
    log_data = module.load_processed_log(config["processed_log_path"])
    to_process, cached_results = module.reconstruct_results_from_log(scan_results, log_data, force=force, force_company=None)

    results = []
    errors = []
    stats = {
        "files_found": len(scan_results),
        "files_to_process": len(to_process),
        "files_processed": 0,
        "files_succeeded": 0,
        "files_failed": 0,
    }

    scan_dicts = [r.__dict__ for r in to_process]
    if scan_dicts:
        executor_cls = _pool_executor()
        with executor_cls(max_workers=_parallel_workers()) as pool:
            futures = [pool.submit(_nl12_worker, str(module_path), d) for d in scan_dicts]
            for fut in as_completed(futures):
                stats["files_processed"] += 1
                try:
                    payload = fut.result()
                    record = payload["record"]
                    scan = module.NL12ScanResult(**payload["scan"])
                    results.append(record)
                    stats["files_succeeded"] += 1
                    module.update_processed_log(log_data, scan, record=record)
                except Exception as exc:
                    stats["files_failed"] += 1
                    errors.append(str(exc))

    module.save_processed_log(config["processed_log_path"], log_data)

    manifest_csv_path = config.get("manifest_csv_path")
    if manifest_csv_path:
        try:
            module.generate_nl12_manifest(config.get("base_path", ""), manifest_csv_path)
        except Exception:
            pass

    all_results = cached_results + results
    if all_results:
        consolidated = module.build_consolidated_nl12_excel(all_results)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        output_path.write_bytes(consolidated.getvalue())
        if not FAST_MODE:
            report_path = str(output_path.with_name("validation_report.csv"))
            issues = module.run_nl12_validations(all_results)
            module.write_nl12_validation_report_csv(issues, report_path)
            module.append_nl12_validation_sheets_from_csv(str(output_path), report_path, stats=stats)

            zip_path = output_path.with_name(output_path.stem + "_individual.zip")
            with module.zipfile.ZipFile(zip_path, "w", module.zipfile.ZIP_DEFLATED) as zf:
                for r in all_results:
                    one = module.build_single_nl12_excel(
                        r["nl12_data"], r["company_name"], r["company_code"], r["quarter"],
                        r["current_date"], r["prev_date"], r["year"], r["year_info"],
                        r["sector"], r["industry_competitors"], r["gi_companies_type"],
                    )
                    zf.writestr(f"NL12_{r['company_name']}_{r['quarter']}_{r['year']}.xlsx", one.getvalue())

    return {"stats": stats, "errors": errors, "results": all_results}


def _run_nl16_parallel(module, module_path: Path, config: dict, output_path: Path, force: bool = False) -> dict[str, Any]:
    scan_results = module.scan_nl16_pipeline(config)
    log_data = module.load_processed_log(config["processed_log_path"])
    to_process, cached_results = module.reconstruct_results_from_log(scan_results, log_data, force=force, force_company=None)

    results = []
    errors = []
    stats = {
        "files_found": len(scan_results),
        "files_to_process": len(to_process),
        "files_processed": 0,
        "files_succeeded": 0,
        "files_failed": 0,
    }

    scan_dicts = [r.__dict__ for r in to_process]
    if scan_dicts:
        executor_cls = _pool_executor()
        with executor_cls(max_workers=_parallel_workers()) as pool:
            futures = [pool.submit(_nl16_worker, str(module_path), d) for d in scan_dicts]
            for fut in as_completed(futures):
                stats["files_processed"] += 1
                try:
                    payload = fut.result()
                    record = payload["record"]
                    scan = module.NL16ScanResult(**payload["scan"])
                    results.append(record)
                    stats["files_succeeded"] += 1
                    module.update_processed_log(log_data, scan, record=record)
                except Exception as exc:
                    stats["files_failed"] += 1
                    errors.append(str(exc))

    all_results = cached_results + results
    coalesced_results = module._coalesce_results_by_company(all_results)
    module.save_processed_log(config["processed_log_path"], log_data)

    manifest_csv_path = config.get("manifest_csv_path")
    if manifest_csv_path:
        try:
            module.generate_nl16_manifest(config.get("base_path", ""), manifest_csv_path)
        except Exception:
            pass

    if coalesced_results:
        consolidated = module.build_consolidated_nl16_excel(coalesced_results)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        output_path.write_bytes(consolidated.getvalue())
        if not FAST_MODE:
            report_path = str(output_path.with_name("validation_report.csv"))
            issues = module.run_nl16_validations(coalesced_results)
            module.write_nl16_validation_report_csv(issues, report_path)
            module.append_nl16_validation_sheets(str(output_path), issues, stats=stats)

            zip_path = output_path.with_name(output_path.stem + "_individual.zip")
            with module.zipfile.ZipFile(zip_path, "w", module.zipfile.ZIP_DEFLATED) as zf:
                for r in coalesced_results:
                    one = module.build_single_nl16_excel(r)
                    zf.writestr(f"NL16_{r['company_name']}_{r['quarter']}_{r['year']}.xlsx", one.getvalue())

    return {"stats": stats, "errors": errors, "results": coalesced_results}


def _nl17_worker(module_path: str, pdf_path: str, quarter: str, year: int, year_info: str) -> dict:
    module = _load_module(Path(module_path), "nl17_worker")
    pdf_bytes = Path(pdf_path).read_bytes()
    fname = Path(pdf_path).name
    company_key = module.detect_company(fname, pdf_bytes, pdf_path)
    meta = module.extract_nl17_meta(pdf_bytes, filename=fname, company_key=company_key)
    eff_quarter, eff_year, eff_year_info = module._resolve_period_values(
        quarter=quarter, year=year, year_info=year_info, input_folder=pdf_path, meta=meta
    )
    current_date, prev_date = module._build_current_prev_dates(eff_quarter, eff_year)
    data = module.extract_nl17_from_pdf(
        pdf_bytes, current_date, prev_date, company_key=company_key, filename=fname
    )
    cname, ccode, sector, ind_comp, gi_type = module.get_company_meta(company_key)
    return {
        "filename": fname,
        "company_key": company_key,
        "company_name": cname,
        "company_code": ccode,
        "quarter": eff_quarter,
        "year": eff_year,
        "year_info": eff_year_info,
        "current_date": current_date,
        "prev_date": prev_date,
        "sector": sector,
        "industry_competitors": ind_comp,
        "gi_companies_type": gi_type,
        "nl17_data": data,
    }


def _run_nl17_parallel(module, module_path: Path, input_folder: str, output_folder: str, quarter: str, year: int, year_info: str) -> dict[str, Any]:
    pdf_files = sorted(glob.glob(os.path.join(input_folder, "**", "*.pdf"), recursive=True))
    results = []
    errors = []
    if pdf_files:
        executor_cls = _pool_executor()
        with executor_cls(max_workers=_parallel_workers()) as pool:
            futures = [pool.submit(_nl17_worker, str(module_path), p, quarter, year, year_info) for p in pdf_files]
            for fut in as_completed(futures):
                try:
                    results.append(fut.result())
                except Exception as exc:
                    errors.append(str(exc))

    results = module._coalesce_results_by_company(results)
    if results:
        consolidated_buf = module.build_consolidated_nl17_excel(results)
        consolidated_name = f"NL17_Consolidated_{quarter}_{year}.xlsx"
        saved_path = module.auto_save_file(io.BytesIO(consolidated_buf.getvalue()), consolidated_name, output_folder)
        if not FAST_MODE:
            issues = module.run_nl17_validations(results)
            report_csv = str(Path(saved_path).with_name("NL17_validation_report.csv"))
            module.write_nl17_validation_report_csv(issues, report_csv)
            module.append_nl17_validation_sheets(saved_path, issues, stats={
                "files_processed": len(results),
                "files_succeeded": len(results),
                "files_failed": len(errors),
            })
            zip_buf = io.BytesIO()
            with module.zipfile.ZipFile(zip_buf, "w", module.zipfile.ZIP_DEFLATED) as zf:
                for r in results:
                    one = module.build_single_nl17_excel(r)
                    zf.writestr(f"NL17_{r['company_name']}_{r['quarter']}_{r['year']}.xlsx", one.getvalue())
            module.auto_save_file(io.BytesIO(zip_buf.getvalue()), f"NL17_Individual_{quarter}_{year}.zip", output_folder)
        return {"consolidated_workbook": saved_path, "errors": errors, "results": results}
    return {"consolidated_workbook": None, "errors": errors, "results": results}


def _nl18_worker(module_path: str, pdf_path: str, quarter: str, year: int, year_info: str) -> dict:
    module = _load_module(Path(module_path), "nl18_worker")
    pdf_bytes = Path(pdf_path).read_bytes()
    fname = Path(pdf_path).name
    company_key = module.detect_company(fname, pdf_bytes, pdf_path)
    eff_quarter, eff_year, eff_year_info = module._resolve_period_values(
        quarter=quarter, year=year, year_info=year_info, input_folder=pdf_path, meta=None
    )
    current_date, prev_date = module._build_current_prev_dates(eff_quarter, eff_year)
    periods = module._build_periods_for_company(eff_quarter, eff_year, company_key, current_date, prev_date)
    data = module.extract_nl18_from_pdf(pdf_bytes, [p["date"] for p in periods], company_key=company_key, filename=fname)
    if not FAST_MODE:
        data["raw_rows"] = [list(r) for r in data["rows"]]
    cname, ccode, sector, ind_comp, gi_type = module.get_company_meta(company_key)
    return {
        "filename": fname,
        "company_key": company_key,
        "company_name": cname,
        "company_code": ccode,
        "quarter": eff_quarter,
        "year": eff_year,
        "year_info": eff_year_info,
        "current_date": current_date,
        "prev_date": prev_date,
        "periods": periods,
        "sector": sector,
        "industry_competitors": ind_comp,
        "gi_companies_type": gi_type,
        "nl18_data": data,
    }


def _run_nl18_parallel(module, module_path: Path, input_folder: str, output_folder: str, quarter: str, year: int, year_info: str) -> dict[str, Any]:
    prefer_direct = os.getenv("NL18_PREFER_DIRECT", "0") == "1"
    pdf_files = []
    if prefer_direct:
        for direct_name in ("NL18", "NL-18"):
            direct_dir = os.path.join(input_folder, direct_name)
            if os.path.isdir(direct_dir):
                pdf_files = sorted(glob.glob(os.path.join(direct_dir, "*.pdf")))
                if pdf_files:
                    break
    if not pdf_files:
        pdf_files = sorted(glob.glob(os.path.join(input_folder, "**", "*.pdf"), recursive=True))
    if pdf_files:
        seen = {}
        unknown = []
        for path in pdf_files:
            fname = Path(path).name
            key = None
            if hasattr(module, "detect_company_from_filename"):
                key = module.detect_company_from_filename(fname)
            if not key and hasattr(module, "detect_company_from_path_text"):
                key = module.detect_company_from_path_text(path)
            if key:
                if key not in seen:
                    seen[key] = path
            else:
                unknown.append(path)
        pdf_files = list(seen.values()) + unknown
    results = []
    errors = []
    if pdf_files:
        executor_cls = _pool_executor()
        try:
            with executor_cls(max_workers=_parallel_workers()) as pool:
                futures = [pool.submit(_nl18_worker, str(module_path), p, quarter, year, year_info) for p in pdf_files]
                for fut in as_completed(futures):
                    try:
                        results.append(fut.result())
                    except Exception as exc:
                        errors.append(str(exc))
        except BrokenProcessPool:
            with ThreadPoolExecutor(max_workers=_parallel_workers()) as pool:
                futures = [pool.submit(_nl18_worker, str(module_path), p, quarter, year, year_info) for p in pdf_files]
                for fut in as_completed(futures):
                    try:
                        results.append(fut.result())
                    except Exception as exc:
                        errors.append(str(exc))

    results = module._coalesce_results_by_company(results)
    if results:
        consolidated_buf = module.build_consolidated_nl18_excel(results)
        consolidated_name = f"NL18_Consolidated_{quarter}_{year}.xlsx"
        saved_path = module.auto_save_file(io.BytesIO(consolidated_buf.getvalue()), consolidated_name, output_folder)
        if not FAST_MODE:
            issues = module.run_nl18_validations(results)
            report_csv = str(Path(saved_path).with_name("NL18_validation_report.csv"))
            module.write_nl18_validation_report_csv(issues, report_csv)
            module._append_nl18_validation_sheets(saved_path, issues, stats={
                "files_processed": len(results),
                "files_succeeded": len(results),
                "files_failed": len(errors),
            })
            zip_buf = io.BytesIO()
            with module.zipfile.ZipFile(zip_buf, "w", module.zipfile.ZIP_DEFLATED) as zf:
                for r in results:
                    one = module.build_single_nl18_excel(r)
                    zf.writestr(f"NL18_{r['company_name']}_{r['quarter']}_{r['year']}.xlsx", one.getvalue())
            module.auto_save_file(io.BytesIO(zip_buf.getvalue()), f"NL18_Individual_{quarter}_{year}.zip", output_folder)
        return {"consolidated_workbook": saved_path, "errors": errors, "results": results}
    return {"consolidated_workbook": None, "errors": errors, "results": results}


def _nl21_worker(module_path: str, pdf_path: str, quarter: str, year: int, year_info: str) -> dict:
    module = _load_module(Path(module_path), "nl21_worker")
    return module.process_pdf_path(pdf_path, quarter, year, year_info)


def _run_nl21_parallel(module, module_path: Path, input_folder: str, output_folder: str, quarter: str, year: int, year_info: str) -> dict[str, Any]:
    pdf_paths = module.scan_pdfs(input_folder)
    raw_results = []
    errors = []
    if pdf_paths:
        executor_cls = _pool_executor()
        with executor_cls(max_workers=_parallel_workers()) as pool:
            futures = [pool.submit(_nl21_worker, str(module_path), p, quarter, year, year_info) for p in pdf_paths]
            for fut in as_completed(futures):
                try:
                    raw_results.append(fut.result())
                except Exception as exc:
                    errors.append(str(exc))

    results = module._coalesce_results(raw_results)
    cons_path = None
    if results:
        cons_buf = module.build_consolidated_nl21_excel(results, quarter, year, year_info)
        cons_path = module.auto_save_file(io.BytesIO(cons_buf.getvalue()), f"NL21_Consolidated_{quarter}_{year}.xlsx", output_folder)
        if not FAST_MODE:
            issues = module.run_nl21_validations(results)
            module.append_validation_sheets(cons_path, issues, stats={
                "files_processed": len(pdf_paths),
                "files_succeeded": len(raw_results),
                "files_failed": len(errors),
                "companies_consolidated": len(results),
            })
            val_csv = str(Path(cons_path).with_name(f"NL21_Validation_{quarter}_{year}.csv"))
            module.write_validation_csv(issues, val_csv)
            zip_buf = io.BytesIO()
            with module.zipfile.ZipFile(zip_buf, "w", module.zipfile.ZIP_DEFLATED) as zf:
                for r in results:
                    one = module.build_single_nl21_excel(r, quarter, year, year_info)
                    zf.writestr(f"NL21_{r['company_meta']['name']}_{quarter}_{year}.xlsx", one.getvalue())
            module.auto_save_file(io.BytesIO(zip_buf.getvalue()), f"NL21_Individual_{quarter}_{year}.zip", output_folder)
    return {"consolidated_workbook": cons_path, "errors": errors, "results": results}


def _nl31_worker(module_path: str, pdf_path: str) -> dict:
    module = _load_module(Path(module_path), "nl31_worker")
    data = module.extract_nl31_from_pdf(pdf_path)
    data = module._apply_company_post_fixes(data)
    return data


def _run_nl31_parallel(module, module_path: Path, input_folder: str, output_folder: str) -> dict[str, Any]:
    pdf_paths = module.generate_nl31_manifest(input_folder)
    raw_results = []
    errors = []
    if pdf_paths:
        executor_cls = _pool_executor()
        with executor_cls(max_workers=_parallel_workers()) as pool:
            futures = [pool.submit(_nl31_worker, str(module_path), p) for p in pdf_paths]
            for fut in as_completed(futures):
                try:
                    raw_results.append(fut.result())
                except Exception as exc:
                    errors.append(str(exc))

    results = module._coalesce_results(raw_results)
    if not results:
        return {"consolidated_workbook": None, "errors": errors, "results": results}

    quarter, year, year_info = module.infer_period_from_input_folder(input_folder)
    buf = module.build_consolidated_nl31_excel(results, quarter, year, year_info)
    import openpyxl
    wb = openpyxl.load_workbook(buf)
    if not FAST_MODE:
        issues = module.run_nl31_validations(results)
        module.append_nl31_validation_sheets(wb, issues)
    else:
        issues = []
    final_buf = io.BytesIO()
    wb.save(final_buf)
    final_buf.seek(0)
    consolidated_name = f"NL31_Consolidated_{quarter}_{year}.xlsx"
    out_path = module.auto_save_file(final_buf, output_folder, consolidated_name)
    if issues and not FAST_MODE:
        csv_name = f"NL31_Validation_{quarter}_{year}.csv"
        csv_path = str(Path(output_folder) / csv_name)
        with open(csv_path, "w", newline="", encoding="utf-8") as f:
            writer = module.csv.DictWriter(f, fieldnames=list(issues[0].keys()))
            writer.writeheader()
            writer.writerows(issues)
    return {"consolidated_workbook": out_path, "errors": errors, "results": results}


def _nl32_worker(module_path: str, pdf_path: str, quarter: str, year: int, year_info: str) -> dict:
    module = _load_module(Path(module_path), "nl32_worker")
    pdf_bytes = Path(pdf_path).read_bytes()
    company_key = module.detect_company(pdf_path, pdf_bytes)
    company_meta = module.get_company_meta(company_key)
    data = module.extract_nl32_from_pdf(pdf_bytes, company_key)
    data = module._apply_company_post_fixes(data, company_key)
    return {
        "company_key": company_key,
        "company_meta": company_meta,
        "quarter": quarter,
        "year": year,
        "year_info": year_info,
        "pdf_path": pdf_path,
        "data": data,
    }


def _run_nl32_parallel(module, module_path: Path, input_folder: str, output_folder: str, quarter: str, year: int, year_info: str) -> dict[str, Any]:
    pdf_paths = sorted(glob.glob(os.path.join(input_folder, "**", "*.pdf"), recursive=True))
    results_raw = []
    errors = []
    if pdf_paths:
        executor_cls = _pool_executor()
        with executor_cls(max_workers=_parallel_workers()) as pool:
            futures = [pool.submit(_nl32_worker, str(module_path), p, quarter, year, year_info) for p in pdf_paths]
            for fut in as_completed(futures):
                try:
                    results_raw.append(fut.result())
                except Exception as exc:
                    errors.append(str(exc))

    results = module._coalesce_results(results_raw)
    if not results:
        return {"consolidated_workbook": None, "errors": errors, "results": results}
    cons_buf = module.build_consolidated_nl32_excel(results, quarter=quarter, year=year)
    cons_name = f"NL32_Consolidated_{quarter}_{year}.xlsx"
    cons_path = module.auto_save_file(io.BytesIO(cons_buf.getvalue()), cons_name, output_folder)
    if not FAST_MODE:
        issues = module.run_nl32_validations(results)
        module.append_nl32_validation_sheets(cons_path, issues, stats={
            "files_processed": len(results_raw),
            "files_succeeded": len(results_raw),
            "files_failed": len(errors),
            "companies_consolidated": len(results),
        })
        val_csv = str(Path(cons_path).with_name(f"NL32_Validation_{quarter}_{year}.csv"))
        module.write_nl32_validation_report_csv(issues, val_csv)
        zip_buf = io.BytesIO()
        with module.zipfile.ZipFile(zip_buf, "w", module.zipfile.ZIP_DEFLATED) as zf:
            for r in results:
                one = module.build_single_nl32_excel(r, quarter=quarter, year=year, year_info=year_info)
                zf.writestr(f"NL32_{r['company_meta']['name']}_{quarter}_{year}.xlsx", one.getvalue())
        module.auto_save_file(io.BytesIO(zip_buf.getvalue()), f"NL32_Individual_{quarter}_{year}.zip", output_folder)
    return {"consolidated_workbook": cons_path, "errors": errors, "results": results}


def _nl33_direct_worker(module_path: str, payload: tuple, quarter: str, year: int) -> dict | None:
    module = _load_module(Path(module_path), "nl33_direct_worker")
    path = Path(payload[0])
    company_key = module.detect_company_from_filename(path.name)
    if not company_key:
        return None
    pdf_bytes = path.read_bytes()
    data = module.extract_from_pdf(pdf_bytes, company_key)
    meta = module.get_company_meta(company_key)
    return {
        "company_key": company_key,
        "filename": path.name,
        "data": data or {},
        "company_name": meta[0],
        "company_code": meta[1],
        "quarter": quarter,
        "quarter_info": "Upto the Quarter",
        "year": year,
        "year_info": "Current Year",
        "sector": meta[2],
        "industry_competitors": meta[3],
        "gi_companies_type": meta[4],
    }


def _nl33_consol_worker(module_path: str, payload: tuple, quarter: str, year: int, skip_keys: set) -> dict | None:
    module = _load_module(Path(module_path), "nl33_consol_worker")
    path = Path(payload[0])
    company_key = module.detect_company_from_filename(path.name)
    if not company_key or company_key in skip_keys:
        return None
    pdf_bytes = path.read_bytes()
    keywords = ["NL-33", "PROPORTIONAL", "FACULTATIVE", "OUTSIDE INDIA", "WITHIN INDIA"]
    section_range = module._find_nl33_section_pages(pdf_bytes, keywords, 4)
    if section_range:
        pdf_bytes = module._slice_pdf_bytes(pdf_bytes, *section_range)
    data = module.extract_from_pdf(pdf_bytes, company_key)
    meta = module.get_company_meta(company_key)
    return {
        "filename": path.name,
        "data": data or {},
        "company_name": meta[0],
        "company_code": meta[1],
        "quarter": quarter,
        "quarter_info": "Upto the Quarter",
        "year": year,
        "year_info": "Current Year",
        "sector": meta[2],
        "industry_competitors": meta[3],
        "gi_companies_type": meta[4],
    }


def _nl37_worker(module_path: str, payload: tuple, quarter: str, year: int) -> dict | None:
    module = _load_module(Path(module_path), "nl37_worker")
    _path, fname, fbytes = payload
    company_key = module.detect_company(fname, fbytes)
    if not company_key:
        return {"error": f"{fname} - could not detect company"}
    df_count, df_amount = module.extract_tables_from_pdf(fbytes, company_key)
    if df_count is None or df_amount is None:
        return {"error": f"{fname} - could not extract NL37 tables"}
    meta = module.get_company_meta(company_key)
    return {
        "filename": fname,
        "df_count": df_count,
        "df_amount": df_amount,
        "company_name": meta[0],
        "company_code": meta[1],
        "quarter": quarter,
        "year": year,
        "year_info": "Current Year",
        "sector": meta[2],
        "industry_competitors": meta[3],
        "gi_companies_type": meta[4],
    }


def _nl41_worker(module_path: str, payload: tuple, quarter: str, year: int) -> dict | None:
    module = _load_module(Path(module_path), "nl41_worker")
    _path, fname, fbytes = payload
    company_key = module.detect_company(fname, fbytes)
    if not company_key:
        return {"error": f"{fname} - could not detect company"}
    channel_data = module.extract_channel_data(fbytes, company_key)
    meta = module.get_company_meta(company_key)
    return {
        "filename": fname,
        "channel_data": channel_data,
        "company_key": company_key,
        "company_name": meta[0],
        "company_code": meta[1],
        "quarter": quarter,
        "quarter_info": "Upto the Quarter",
        "year": year,
        "year_info": "Current Year",
        "sector": meta[2],
        "industry_competitors": meta[3],
        "gi_companies_type": meta[4],
    }


def run_nl_job(
    nl_code: str,
    fy: str,
    quarter: str,
    base_path: Path,
    output_root: Path,
    workspace_root: Path,
    force: bool = False,
) -> dict[str, Any]:
    # Multi-quarter interceptor
    quarters_list = [q.strip() for q in quarter.split(",") if q.strip()]
    if len(quarters_list) > 1:
        info = NL_REGISTRY[nl_code]
        quarter_label = "_".join(quarters_list)
        source_fy = _resolve_fy_folder(base_path, fy)
        output_path = output_root / f"{nl_code}_Consolidated_{quarter_label}_{source_fy}.xlsx"
        
        input_folders = []
        for q in quarters_list:
            input_folders.extend([
                base_path / source_fy / q / info["direct_folder"],
                base_path / source_fy / q / "Consolidated",
            ])
            
        if not force and _is_output_fresh(output_path, input_folders):
            return {
                "status": "OK",
                "output_path": str(output_path),
                "details": {"cached": True},
            }
            
        all_results = []
        all_errors = []
        all_stats = {
            "files_found": 0,
            "files_to_process": 0,
            "files_processed": 0,
            "files_succeeded": 0,
            "files_failed": 0,
        }
        for q in quarters_list:
            sub_job = run_nl_job(
                nl_code=nl_code,
                fy=fy,
                quarter=q,
                base_path=base_path,
                output_root=output_root,
                workspace_root=workspace_root,
                force=True,
            )
            if sub_job["status"] in ("OK", "EMPTY"):
                details = sub_job.get("details", {})
                q_results = sub_job.get("results")
                if q_results is None and isinstance(details, dict):
                    q_results = details.get("results")
                if q_results:
                    all_results.extend(q_results)
                    
                q_errors = sub_job.get("errors")
                if q_errors is None and isinstance(details, dict):
                    q_errors = details.get("errors")
                if q_errors:
                    all_errors.extend(q_errors)
                    
                q_stats = details.get("stats") if isinstance(details, dict) else None
                if q_stats:
                    for key in all_stats:
                         if key in q_stats:
                             all_stats[key] += q_stats[key]
                             
        if not all_results:
            return {
                "status": "EMPTY",
                "output_path": None,
                "details": {"errors": all_errors, "stats": all_stats},
            }
            
        module_path = workspace_root / info["module_path"]
        module = _load_module(module_path, f"nl_module_{nl_code.lower()}")
        
        if nl_code == "NL12":
            consolidated = module.build_consolidated_nl12_excel(all_results)
            output_path.write_bytes(consolidated.getvalue())
        elif nl_code == "NL16":
            consolidated = module.build_consolidated_nl16_excel(all_results)
            output_path.write_bytes(consolidated.getvalue())
        elif nl_code == "NL17":
            consolidated_buf = module.build_consolidated_nl17_excel(all_results)
            output_path.write_bytes(consolidated_buf.getvalue())
        elif nl_code == "NL18":
            consolidated_buf = module.build_consolidated_nl18_excel(all_results)
            output_path.write_bytes(consolidated_buf.getvalue())
        elif nl_code == "NL21":
            cons_buf = module.build_consolidated_nl21_excel(all_results, quarter_label, _fy_to_year(fy), "Current Year")
            output_path.write_bytes(cons_buf.getvalue())
        elif nl_code == "NL31":
            buf = module.build_consolidated_nl31_excel(all_results, quarter_label, _fy_to_year(fy), "Current Year")
            import openpyxl
            wb = openpyxl.load_workbook(buf)
            if not FAST_MODE:
                issues = module.run_nl31_validations(all_results)
                module.append_nl31_validation_sheets(wb, issues)
            wb.save(output_path)
        elif nl_code == "NL32":
            cons_buf = module.build_consolidated_nl32_excel(all_results, quarter=quarter_label, year=_fy_to_year(fy))
            output_path.write_bytes(cons_buf.getvalue())
            if not FAST_MODE:
                issues = module.run_nl32_validations(all_results)
                module.append_nl32_validation_sheets(str(output_path), issues, stats=all_stats)
        elif nl_code == "NL33":
            buf = module.build_consolidated_excel(all_results, stats=all_stats)
            output_path.write_bytes(buf.getvalue())
            if not FAST_MODE:
                report_csv = output_path.with_name(f"NL33_Consolidated_{quarter_label}_{source_fy}_validation_report.csv")
                rows = module.build_nl33_validation_rows(all_results)
                module.write_nl33_validation_report_csv(rows, str(report_csv))
                module.append_nl33_validation_sheets_from_csv(str(output_path), str(report_csv), stats=all_stats)
        elif nl_code == "NL37":
            buf = module.build_consolidated_excel(all_results, stats=all_stats)
            output_path.write_bytes(buf.getvalue())
            if not FAST_MODE:
                report_csv = output_path.with_name(f"NL37_Consolidated_{quarter_label}_{source_fy}_validation_report.csv")
                rows = module.generate_nl37_validation_rows(all_results)
                module.write_nl37_validation_report_csv(rows, str(report_csv))
                module.append_nl37_validation_sheets_from_csv(str(output_path), str(report_csv), stats=all_stats)
        elif nl_code == "NL41":
            buf = module.build_consolidated_excel(all_results)
            output_path.write_bytes(buf.getvalue())
            report_csv = output_path.with_name(f"NL41_Consolidated_{quarter_label}_{source_fy}_validation_report.csv")
            rows = module.generate_nl41_validation_rows(all_results)
            module.write_nl41_validation_report_csv(rows, str(report_csv))
            module.append_nl41_validation_sheets_from_csv(str(output_path), str(report_csv), stats=all_stats)
        else:
            raise ValueError(f"No multi-quarter builder defined for {nl_code}")
            
        return {
            "status": "OK",
            "output_path": str(output_path),
            "details": {"errors": all_errors, "stats": all_stats, "results": all_results},
            "results": all_results,
        }

    info = NL_REGISTRY[nl_code]
    staging_root = output_root / "_staging"
    source_fy = _resolve_fy_folder(base_path, fy)
    output_path = _standard_output_path(output_root, nl_code, source_fy, quarter)
    input_folders = [
        base_path / source_fy / quarter / info["direct_folder"],
        base_path / source_fy / quarter / "Consolidated",
    ]
    if not force and _is_output_fresh(output_path, input_folders):
        return {
            "status": "OK",
            "output_path": str(output_path),
            "details": {"cached": True},
        }

    staging_base = ensure_staging(nl_code, source_fy, quarter, base_path, staging_root)
    staging_q_path = staging_base / source_fy / quarter

    module_path = workspace_root / info["module_path"]
    module = _load_module(module_path, f"nl_module_{nl_code.lower()}")

    if info["mode"] == "pipeline":
        prefer_direct = os.getenv("NL_PREFER_DIRECT", "0") == "1"
        direct_dir = staging_q_path / info["direct_folder"]
        has_direct = direct_dir.exists() and list(direct_dir.glob("*.pdf"))
        if not prefer_direct and _direct_has_min_pdfs(direct_dir):
            prefer_direct = True

        def _run_pipeline(consolidated_mode: str):
            config = {
                "base_path": str(staging_base),
                "fiscal_years": [source_fy],
                "quarters": [quarter],
                "master_sheet_path": str(output_path),
                "processed_log_path": str(output_root / f".{nl_code}_{fy}_{quarter}_processed_log.json"),
                "manifest_csv_path": str(output_root / f"{nl_code}_{fy}_{quarter}_manifest.csv"),
                "organised_output_root": str(output_root / f"_organised_{nl_code}"),
                "consolidated_mode": consolidated_mode,
            }
            if nl_code == "NL12":
                return _run_nl12_parallel(module, module_path, config, output_path, force=force)
            if nl_code == "NL16":
                return _run_nl16_parallel(module, module_path, config, output_path, force=force)
            runner = getattr(module, info["runner"])
            return runner(config=config, force=False, dry_run=False, skip_consolidated=False)

        if prefer_direct and has_direct:
            result = _run_pipeline("skip")
            if not output_path.exists():
                result = _run_pipeline("dynamic")
        else:
            result = _run_pipeline("dynamic")
        if not output_path.exists():
            return {
                "status": "EMPTY",
                "output_path": None,
                "details": result,
            }
        return {
            "status": "OK",
            "output_path": str(output_path),
            "details": result,
        }

    if info["mode"] == "terminal_e2e":
        year_val = _fy_to_year(fy)
        input_folder = str(staging_q_path)
        prefer_direct = os.getenv("NL_PREFER_DIRECT", "0") == "1"
        if not prefer_direct and _direct_has_min_pdfs(staging_q_path / info["direct_folder"]):
            prefer_direct = True
        if prefer_direct:
            direct_dir = staging_q_path / info["direct_folder"]
            if direct_dir.exists() and list(direct_dir.glob("*.pdf")):
                input_folder = str(direct_dir)
        if nl_code == "NL17":
            result = _run_nl17_parallel(module, module_path, input_folder, str(output_root), quarter, year_val, "Current Year")
        elif nl_code == "NL18":
            result = _run_nl18_parallel(module, module_path, input_folder, str(output_root), quarter, year_val, "Current Year")
        elif nl_code == "NL21":
            result = _run_nl21_parallel(module, module_path, input_folder, str(output_root), quarter, year_val, "Current Year")
        elif nl_code == "NL31":
            result = _run_nl31_parallel(module, module_path, input_folder, str(output_root))
        elif nl_code == "NL32":
            result = _run_nl32_parallel(module, module_path, input_folder, str(output_root), quarter, year_val, "Current Year")
        else:
            runner = getattr(module, info["runner"])
            result = runner(
                input_folder=input_folder,
                output_folder=str(output_root),
                quarter=quarter,
                year=year_val,
                year_info="Current Year",
                show_progress=False,
            )
        result_path = result.get("consolidated_workbook")
        if not result_path or not Path(result_path).exists():
            return {
                "status": "EMPTY",
                "output_path": None,
                "details": result,
            }
        return {
            "status": "OK",
            "output_path": result_path,
            "details": result,
        }

    if info["mode"] == "nl33_custom":
        return _run_nl33_custom(module, staging_q_path, output_root, fy, quarter)

    if info["mode"] == "nl37_custom":
        return _run_nl37_custom(module, staging_q_path, output_root, fy, quarter)

    if info["mode"] == "nl41_custom":
        return _run_nl41_custom(module, staging_q_path, output_root, fy, quarter)

    raise ValueError(f"Unsupported NL mode: {info['mode']}")


def _run_nl33_custom(module, staging_q_path: Path, output_root: Path, fy: str, quarter: str) -> dict[str, Any]:
    direct_dir = staging_q_path / "NL33"
    consolidated_dir = staging_q_path / "Consolidated"

    results = []
    errors = []
    seen_direct = set()

    if direct_dir.exists():
        pdf_paths = [str(p) for p in sorted(direct_dir.glob("*.pdf"))]
        executor_cls = _pool_executor()
        with executor_cls(max_workers=_parallel_workers()) as pool:
            future_map = {
                pool.submit(_nl33_direct_worker, str(module.__file__), (p,), quarter, _fy_to_year(fy)): Path(p).name
                for p in pdf_paths
            }
            for fut in as_completed(future_map):
                try:
                    payload = fut.result()
                    if not payload:
                        continue
                    seen_direct.add(payload["company_key"])
                    results.append({k: v for k, v in payload.items() if k != "company_key"})
                except Exception as exc:
                    errors.append(f"{future_map[fut]} - {exc}")

    skip_consolidated = os.getenv("NL33_SKIP_CONSOLIDATED", "0") == "1"
    if consolidated_dir.exists() and not (skip_consolidated and results):
        pdf_paths = [str(p) for p in sorted(consolidated_dir.glob("*.pdf"))]
        executor_cls = _pool_executor()
        with executor_cls(max_workers=_parallel_workers()) as pool:
            future_map = {
                pool.submit(_nl33_consol_worker, str(module.__file__), (p,), quarter, _fy_to_year(fy), seen_direct): Path(p).name
                for p in pdf_paths
            }
            for fut in as_completed(future_map):
                try:
                    payload = fut.result()
                    if payload:
                        results.append(payload)
                except Exception as exc:
                    errors.append(f"{future_map[fut]} - {exc}")

    if not results:
        return {"status": "EMPTY", "output_path": None, "details": {"errors": errors}, "results": results}

    output_path = _standard_output_path(output_root, "NL33", fy, quarter)
    stats = {"files_processed": len(results), "files_succeeded": len(results), "files_failed": len(errors)}
    buf = module.build_consolidated_excel(results, stats=stats)
    output_path.write_bytes(buf.getvalue())

    if not FAST_MODE:
        report_csv = output_path.with_name("NL33_validation_report.csv")
        rows = module.build_nl33_validation_rows(results)
        module.write_nl33_validation_report_csv(rows, str(report_csv))
        module.append_nl33_validation_sheets_from_csv(str(output_path), str(report_csv), stats=stats)

    return {
        "status": "OK",
        "output_path": str(output_path),
        "details": {"errors": errors, "stats": stats},
        "results": results,
    }


def _run_nl37_custom(module, staging_q_path: Path, output_root: Path, fy: str, quarter: str) -> dict[str, Any]:
    direct_dir = staging_q_path / "NL37"
    files, err = module.scan_pdf_folder(str(direct_dir))
    if err:
        return {"status": "EMPTY", "output_path": None, "details": {"errors": [err]}}

    results = []
    errors = []
    executor_cls = _pool_executor()
    with executor_cls(max_workers=_parallel_workers()) as pool:
        futures = [pool.submit(_nl37_worker, str(module.__file__), f, quarter, _fy_to_year(fy)) for f in files]
        for fut in as_completed(futures):
            try:
                payload = fut.result()
                if payload and "error" not in payload:
                    results.append(payload)
                else:
                    errors.append(payload["error"] if payload else "NL37 extraction failed")
            except Exception as exc:
                errors.append(str(exc))

    if not results:
        return {"status": "EMPTY", "output_path": None, "details": {"errors": errors}, "results": results}

    output_path = _standard_output_path(output_root, "NL37", fy, quarter)
    stats = {"files_processed": len(results), "files_succeeded": len(results), "files_failed": len(errors)}
    buf = module.build_consolidated_excel(results, stats=stats)
    output_path.write_bytes(buf.getvalue())

    if not FAST_MODE:
        report_csv = output_path.with_name("NL37_validation_report.csv")
        rows = module.generate_nl37_validation_rows(results)
        module.write_nl37_validation_report_csv(rows, str(report_csv))
        module.append_nl37_validation_sheets_from_csv(str(output_path), str(report_csv), stats=stats)

    return {
        "status": "OK",
        "output_path": str(output_path),
        "details": {"errors": errors, "stats": stats},
        "results": results,
    }


def _run_nl41_custom(module, staging_q_path: Path, output_root: Path, fy: str, quarter: str) -> dict[str, Any]:
    direct_dir = staging_q_path / "NL41"
    files, err = module.scan_pdf_folder(str(direct_dir))
    if err:
        return {"status": "EMPTY", "output_path": None, "details": {"errors": [err]}}

    results = []
    errors = []
    executor_cls = _pool_executor()
    with executor_cls(max_workers=_parallel_workers()) as pool:
        futures = [pool.submit(_nl41_worker, str(module.__file__), f, quarter, _fy_to_year(fy)) for f in files]
        for fut in as_completed(futures):
            try:
                payload = fut.result()
                if payload and "error" not in payload:
                    results.append(payload)
                else:
                    errors.append(payload["error"] if payload else "NL41 extraction failed")
            except Exception as exc:
                errors.append(str(exc))

    if not results:
        return {"status": "EMPTY", "output_path": None, "details": {"errors": errors}, "results": results}

    output_path = _standard_output_path(output_root, "NL41", fy, quarter)
    stats = {"files_processed": len(results), "files_succeeded": len(results), "files_failed": len(errors)}
    buf = module.build_consolidated_excel(results)
    output_path.write_bytes(buf.getvalue())

    report_csv = output_path.with_name("NL41_validation_report.csv")
    rows = module.generate_nl41_validation_rows(results)
    module.write_nl41_validation_report_csv(rows, str(report_csv))
    module.append_nl41_validation_sheets_from_csv(str(output_path), str(report_csv), stats=stats)

    return {
        "status": "OK",
        "output_path": str(output_path),
        "details": {"errors": errors, "stats": stats},
        "results": results,
    }
