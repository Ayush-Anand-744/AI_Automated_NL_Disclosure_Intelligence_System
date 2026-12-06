from __future__ import annotations

import inspect
import importlib.util
from pathlib import Path
from typing import Any


EXTRACTOR_REGISTRY: dict[str, str] = {
    "Acko": "acko_extractor.py",
    "Bajaj": "bajaj_extractor.py",
    "Chola": "chola_extractor.py",
    "GCI": "gci_extractor.py",
    "GoDigit": "godigit_extractor.py",
    "ICICI Lombard": "icici_lombard_extractor.py",
    "IFFCO Tokio": "iffcotokio_extractor.py",
    "IndusInd / Reliance": "indusind_reliance_extractor.py",
    "Kshema": "kshema_extractor.py",
    "Liberty": "liberty_extractor.py",
    "Magma": "magma_extractor.py",
    "Manipal": "manipal_extractor.py",
    "New India": "newindia_extractor.py",
    "NIC": "nic_extractor.py",
    "Niva Bupa": "nivabupna_extractor.py",
    "Raheja QBE": "raheja_extractor.py",
    "Star Health": "star_extractor.py",
    "TATA AIG": "tataaig_extractor.py",
    "Universal Sompo": "universal_sompo_extractor.py",
}


def _load_module(module_path: Path, module_name: str):
    spec = importlib.util.spec_from_file_location(module_name, str(module_path))
    if not spec or not spec.loader:
        raise ImportError(f"Could not load module: {module_path}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def run_backup_download(
    extractor_key: str,
    year: str,
    quarters: list[str],
    output_root: Path,
    workspace_root: Path,
    use_selenium: bool = True,
) -> dict[str, Any]:
    extractor_file = EXTRACTOR_REGISTRY[extractor_key]
    extractor_path = workspace_root / "NL_Disclosure_AI_Agent" / "NL_Disclosure_AI_Agent" / "NL_Disclosure_AI_Agent" / "extractors" / extractor_file

    module = _load_module(extractor_path, f"backup_{extractor_key.lower().replace(' ', '_')}")

    if hasattr(module, "fetch_and_download"):
        fn = module.fetch_and_download
    elif hasattr(module, "fetch_and_download_interactive"):
        fn = module.fetch_and_download_interactive
    else:
        raise AttributeError(f"Extractor has no fetch_and_download: {extractor_file}")

    sig = inspect.signature(fn)
    kwargs: dict[str, Any] = {}

    if "year_input" in sig.parameters:
        kwargs["year_input"] = year
    elif "year" in sig.parameters:
        kwargs["year"] = year

    if "quarters" in sig.parameters:
        kwargs["quarters"] = quarters

    if "download_root" in sig.parameters:
        kwargs["download_root"] = str(output_root)

    if "debug" in sig.parameters:
        kwargs["debug"] = False

    if "use_streamlit" in sig.parameters:
        kwargs["use_streamlit"] = False

    if "use_selenium" in sig.parameters:
        kwargs["use_selenium"] = use_selenium

    result = fn(**kwargs)
    return {
        "status": "OK",
        "result": result,
        "output_root": str(output_root),
    }
