from __future__ import annotations

# NL registry describing available formatters and how to run them.
# module_path is workspace-relative, resolved at runtime.

NL_REGISTRY: dict[str, dict[str, str]] = {
    "NL12": {
        "mode": "pipeline",
        "module_path": "NL12-main/nl12_formatter.py",
        "runner": "run_nl12_pipeline",
        "direct_folder": "NL12",
        "consolidated_folder": "NL12_Consolidated",
    },
    "NL16": {
        "mode": "pipeline",
        "module_path": "NL16-main/nl16_extractor.py",
        "runner": "run_nl16_pipeline",
        "direct_folder": "NL16",
        "consolidated_folder": "NL16_Consolidated",
    },
    "NL17": {
        "mode": "terminal_e2e",
        "module_path": "NL17-main/nl17_extractor.py",
        "runner": "run_nl17_terminal_e2e",
        "direct_folder": "NL17",
        "consolidated_folder": "Consolidated",
    },
    "NL18": {
        "mode": "terminal_e2e",
        "module_path": "NL18-main/nl18_extractor.py",
        "runner": "run_nl18_terminal_e2e",
        "direct_folder": "NL18",
        "consolidated_folder": "Consolidated",
    },
    "NL21": {
        "mode": "terminal_e2e",
        "module_path": "NL21-main/nl21_extractor.py",
        "runner": "run_nl21_terminal_e2e",
        "direct_folder": "NL21",
        "consolidated_folder": "Consolidated",
    },
    "NL31": {
        "mode": "terminal_e2e",
        "module_path": "NL31-main/nl31_extractor.py",
        "runner": "run_nl31_terminal_e2e",
        "direct_folder": "NL31",
        "consolidated_folder": "Consolidated",
    },
    "NL32": {
        "mode": "terminal_e2e",
        "module_path": "NL32-main/nl32_extractor.py",
        "runner": "run_nl32_terminal_e2e",
        "direct_folder": "NL32",
        "consolidated_folder": "Consolidated",
    },
    "NL33": {
        "mode": "nl33_custom",
        "module_path": "NL33-main/nl33_extractor.py",
        "direct_folder": "NL33",
        "consolidated_folder": "Consolidated",
    },
    "NL37": {
        "mode": "nl37_custom",
        "module_path": "NL37-main/nl37_formatter.py",
        "direct_folder": "NL37",
        "consolidated_folder": "Consolidated",
    },
    "NL41": {
        "mode": "nl41_custom",
        "module_path": "NL41-main/nl41_formatter.py",
        "direct_folder": "NL41",
        "consolidated_folder": "Consolidated",
    },
}

SUPPORTED_NLS = sorted(NL_REGISTRY.keys())
ALL_NLS = [f"NL{i}" for i in range(1, 47)]
