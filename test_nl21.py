import sys
from pathlib import Path

# Add project root to path (in case it is run from another directory)
project_root = Path(__file__).resolve().parent
sys.path.insert(0, str(project_root))
sys.path.insert(0, str(project_root / "nl_disclosure_web"))

from nl_disclosure_web.nl_runner import run_nl_job
from nl_disclosure_web.config import DEFAULT_BASE_PATH, DEFAULT_OUTPUT_PATH

def main():
    print("=" * 60)
    print("NL21 Extraction Runner (Consolidated + Individual)")
    print(f"Workspace Root: {project_root}")
    print(f"Base Path:      {DEFAULT_BASE_PATH}")
    print(f"Output Path:    {DEFAULT_OUTPUT_PATH}")
    print("=" * 60)
    
    print("\nStarting NL21 extraction job...")
    result = run_nl_job(
        nl_code="NL21",
        fy="FY26",
        quarter="Q1",
        base_path=DEFAULT_BASE_PATH,
        output_root=DEFAULT_OUTPUT_PATH,
        workspace_root=project_root,
        force=True
    )
    
    print("\nJob execution completed!")
    print("Status:", result.get("status"))
    print("Output Path:", result.get("output_path"))
    print("\nDetails:")
    details = result.get("details", {})
    for k, v in details.items():
        if k == "stats":
            print("  Stats:")
            for sk, sv in v.items():
                print(f"    {sk}: {sv}")
        elif k == "errors" and v:
            print("  Errors (first 5):")
            for err in v[:5]:
                print(f"    - {err}")
        else:
            print(f"  {k}: {v}")

if __name__ == "__main__":
    main()
