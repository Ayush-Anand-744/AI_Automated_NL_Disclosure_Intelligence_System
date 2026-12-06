import os
import sys
import re
import shutil
import time
from pathlib import Path
from typing import List, Dict, Tuple
import importlib.util

# ============================================================================
# CONFIGURATION
# ============================================================================

# Base directory - adjust this to your actual path
BASE_DIR = Path(__file__).parent
OUTPUTS_DIR = BASE_DIR / "outputs"
MASTER_SORTED_DIR = OUTPUTS_DIR / "_NL_SORTED_ALL"
MAX_NL = 46

# Extractor file paths (update these to your actual extractor locations)
EXTRACTOR_FILES = [
    "acko_extractor.py",
    "bajaj_extractor.py",
    "chola_extractor.py",
    "gci_extractor.py",
    "godigit_extractor.py",
    "icici_lombard_extractor.py",
    "iffcotokio_extractor.py",
    "indusind_reliance_extractor.py",
    "kshema_extractor.py",
    "liberty_extractor.py",
    "magma_extractor.py",
    "manipal_extractor.py",
    "newindia_extractor.py",
    "nic_extractor.py",
    "nivabupna_extractor.py",
    "raheja_extractor.py",
    "tataaig_extractor.py",
    "universal_sompo_extractor.py",
]

# Default parameters for extractors
DEFAULT_YEAR = "2024-25"
DEFAULT_QUARTERS = ["Q1", "Q2", "Q3", "Q4"]

# ============================================================================
# NL SORTING FUNCTIONS
# ============================================================================

def create_nl_folders(base_dir: Path, max_nl: int = 46) -> None:
    """Create NL-1 through NL-46 folders plus UNCLASSIFIED"""
    print(f"\n📁 Creating NL folders in: {base_dir}")
    base_dir.mkdir(parents=True, exist_ok=True)
    
    for i in range(1, max_nl + 1):
        folder = base_dir / f"NL-{i}"
        folder.mkdir(parents=True, exist_ok=True)
    
    (base_dir / "UNCLASSIFIED").mkdir(parents=True, exist_ok=True)
    print(f"✅ Created {max_nl} NL folders + UNCLASSIFIED")

def extract_nl_number(filename: str) -> int:
    """
    Extract NL number from filename.
    Matches patterns like: NL-1, NL 1, NL_01, NL01, nl-46, etc.
    """
    # Pattern matches: NL followed by optional separator, optional leading zeros, then 1-2 digits
    pattern = r"\bNL[\s\-_]?0*(\d{1,2})\b"
    match = re.search(pattern, filename, flags=re.IGNORECASE)
    
    if not match:
        return None
    
    nl_num = int(match.group(1))
    
    # Validate range
    if 1 <= nl_num <= MAX_NL:
        return nl_num
    
    return None

def safe_move(src: Path, dest_dir: Path) -> Path:
    """
    Move file to destination, handling duplicates by appending __dup{N}
    """
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest = dest_dir / src.name
    
    # Handle duplicates
    if dest.exists():
        stem, suffix = src.stem, src.suffix
        k = 1
        while True:
            candidate = dest_dir / f"{stem}__dup{k}{suffix}"
            if not candidate.exists():
                dest = candidate
                break
            k += 1
    
    shutil.move(str(src), str(dest))
    return dest

def safe_copy(src: Path, dest_dir: Path) -> Path:
    """
    Copy file to destination, handling duplicates by appending __dup{N}
    """
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest = dest_dir / src.name
    
    # Handle duplicates
    if dest.exists():
        stem, suffix = src.stem, src.suffix
        k = 1
        while True:
            candidate = dest_dir / f"{stem}__dup{k}{suffix}"
            if not candidate.exists():
                dest = candidate
                break
            k += 1
    
    shutil.copy2(str(src), str(dest))
    return dest

def sort_pdfs_to_nl_folders(outputs_dir: Path, master_dir: Path, move_files: bool = False) -> Dict[str, int]:
    """
    Sort all PDFs from outputs into NL folders.
    
    Args:
        outputs_dir: Source directory containing company output folders
        master_dir: Destination master sorted directory
        move_files: If True, move files; if False, copy files (safer)
    
    Returns:
        Dictionary with sorting statistics
    """
    print(f"\n📊 Sorting PDFs from: {outputs_dir}")
    print(f"📂 Destination: {master_dir}")
    print(f"🔄 Mode: {'MOVE' if move_files else 'COPY'}")
    
    stats = {
        "total_found": 0,
        "sorted": 0,
        "unclassified": 0,
        "skipped": 0,
        "by_nl": {i: 0 for i in range(1, MAX_NL + 1)}
    }
    
    # Find all PDFs
    all_pdfs = list(outputs_dir.rglob("*.pdf"))
    stats["total_found"] = len(all_pdfs)
    
    print(f"\n🔍 Found {stats['total_found']} PDF files")
    
    for pdf_path in all_pdfs:
        # Skip PDFs already in master sorted folder
        if master_dir in pdf_path.parents:
            stats["skipped"] += 1
            continue
        
        # Extract NL number from filename
        nl_num = extract_nl_number(pdf_path.name)
        
        if nl_num is None:
            # No NL number found - move to UNCLASSIFIED
            dest_folder = master_dir / "UNCLASSIFIED"
            stats["unclassified"] += 1
            print(f"  ❓ UNCLASSIFIED: {pdf_path.name}")
        else:
            # NL number found - move to appropriate NL folder
            dest_folder = master_dir / f"NL-{nl_num}"
            stats["by_nl"][nl_num] += 1
            stats["sorted"] += 1
            print(f"  ✅ NL-{nl_num}: {pdf_path.name}")
        
        # Move or copy the file
        try:
            if move_files:
                safe_move(pdf_path, dest_folder)
            else:
                safe_copy(pdf_path, dest_folder)
        except Exception as e:
            print(f"  ⚠️ Error processing {pdf_path.name}: {e}")
    
    return stats

def print_sorting_summary(stats: Dict[str, int]) -> None:
    """Print a summary of sorting results"""
    print("\n" + "="*70)
    print("📊 SORTING SUMMARY")
    print("="*70)
    print(f"Total PDFs found:     {stats['total_found']}")
    print(f"Successfully sorted:  {stats['sorted']}")
    print(f"Unclassified:         {stats['unclassified']}")
    print(f"Skipped (already sorted): {stats['skipped']}")
    
    print("\n📋 Distribution by NL:")
    for nl_num in range(1, MAX_NL + 1):
        count = stats['by_nl'][nl_num]
        if count > 0:
            print(f"  NL-{nl_num:2d}: {count:3d} files")
    
    print("="*70)

# ============================================================================
# EXTRACTOR RUNNER FUNCTIONS
# ============================================================================

def load_extractor_module(extractor_path: Path):
    """Dynamically load an extractor module"""
    spec = importlib.util.spec_from_file_location("extractor", extractor_path)
    module = importlib.util.module_from_spec(spec)
    sys.modules["extractor"] = module
    spec.loader.exec_module(module)
    return module

def run_extractor(extractor_path: Path, year: str, quarters: List[str]) -> Tuple[str, bool, List[str]]:
    """
    Run a single extractor programmatically.
    
    Returns:
        Tuple of (extractor_name, success, downloaded_files)
    """
    extractor_name = extractor_path.stem
    
    print(f"\n{'='*70}")
    print(f"🚀 Running: {extractor_name}")
    print(f"📅 Year: {year}, Quarters: {', '.join(quarters)}")
    print(f"{'='*70}")
    
    try:
        # Load the extractor module
        module = load_extractor_module(extractor_path)
        
        # Check if module has a 'run' function (programmatic entry point)
        if hasattr(module, 'run'):
            print(f"✅ Found 'run' function in {extractor_name}")
            downloaded_files = module.run(year, quarters)
        elif hasattr(module, 'fetch_and_download'):
            print(f"✅ Found 'fetch_and_download' function in {extractor_name}")
            downloaded_files = module.fetch_and_download(year, quarters)
        else:
            print(f"⚠️ No 'run' or 'fetch_and_download' function found in {extractor_name}")
            return extractor_name, False, []
        
        if downloaded_files:
            print(f"✅ {extractor_name}: Downloaded {len(downloaded_files)} files")
            return extractor_name, True, downloaded_files
        else:
            print(f"⚠️ {extractor_name}: No files downloaded")
            return extractor_name, False, []
            
    except Exception as e:
        print(f"❌ {extractor_name}: ERROR - {e}")
        import traceback
        traceback.print_exc()
        return extractor_name, False, []

def run_all_extractors(extractor_files: List[str], year: str, quarters: List[str]) -> Dict:
    """
    Run all extractors sequentially.
    
    Returns:
        Dictionary with results for each extractor
    """
    results = {
        "successful": [],
        "failed": [],
        "total_files": 0,
        "details": {}
    }
    
    print("\n" + "="*70)
    print("🎯 STARTING BATCH EXTRACTION")
    print("="*70)
    print(f"Total extractors: {len(extractor_files)}")
    print(f"Year: {year}")
    print(f"Quarters: {', '.join(quarters)}")
    
    for extractor_file in extractor_files:
        extractor_path = BASE_DIR / extractor_file
        
        if not extractor_path.exists():
            print(f"\n⚠️ WARNING: {extractor_file} not found at {extractor_path}")
            results["failed"].append(extractor_file)
            continue
        
        name, success, files = run_extractor(extractor_path, year, quarters)
        
        results["details"][name] = {
            "success": success,
            "files_downloaded": len(files),
            "files": files
        }
        
        if success:
            results["successful"].append(name)
            results["total_files"] += len(files)
        else:
            results["failed"].append(name)
        
        # Small delay between extractors to avoid overwhelming servers
        time.sleep(2)
    
    return results

def print_extraction_summary(results: Dict) -> None:
    """Print summary of extraction results"""
    print("\n" + "="*70)
    print("📊 EXTRACTION SUMMARY")
    print("="*70)
    print(f"✅ Successful: {len(results['successful'])}")
    print(f"❌ Failed:     {len(results['failed'])}")
    print(f"📄 Total files downloaded: {results['total_files']}")
    
    if results['successful']:
        print("\n✅ Successful extractors:")
        for name in results['successful']:
            count = results['details'][name]['files_downloaded']
            print(f"   • {name}: {count} files")
    
    if results['failed']:
        print("\n❌ Failed extractors:")
        for name in results['failed']:
            print(f"   • {name}")
    
    print("="*70)

# ============================================================================
# MAIN EXECUTION
# ============================================================================

def main():
    """Main execution function"""
    print("\n" + "="*70)
    print("🏥 INSURANCE NL DISCLOSURE MASTER EXTRACTOR")
    print("="*70)
    
    # Step 1: Create NL folder structure
    create_nl_folders(MASTER_SORTED_DIR, MAX_NL)
    
    # Step 2: Get user input for year and quarters
    print("\n" + "="*70)
    print("⚙️ CONFIGURATION")
    print("="*70)
    
    # You can modify these or make them interactive
    year = input(f"Enter year (default: {DEFAULT_YEAR}): ").strip() or DEFAULT_YEAR
    
    print(f"Available quarters: Q1, Q2, Q3, Q4")
    quarters_input = input(f"Enter quarters separated by comma (default: all): ").strip()
    if quarters_input:
        quarters = [q.strip().upper() for q in quarters_input.split(",")]
    else:
        quarters = DEFAULT_QUARTERS
    
    print(f"\n✅ Year: {year}")
    print(f"✅ Quarters: {', '.join(quarters)}")
    
    # Step 3: Run all extractors
    extraction_results = run_all_extractors(EXTRACTOR_FILES, year, quarters)
    print_extraction_summary(extraction_results)
    
    # Step 4: Sort PDFs into NL folders
    print("\n" + "="*70)
    print("📁 STARTING PDF SORTING")
    print("="*70)
    
    # Ask whether to move or copy
    move_choice = input("\nMove files or copy? (move/copy, default: copy): ").strip().lower()
    move_files = (move_choice == "move")
    
    sorting_stats = sort_pdfs_to_nl_folders(OUTPUTS_DIR, MASTER_SORTED_DIR, move_files)
    print_sorting_summary(sorting_stats)
    
    # Final summary
    print("\n" + "="*70)
    print("✅ ALL OPERATIONS COMPLETED")
    print("="*70)
    print(f"📂 Sorted PDFs location: {MASTER_SORTED_DIR}")
    print(f"📊 Total extractors run: {len(EXTRACTOR_FILES)}")
    print(f"📄 Total files extracted: {extraction_results['total_files']}")
    print(f"📁 Total files sorted: {sorting_stats['sorted'] + sorting_stats['unclassified']}")
    print("="*70)

if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\n⚠️ Operation cancelled by user")
        sys.exit(1)
    except Exception as e:
        print(f"\n\n❌ Fatal error: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)