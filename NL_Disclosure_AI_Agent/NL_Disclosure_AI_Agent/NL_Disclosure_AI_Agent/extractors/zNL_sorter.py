import re
import shutil
import os
from pathlib import Path
from typing import Dict, Optional

# ============================================================================
# CONFIGURATION
# ============================================================================

# Update this path to match your setup
OUTPUTS_DIR = Path(r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs")
MASTER_DIR = OUTPUTS_DIR / "_NL_SORTED_ALL"
MAX_NL = 46

# ============================================================================
# HELPER FUNCTIONS
# ============================================================================

def is_valid_pdf(filepath: Path) -> bool:
    """Check if file is a valid PDF by reading header"""
    try:
        with open(filepath, 'rb') as f:
            header = f.read(5)
            return header == b'%PDF-'
    except:
        return False

def create_nl_folders(base_dir: Path, max_nl: int = 46) -> None:
    """Create NL-1 through NL-{max_nl} folders plus UNCLASSIFIED"""
    print(f"\n📁 Creating folder structure in: {base_dir}")
    base_dir.mkdir(parents=True, exist_ok=True)
    
    for i in range(1, max_nl + 1):
        folder = base_dir / f"NL-{i}"
        folder.mkdir(parents=True, exist_ok=True)
    
    (base_dir / "UNCLASSIFIED").mkdir(parents=True, exist_ok=True)
    (base_dir / "INVALID_PDFS").mkdir(parents=True, exist_ok=True)
    
    print(f"✅ Created {max_nl} NL folders + UNCLASSIFIED + INVALID_PDFS")

def extract_nl_number(filename: str) -> Optional[int]:
    """
    Extract NL number from filename with comprehensive pattern matching.
    
    Matches patterns like:
    - NL-1, NL-01, NL-46
    - NL_1, NL_01, NL_46
    - NL 1, NL 01, NL 46
    - NL1, NL01, NL46
    - nl-1, nl_1 (case insensitive)
    
    Returns:
        NL number (1-46) if found, None otherwise
    """
    # Primary pattern: NL followed by optional separator and number
    patterns = [
        r"\bNL[\s\-_]?0*(\d{1,2})\b",  # Standard: NL-1, NL_01, etc.
        r"\bNL0*(\d{1,2})\b",           # No separator: NL1, NL01
        r"_NL[\s\-_]?0*(\d{1,2})_",     # Surrounded: _NL-1_
        r"NL[\s\-_]?0*(\d{1,2})[\s\-_]", # Followed by separator
    ]
    
    for pattern in patterns:
        match = re.search(pattern, filename, flags=re.IGNORECASE)
        if match:
            nl_num = int(match.group(1))
            if 1 <= nl_num <= MAX_NL:
                return nl_num
    
    return None

def safe_move_file(src: Path, dest_dir: Path) -> Path:
    """
    Move file to destination, handling duplicates by appending __dup{N}.
    
    Args:
        src: Source file path
        dest_dir: Destination directory
    
    Returns:
        Final destination path
    """
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest = dest_dir / src.name
    
    # Handle duplicate filenames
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

def safe_copy_file(src: Path, dest_dir: Path) -> Path:
    """
    Copy file to destination, handling duplicates by appending __dup{N}.
    
    Args:
        src: Source file path
        dest_dir: Destination directory
    
    Returns:
        Final destination path
    """
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest = dest_dir / src.name
    
    # Handle duplicate filenames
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

# ============================================================================
# MAIN SORTING FUNCTION
# ============================================================================

def segregate_all_company_pdfs(
    outputs_dir: Path,
    master_dir: Path,
    move_files: bool = False,
    validate_pdfs: bool = True
) -> Dict[str, int]:
    """
    Sort all PDFs from outputs directory into NL folders.
    
    Args:
        outputs_dir: Source directory containing company outputs
        master_dir: Destination master sorted directory
        move_files: If True, move files; if False, copy files
        validate_pdfs: If True, validate PDF headers before sorting
    
    Returns:
        Dictionary with sorting statistics
    """
    print(f"\n{'='*70}")
    print(f"📊 PDF SORTING OPERATION")
    print(f"{'='*70}")
    print(f"Source:      {outputs_dir}")
    print(f"Destination: {master_dir}")
    print(f"Mode:        {'MOVE' if move_files else 'COPY'}")
    print(f"Validate:    {'YES' if validate_pdfs else 'NO'}")
    print(f"{'='*70}\n")
    
    # Statistics
    stats = {
        "total_found": 0,
        "sorted": 0,
        "unclassified": 0,
        "invalid": 0,
        "skipped": 0,
        "errors": 0,
        "by_nl": {i: 0 for i in range(1, MAX_NL + 1)}
    }
    
    # Find all PDF files recursively
    all_pdfs = list(outputs_dir.rglob("*.pdf"))
    stats["total_found"] = len(all_pdfs)
    
    print(f"🔍 Found {stats['total_found']} PDF files\n")
    
    for idx, pdf_path in enumerate(all_pdfs, 1):
        # Skip PDFs already in master sorted folder
        if master_dir in pdf_path.parents:
            stats["skipped"] += 1
            continue
        
        # Validate PDF if requested
        if validate_pdfs and not is_valid_pdf(pdf_path):
            dest_folder = master_dir / "INVALID_PDFS"
            stats["invalid"] += 1
            print(f"  [{idx}/{stats['total_found']}] ⚠️ INVALID PDF: {pdf_path.name}")
            try:
                if move_files:
                    safe_move_file(pdf_path, dest_folder)
                else:
                    safe_copy_file(pdf_path, dest_folder)
            except Exception as e:
                print(f"       ❌ Error: {e}")
                stats["errors"] += 1
            continue
        
        # Extract NL number from filename
        nl_num = extract_nl_number(pdf_path.name)
        
        if nl_num is None:
            # No NL number found - move to UNCLASSIFIED
            dest_folder = master_dir / "UNCLASSIFIED"
            stats["unclassified"] += 1
            print(f"  [{idx}/{stats['total_found']}] ❓ UNCLASSIFIED: {pdf_path.name}")
        else:
            # NL number found - move to appropriate NL folder
            dest_folder = master_dir / f"NL-{nl_num}"
            stats["by_nl"][nl_num] += 1
            stats["sorted"] += 1
            print(f"  [{idx}/{stats['total_found']}] ✅ NL-{nl_num:02d}: {pdf_path.name}")
        
        # Move or copy the file
        try:
            if move_files:
                safe_move_file(pdf_path, dest_folder)
            else:
                safe_copy_file(pdf_path, dest_folder)
        except Exception as e:
            print(f"       ❌ Error processing file: {e}")
            stats["errors"] += 1
    
    return stats

def print_sorting_summary(stats: Dict[str, int]) -> None:
    """Print detailed summary of sorting results"""
    print(f"\n{'='*70}")
    print(f"📊 SORTING SUMMARY")
    print(f"{'='*70}")
    print(f"Total PDFs found:           {stats['total_found']}")
    print(f"Successfully sorted:        {stats['sorted']}")
    print(f"Unclassified:               {stats['unclassified']}")
    print(f"Invalid PDFs:               {stats['invalid']}")
    print(f"Skipped (already sorted):   {stats['skipped']}")
    print(f"Errors:                     {stats['errors']}")
    
    print(f"\n📋 Distribution by NL Number:")
    print(f"{'-'*70}")
    
    # Print in columns for better readability
    cols = 3
    nl_items = [(nl, count) for nl, count in stats['by_nl'].items() if count > 0]
    
    for i in range(0, len(nl_items), cols):
        row_items = nl_items[i:i+cols]
        row_str = "  ".join([f"NL-{nl:02d}: {count:3d}" for nl, count in row_items])
        print(f"  {row_str}")
    
    if not nl_items:
        print("  (No PDFs sorted into NL folders)")
    
    print(f"{'='*70}")

# ============================================================================
# MAIN EXECUTION
# ============================================================================

def main():
    """Main execution function"""
    print("\n" + "="*70)
    print("🏥 NL DISCLOSURE PDF SORTER")
    print("="*70)
    
    # Check if outputs directory exists
    if not OUTPUTS_DIR.exists():
        print(f"\n❌ ERROR: Outputs directory not found: {OUTPUTS_DIR}")
        print(f"Please update OUTPUTS_DIR in the script to point to your actual outputs folder.")
        return
    
    print(f"\n✅ Outputs directory found: {OUTPUTS_DIR}")
    
    # Step 1: Create NL folder structure
    create_nl_folders(MASTER_DIR, MAX_NL)
    
    # Step 2: Get user preferences
    print(f"\n⚙️ CONFIGURATION")
    print(f"{'-'*70}")
    
    move_choice = input("Move files or copy? (move/copy, default: copy): ").strip().lower()
    move_files = (move_choice == "move")
    
    validate_choice = input("Validate PDF headers? (yes/no, default: yes): ").strip().lower()
    validate_pdfs = (validate_choice != "no")
    
    # Confirmation
    print(f"\n📋 Settings:")
    print(f"  • Mode: {'MOVE (files will be relocated)' if move_files else 'COPY (files will be duplicated)'}")
    print(f"  • Validation: {'ENABLED (invalid PDFs will be separated)' if validate_pdfs else 'DISABLED'}")
    
    proceed = input(f"\nProceed with sorting? (yes/no): ").strip().lower()
    if proceed != "yes":
        print("\n❌ Operation cancelled.")
        return
    
    # Step 3: Sort PDFs
    stats = segregate_all_company_pdfs(
        OUTPUTS_DIR,
        MASTER_DIR,
        move_files=move_files,
        validate_pdfs=validate_pdfs
    )
    
    # Step 4: Print summary
    print_sorting_summary(stats)
    
    # Final message
    print(f"\n✅ Sorting complete!")
    print(f"📂 Sorted PDFs location: {MASTER_DIR}")
    print(f"{'='*70}\n")

if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\n⚠️ Operation cancelled by user")
    except Exception as e:
        print(f"\n\n❌ Fatal error: {e}")
        import traceback
        traceback.print_exc()