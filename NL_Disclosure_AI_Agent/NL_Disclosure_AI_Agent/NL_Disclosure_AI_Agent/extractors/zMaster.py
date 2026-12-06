import subprocess
import time
import os
import sys
import shutil
import re
from pathlib import Path

# Fix encoding for Windows
if sys.platform == 'win32':
    import io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')

# Set console code page to UTF-8 on Windows
if os.name == 'nt':
    os.system('chcp 65001 >nul 2>&1')

# ============================================================================
# CONFIGURATION - UPDATE THIS PATH TO YOUR EXTRACTORS FOLDER
# ============================================================================
BASE_DIR = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\NL_Disclosure_AI_Agent\NL_Disclosure_AI_Agent\extractors"
ORGANIZED_OUTPUT = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\organized_outputs"
# ============================================================================

# Company configurations
COMPANIES = [
    ("acko_extractor.py", 8501, "ACKO", "outputs/ACKO_PUBLIC_DISCLOSURES"),
    ("bajaj_extractor.py", 8502, "BAJAJ", "outputs/BAJAJ_PUBLIC_DISCLOSURES"),
    ("chola_extractor.py", 8503, "CHOLA", "outputs/CHOLA_PUBLIC_DISCLOSURES"),
    ("gci_extractor.py", 8504, "GCI", "outputs/GCI_PUBLIC_DISCLOSURES"),
    ("godigit_extractor.py", 8505, "GODIGIT", "outputs/GODIGIT_PUBLIC_DISCLOSURES"),
    ("icici_lombard_extractor.py", 8506, "ICICI_LOMBARD", "outputs/ICICI_LOMBARD_PUBLIC_DISCLOSURES"),
    ("iffcotokio_extractor.py", 8507, "IFFCOTOKIO", "outputs/IFFCOTOKIO_PUBLIC_DISCLOSURES"),
    ("indusind_reliance_extractor.py", 8508, "RELIANCE", "outputs/RELIANCE_GENERAL_INSURANCE_PUBLIC_DISCLOSURES"),
    ("kshema_extractor.py", 8509, "KSHEMA", "outputs/KSHEMA_PUBLIC_DISCLOSURES"),
    ("liberty_extractor.py", 8510, "LIBERTY", "outputs/LIBERTY_PUBLIC_DISCLOSURES"),
    ("magma_extractor.py", 8511, "MAGMA", "outputs/MAGMA_PUBLIC_DISCLOSURES"),
    ("manipal_extractor.py", 8512, "MANIPAL_CIGNA", "outputs/MANIPAL_CIGNA_PUBLIC_DISCLOSURES"),
    ("newindia_extractor.py", 8513, "NEWINDIA", "outputs/NEWINDIA_PUBLIC_DISCLOSURES"),
    ("nic_extractor.py", 8514, "NIC", "outputs/NIC_PUBLIC_DISCLOSURES"),
    ("nivabupna_extractor.py", 8515, "NIVA_BUPA", "outputs/NIVA_BUPA_PUBLIC_DISCLOSURES"),
    ("raheja_extractor.py", 8516, "RAHEJA", "outputs/RAHEJA_PUBLIC_DISCLOSURES"),
    ("tataaig_extractor.py", 8517, "TATA_AIG", "outputs/TATA_AIG_PUBLIC_DISCLOSURES"),
    ("universal_sompo_extractor.py", 8518, "UNIVERSAL_SOMPO", "outputs/UNIVERSAL_SOMPO_PUBLIC_DISCLOSURES"),
]

def print_header(title):
    """Print a formatted header"""
    print("\n" + "="*80)
    print(f"  {title}")
    print("="*80)

def launch_all_extractors():
    """Launch all 18 Streamlit extractors with proper encoding"""
    print_header("STEP 1: LAUNCHING 18 STREAMLIT EXTRACTORS")
    
    processes = []
    urls = []
    
    # Set UTF-8 encoding environment variable
    env = os.environ.copy()
    env['PYTHONIOENCODING'] = 'utf-8'
    
    for filename, port, company, _ in COMPANIES:
        filepath = os.path.join(BASE_DIR, filename)
        
        if not os.path.exists(filepath):
            print(f"[X] File not found: {filepath}")
            continue
        
        print(f"[*] Launching {company:<20} on port {port}...")
        
        try:
            # Create startup script to set encoding
            startup_cmd = f'set PYTHONIOENCODING=utf-8 && streamlit run "{filepath}" --server.port {port} --server.headless true'
            
            process = subprocess.Popen(
                startup_cmd,
                shell=True,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                env=env
            )
            processes.append(process)
            urls.append(f"http://localhost:{port}")
            print(f"    [OK] Started successfully")
            time.sleep(0.5)
        except Exception as e:
            print(f"    [ERROR] {e}")
    
    print(f"\n[OK] Launched {len(processes)} extractors")
    print(f"[WAIT] Waiting 15 seconds for apps to fully start...")
    time.sleep(15)
    
    # Open Chrome tabs
    if urls:
        print(f"\n[CHROME] Opening {len(urls)} tabs...")
        try:
            urls_str = ' '.join(urls)
            subprocess.run(f'start chrome {urls_str}', shell=True)
            print("[OK] Chrome tabs opened!")
        except Exception as e:
            print(f"[ERROR] Could not open Chrome: {e}")
            print("\n[INFO] Manual URLs:")
            for i, url in enumerate(urls, 1):
                print(f"   {i:2d}. {url}")
    
    return processes

def detect_nl_number(filename):
    """Detect NL number from filename"""
    filename_upper = filename.upper()
    
    patterns = [
        r'NL[-_\s]*(\d+)',
        r'FORM[-_\s]*(\d+)',
        r'SCHEDULE[-_\s]*(\d+)',
    ]
    
    for pattern in patterns:
        match = re.search(pattern, filename_upper)
        if match:
            num = match.group(1)
            return f"NL_{num}"
    
    return "Consolidated"

def extract_year_quarter(filepath):
    """Extract year and quarter from file path"""
    path_upper = str(filepath).upper()
    
    # Extract year
    year = "UNKNOWN"
    year_match = re.search(r'(\d{4}[-_]\d{2,4})', path_upper)
    if year_match:
        year = year_match.group(1).replace('_', '-')
    else:
        year_match = re.search(r'(\d{4})', path_upper)
        if year_match:
            year = year_match.group(1)
    
    # Extract quarter
    quarter = "UNKNOWN"
    quarter_patterns = [
        (r'\bQ1\b', 'Q1'),
        (r'\bQ2\b', 'Q2'),
        (r'\bQ3\b', 'Q3'),
        (r'\bQ4\b', 'Q4'),
        (r'1ST.QUARTER', 'Q1'),
        (r'2ND.QUARTER', 'Q2'),
        (r'3RD.QUARTER', 'Q3'),
        (r'4TH.QUARTER', 'Q4'),
    ]
    
    for pattern, q_name in quarter_patterns:
        if re.search(pattern, path_upper):
            quarter = q_name
            break
    
    return year, quarter

def organize_files():
    """Organize all downloaded files"""
    print_header("STEP 2: ORGANIZING DOWNLOADED FILES")
    
    # Create output directories
    os.makedirs(ORGANIZED_OUTPUT, exist_ok=True)
    company_folder = os.path.join(ORGANIZED_OUTPUT, "1_Company_Folders")
    nl_folder = os.path.join(ORGANIZED_OUTPUT, "2_NL_Sorted")
    os.makedirs(company_folder, exist_ok=True)
    os.makedirs(nl_folder, exist_ok=True)
    
    # Create NL subdirectories
    for i in range(1, 47):
        os.makedirs(os.path.join(nl_folder, f"NL_{i}"), exist_ok=True)
    os.makedirs(os.path.join(nl_folder, "Consolidated"), exist_ok=True)
    
    total_files = 0
    
    # Process each company
    for filename, port, company, output_dir in COMPANIES:
        print(f"\n[PROCESS] {company}...")
        
        # Get absolute path
        if not os.path.isabs(output_dir):
            output_path = os.path.join(BASE_DIR, output_dir)
        else:
            output_path = output_dir
        
        if not os.path.exists(output_path):
            print(f"    [WARN] Output folder not found: {output_path}")
            continue
        
        files_found = 0
        for root, dirs, files in os.walk(output_path):
            for file in files:
                if not (file.endswith('.pdf') or file.endswith('.zip')):
                    continue
                
                source = os.path.join(root, file)
                year, quarter = extract_year_quarter(source)
                nl_num = detect_nl_number(file)
                
                # Create company folder
                comp_folder_name = f"{company}_{year}_{quarter}"
                comp_folder_path = os.path.join(company_folder, comp_folder_name)
                os.makedirs(comp_folder_path, exist_ok=True)
                
                # Create new filename
                ext = os.path.splitext(file)[1]
                if nl_num == "Consolidated":
                    new_name = f"Consolidated_{year}_{quarter}_{company}{ext}"
                else:
                    new_name = f"{nl_num}_{year}_{quarter}_{company}{ext}"
                
                # Copy to both locations
                try:
                    dest1 = os.path.join(comp_folder_path, new_name)
                    shutil.copy2(source, dest1)
                    
                    nl_dest_folder = os.path.join(nl_folder, nl_num)
                    dest2 = os.path.join(nl_dest_folder, new_name)
                    shutil.copy2(source, dest2)
                    
                    files_found += 1
                    total_files += 1
                    print(f"    [OK] {file[:40]:<40} -> {nl_num}")
                except Exception as e:
                    print(f"    [ERROR] Failed to copy {file}: {e}")
        
        if files_found == 0:
            print(f"    [INFO] No files found")
        else:
            print(f"    [OK] Processed {files_found} files")
    
    print(f"\n{'='*80}")
    print(f"[SUCCESS] ORGANIZATION COMPLETE!")
    print(f"{'='*80}")
    print(f"[STATS] Total files organized: {total_files}")
    print(f"\n[LOCATION] {ORGANIZED_OUTPUT}")
    print(f"    +-- 1_Company_Folders/")
    print(f"    |   +-- ACKO_2024-25_Q1/")
    print(f"    |   +-- BAJAJ_2024-25_Q1/")
    print(f"    |   +-- ...")
    print(f"    +-- 2_NL_Sorted/")
    print(f"        +-- NL_1/")
    print(f"        +-- NL_2/")
    print(f"        +-- ...")
    print(f"        +-- NL_46/")
    print(f"        +-- Consolidated/")

def show_urls():
    """Display all dashboard URLs"""
    print_header("DASHBOARD URLs")
    for i, (_, port, company, _) in enumerate(COMPANIES, 1):
        print(f"  {i:2d}. http://localhost:{port:4d}  -  {company}")

def main():
    """Main function"""
    print("\n" + "="*80)
    print("  NL DISCLOSURE MASTER ORCHESTRATOR - ENCODING FIXED".center(80))
    print("="*80)
    
    print("\n[INFO] What this script does:")
    print("   1. Launches 18 Streamlit extractors (one per insurance company)")
    print("   2. Opens 18 Chrome tabs with UI dashboards")
    print("   3. Organizes downloaded files into structured folders")
    print("   4. Renames files: NL_(Number)_Year_Quarter_Company")
    print("   5. Sorts files into NL_1 through NL_46 folders")
    
    print("\n[TIP] If you see Unicode errors in the extractors:")
    print("      Run 'fix_unicode_emojis.py' first to fix the extractor files")
    
    input("\n[PROMPT] Press ENTER to start launching extractors...")
    
    # Launch extractors
    processes = launch_all_extractors()
    
    if not processes:
        print("\n[ERROR] No extractors were launched. Check your BASE_DIR path.")
        return
    
    print("\n" + "="*80)
    print("  [SUCCESS] ALL EXTRACTORS ARE RUNNING!")
    print("="*80)
    print("\n[NEXT] Steps:")
    print("   1. Use the Chrome tabs to select year, quarter, and download files")
    print("   2. When done downloading, come back here")
    print("   3. Choose option to organize files")
    
    # Menu loop
    try:
        while True:
            print("\n" + "="*80)
            print("  MENU")
            print("="*80)
            print("  1. Organize downloaded files")
            print("  2. Show dashboard URLs again")
            print("  3. Stop all extractors and exit")
            print("="*80)
            
            choice = input("\n[PROMPT] Enter choice (1-3): ").strip()
            
            if choice == '1':
                organize_files()
            elif choice == '2':
                show_urls()
            elif choice == '3':
                print("\n[STOP] Stopping all extractors...")
                break
            else:
                print("[ERROR] Invalid choice. Please enter 1, 2, or 3.")
    
    except KeyboardInterrupt:
        print("\n\n[INTERRUPT] Keyboard interrupt received...")
    
    finally:
        print("\n[CLEANUP] Terminating processes...")
        for proc in processes:
            try:
                proc.terminate()
            except:
                pass
        
        time.sleep(2)
        
        for proc in processes:
            try:
                proc.kill()
            except:
                pass
        
        print("[OK] All processes stopped")
        print("\n[GOODBYE] Thanks for using the orchestrator!")

if __name__ == "__main__":
    main()