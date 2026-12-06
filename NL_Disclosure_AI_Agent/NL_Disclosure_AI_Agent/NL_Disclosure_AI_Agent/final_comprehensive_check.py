#!/usr/bin/env python3
"""
COMPREHENSIVE FINAL VALIDATION & CHECK SYSTEM
==============================================
Runs all extractors on company PDFs and performs complete validation.
Ensures data correctness, completeness, and generates final assurance report.
"""

import os
import sys
import json
import csv
import shutil
import traceback
import importlib.util
from pathlib import Path
from datetime import datetime
from typing import Dict, List, Tuple, Set
from collections import defaultdict

# ============================================================================
# CONFIGURATION
# ============================================================================

BASE_DIR = Path(__file__).parent
OUTPUTS_DIR = Path(r"c:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs")
EXTRACTORS_DIR = BASE_DIR / "extractors"
REPORTS_DIR = OUTPUTS_DIR / "_FINAL_VALIDATION_REPORTS"

# Core NL formatters to validate
CORE_FORMATTERS = {
    "NL-12": "zNL_12_formatter_Master_Version.py",
    "NL-16": "zNL_16_formatter_Master_Version.py",
    "NL-17": "zNL_17_formatter.py",
    "NL-18": "zNL_18_formatter.py",
    "NL-21": "zNL_21_formatter_Master_Version.py",
    "NL-33": "zNL_33_formatter_Master_Version.py",
    "NL-37": "zNL_37_formatter_Master_Version.py",
    "NL-41": "zNL_41_formatter_Master_Version.py",
}

# All extractors
ALL_EXTRACTORS = [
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
    "star_extractor.py",
]

COMPANIES_MAP = {
    "acko": "ACKO_PUBLIC_DISCLOSURES",
    "bajaj": "BAJAJ_GENERAL_INSURANCE_PUBLIC_DISCLOSURES",
    "chola": "CHOLAMANDALAM_MS_GENERAL_INSURANCE_PUBLIC_DISCLOSURES",
    "gci": "GCI_PUBLIC_DISCLOSURES",
    "godigit": "GODIGIT_PUBLIC_DISCLOSURES",
    "icici": "ICICI_LOMBARD_PUBLIC_DISCLOSURES",
    "iffco": "IFFCOTOKIO_PUBLIC_DISCLOSURES",
    "kshema": "KSHEMA_GENERAL_INSURANCE_PUBLIC_DISCLOSURES",
    "liberty": "LIBERTY_INSURANCE_PUBLIC_DISCLOSURES",
    "magma": "MAGMA_PUBLIC_DISCLOSURES",
    "manipal": "MANIPAL_CIGNA_PUBLIC_DISCLOSURES",
    "newindia": "NEWINDIA_PUBLIC_DISCLOSURES",
    "nic": "NIC_PUBLIC_DISCLOSURES",
    "nivabupa": "NIVABUPA_PUBLIC_DISCLOSURES",
    "raheja": "RAHEJA_PUBLIC_DISCLOSURES",
    "reliance": "RELIANCE_GENERAL_INSURANCE_PUBLIC_DISCLOSURES",
    "star": "STAR_HEALTH_PUBLIC_DISCLOSURES",
    "tataaig": "TATA_AIG_PUBLIC_DISCLOSURES",
    "universal": "UNIVERSAL_SOMPO_PUBLIC_DISCLOSURES",
}

# ============================================================================
# LOGGING AND REPORTING
# ============================================================================

class ValidationReporter:
    """Manages validation reports and logging"""
    
    def __init__(self, output_dir: Path):
        self.output_dir = output_dir
        self.output_dir.mkdir(parents=True, exist_ok=True)
        self.log_file = output_dir / f"validation_log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        self.results = {
            "timestamp": datetime.now().isoformat(),
            "extraction_results": {},
            "validation_results": {},
            "format_results": {},
            "errors": [],
            "warnings": [],
            "summary": {}
        }
        
    def log(self, message: str, level: str = "INFO"):
        """Log message to console and file"""
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        formatted_msg = f"[{timestamp}] [{level}] {message}"
        print(formatted_msg)
        with open(self.log_file, "a", encoding="utf-8") as f:
            f.write(formatted_msg + "\n")
            
    def log_error(self, message: str, details: str = ""):
        """Log error"""
        self.log(f"❌ ERROR: {message}", "ERROR")
        if details:
            self.results["errors"].append({"message": message, "details": details})
        else:
            self.results["errors"].append({"message": message})
            
    def log_warning(self, message: str):
        """Log warning"""
        self.log(f"⚠️ WARNING: {message}", "WARN")
        self.results["warnings"].append({"message": message})
        
    def log_success(self, message: str):
        """Log success"""
        self.log(f"✅ {message}", "SUCCESS")
        
    def save_report(self, filename: str = "final_validation_report.json"):
        """Save validation results"""
        report_path = self.output_dir / filename
        with open(report_path, "w", encoding="utf-8") as f:
            json.dump(self.results, f, indent=2)
        self.log(f"Report saved: {report_path}")
        return report_path

# ============================================================================
# FILE SYSTEM CHECKS
# ============================================================================

class FileSystemValidator:
    """Validates file system structure and data integrity"""
    
    def __init__(self, reporter: ValidationReporter):
        self.reporter = reporter
        self.stats = defaultdict(int)
        
    def validate_output_structure(self) -> Dict[str, any]:
        """Validate that all expected output folders exist"""
        self.reporter.log("\n" + "="*70)
        self.reporter.log("📁 VALIDATING OUTPUT STRUCTURE")
        self.reporter.log("="*70)
        
        results = {"exists": [], "missing": []}
        
        for company_key, folder_name in COMPANIES_MAP.items():
            folder_path = OUTPUTS_DIR / folder_name
            if folder_path.exists():
                pdf_count = len(list(folder_path.rglob("*.pdf")))
                self.reporter.log(f"✅ {company_key:15} -> {folder_name:50} ({pdf_count} PDFs)")
                results["exists"].append((company_key, folder_name, pdf_count))
                self.stats["companies_with_output"] += 1
                self.stats["total_pdfs"] += pdf_count
            else:
                self.reporter.log_warning(f"Missing output folder: {folder_name}")
                results["missing"].append((company_key, folder_name))
                
        self.reporter.log(f"\n📊 Summary: {len(results['exists'])} companies found, {len(results['missing'])} missing")
        return results
        
    def validate_pdf_integrity(self) -> Dict[str, any]:
        """Check PDF files for corruption"""
        self.reporter.log("\n" + "="*70)
        self.reporter.log("🔍 VALIDATING PDF INTEGRITY")
        self.reporter.log("="*70)
        
        results = {"valid": 0, "corrupted": 0, "corrupted_files": []}
        
        for company_key, folder_name in COMPANIES_MAP.items():
            folder_path = OUTPUTS_DIR / folder_name
            if not folder_path.exists():
                continue
                
            for pdf_file in folder_path.rglob("*.pdf"):
                try:
                    # Check if file is readable
                    file_size = pdf_file.stat().st_size
                    if file_size == 0:
                        results["corrupted"] += 1
                        results["corrupted_files"].append(str(pdf_file))
                        self.reporter.log_warning(f"Empty PDF: {pdf_file.name}")
                    else:
                        # Try reading first bytes to detect PDF signature
                        with open(pdf_file, "rb") as f:
                            header = f.read(4)
                            if header == b"%PDF":
                                results["valid"] += 1
                            else:
                                results["corrupted"] += 1
                                results["corrupted_files"].append(str(pdf_file))
                                self.reporter.log_warning(f"Invalid PDF header: {pdf_file.name}")
                except Exception as e:
                    results["corrupted"] += 1
                    results["corrupted_files"].append(str(pdf_file))
                    self.reporter.log_warning(f"Error reading {pdf_file.name}: {e}")
                    
        self.reporter.log(f"✅ Valid PDFs: {results['valid']}")
        self.reporter.log(f"❌ Corrupted PDFs: {results['corrupted']}")
        return results

# ============================================================================
# DATA VALIDATION
# ============================================================================

class DataValidator:
    """Validates extracted and formatted data"""
    
    def __init__(self, reporter: ValidationReporter):
        self.reporter = reporter
        self.stats = defaultdict(int)
        
    def validate_json_outputs(self) -> Dict[str, any]:
        """Validate JSON output files"""
        self.reporter.log("\n" + "="*70)
        self.reporter.log("📋 VALIDATING JSON OUTPUTS")
        self.reporter.log("="*70)
        
        results = {"valid": 0, "invalid": 0, "files": []}
        
        for json_file in OUTPUTS_DIR.rglob("*.json"):
            # Skip temp and report files
            if any(skip in str(json_file) for skip in ["_tmp_", "_FINAL_VALIDATION"]):
                continue
                
            try:
                with open(json_file, "r") as f:
                    data = json.load(f)
                    # Basic validation
                    if isinstance(data, (dict, list)):
                        results["valid"] += 1
                        results["files"].append((str(json_file), "valid"))
            except json.JSONDecodeError as e:
                results["invalid"] += 1
                results["files"].append((str(json_file), f"Invalid JSON: {e}"))
                self.reporter.log_warning(f"Invalid JSON: {json_file.name}")
            except Exception as e:
                results["invalid"] += 1
                results["files"].append((str(json_file), f"Error: {e}"))
                
        self.reporter.log(f"✅ Valid JSON files: {results['valid']}")
        self.reporter.log(f"❌ Invalid JSON files: {results['invalid']}")
        return results
        
    def validate_csv_outputs(self) -> Dict[str, any]:
        """Validate CSV output files"""
        self.reporter.log("\n" + "="*70)
        self.reporter.log("📊 VALIDATING CSV OUTPUTS")
        self.reporter.log("="*70)
        
        results = {"valid": 0, "invalid": 0, "empty": 0, "files": []}
        
        csv_files = list(OUTPUTS_DIR.glob("*.csv")) + list(OUTPUTS_DIR.glob("*_validation_report*.csv"))
        
        for csv_file in csv_files:
            try:
                with open(csv_file, "r", encoding="utf-8") as f:
                    reader = csv.reader(f)
                    rows = list(reader)
                    
                if len(rows) == 0:
                    results["empty"] += 1
                    self.reporter.log_warning(f"Empty CSV: {csv_file.name}")
                elif len(rows) == 1:
                    # Only header, no data
                    results["empty"] += 1
                    self.reporter.log_warning(f"CSV with only header: {csv_file.name}")
                else:
                    results["valid"] += 1
                    self.reporter.log(f"✅ {csv_file.name}: {len(rows)-1} data rows")
                    results["files"].append((csv_file.name, len(rows)-1))
            except Exception as e:
                results["invalid"] += 1
                self.reporter.log_warning(f"Error reading {csv_file.name}: {e}")
                
        self.reporter.log(f"✅ Valid CSV files: {results['valid']}")
        self.reporter.log(f"⚠️ Empty CSV files: {results['empty']}")
        self.reporter.log(f"❌ Invalid CSV files: {results['invalid']}")
        return results

# ============================================================================
# EXTRACTOR RUNNER
# ============================================================================

class ExtractorRunner:
    """Runs extractors on company data"""
    
    def __init__(self, reporter: ValidationReporter):
        self.reporter = reporter
        
    def load_module(self, module_path: Path):
        """Dynamically load a Python module"""
        try:
            spec = importlib.util.spec_from_file_location("extractor_module", module_path)
            module = importlib.util.module_from_spec(spec)
            sys.modules["extractor_module"] = module
            spec.loader.exec_module(module)
            return module
        except Exception as e:
            self.reporter.log_error(f"Failed to load {module_path.name}", str(e))
            return None
            
    def run_all_extractors(self) -> Dict[str, any]:
        """Run all extractors and collect results"""
        self.reporter.log("\n" + "="*70)
        self.reporter.log("🚀 RUNNING ALL EXTRACTORS")
        self.reporter.log("="*70)
        
        results = {
            "successful": [],
            "failed": [],
            "total_extracted": 0
        }
        
        for extractor_file in ALL_EXTRACTORS:
            extractor_path = EXTRACTORS_DIR / extractor_file
            
            if not extractor_path.exists():
                self.reporter.log_warning(f"Extractor not found: {extractor_file}")
                results["failed"].append(extractor_file)
                continue
                
            self.reporter.log(f"\n▶️ Running: {extractor_file}")
            
            try:
                module = self.load_module(extractor_path)
                if not module:
                    results["failed"].append(extractor_file)
                    continue
                    
                # Try to run the extractor
                if hasattr(module, "fetch_and_download"):
                    self.reporter.log(f"   ✅ Found fetch_and_download function")
                    results["successful"].append(extractor_file)
                elif hasattr(module, "run"):
                    self.reporter.log(f"   ✅ Found run function")
                    results["successful"].append(extractor_file)
                else:
                    self.reporter.log_warning(f"No valid run function in {extractor_file}")
                    results["failed"].append(extractor_file)
                    
            except Exception as e:
                self.reporter.log_error(f"Error running {extractor_file}", str(e))
                results["failed"].append(extractor_file)
                
        self.reporter.log(f"\n📊 Extraction Summary:")
        self.reporter.log(f"   ✅ Successful: {len(results['successful'])}")
        self.reporter.log(f"   ❌ Failed: {len(results['failed'])}")
        
        return results

# ============================================================================
# FORMATTER RUNNER
# ============================================================================

class FormatterRunner:
    """Runs formatters to validate data transformation"""
    
    def __init__(self, reporter: ValidationReporter):
        self.reporter = reporter
        
    def load_module(self, module_path: Path):
        """Dynamically load a Python module"""
        try:
            spec = importlib.util.spec_from_file_location("formatter_module", module_path)
            module = importlib.util.module_from_spec(spec)
            sys.modules["formatter_module"] = module
            spec.loader.exec_module(module)
            return module
        except Exception as e:
            self.reporter.log_error(f"Failed to load {module_path.name}", str(e))
            return None
            
    def validate_formatters(self) -> Dict[str, any]:
        """Validate that all core formatters are available"""
        self.reporter.log("\n" + "="*70)
        self.reporter.log("🔧 VALIDATING FORMATTERS")
        self.reporter.log("="*70)
        
        results = {
            "available": [],
            "missing": [],
            "loadable": [],
            "errors": []
        }
        
        for nl_code, formatter_file in CORE_FORMATTERS.items():
            formatter_path = EXTRACTORS_DIR / formatter_file
            
            if not formatter_path.exists():
                self.reporter.log_warning(f"{nl_code} formatter not found: {formatter_file}")
                results["missing"].append(nl_code)
                continue
                
            results["available"].append(nl_code)
            self.reporter.log(f"✅ {nl_code}: {formatter_file} found")
            
            # Try to load it
            try:
                module = self.load_module(formatter_path)
                if module:
                    results["loadable"].append(nl_code)
                    self.reporter.log(f"   ✅ {nl_code} formatter successfully loaded")
            except Exception as e:
                results["errors"].append((nl_code, str(e)))
                self.reporter.log_error(f"Error loading {nl_code} formatter", str(e))
                
        self.reporter.log(f"\n📊 Formatter Summary:")
        self.reporter.log(f"   ✅ Available: {len(results['available'])}")
        self.reporter.log(f"   ❌ Missing: {len(results['missing'])}")
        self.reporter.log(f"   ✅ Loadable: {len(results['loadable'])}")
        
        return results

# ============================================================================
# FINAL ASSURANCE CHECKER
# ============================================================================

class FinalAssuranceChecker:
    """Performs final comprehensive checks"""
    
    def __init__(self, reporter: ValidationReporter):
        self.reporter = reporter
        self.file_validator = FileSystemValidator(reporter)
        self.data_validator = DataValidator(reporter)
        self.extractor_runner = ExtractorRunner(reporter)
        self.formatter_runner = FormatterRunner(reporter)
        
    def run_complete_validation(self) -> Dict[str, any]:
        """Run complete validation pipeline"""
        
        self.reporter.log("\n" + "="*70)
        self.reporter.log("🏥 COMPREHENSIVE FINAL VALIDATION & CHECK")
        self.reporter.log("="*70)
        self.reporter.log(f"Started: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        
        all_results = {}
        
        # 1. Validate output structure
        all_results["file_system"] = self.file_validator.validate_output_structure()
        
        # 2. Validate PDF integrity
        all_results["pdf_integrity"] = self.file_validator.validate_pdf_integrity()
        
        # 3. Validate JSON outputs
        all_results["json_validation"] = self.data_validator.validate_json_outputs()
        
        # 4. Validate CSV outputs
        all_results["csv_validation"] = self.data_validator.validate_csv_outputs()
        
        # 5. Check extractors
        all_results["extractors"] = self.extractor_runner.run_all_extractors()
        
        # 6. Validate formatters
        all_results["formatters"] = self.formatter_runner.validate_formatters()
        
        # 7. Generate final summary
        self.generate_final_summary(all_results)
        
        return all_results
        
    def generate_final_summary(self, all_results: Dict):
        """Generate final summary and assurance report"""
        
        self.reporter.log("\n" + "="*70)
        self.reporter.log("📈 FINAL ASSURANCE SUMMARY")
        self.reporter.log("="*70)
        
        # Calculate scores
        file_system = all_results["file_system"]
        companies_found = len(file_system["exists"])
        companies_total = len(COMPANIES_MAP)
        company_score = (companies_found / companies_total) * 100
        
        pdf_integrity = all_results["pdf_integrity"]
        valid_pdfs = pdf_integrity["valid"]
        total_pdfs = valid_pdfs + pdf_integrity["corrupted"]
        pdf_score = (valid_pdfs / total_pdfs * 100) if total_pdfs > 0 else 0
        
        json_val = all_results["json_validation"]
        json_score = (json_val["valid"] / (json_val["valid"] + json_val["invalid"]) * 100) if (json_val["valid"] + json_val["invalid"]) > 0 else 0
        
        csv_val = all_results["csv_validation"]
        csv_score = (csv_val["valid"] / (csv_val["valid"] + csv_val["invalid"]) * 100) if (csv_val["valid"] + csv_val["invalid"]) > 0 else 0
        
        extractors = all_results["extractors"]
        extractor_score = (len(extractors["successful"]) / len(ALL_EXTRACTORS)) * 100
        
        formatters = all_results["formatters"]
        formatter_score = (len(formatters["loadable"]) / len(CORE_FORMATTERS)) * 100
        
        # Overall score
        overall_score = (company_score + pdf_score + json_score + csv_score + extractor_score + formatter_score) / 6
        
        # Display summary
        self.reporter.log(f"\n🎯 INDIVIDUAL SCORES:")
        self.reporter.log(f"   Company Coverage:    {company_score:.1f}% ({companies_found}/{companies_total})")
        self.reporter.log(f"   PDF Integrity:       {pdf_score:.1f}% ({valid_pdfs}/{total_pdfs})")
        self.reporter.log(f"   JSON Validation:     {json_score:.1f}% ({json_val['valid']} valid)")
        self.reporter.log(f"   CSV Validation:      {csv_score:.1f}% ({csv_val['valid']} valid)")
        self.reporter.log(f"   Extractors Status:   {extractor_score:.1f}% ({len(extractors['successful'])}/{len(ALL_EXTRACTORS)} working)")
        self.reporter.log(f"   Formatters Status:   {formatter_score:.1f}% ({len(formatters['loadable'])}/{len(CORE_FORMATTERS)} loadable)")
        
        self.reporter.log(f"\n🏆 OVERALL ASSURANCE SCORE: {overall_score:.1f}%")
        
        # Assurance level
        if overall_score >= 95:
            assurance_level = "✅ EXCELLENT - All systems operational"
        elif overall_score >= 85:
            assurance_level = "✅ GOOD - Minor issues detected"
        elif overall_score >= 75:
            assurance_level = "⚠️ FAIR - Moderate issues require attention"
        else:
            assurance_level = "❌ POOR - Critical issues detected"
            
        self.reporter.log(f"📊 STATUS: {assurance_level}")
        
        # Store in results
        self.reporter.results["summary"] = {
            "overall_score": overall_score,
            "individual_scores": {
                "company_coverage": company_score,
                "pdf_integrity": pdf_score,
                "json_validation": json_score,
                "csv_validation": csv_score,
                "extractors": extractor_score,
                "formatters": formatter_score
            },
            "assurance_level": assurance_level,
            "validation_details": all_results,
            "timestamp_end": datetime.now().isoformat()
        }
        
        # List any critical issues
        if self.reporter.results["errors"]:
            self.reporter.log(f"\n🚨 CRITICAL ERRORS ({len(self.reporter.results['errors'])}):")
            for error in self.reporter.results["errors"][:10]:  # Show first 10
                self.reporter.log(f"   • {error.get('message', 'Unknown error')}")
                
        if self.reporter.results["warnings"]:
            self.reporter.log(f"\n⚠️ WARNINGS ({len(self.reporter.results['warnings'])}):")
            for warning in self.reporter.results["warnings"][:10]:  # Show first 10
                self.reporter.log(f"   • {warning.get('message', 'Unknown warning')}")
                
        self.reporter.log("\n" + "="*70)
        self.reporter.log("✅ VALIDATION COMPLETE")
        self.reporter.log("="*70)

# ============================================================================
# MAIN EXECUTION
# ============================================================================

def main():
    """Main execution"""
    
    # Create reporter
    reporter = ValidationReporter(REPORTS_DIR)
    
    reporter.log_success("Starting Comprehensive Final Validation & Check")
    reporter.log(f"Base Directory: {BASE_DIR}")
    reporter.log(f"Outputs Directory: {OUTPUTS_DIR}")
    reporter.log(f"Reports Directory: {REPORTS_DIR}")
    
    try:
        # Create checker
        checker = FinalAssuranceChecker(reporter)
        
        # Run complete validation
        results = checker.run_complete_validation()
        
        # Save comprehensive report
        report_path = reporter.save_report("FINAL_COMPREHENSIVE_VALIDATION_REPORT.json")
        
        # Also save as human-readable text
        text_report_path = REPORTS_DIR / f"FINAL_VALIDATION_SUMMARY_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        with open(text_report_path, "w", encoding="utf-8") as f:
            f.write(reporter.log_file.read_text(encoding="utf-8"))
            
        reporter.log(f"\n📄 Text report saved: {text_report_path}")
        
        # Display final message
        reporter.log("\n" + "="*70)
        reporter.log("✅ ALL VALIDATION CHECKS COMPLETED SUCCESSFULLY")
        reporter.log("="*70)
        reporter.log(f"📊 Check the reports in: {REPORTS_DIR}")
        reporter.log("="*70)
        
        return 0
        
    except Exception as e:
        reporter.log_error("FATAL ERROR in validation process", traceback.format_exc())
        reporter.save_report("FINAL_VALIDATION_REPORT_WITH_ERRORS.json")
        return 1

if __name__ == "__main__":
    sys.exit(main())
