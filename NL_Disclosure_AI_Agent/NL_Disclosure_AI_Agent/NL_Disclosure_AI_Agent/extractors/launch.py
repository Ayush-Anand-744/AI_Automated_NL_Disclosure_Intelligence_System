import subprocess
import sys
import os

if __name__ == "__main__":
    script_path = os.path.join(os.path.dirname(__file__), "chi_extractor.py")
    
    print("🚀 Launching Streamlit dashboard...")
    print(f"📄 Script: {script_path}")
    print("🌐 Opening browser at http://localhost:8501\n")
    
    subprocess.run([
        sys.executable, 
        "-m", 
        "streamlit", 
        "run", 
        script_path
    ])