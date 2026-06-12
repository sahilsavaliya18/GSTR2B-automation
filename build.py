import os
import subprocess
import sys

def main():
    print("=== GSTR-2B Automation Compiler ===")
    print("Installing PyInstaller if missing...")
    subprocess.run([sys.executable, "-m", "pip", "install", "pyinstaller"])
    
    print("\nBuilding GSTR2B Automation Desktop App...")
    
    # We must include the FRONTEND, SCRIPT, and FOLDERS.py in the final .exe
    cmd = [
        "pyinstaller",
        "--name", "GSTR2B_Automation",
        "--noconsole",  # Hides the black terminal window for a pure desktop app experience
        "--add-data", f"src{os.pathsep}src",
        # Ensure Playwright dependencies are packed
        "--hidden-import", "playwright",
        "--hidden-import", "yagmail",
        "--hidden-import", "pandas",
        "--hidden-import", "openpyxl",
        "--hidden-import", "dotenv",
        r"src\app\desktop_app.py"
    ]
    
    print("Running command:", " ".join(cmd))
    subprocess.run(cmd)
    
    print("\n" + "="*50)
    print("✅ Build complete! ")
    print("Your final standalone software is located in the 'dist/GSTR2B_Automation' folder.")
    print("="*50)

if __name__ == "__main__":
    main()
