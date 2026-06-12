import os
import shutil
from pathlib import Path

def main():
    root = Path(r"d:\OneDrive\Desktop\pinecode rsi\GST")
    
    # 1. Create new directories
    dirs_to_create = [
        "src/core",
        "src/app",
        "src/frontend",
        "data/clients",
        "data/working"
    ]
    for d in dirs_to_create:
        (root / d).mkdir(parents=True, exist_ok=True)
        print(f"Created directory: {d}")
        
    # 2. Move files
    moves = [
        ("SCRIPT/config.py", "src/core/config.py"),
        ("SCRIPT/main.py", "src/core/main.py"),
        ("SCRIPT/gst_portal.py", "src/core/gst_portal.py"),
        ("SCRIPT/gst_api.py", "src/core/gst_api.py"),
        ("SCRIPT/json_to_excel.py", "src/core/json_to_excel.py"),
        ("SCRIPT/email_sender.py", "src/core/email_sender.py"),
        ("SCRIPT/file_manager.py", "src/core/file_manager.py"),
        ("SCRIPT/run_log.py", "src/core/run_log.py"),
        ("SCRIPT/run_report.py", "src/core/run_report.py"),
        ("FOLDERS.py", "src/core/folders.py"),
        ("APP/desktop_app.py", "src/app/desktop_app.py"),
        ("FRONTEND/frontend.html", "src/frontend/frontend.html"),
        ("FRONTEND/frontend.css", "src/frontend/frontend.css"),
        ("FRONTEND/frontend.js", "src/frontend/frontend.js"),
        ("WORKING/GST_REGISTER.xlsx", "data/working/GST_REGISTER.xlsx"),
        ("SCRIPT/requirements.txt", "requirements.txt"),
    ]
    
    for src, dst in moves:
        src_path = root / src
        dst_path = root / dst
        if src_path.exists():
            shutil.move(str(src_path), str(dst_path))
            print(f"Moved {src} to {dst}")
            
    # 3. Delete files and folders
    deletes = [
        "SCRIPT/fix_json_to_excel.py",
        "WORKING/prompt.sty",
        "clean.py",
        "desktop_app.py",  # The duplicate in root
        "APP/.run_payload.json"
    ]
    for f in deletes:
        p = root / f
        if p.exists():
            if p.is_file():
                p.unlink()
            else:
                shutil.rmtree(str(p))
            print(f"Deleted {f}")
            
    delete_dirs = [
        "SCRIPT/captured_apis",
        "_devtools_capture",
        "_temp_downloads",
        "ALL_CLIENTS",
        "NEW_CLIENTS",
        "WORKING",
        "APP",
        "FRONTEND",
        "SCRIPT"
    ]
    for d in delete_dirs:
        p = root / d
        if p.exists():
            try:
                shutil.rmtree(str(p))
                print(f"Deleted directory {d}")
            except Exception as e:
                print(f"Could not delete {d}: {e}")

if __name__ == "__main__":
    main()
