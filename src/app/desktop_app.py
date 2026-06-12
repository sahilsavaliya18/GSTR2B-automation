import webview
import os
import subprocess
import json
import sys

class Api:
    def select_excel_file(self):
        file_types = ('Excel Files (*.xlsx;*.xls)', 'All files (*.*)')
        result = webview.windows[0].create_file_dialog(
            webview.OPEN_DIALOG, allow_multiple=False, file_types=file_types # type: ignore
        )
        if result and len(result) > 0:
            return result[0]
        return None

    def select_folder(self):
        result = webview.windows[0].create_file_dialog(
            webview.FOLDER_DIALOG, allow_multiple=False # type: ignore
        )
        if result and len(result) > 0:
            return result[0]
        return None

    def generate_folders(self, excel_path, root_folder="ALL_CLIENTS"):
        print(f"\n--- Generating Folders for: {excel_path} (Output: {root_folder}) ---")
        if not excel_path:
            return "Error: No Excel file selected."
            
        project_root = getattr(sys, '_MEIPASS', os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
        
        if project_root not in sys.path:
            sys.path.append(project_root)
            
        try:
            from src.core import folders
            # Call the refactored function
            folders.create_client_folders(excel_file=excel_path, root_folder=root_folder)
            return "SUCCESS"
        except Exception as e:
            print(f"Error generating folders: {e}")
            return f"Error: {str(e)}"

    def run_gstr2b_fetch(self, payload):
        print(f"\n--- Received Payload from UI ---")
        print(json.dumps(payload, indent=2))
        
        excel_path = payload.get("excel_path", "")
        resolved_periods = payload.get("resolved_periods", [])
        
        # We need the path to the project root to run src/core/main.py
        project_root = getattr(sys, '_MEIPASS', os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))
        
        # Save payload to a file so main.py can read multiline email bodies
        payload_file = os.path.join(project_root, ".run_payload.json")
        with open(payload_file, "w", encoding="utf-8") as f:
            json.dump(payload, f)
        
        for p in resolved_periods:
            month = p.get('month')
            year = p.get('year')
            
            # Setup sys.argv so main() reads it correctly
            old_argv = sys.argv.copy()
            sys.argv = ["main.py", "--payload-file", payload_file]
            if excel_path:
                sys.argv.extend(["--excel-path", excel_path])
            if month and year:
                sys.argv.extend(["--month", str(month), "--year", str(year)])
            
            print(f"Executing In-Process: {' '.join(sys.argv)}")
            
            # Ensure src is in path so we can import core.main
            src_dir = os.path.join(project_root, "src")
            if src_dir not in sys.path:
                sys.path.insert(0, src_dir)
            
            try:
                from core import main # type: ignore
                main.main()
            except SystemExit as e:
                print(f"SystemExit from main: {e.code}")
                # We can't return "ERROR" if it's a successful exit (0) 
                # but if there are no clients it's an exit(0)
                if e.code != 0 and e.code is not None:
                    return f"ERROR: Script exited with code {e.code}. Check the excel file and logs."
                else:
                    return "ERROR: No clients marked with RUN=Y or invalid selection."
            except Exception as e:
                print(f"Error executing main: {e}")
                return f"ERROR: {str(e)}"
            finally:
                sys.argv = old_argv
            
        print("--- Fetch Completed ---")
        return "SUCCESS"

if __name__ == '__main__':
    api = Api()
    
    # Handle paths correctly whether running as Python script or compiled .exe
    project_root = getattr(sys, '_MEIPASS', os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))
        
    html_path = os.path.join(project_root, "src", "frontend", "frontend.html")
    
    # Disable HTTP server if not needed, but pywebview uses it for local files usually
    window = webview.create_window(
        "GSTR-2B Fetch Software", 
        url=html_path, 
        js_api=api, 
        width=1200, 
        height=800
    )
    
    webview.start()
