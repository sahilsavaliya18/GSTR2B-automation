import os
import pandas as pd
from pathlib import Path

def create_client_folders(excel_file: str, root_folder="ALL_CLIENTS", financial_years=None):
    if financial_years is None:
        financial_years = ["2024_25", "2025_26", "2026_27", "2027_28"]
        
    print("=== Client Folder Creator for CA ===\n")
    
    # Column name in Excel that contains client names
    client_column = "CLIENT_NAME"                      # ← CHANGE if different
    
    # Read Excel file
    try:
        df = pd.read_excel(excel_file)
        clients = df[client_column].dropna().astype(str).str.strip().tolist()
        print(f"✅ Found {len(clients)} clients in Excel file.\n")
    except Exception as e:
        print(f"❌ Error reading Excel: {e}")
        print("Please check file path and column name.")
        return
    
    # Create root folder
    root_path = Path(root_folder)
    root_path.mkdir(exist_ok=True)
    print(f"Root folder created: {root_path}\n")
    
    # Subfolders that will be created under each FY
    gst_subfolders = ["GSTR_R1", "GSTR_2B", "GSTR_3B"]
    
    # Create structure for each client
    created = 0
    for client in clients:
        if not client or client.lower() == 'nan':
            continue
            
        client_path = root_path / client
        
        try:
            # Create client main folder
            client_path.mkdir(exist_ok=True)
            
            # Create GST_RETURNS folder
            gst_returns = client_path / "GST_RETURNS"
            gst_returns.mkdir(exist_ok=True)
            
            # Create folders for each financial year
            for fy in financial_years:
                fy_path = gst_returns / f"FY_{fy}"
                fy_path.mkdir(exist_ok=True)
                
                # Create GSTR subfolders
                for sub in gst_subfolders:
                    (fy_path / sub).mkdir(exist_ok=True)
            
            print(f"✅ Created: {client}")
            created += 1
            
        except Exception as e:
            print(f"❌ Error creating folders for {client}: {e}")
    
    print("\n" + "="*50)
    print(f"🎉 DONE! {created} client folders created successfully.")
    print(f"Location: {root_path.absolute()}")
    print("="*50)

if __name__ == "__main__":
    # Example usage for manual execution
    create_client_folders(excel_file=r"D:\OneDrive\Desktop\pinecode rsi\GST\WORKING\GST_REGISTER.xlsx")