#!/usr/bin/env python3
import pandas as pd
from pathlib import Path

def check_generated_checklist():
    # Find most recent checklist
    output_dir = Path('/Users/william.ihlenfeldt/QA Process Tools/output')
    latest_file = max(output_dir.glob('QA_Checklist_*.xlsx'), key=lambda x: x.stat().st_mtime)
    
    print(f"\nAnalyzing checklist: {latest_file.name}")
    print("-" * 50)
    
    # Load both sheets without headers
    overview = pd.read_excel(latest_file, sheet_name='Overview', header=None)
    promotions = pd.read_excel(latest_file, sheet_name='Promotion Verification', header=None)
    
    print("\nOverview Sheet:")
    print(f"- Rows: {len(overview)}")
    print(f"- Columns: {len(overview.columns)}")
    print("\nFirst 20 rows:")
    print("-" * 50)
    for idx, row in overview.head(20).iterrows():
        # Print non-empty values
        values = [str(val) for val in row if str(val) != 'nan']
        if values:
            print(values)
            
    print("\nPromotion Verification Sheet:")
    print(f"- Rows: {len(promotions)}")
    print(f"- Columns: {len(promotions.columns)}")
    print("\nFirst few rows (headers and data):")
    print("-" * 50)
    for idx, row in promotions.head(5).iterrows():
        # Print non-empty values
        values = [str(val) for val in row if str(val) != 'nan']
        if values:
            print(values)

if __name__ == '__main__':
    check_generated_checklist()