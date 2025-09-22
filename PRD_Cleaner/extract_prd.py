#!/usr/bin/env python3
"""
PRD Scoring Config → QA Report (Cleaner Only)
--------------------------------------------

Purpose
- Ingest a Program Requirements Document (PRD) and extract only the **Scoring Config** details QA cares about
- Normalize messy headers (multi‑line / exported CSV quirks)
- Emit outputs in chosen format (CSV, Excel, or Markdown)

Supported Inputs
- **XLSX/XLSM**: reads the sheet named `Scoring Config` (case‑insensitive); falls back to first sheet if not found
- **CSV**: reads a CSV export of the Scoring Config sheet
  • Handles complex CSV formats with instruction rows

Quickstart
- `pip install -U pandas openpyxl python-dateutil`
- `python prd_cleaner.py --in path/to/PRD.csv --out ./out --program CA --format csv`
"""

import pandas as pd
import numpy as np
import os
import re
import csv
import argparse
from datetime import datetime, date
from typing import Optional, List, Dict, Any, Tuple
from dataclasses import dataclass, field
from dateutil import parser as dtparser

@dataclass
class Activity:
    """Represents a single activity from the PRD"""
    name: str  # Portal Copy Activity name
    start_date: Optional[str] = None
    end_date: Optional[str] = None
    behavior_code: Optional[str] = None
    eligible_member_identifiers: Optional[str] = None
    member_eligibility: Optional[str] = None
    incentive_amount: Optional[str] = None
    reward_type: Optional[str] = None
    incentive_cap: Optional[str] = None
    reward_vendor_product: Optional[str] = None
    reward_merchant: Optional[str] = None
    notes: Optional[str] = None

def clean_text(text: str) -> str:
    """Clean up text fields, removing extra whitespace and newlines"""
    if not text:
        return ""
    return re.sub(r'\s+', ' ', str(text).strip())

def parse_date(date_str: str) -> Optional[str]:
    """Parse a date string into ISO format"""
    if not date_str or date_str.strip() in ['', 'N/A', 'NA']:
        return None
    try:
        dt = dtparser.parse(date_str)
        return dt.date().isoformat()
    except:
        return None

def find_header_row(rows: List[List[str]]) -> int:
    """Find the row that contains the actual headers"""
    for idx, row in enumerate(rows):
        # Look for rows that have key column names
        row_text = ' '.join(str(cell).lower() for cell in row if cell)
        if 'activity name' in row_text or 'activity start date' in row_text:
            return idx
    return 0

def identify_columns(header_row: List[str]) -> Dict[str, int]:
    """Map column headers to their indices"""
    column_map = {}
    
    # Clean and lowercase headers
    headers = [clean_text(h).lower() if h else '' for h in header_row]
    
    # Print headers for debugging
    print("\nFound headers:")
    for idx, header in enumerate(headers):
        if header:
            print(f"{idx}: {header}")
    
    # Map columns to their indices
    column_patterns = {
        'name': ['activity name', 'state approved name', 'portal copy'],
        'start_date': ['start date', 'activity start', 'visible start'],
        'end_date': ['end date', 'activity end', 'visibility end'],
        'behavior_code': ['behavior code'],
        'eligible_member_identifiers': ['eligible member', 'member identifiers', 'member restrictions'],
        'member_eligibility': ['member eligibility', 'eligibility requirements'],
        'incentive_amount': ['incentive amount', 'reward amount'],
        'reward_type': ['reward type'],
        'incentive_cap': ['incentive maximum', 'incentive cap', 'cap'],
        'reward_vendor_product': ['reward vendor', 'vendor + product'],
        'reward_merchant': ['reward merchant', 'merchant'],
        'notes': ['note', 'comment']
    }
    
    for field, patterns in column_patterns.items():
        for idx, header in enumerate(headers):
            if any(pattern in header for pattern in patterns):
                column_map[field] = idx
                break
    
    # Print found mappings
    print("\nColumn mappings:")
    for field, idx in column_map.items():
        print(f"{field}: {headers[idx]}")
    
    return column_map

def process_csv_file(file_path: str) -> Tuple[List[Activity], Dict[str, int]]:
    """Read and process the CSV file"""
    # Read the entire file with a more lenient encoding
    with open(file_path, 'r', encoding='latin1') as f:
        reader = csv.reader(f)
        rows = list(reader)
    
    if not rows:
        raise ValueError("CSV file is empty")
    
    # Find the header row
    header_idx = find_header_row(rows)
    header_row = rows[header_idx]
    print(f"\nFound header row at index {header_idx}")
    
    # Map columns to their purposes
    column_map = identify_columns(header_row)
    
    if 'name' not in column_map:
        raise ValueError("Could not find activity name column")
    
    # Process data rows
    activities = []
    for row in rows[header_idx + 1:]:
        # Skip empty rows or instruction rows
        if not row or not any(row) or any(marker in str(row[0]).lower() for marker in ['instruction', 'note:', 'config to']):
            continue
        
        # Get activity name
        name = clean_text(row[column_map['name']]) if len(row) > column_map['name'] else None
        if not name:
            continue
        
        # Create activity
        activity = Activity(
            name=name,
            start_date=parse_date(row[column_map['start_date']]) if 'start_date' in column_map and len(row) > column_map['start_date'] else None,
            end_date=parse_date(row[column_map['end_date']]) if 'end_date' in column_map and len(row) > column_map['end_date'] else None,
            behavior_code=clean_text(row[column_map['behavior_code']]) if 'behavior_code' in column_map and len(row) > column_map['behavior_code'] else None,
            eligible_member_identifiers=clean_text(row[column_map['eligible_member_identifiers']]) if 'eligible_member_identifiers' in column_map and len(row) > column_map['eligible_member_identifiers'] else None,
            member_eligibility=clean_text(row[column_map['member_eligibility']]) if 'member_eligibility' in column_map and len(row) > column_map['member_eligibility'] else None,
            incentive_amount=clean_text(row[column_map['incentive_amount']]) if 'incentive_amount' in column_map and len(row) > column_map['incentive_amount'] else None,
            reward_type=clean_text(row[column_map['reward_type']]) if 'reward_type' in column_map and len(row) > column_map['reward_type'] else None,
            incentive_cap=clean_text(row[column_map['incentive_cap']]) if 'incentive_cap' in column_map and len(row) > column_map['incentive_cap'] else None,
            reward_vendor_product=clean_text(row[column_map['reward_vendor_product']]) if 'reward_vendor_product' in column_map and len(row) > column_map['reward_vendor_product'] else None,
            reward_merchant=clean_text(row[column_map['reward_merchant']]) if 'reward_merchant' in column_map and len(row) > column_map['reward_merchant'] else None,
            notes=clean_text(row[column_map['notes']]) if 'notes' in column_map and len(row) > column_map['notes'] else None
        )
        activities.append(activity)
    
    return activities, column_map

def write_csv_output(activities: List[Activity], output_path: str):
    """Write activities to a CSV file"""
    with open(output_path, 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        # Write header
        writer.writerow([
            'Portal Copy Activity Name',
            'Start Date',
            'End Date',
            'Behavior Code',
            'Eligible Member Identifiers',
            'Member Eligibility',
            'Incentive Amount',
            'Reward Type',
            'Incentive Maximum/Cap',
            'Reward Vendor + Product',
            'Reward Merchant',
            'Notes'
        ])
        # Write data
        for activity in activities:
            writer.writerow([
                activity.name,
                activity.start_date or '',
                activity.end_date or '',
                activity.behavior_code or '',
                activity.eligible_member_identifiers or '',
                activity.member_eligibility or '',
                activity.incentive_amount or '',
                activity.reward_type or '',
                activity.incentive_cap or '',
                activity.reward_vendor_product or '',
                activity.reward_merchant or '',
                activity.notes or ''
            ])

def write_excel_output(activities: List[Activity], output_path: str):
    """Write activities to an Excel file"""
    data = []
    for activity in activities:
        data.append({
            'Activity Name': activity.name,
            'Start Date': activity.start_date or '',
            'End Date': activity.end_date or '',
            'Behavior Code': activity.behavior_code or '',
            'Exception Behavior Code': activity.exception_behavior_code or '',
            'Market/State': activity.market or '',
            'Notes': activity.notes or ''
        })
    df = pd.DataFrame(data)
    df.to_excel(output_path, index=False)

def write_markdown_output(activities: List[Activity], output_path: str, program: str):
    """Write activities to a Markdown file"""
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(f"# QA PRD Report — Scoring Config (Program: {program})\n\n")
        f.write(f"Generated: {datetime.now().isoformat(timespec='seconds')}\n\n")
        
        for idx, activity in enumerate(activities, 1):
            f.write(f"## {idx}. {activity.name}\n\n")
            f.write("| Field | Value |\n")
            f.write("|---|---|\n")
            
            if activity.start_date:
                f.write(f"| Start Date | {activity.start_date} |\n")
            if activity.end_date:
                f.write(f"| End Date | {activity.end_date} |\n")
            if activity.behavior_code:
                f.write(f"| Behavior Code | {activity.behavior_code} |\n")
            if activity.exception_behavior_code:
                f.write(f"| Exception Behavior Code | {activity.exception_behavior_code} |\n")
            if activity.market:
                f.write(f"| Market/State | {activity.market} |\n")
            if activity.notes:
                f.write(f"| Notes | {activity.notes} |\n")
            
            f.write("\n")

def main():
    parser = argparse.ArgumentParser(description='Process PRD Scoring Config document')
    parser.add_argument('--in', dest='input_file', required=True, help='Input CSV file path')
    parser.add_argument('--out', dest='output_dir', required=True, help='Output directory')
    parser.add_argument('--program', dest='program', default='Unknown', help='Program name')
    parser.add_argument('--format', dest='format', choices=['csv', 'xlsx', 'md'], default='csv',
                      help='Output format (csv, xlsx, or md)')
    args = parser.parse_args()
    
    # Create output directory if it doesn't exist
    os.makedirs(args.output_dir, exist_ok=True)
    
    print("Processing CSV file...")
    activities, column_map = process_csv_file(args.input_file)
    print(f"Found {len(activities)} activities")
    
    # Determine output file with program name and date
    current_date = datetime.now().strftime("%Y%m%d")
    output_file = f"qa_report_{args.program}_{current_date}.{args.format}"
    output_path = os.path.join(args.output_dir, output_file)
    
    # Generate output in requested format
    if args.format == 'csv':
        write_csv_output(activities, output_path)
    elif args.format == 'xlsx':
        write_excel_output(activities, output_path)
    else:  # md
        write_markdown_output(activities, output_path, args.program)
    
    print(f"Output written to: {output_path}")

if __name__ == '__main__':
    main()