#!/usr/bin/env python3
"""
PRD Parser Module
----------------
Parses Program Requirements Documents (PRD) and extracts program details.
Supports Excel format with multiple sheets containing program information.
"""

import pandas as pd
import os
import re
from pathlib import Path
from typing import Dict, Any, List
import yaml

class PRDParser:
    """Parser for Program Requirements Documents."""
    
    def __init__(self, config_path: str):
        """Initialize the parser with field mappings."""
        self.config_path = config_path
        self.field_mappings = self._load_field_mappings()
        
    def _load_field_mappings(self) -> Dict[str, Any]:
        """Load field mappings from configuration file."""
        with open(self.config_path, 'r') as f:
            return yaml.safe_load(f)
    
    def parse_prd(self, file_path: str) -> Dict[str, Any]:
        """
        Parse PRD file and extract relevant information.
        
        Args:
            file_path: Path to the PRD Excel file
            
        Returns:
            Dictionary containing extracted program information
        """
        # Extract program ID from filename
        program_id = self._extract_program_id(file_path)
        
        # Load relevant sheets
        excel_file = pd.ExcelFile(file_path)
        program_data = {
            'program_id': program_id,
            'file_path': file_path
        }
        
        # Try to find program information in each relevant sheet
        if 'Client Market Profile Grid' in excel_file.sheet_names:
            df = pd.read_excel(file_path, sheet_name='Client Market Profile Grid')
            program_data.update(self._extract_program_info(df))
        
        if 'Speak BRD - NEW' in excel_file.sheet_names:
            df = pd.read_excel(file_path, sheet_name='Speak BRD - NEW')
            program_data.update(self._extract_additional_info(df))
            
        if 'Execution Kickoff Notes' in excel_file.sheet_names:
            df = pd.read_excel(file_path, sheet_name='Execution Kickoff Notes')
            program_data.update(self._extract_kickoff_info(df))
            
        if 'Scoring Config' in excel_file.sheet_names:
            df = pd.read_excel(file_path, sheet_name='Scoring Config')
            program_data['promotions'] = self._extract_promotions(df)
            
        return program_data
    
    def _extract_program_id(self, file_path: str) -> str:
        """Extract program ID from filename."""
        filename = Path(file_path).stem
        match = re.search(r'\d{4,5}-\d{2}-\d{2}-[A-Z]+-[A-Z]+-[A-Z]+', filename)
        if match:
            return match.group(0)
        raise ValueError(f"Could not extract program ID from filename: {filename}")
    
    def _extract_program_info(self, df: pd.DataFrame) -> Dict[str, str]:
        """Extract program information from Client Market Profile Grid."""
        info = {}
        
        # Map fields based on configuration
        field_mappings = self.field_mappings.get('fields', {})
        
        for field_name, patterns in field_mappings.items():
            if not isinstance(patterns, list):
                continue
                
            # Try each pattern
            for pattern in patterns:
                if pattern in df.columns:
                    value = df[pattern].dropna().iloc[0] if not df[pattern].isna().all() else ""
                    info[field_name] = str(value).strip()
                    break
        
        return info
    
    def _extract_additional_info(self, df: pd.DataFrame) -> Dict[str, str]:
        """Extract additional information from Speak BRD sheet."""
        # This can be expanded based on what additional information we need
        return {}

    def _extract_promotions(self, df: pd.DataFrame) -> List[Dict[str, str]]:
        """Extract promotion information from Scoring Config tab."""
        promotions = []
        
        # Column mappings (based on the actual structure of the Scoring Config tab)
        col_maps = {
            'activity_name': 'Owner of this tab: Configuration and Rewards',
            'activity_start_date': 'Users of this tab:  All teams',
            'activity_end_date': 'Unnamed: 2',
            'visibility': 'Unnamed: 3',
            'behavior_code': 'Unnamed: 4',
            'exception_behavior_code': 'Unnamed: 5',
            'data_source': 'Unnamed: 6',
            'sub_population': 'Unnamed: 7',
            'activity_description': 'Unnamed: 8',
            'eligible_members': 'Unnamed: 9',
            'attribute_assignment': 'Unnamed: 10',
            'incentive_details': 'Unnamed: 11',
            'reward_type': 'Unnamed: 14',
            'reward_vendor': 'Unnamed: 15',
            'reward_merchant': 'Unnamed: 16'
        }
        
        # Find the actual start of the promotion data (skip header rows)
        for idx in range(len(df)):
            cell_value = str(df.iloc[idx][col_maps['activity_name']]).strip()
            if "Activity Name" in cell_value:
                start_row = idx + 1
                break
        else:
            start_row = 2  # Default if header not found
        
        # Process each row
        for idx in range(start_row, len(df)):
            row = df.iloc[idx]
            
            # Skip empty rows or section headers
            activity_name = str(row[col_maps['activity_name']]).strip()
            if pd.isna(activity_name) or activity_name == '' or activity_name.lower() in ['inputs', 'legend/notes']:
                continue
                
            promotion = {}
            for field, col in col_maps.items():
                value = row[col]
                if pd.notna(value):
                    # Clean up the value
                    value = str(value).strip()
                    # Skip if it's a header or note
                    if value.lower() in ['inputs', 'legend/notes', 'notes']:
                        continue
                    promotion[field] = value
            
            if promotion and 'activity_name' in promotion:  # Only add if we have valid data
                promotions.append(promotion)
        
        return promotions
        
    def _extract_kickoff_info(self, df: pd.DataFrame) -> Dict[str, str]:
        """Extract information from Execution Kickoff Notes sheet."""
        info = {}
        field_mappings = self.field_mappings.get('fields', {})
        
        # Debug: Print field mappings
        print("Field mappings:", field_mappings)
        
        # Convert column names to strings
        df.columns = df.columns.astype(str)
        
        # The Execution Kickoff Notes sheet has a different structure
        # It has key-value pairs in columns 'Owner of this tab: PM' and 'Users of this tab:  All teams'
        keys_col = 'Owner of this tab: PM'
        values_col = 'Users of this tab:  All teams'
        
        # Debug: Print available keys
        if keys_col in df.columns:
            print("\nAvailable keys in Execution Kickoff Notes:")
            for key in df[keys_col].fillna('').values:
                print(f"  - {key}")
        
        if keys_col in df.columns and values_col in df.columns:
            # Create a key-value mapping from the sheet
            sheet_data = dict(zip(df[keys_col].fillna(''), df[values_col].fillna('')))
            
            # For each field in our mappings
            for field_name, patterns in field_mappings.items():
                if not isinstance(patterns, list):
                    continue
                
                # Try each pattern
                for pattern in patterns:
                    print(f"\nLooking for pattern '{pattern}'")  # Debug
                    for key in sheet_data:
                        if not isinstance(key, str):
                            continue
                        # Normalize both strings by removing extra whitespace and making them lowercase
                        norm_key = ' '.join(key.lower().split())
                        norm_pattern = ' '.join(pattern.lower().split())
                        if norm_pattern in norm_key:
                            value = sheet_data[key]
                            print(f"Found match! Key: '{key}', Value: '{value}'")  # Debug
                            
                            # Format dates for date fields (remove time component)
                            if field_name in ['program_start_date', 'program_end_date', 'redemption_end_date']:
                                try:
                                    # Handle both string and pandas timestamp objects
                                    if hasattr(value, 'strftime'):  # pandas timestamp or datetime
                                        value = value.strftime('%Y-%m-%d')
                                    elif isinstance(value, str):
                                        # Try to parse the date string and reformat it
                                        from datetime import datetime
                                        parsed_date = datetime.strptime(value.strip(), '%Y-%m-%d %H:%M:%S')
                                        value = parsed_date.strftime('%Y-%m-%d')
                                except:
                                    # If parsing fails, try to split on space as a fallback
                                    try:
                                        if isinstance(value, str) and ' ' in value:
                                            value = value.split()[0]
                                    except:
                                        pass
                            
                            if isinstance(value, str):
                                info[field_name] = value.strip()
                            else:
                                info[field_name] = str(value)
                            break
                    if field_name in info:
                        break  # Stop if we found a match for this field
        
        return info