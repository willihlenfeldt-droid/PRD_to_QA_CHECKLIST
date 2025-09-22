"""
Handles loading and manipulation of the QA checklist Excel template with multiple sheets.
"""
from pathlib import Path
import pandas as pd
from typing import Dict, Any, List, Optional
from datetime import datetime
from openpyxl.styles import Font, PatternFill, Color
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import Rule, CellIsRule
from openpyxl.styles.differential import DifferentialStyle

class ChecklistTemplate:
    """Manages the QA checklist Excel template and its modifications."""
    
    def __init__(self, template_path: str):
        """
        Initialize the checklist template handler.
        
        Args:
            template_path: Path to the Excel template file
        """
        self.template_path = Path(template_path)
        
        # Load the template if it exists
        if self.template_path.exists():
            excel_file = pd.ExcelFile(self.template_path)
            self.sheets = {
                'Overview': pd.DataFrame(),
                'Promotion Info': pd.DataFrame(),
                'Program Checklist': pd.DataFrame(),
                'Alpaca-Cheetah Checklist': pd.DataFrame()
            }
            if len(excel_file.sheet_names) > 0:
                self.sheets['Overview'] = pd.read_excel(excel_file, sheet_name=0)
        else:
            self.sheets = {
                'Overview': pd.DataFrame(),
                'Promotion Info': pd.DataFrame(),
                'Program Checklist': pd.DataFrame(),
                'Alpaca-Cheetah Checklist': pd.DataFrame()
            }
            
    def _format_date(self, date_str: str) -> str:
        """Format a date string to YYYY-MM-DD format."""
        if not date_str:
            return ''
        try:
            # Try to parse the date string
            from datetime import datetime
            # Handle multiple possible formats
            for fmt in ['%Y-%m-%d %H:%M:%S', '%Y-%m-%d']:
                try:
                    parsed_date = datetime.strptime(date_str.strip(), fmt)
                    return parsed_date.strftime('%Y-%m-%d')
                except ValueError:
                    continue
            return date_str.split()[0] if ' ' in date_str else date_str
        except:
            return date_str
        
    def create_overview_sheet(self, metadata: Dict[str, Any]) -> None:
        """
        Create the Program Overview sheet with metadata and high-level checks.
        
        Args:
            metadata: Dictionary containing program metadata
        """
        # Initialize sheets dictionary if it doesn't exist
        if not hasattr(self, 'sheets'):
            self.sheets = {}
        
        # Create rows for the overview sheet
        rows = [
            ["Cheetah Launch Readiness Checklist - Elevance"],
            [f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"],
            [""],
            ["Program Information"],
            ["CS Reviewer:", metadata.get('cs_reviewer', '')],
            ["QA Reviewer:", metadata.get('qa_reviewer', '')],
            [""],
            ["Program ID:", metadata.get('program_id', '')],
            ["PRD Reference:", metadata.get('file_path', '')],
            [""],
            ["Program Details"],
            ["Name:", metadata.get('display_name', '')],  # Using member-facing name
            ["Internal ID:", metadata.get('program_name', '')],
            ["Start Date:", self._format_date(metadata.get('program_start_date', ''))],
            ["End Date:", self._format_date(metadata.get('program_end_date', ''))],
            ["Redemption End Date:", self._format_date(metadata.get('redemption_end_date', ''))],
            ["Description:", metadata.get('description', '')],
            ["Target Population:", metadata.get('target_population', '')],
            ["Eligibility Criteria:", metadata.get('eligibility_criteria', '')],
            ["Redemption Limit:", metadata.get('redemption_limit', '')],
            [""],
            ["High-Level Verification"],
            ["Item", "Status", "Notes"],
            ["Program ID format correct", "", ""],
            ["PRD document accessible", "", ""],
            ["All required sections present", "", ""],
            ["Target population defined", "", ""],
            ["Eligibility criteria clear", "", ""]
        ]
        
        # Create DataFrame for overview sheet
        df = pd.DataFrame(rows)
        self.sheets['Overview'] = df
    
    def create_promotion_info_sheet(self, promotions: List[Dict[str, Any]]) -> None:
        """
        Create the Promotion Info sheet with detailed promotion information.
        
        Args:
            promotions: List of promotions to verify
        """
        # Define columns
        columns = [
            "Promotion Name",
            "Start Date",
            "End Date",
            "Member/Admin",
            "Behavior Code",
            "Exception Code",
            "Data Source",
            "Sub Population",
            "Description",
            "Eligibility",
            "Incentive Details",
            "Reward Type",
            "Reward Vendor",
            "Reward Merchant",
            "Status",
            "Notes"
        ]
        
        if not promotions:
            # If no promotions, create DataFrame with headers and empty message
            final_df = pd.DataFrame([
                columns,  # Headers in row 1
                [''] * len(columns),  # Empty row 2
                ['No promotions found'] + [''] * (len(columns) - 1)  # Message in row 3
            ])
        else:
            # Create data rows as lists to maintain column order
            data = []
            for promotion in promotions:
                row = [
                    promotion.get('activity_name', ''),  # Promotion Name
                    self._format_date(promotion.get('activity_start_date', '')),  # Start Date
                    self._format_date(promotion.get('activity_end_date', '')),  # End Date
                    promotion.get('visibility', ''),  # Member/Admin
                    promotion.get('behavior_code', ''),  # Behavior Code
                    promotion.get('exception_behavior_code', ''),  # Exception Code
                    promotion.get('data_source', ''),  # Data Source
                    promotion.get('sub_population', ''),  # Sub Population
                    promotion.get('activity_description', ''),  # Description
                    promotion.get('eligible_members', ''),  # Eligibility
                    promotion.get('incentive_details', ''),  # Incentive Details
                    promotion.get('reward_type', ''),  # Reward Type
                    promotion.get('reward_vendor', ''),  # Reward Vendor
                    promotion.get('reward_merchant', ''),  # Reward Merchant
                    '',  # Status
                    ''   # Notes
                ]
                data.append(row)
            
            # Create DataFrame for all rows
            final_df = pd.DataFrame([
                columns,  # Headers in row 1
                [''] * len(columns),  # Empty row 2
                *data  # Promotion data starting from row 3
            ])
        
        self.sheets['Promotion Info'] = final_df

    def create_program_checklist_sheet(self, promotions: List[Dict[str, Any]]) -> None:
        """
        Create the Program Checklist sheet with verification items.
        
        Args:
            promotions: List of promotions to verify
        """
        # Define columns for the checklist
        columns = [
            "Promotion Name",
            "Active on Programs side?",
            "Start and end dates added to promotion template?",
            "Program Contains new version of promotion template?",
            "Location Code Verified?",
            "Program contains new promotion display template?",
            "Display template has completion indicator defined?",
            "Exception Promotion created?",
            "Exception only promotion cap is 2x what is listed on PRD?",
            "Promotion range reflects correct year?",
            "Notes"
        ]
        
        if not promotions:
            # If no promotions, create empty checklist with headers
            final_df = pd.DataFrame([
                columns,  # Headers in row 1
                ['No promotions to verify'] + [''] * (len(columns) - 1)  # Message in row 2
            ])
        else:
            # Create data rows as lists to maintain column order
            rows = [columns]  # Start with headers only
            
            # Add one row per promotion
            for promotion in promotions:
                row = [
                    promotion.get('activity_name', ''),  # Promotion Name
                    '',  # Active on Programs side?
                    '',  # Start and end dates added to promotion template?
                    '',  # Program Contains new version of promotion template?
                    '',  # Location Code Verified?
                    '',  # Program contains new promotion display template?
                    '',  # Display template has completion indicator defined?
                    '',  # Exception Promotion created?
                    '',  # Exception only promotion cap is 2x what is listed on PRD?
                    '',  # Promotion range reflects correct year?
                    ''   # Notes
                ]
                rows.append(row)
            
            final_df = pd.DataFrame(rows)
        
        self.sheets['Program Checklist'] = final_df
    
    def create_alpaca_cheetah_checklist_sheet(self, promotions: List[Dict[str, Any]]) -> None:
        """
        Create the Alpaca-Cheetah Checklist sheet with verification items.
        
        Args:
            promotions: List of promotions to verify
        """
        # Define all columns for the checklist
        columns = [
            "Promotion Name",
            "Survey built out?",
            "Survey transaction code matches Cheetah promotion configuration code?",
            "All survey questions are required?",
            "Verify Match Value has been added for each option, and matches Cheetah?",
            "A restriction has been setup?",
            "Reward type matches what is in Cheetah promotion configuration?",
            "Survey components are setup?",
            "Learn More modals are setup?",
            "All promotions present in Alpaca program pages?",
            "Icario copyright added to footer?",
            "Redemption components setup under Main Dash?",
            "Reward type aligned with Cheetah?",
            "Reward value aligned with Cheetah?",
            "Redemption component has correct restriction?",
            "Redemption component types and New Market Configurations",
            "Notes"
        ]
        
        if not promotions:
            # If no promotions, create empty checklist with headers
            alpaca_df = pd.DataFrame([
                columns,  # Headers in row 1
                ['No promotions to verify'] + [''] * (len(columns) - 1)  # Message in row 2
            ])
        else:
            # Create data rows as lists to maintain column order
            rows = [columns]  # Start with headers only
            
            # Add one row per promotion
            for promotion in promotions:
                # Create a row with empty cells for all columns except Promotion Name and Notes
                row = [promotion.get('activity_name', '')] + [''] * (len(columns) - 1)
                rows.append(row)
            
            alpaca_df = pd.DataFrame(rows)
        
        self.sheets['Alpaca-Cheetah Checklist'] = alpaca_df

    def save(self, output_path: str) -> None:
        """
        Save the workbook to the specified path with proper formatting.
        
        Args:
            output_path: Path where to save the Excel file
        """
        # Create a new Excel writer object
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            # Write each sheet
            for sheet_name, df in self.sheets.items():
                df.to_excel(writer, sheet_name=sheet_name, index=False, header=False)
                
                # Get the worksheet
                worksheet = writer.sheets[sheet_name]
                
                # Format headers (first row)
                for cell in worksheet[1]:
                    cell.font = Font(bold=True)
                
                # Freeze the header row
                worksheet.freeze_panes = 'A2'
                
                # Add validation and conditional formatting for checklist sheets
                if sheet_name in ['Program Checklist', 'Alpaca-Cheetah Checklist']:
                    # Determine which columns should have validation
                    # All columns except Promotion Name (first) and Notes (last)
                    last_col = 10 if sheet_name == 'Program Checklist' else 16
                    
                    # Create validation list (simpler format for Mac Excel)
                    dv = DataValidation(
                        type="list",
                        formula1='"Yes,No,N/A"',
                        allow_blank=True,
                        showErrorMessage=False,
                        errorTitle='',
                        error='',
                        promptTitle='',
                        prompt=''
                    )
                    worksheet.add_data_validation(dv)
                    
                    # Apply validation to each column individually
                    for col in range(2, last_col + 1):
                        col_letter = get_column_letter(col)
                        for row in range(2, worksheet.max_row + 1):
                            cell_ref = f"{col_letter}{row}"
                            dv.add(cell_ref)
                            
                            # Set an initial empty value to ensure cell format is set
                            if not worksheet[cell_ref].value:
                                worksheet[cell_ref].value = None
                        
                        # Set up conditional formatting for each column
                        col_range = f"{col_letter}2:{col_letter}{worksheet.max_row}"
                        
                        # Green fill for "Yes" answers
                        yes_rule = CellIsRule(
                            operator='equal',
                            formula=['"Yes"'],
                            stopIfTrue=True,
                            fill=PatternFill(start_color='90EE90', end_color='90EE90', fill_type='solid')  # Light green
                        )
                        worksheet.conditional_formatting.add(col_range, yes_rule)
                        
                        # Red fill for "No" answers
                        no_rule = CellIsRule(
                            operator='equal',
                            formula=['"No"'],
                            stopIfTrue=True,
                            fill=PatternFill(start_color='FFB6C1', end_color='FFB6C1', fill_type='solid')  # Light red
                        )
                        worksheet.conditional_formatting.add(col_range, no_rule)
                
                # Auto-adjust column widths
                for column in worksheet.columns:
                    max_length = 0
                    column_name = get_column_letter(column[0].column)
                    
                    # Find the maximum length in the column
                    for cell in column:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                    
                    # Add some padding and set the width
                    adjusted_width = max_length + 2
                    worksheet.column_dimensions[column_name].width = min(adjusted_width, 50)  # Cap width at 50
            
    @staticmethod
    def create_metadata(
        program_id: str,
        prd_ref: str,
        program_data: Dict[str, Any],
        cs_reviewer: Optional[str] = "",
        qa_reviewer: Optional[str] = ""
    ) -> Dict[str, str]:
        """
        Create a metadata dictionary for the checklist.
        
        Args:
            program_id: The program ID
            prd_ref: Reference to the PRD document
            program_data: Dictionary containing program details
            cs_reviewer: Name of the CS reviewer (optional)
            qa_reviewer: Name of the QA reviewer (optional)
            
        Returns:
            Dictionary containing the metadata fields
        """
        return {
            'program_id': program_id,
            'file_path': prd_ref,
            'cs_reviewer': cs_reviewer,
            'qa_reviewer': qa_reviewer,
            **program_data  # Include all program data
        }