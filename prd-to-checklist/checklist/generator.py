"""
Main module for generating QA checklists from PRD data.
"""
from pathlib import Path
from typing import Dict, Any, Optional
import yaml
from datetime import datetime

from .template_handler import ChecklistTemplate

class ChecklistGenerator:
    """Generates QA checklists from PRD data using the template."""
    
    def __init__(self, config_path: str):
        """
        Initialize the checklist generator.
        
        Args:
            config_path: Path to the field mapping configuration file
        """
        self.config_path = Path(config_path)
        self.config = self._load_config()
        
    def _load_config(self) -> Dict[str, Any]:
        """Load the field mapping configuration."""
        with open(self.config_path) as f:
            return yaml.safe_load(f)
    
    def generate_checklist(
        self,
        prd_data: Dict[str, Any],
        output_dir: str,
        template_path: str,
        cs_reviewer: Optional[str] = "",
        qa_reviewer: Optional[str] = ""
    ) -> str:
        """
        Generate a QA checklist from PRD data.
        
        Args:
            prd_data: Dictionary containing the PRD data
            output_dir: Directory to save the generated checklist
            cs_reviewer: Name of the CS reviewer (optional)
            qa_reviewer: Name of the QA reviewer (optional)
            
        Returns:
            Path to the generated checklist file
        """
        # Create the template handler
        template = ChecklistTemplate(template_path)
        
        # Create metadata including program data
        metadata = ChecklistTemplate.create_metadata(
            program_id=prd_data['program_id'],
            prd_ref=prd_data['file_path'],
            program_data=prd_data,
            cs_reviewer=cs_reviewer,
            qa_reviewer=qa_reviewer
        )
        
        # Generate overview sheet
        template.create_overview_sheet(metadata)
        
        # Generate promotion info and checklist sheets
        promotions = prd_data.get('promotions', [])
        template.create_promotion_info_sheet(promotions)
        template.create_program_checklist_sheet(promotions)
        template.create_alpaca_cheetah_checklist_sheet(promotions)
        
        # Generate output filename
        output_path = self._get_output_path(metadata, output_dir)
        
        # Save the generated checklist
        template.save(output_path)
        return output_path
    
    def _extract_metadata(self, prd_data: Dict[str, Any]) -> Dict[str, str]:
        """Extract metadata fields from PRD data according to configuration."""
        metadata = {}
        checklist_config = self.config.get('checklist', {}).get('metadata', {})
        
        for field, field_config in checklist_config.items():
            prd_field = field_config['prd_field']
            if prd_field in prd_data:
                metadata[field] = prd_data[prd_field]
            elif field_config.get('required', False):
                raise ValueError(f"Required field '{prd_field}' not found in PRD data")
        
        return metadata
    
    def _get_output_path(self, metadata: Dict[str, str], output_dir: str) -> str:
        """Generate the output file path for the checklist."""
        # Create filename with program ID and timestamp
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"QA_Checklist_{metadata['program_id']}_{timestamp}.xlsx"
        
        # Ensure output directory exists
        output_path = Path(output_dir)
        output_path.mkdir(parents=True, exist_ok=True)
        
        return str(output_path / filename)