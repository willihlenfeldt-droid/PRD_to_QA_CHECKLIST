#!/usr/bin/env python3
"""
PRD to Checklist CLI
-------------------
Command-line interface for converting PRDs to QA checklists.
"""

import argparse
import os
import sys
from pathlib import Path
from typing import Dict, Any
from prd_ingest.parse_prd import PRDParser
from prd_ingest.normalize_fields import FieldNormalizer
from checklist.generator import ChecklistGenerator

def main():
    parser = argparse.ArgumentParser(description='Convert PRD to QA Checklist')
    
    # Required arguments
    parser.add_argument('--in', dest='input_file', required=True,
                    help='Input PRD file path (CSV or Excel)')
    parser.add_argument('--out', dest='output_dir', required=True,
                    help='Output directory for generated checklist')
    parser.add_argument('--template', dest='template_path', required=True,
                    help='Path to QA checklist template Excel file')
    
    # Optional arguments
    parser.add_argument('--config', dest='config_path', 
                    default='config/field_map.yaml',
                    help='Path to field mapping configuration')
    parser.add_argument('--cs-reviewer', dest='cs_reviewer',
                    help='Name of CS reviewer (optional)')
    parser.add_argument('--qa-reviewer', dest='qa_reviewer',
                    help='Name of QA reviewer (optional)')
    
    args = parser.parse_args()
    
    try:
        # Ensure paths are absolute
        input_file = os.path.abspath(args.input_file)
        output_dir = os.path.abspath(args.output_dir)
        template_path = os.path.abspath(args.template_path)
        config_path = os.path.abspath(args.config_path)
        
        # Validate paths
        if not os.path.exists(input_file):
            raise FileNotFoundError(f"PRD file not found: {input_file}")
        if not os.path.exists(template_path):
            raise FileNotFoundError(f"Template file not found: {template_path}")
        if not os.path.exists(config_path):
            raise FileNotFoundError(f"Configuration file not found: {config_path}")
            
        # Create output directory if it doesn't exist
        os.makedirs(output_dir, exist_ok=True)
        
        # Initialize components
        prd_parser = PRDParser(config_path)
        generator = ChecklistGenerator(config_path)
        
        # Process PRD
        print(f"Processing PRD file: {input_file}")
        prd_data = prd_parser.parse_prd(input_file)
        
        # Generate checklist
        print("Generating QA checklist...")
        output_path = generator.generate_checklist(
            prd_data=prd_data,
            template_path=template_path,
            output_dir=output_dir,
            cs_reviewer=args.cs_reviewer,
            qa_reviewer=args.qa_reviewer
        )
        
        print(f"\nQA checklist generated successfully: {output_path}")
    except FileNotFoundError as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)
    except Exception as e:
        print(f"Error: An unexpected error occurred: {e}", file=sys.stderr)
        sys.exit(1)

if __name__ == '__main__':
    main()