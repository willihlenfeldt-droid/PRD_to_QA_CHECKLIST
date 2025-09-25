# GitHub Copilot Instructions

## Project Overview
This is a Python-based QA automation tool that converts Program Requirements Documents (PRDs) into QA checklists for healthcare program validation. The system consists of two main components:

1. **PRD Cleaner** (`PRD_Cleaner/`) - Extracts scoring configuration from PRDs
2. **PRD-to-Checklist** (`prd-to-checklist/`) - Full PRD parsing and checklist generation

## Architecture & Data Flow

### Core Pipeline
```
PRD Excel File → Parse/Normalize → Field Mapping → Template Population → QA Checklist
```

The system follows a 3-layer architecture:
- **Ingestion Layer** (`prd_ingest/`): Parses Excel PRDs and normalizes field names using fuzzy matching
- **Configuration Layer** (`config/field_map.yaml`): Maps PRD headers to canonical field names
- **Output Layer** (`checklist/`): Populates Excel templates with extracted data

### Key Components
- `PRDParser`: Handles multi-sheet Excel parsing, extracts program IDs from filenames using regex patterns like `10701-26-29-ELEV-CA-VAB`
- `FieldNormalizer`: Uses YAML-based field mappings with fallback patterns for messy PRD headers
- `ChecklistGenerator`: Coordinates template population and output generation
- `ChecklistTemplate`: Manages Excel template manipulation with openpyxl formatting

## Development Patterns

### Field Mapping Strategy
The system uses a hierarchical field mapping approach in `config/field_map.yaml`:
```yaml
fields:
  program_name:
    - "Value Added Benefit Name"
    - "Client Name" 
    - "Program name - internal"
```
When adding new field mappings, always include common variations and consider multi-line headers from CSV exports.

### PRD Processing Workflow
1. Extract program ID from filename using regex pattern matching
2. Load multiple Excel sheets (`Client Market Profile Grid`, `Scoring Config`, etc.)
3. Apply field normalization using fuzzy string matching
4. Validate required fields based on program type (CA, TX, NY)
5. Populate multi-sheet Excel templates with formatting preservation

### Excel Template Handling
Templates have 4 standard sheets: `Overview`, `Promotion Info`, `Program Checklist`, `Alpaca-Cheetah Checklist`
- Use `openpyxl` for template manipulation, not `pandas.to_excel()` to preserve formatting
- Apply conditional formatting and data validation during template population
- Handle date formatting consistently as `YYYY-MM-DD`

## CLI Usage Patterns

### Primary Command Structure
```bash
python cli.py --in path/to/PRD.xlsx --out ./output --template templates/qa_checklist_template.xlsx
```

Required arguments: `--in` (PRD file), `--out` (output directory), `--template` (Excel template)
Optional: `--config` (field mapping), `--cs-reviewer`, `--qa-reviewer`

### PRD Cleaner Usage
```bash  
python extract_prd.py --in path/to/PRD.csv --out ./out --program CA --format csv
```

## Testing & Validation

### Key Test Scenarios
- Multi-sheet Excel parsing with missing sheets
- CSV export handling with instruction rows
- Field mapping fallbacks for typos/variations
- Program ID extraction from various filename formats
- Template population with missing data graceful degradation

### Output Validation
Check generated Excel files in `output/` directory with naming pattern: `QA_Checklist_{program_id}_{timestamp}.xlsx`

## Dependencies & Setup

Core dependencies: `pandas>=2.0.0`, `openpyxl>=3.1.0`, `python-dateutil>=2.8.2`, `pyyaml>=6.0.1`

Virtual environment setup:
```bash
cd prd-to-checklist
python -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

## Configuration Management

### Field Mapping Updates
When PRD formats change, update `config/field_map.yaml`:
- Add new header variations to existing field mappings
- Create program-specific configurations under `programs:` section
- Test with actual PRD files before deployment

### Template Customization
Templates in `checklist/templates/` are program-specific. When modifying:
- Preserve Excel formatting and data validation rules
- Update corresponding field mappings in YAML config
- Test multi-sheet population logic in `template_handler.py`