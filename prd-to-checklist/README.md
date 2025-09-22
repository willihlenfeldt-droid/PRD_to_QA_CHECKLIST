# PRD to Checklist Converter

Automates the process of converting Program Requirements Documents (PRDs) into QA checklists.

## Project Structure

```
prd-to-checklist/
  ├─ prd_ingest/           # PRD parsing and field normalization
  │   ├─ parse_prd.py      # PRD parsing logic
  │   └─ normalize_fields.py # Field normalization and validation
  ├─ checklist/            # Checklist generation
  │   ├─ render_checklist.py # Excel checklist builder
  │   ├─ templates/        # Excel templates
  │   │   └─ final_checklist_template.xlsx
  ├─ config/
  │   └─ field_map.yaml    # Field mappings and program configs
  ├─ cli.py                # Command-line interface
  └─ README.md
```

## Installation

1. Create a virtual environment:
```bash
python -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate
```

2. Install dependencies:
```bash
pip install -r requirements.txt
```

## Usage

Basic usage:
```bash
python cli.py --in path/to/PRD.csv --out ./out --program CA
```

Arguments:
- `--in`: Path to input PRD file (CSV or Excel)
- `--out`: Output directory for generated checklist
- `--program`: Program code (e.g., CA, TX)
- `--format`: Output format (currently only xlsx supported)

## Features

- Supports both CSV and Excel PRD inputs
- Flexible header detection with configurable mappings
- Normalizes dates, currency values, and other fields
- Program-specific validation and template selection
- Generates formatted Excel checklists

## Configuration

Field mappings and program-specific settings are configured in `config/field_map.yaml`.