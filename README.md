# REDCap Data Dictionary Merger

A Python tool for merging REDCap data dictionaries while preserving data integrity and providing comprehensive validation.

## What This Project Is

This tool merges a new REDCap data dictionary with an existing one, updating specified instruments while preserving unchanged ones. It provides detailed logging, validation, and analytics to ensure safe deployment to testing environments.

**Key Features**:
- Updates only specified instruments, preserves all others
- Tracks every field addition, removal, and modification
- Validates for duplicates, missing data, and consistency issues
- Generates multiple output formats (CSV logs and text reports)
- Maintains REDCap import format and field ordering

## How It Works

The merger follows these steps:

1. **Load Data**: Reads current dictionary, new dictionary, and optional merger plan
2. **Identify Instruments**: Determines which instruments are being updated vs. preserved
3. **Analyze Changes**: Compares dictionaries field-by-field to detect additions, removals, and modifications
4. **Perform Merge**: Combines updated instruments from new dictionary with preserved instruments from current dictionary
5. **Validate**: Checks for duplicates, missing data, and consistency issues
6. **Export**: Generates merged dictionary and comprehensive reports

**Output Files Generated**:
- `merged_data_dictionary_[timestamp].csv` - Ready to import into REDCap
- `merger_analytics_[timestamp].csv` - Summary statistics by instrument
- `changes_log_[timestamp].csv` - Detailed log of every change
- `validation_report_[timestamp].txt` - Validation status and summary

## How to Use It

### Requirements

- Python 3.7 or higher
- Required packages: `pip install pandas numpy openpyxl`

### Input Files

Place these files in your input directory:

1. **current_dictionary.csv** - Your existing REDCap data dictionary export
2. **new_dictionary.csv** - Updated data dictionary with changes to specific instruments
3. **merger_plan.xlsx** - (Optional) Reference file showing expected changes

### Usage

**Option 1: Command Line**
```bash
python redcap_merger.py
```

**Option 2: Python Script**
```python
from redcap_merger import REDCapMerger

merger = REDCapMerger(
    current_dd_path='input/current_dictionary.csv',
    new_dd_path='input/new_dictionary.csv',
    merger_plan_path='input/merger_plan.xlsx'
)

merger.run(output_dir='output')
```

### Workflow

1. Prepare input files in the input directory
2. Run the merger
3. Review `validation_report_[timestamp].txt` to verify success
4. Review `merger_analytics_[timestamp].csv` to understand changes
5. Import `merged_data_dictionary_[timestamp].csv` into REDCap testing environment
6. Validate changes in REDCap before deploying to production
