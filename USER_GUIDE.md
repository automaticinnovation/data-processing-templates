# Data Processing Utilities - Complete Step-by-Step User Guide

## Table of Contents

1. [Introduction](#introduction)
2. [Prerequisites](#prerequisites)
3. [Installation](#installation)
4. [Quick Start Tutorial](#quick-start-tutorial)
5. [Step-by-Step Workflows](#step-by-step-workflows)
   - [Workflow 1: Cleaning Messy Data](#workflow-1-cleaning-messy-data)
   - [Workflow 2: Validating Data Quality](#workflow-2-validating-data-quality)
   - [Workflow 3: Merging Multiple Data Sources](#workflow-3-merging-multiple-data-sources)
   - [Workflow 4: Batch Renaming Files](#workflow-4-batch-renaming-files)
6. [Configuration Guide](#configuration-guide)
7. [Advanced Usage](#advanced-usage)
8. [Troubleshooting](#troubleshooting)
9. [Best Practices](#best-practices)

---

## Introduction

Welcome to the Data Processing Utilities! This comprehensive suite of Python tools is designed to help you automate common data processing tasks. Whether you're cleaning messy spreadsheets, validating data quality, merging files from multiple sources, or organizing files, these utilities have you covered.

**What can you do with these tools?**

- **Clean Data**: Remove duplicates, standardize formatting, handle missing values
- **Validate Data**: Check emails, phone numbers, URLs, dates, and custom rules
- **Merge Data**: Combine multiple files with smart matching and conflict resolution
- **Rename Files**: Batch rename files with patterns, dates, and sequential numbering

**Who is this for?**

- Data analysts working with messy spreadsheets
- Automation consultants handling client data
- Anyone who needs to process CSV/Excel files regularly
- Teams that need reproducible data workflows

---

## Prerequisites

Before you begin, make sure you have:

### System Requirements

- **Python 3.8 or higher** installed on your system
- **pip** (Python package installer)
- Basic familiarity with command line/terminal

### Check Your Python Version

Open a terminal/command prompt and run:

```bash
python --version
# or
python3 --version
```

You should see Python 3.8 or higher. If not, download and install Python from [python.org](https://www.python.org/downloads/).

### Verify pip is installed

```bash
pip --version
# or
pip3 --version
```

---

## Installation

Follow these steps to get the Data Processing Utilities up and running:

### Step 1: Download the Repository

If you have git installed:

```bash
git clone <repository-url>
cd data-processing-templates
```

Or download and extract the ZIP file from your repository.

### Step 2: Navigate to the Directory

```bash
cd data-processing-templates
```

### Step 3: Install Required Dependencies

Install all the necessary Python packages:

```bash
pip install -r requirements.txt
```

**What gets installed:**
- `pandas` - Data manipulation and analysis
- `openpyxl` - Excel file support
- `email-validator` - Email validation
- `phonenumbers` - Phone number validation
- `fuzzywuzzy` - Fuzzy string matching for merging
- `PyYAML` - Configuration file support

### Step 4: Verify Installation

Test that everything works:

```bash
python data_utils.py --help
```

You should see the help menu with available commands. If you see an error, review the troubleshooting section.

### Step 5: Copy the Example Configuration

```bash
cp example_config.yaml config.yaml
```

This creates your own configuration file that you can customize.

---

## Quick Start Tutorial

Let's walk through a simple example to get you familiar with the tools.

### Example Scenario: Cleaning a Contact List

Imagine you have a messy contact list called `contacts.csv` with:
- Duplicate entries
- Inconsistent capitalization
- Mixed date formats
- Missing required fields

**Step 1: Prepare Your Data File**

Create a sample CSV file or use your own data. Here's an example structure:

```csv
name,email,phone,created_date
john doe,JOHN@EXAMPLE.COM,555-1234,01/15/2024
Jane Smith,jane@example.com,5551234567,2024-01-20
john doe,john@example.com,555-1234,01/15/2024
Bob Wilson,bob@,555-999-8888,15-01-2024
```

**Step 2: Clean the Data**

Run the cleaner with default settings:

```bash
python data_utils.py clean contacts.csv --output contacts_cleaned.xlsx
```

**What happens:**
- Duplicates are removed (based on all columns)
- Text is standardized (proper capitalization)
- Dates are formatted consistently
- Invalid data is flagged

**Step 3: Review the Results**

Open `contacts_cleaned.xlsx` in Excel or any spreadsheet program to see the cleaned data.

**Step 4: Generate a Detailed Report**

To see what changes were made:

```bash
python data_utils.py clean contacts.csv --output contacts_cleaned.xlsx --report cleaning_report.txt
```

Open `cleaning_report.txt` to see details about all changes.

**Congratulations!** You've just cleaned your first dataset. Now let's dive deeper into each tool.

---

## Step-by-Step Workflows

### Workflow 1: Cleaning Messy Data

**Goal**: Clean and standardize a messy Excel file with customer data.

**Input File**: `customer_data.xlsx` with issues:
- Duplicate customers
- Inconsistent name capitalization
- Mixed date formats
- Invalid phone numbers
- Missing email addresses

#### Step 1.1: Inspect Your Data

First, take a look at your data to understand what you're working with:

```bash
# On Linux/Mac, you can use:
head customer_data.csv

# Or open it in Excel/Google Sheets
```

Identify:
- Which columns contain duplicates (e.g., `email`, `customer_id`)
- Which fields are required
- What formatting issues exist

#### Step 1.2: Configure the Cleaner

Edit your `config.yaml` file to specify cleaning rules:

```yaml
data_cleaner:
  # Remove duplicates based on email and phone
  duplicate_key_fields: ["email", "phone"]

  # Standardize text formatting
  text_standardization:
    trim_whitespace: true
    fix_capitalization: "title"  # John Doe instead of john doe
    remove_special_chars: false
    special_chars_to_keep: "-_@."

  # Standardize date formats
  date_formatting:
    enabled: true
    input_formats:
      - "%m/%d/%Y"      # 01/15/2024
      - "%Y-%m-%d"      # 2024-01-15
      - "%d-%m-%Y"      # 15-01-2024
    output_format: "%Y-%m-%d"  # Output as 2024-01-15

  # Format phone numbers
  phone_formatting:
    enabled: true
    country_code: "US"

  # Handle missing data
  missing_data:
    required_fields: ["name", "email"]
    fill_strategy: "flag"  # Mark missing data with a flag
```

#### Step 1.3: Run the Cleaner

Execute the cleaning operation:

```bash
python data_cleaner.py customer_data.xlsx \
  --output customer_data_cleaned.xlsx \
  --config config.yaml \
  --report cleaning_report.txt
```

**Breaking down the command:**
- `data_cleaner.py` - The cleaning utility
- `customer_data.xlsx` - Your input file
- `--output customer_data_cleaned.xlsx` - Where to save cleaned data
- `--config config.yaml` - Use your configuration file
- `--report cleaning_report.txt` - Generate a detailed report

#### Step 1.4: Review the Cleaning Report

Open `cleaning_report.txt` to see:

```
======================================================================
DATA CLEANING REPORT
======================================================================
Generated: 2024-01-15 10:30:45

Total Rows Processed: 1000
Duplicates Removed: 45
Text Values Standardized: 234
Dates Formatted: 567
Phone Numbers Formatted: 123
Missing Data Handled: 12

Detailed Changes:
----------------------------------------------------------------------
  - Removed 45 duplicate rows based on email, phone
  - Standardized 234 text values across 5 columns
  - Formatted 567 date values to YYYY-MM-DD format
  - Formatted 123 phone numbers to US format
  - Flagged 12 rows with missing required fields
```

#### Step 1.5: Verify the Results

Open `customer_data_cleaned.xlsx` and verify:
- ✓ No duplicate entries
- ✓ Consistent name capitalization
- ✓ Uniform date format (YYYY-MM-DD)
- ✓ Standardized phone numbers
- ✓ Missing data is flagged

#### Alternative: Quick Cleaning Without Config

For simple cleaning without a config file:

```bash
python data_cleaner.py customer_data.xlsx \
  --output cleaned.xlsx \
  --duplicates email,phone
```

This performs basic cleaning and removes duplicates based on email and phone columns.

---

### Workflow 2: Validating Data Quality

**Goal**: Validate that your data meets quality standards before importing it into another system.

**Input File**: `customer_import.xlsx` that needs validation:
- Emails must be valid
- Phone numbers must be valid
- Age must be between 18-100
- Status must be "active", "inactive", or "pending"
- Certain fields are required

#### Step 2.1: Define Validation Rules

Edit `config.yaml` to specify what you want to validate:

```yaml
data_validator:
  # Required fields that cannot be empty
  required_fields: ["name", "email", "phone", "status"]

  # Field type validations
  validations:
    email_fields: ["email", "alternate_email"]
    phone_fields: ["phone", "mobile"]
    url_fields: ["website"]
    date_fields: ["birth_date", "signup_date"]

  # Custom validation rules
  custom_rules:
    age:
      type: "range"
      min: 18
      max: 100
    status:
      type: "allowed_list"
      values: ["active", "inactive", "pending"]
    customer_id:
      type: "regex"
      pattern: "^CUST-\\d{5}$"  # Must be CUST-12345 format

  # Data type validations
  type_validations:
    age:
      type: "integer"
    account_balance:
      type: "float"
```

#### Step 2.2: Run the Validator

```bash
python data_validator.py customer_import.xlsx \
  --config config.yaml \
  --errors validation_errors.xlsx \
  --report validation_report.txt
```

**Breaking down the command:**
- `data_validator.py` - The validation utility
- `customer_import.xlsx` - Your input file
- `--config config.yaml` - Your validation rules
- `--errors validation_errors.xlsx` - File to save error details
- `--report validation_report.txt` - Summary report

#### Step 2.3: Review the Validation Report

Open `validation_report.txt`:

```
======================================================================
DATA VALIDATION REPORT
======================================================================
Generated: 2024-01-15 10:35:22

Total Rows: 955
Valid Rows: 920
Invalid Rows: 35
Total Errors: 47

Errors by Type:
----------------------------------------------------------------------
  INVALID_EMAIL................................     23
  INVALID_PHONE................................     15
  OUT_OF_RANGE (age)...........................      5
  INVALID_VALUE (status).......................      4

Errors by Field:
----------------------------------------------------------------------
  email........................................     23
  phone........................................     15
  age..........................................      5
  status.......................................      4
```

#### Step 2.4: Review Error Details

Open `validation_errors.xlsx` to see exactly which rows have errors:

| Row | Field | Error Type | Current Value | Expected |
|-----|-------|------------|---------------|----------|
| 45  | email | INVALID_EMAIL | john@invalid | Valid email format |
| 67  | age   | OUT_OF_RANGE | 150 | Between 18-100 |
| 89  | status | INVALID_VALUE | archived | Must be: active, inactive, pending |

#### Step 2.5: Fix Errors and Re-validate

1. Open the original file
2. Fix the errors listed in `validation_errors.xlsx`
3. Save your corrections
4. Run validation again:

```bash
python data_validator.py customer_import_fixed.xlsx \
  --config config.yaml
```

If all validations pass, you'll see:

```
✓ Data validation passed
```

#### Quick Validation Without Config File

For simple validation:

```bash
python data_validator.py contacts.csv \
  --required name,email,phone \
  --emails email \
  --phones phone
```

This validates:
- Required fields are not empty
- Email addresses are valid
- Phone numbers are valid

---

### Workflow 3: Merging Multiple Data Sources

**Goal**: Combine customer data from multiple sources (CRM export, email list, purchase history) into one master file.

**Input Files**:
- `crm_export.xlsx` - Main customer data with customer_id
- `email_list.csv` - Email marketing list with email addresses
- `purchases.csv` - Purchase history with customer_id

#### Step 3.1: Understand Your Data

Before merging, identify:
- **Key fields**: What columns should be used to match records? (e.g., `customer_id`, `email`)
- **Join type**: Do you want all records or only matching ones?
- **Conflicts**: What happens if the same customer appears in multiple files with different data?

**Example data structure:**

`crm_export.xlsx`:
```
customer_id | name          | email
1001        | John Doe      | john@example.com
1002        | Jane Smith    | jane@example.com
```

`email_list.csv`:
```
email             | subscribed | preferences
john@example.com  | yes        | weekly
bob@example.com   | yes        | daily
```

`purchases.csv`:
```
customer_id | total_spent | last_purchase
1001        | 1250.00     | 2024-01-15
1003        | 340.50      | 2024-01-20
```

#### Step 3.2: Configure the Merger

Edit `config.yaml`:

```yaml
data_merger:
  merge:
    key_fields: ["customer_id"]  # Primary key to merge on
    join_type: "outer"  # Keep all records from all files
    conflict_strategy: "flag"  # Flag conflicts for manual review

  # Optional: Enable fuzzy matching for similar names
  fuzzy_matching:
    enabled: true
    fields: ["name", "company"]
    threshold: 0.85  # 85% similarity required
    algorithm: "token_sort_ratio"

  output:
    include_source_info: true  # Add column showing source file
```

#### Step 3.3: Decide on Join Type

Choose the right join type for your needs:

**Inner Join** (only matching records):
```bash
--join inner
```
Use when: You only want customers that appear in ALL files

**Outer Join** (all records):
```bash
--join outer
```
Use when: You want everyone from all sources, even if they don't match

**Left Join** (all from first file):
```bash
--join left
```
Use when: First file is authoritative, just adding extra data from others

**Right Join** (all from last file):
```bash
--join right
```
Use when: Last file is authoritative

#### Step 3.4: Run the Merge

```bash
python data_merger.py \
  crm_export.xlsx \
  email_list.csv \
  purchases.csv \
  --keys customer_id \
  --join outer \
  --conflict flag \
  --output master_customer_list.xlsx \
  --report merge_report.txt
```

**Breaking down the command:**
- List all input files (separated by spaces)
- `--keys customer_id` - Column(s) to match on
- `--join outer` - Include all records from all files
- `--conflict flag` - Flag conflicts instead of choosing one
- `--output master_customer_list.xlsx` - Output file
- `--report merge_report.txt` - Detailed merge report

#### Step 3.5: Review the Merge Report

Open `merge_report.txt`:

```
======================================================================
DATA MERGE REPORT
======================================================================
Generated: 2024-01-15 10:40:15

Total Files Merged: 3
Total Input Rows: 2500
Total Output Rows: 1850

Source Breakdown:
----------------------------------------------------------------------
  crm_export.xlsx..............................   1000
  email_list.csv...............................    850
  purchases.csv................................    650

Exact Matches: 1200
Fuzzy Matches: 150
Orphan Records (no match): 500
Conflicts Detected: 75

Merge Statistics:
----------------------------------------------------------------------
  Records in all 3 files.......................    600
  Records in 2 files...........................    600
  Records in only 1 file.......................    650
```

#### Step 3.6: Handle Conflicts

Open `master_customer_list.xlsx` and look for the `_conflict` column. It will mark rows where data differs between sources:

| customer_id | name | email | _conflict | _source |
|-------------|------|-------|-----------|---------|
| 1001 | John Doe | john@example.com | name_mismatch | crm_export.xlsx,email_list.csv |

Review and manually resolve conflicts, then clean up the `_conflict` and `_source` columns.

#### Step 3.7: Advanced - Fuzzy Matching

If you're merging on email but names might be slightly different:

```bash
python data_merger.py \
  file1.xlsx file2.csv \
  --keys email \
  --fuzzy name,company \
  --threshold 0.85 \
  --join outer \
  --output merged.xlsx
```

This will:
- Match on email exactly
- For non-exact matches, try fuzzy matching on name and company
- Threshold 0.85 means 85% similarity required

**Example fuzzy matches:**
- "John Doe" ↔ "John  Doe" (extra space)
- "ABC Corp" ↔ "ABC Corporation"
- "Smith & Associates" ↔ "Smith and Associates"

#### Quick Merge Without Config

Simple merge on a single key:

```bash
python data_merger.py file1.xlsx file2.csv file3.csv \
  --keys customer_id \
  --output merged.xlsx
```

---

### Workflow 4: Batch Renaming Files

**Goal**: Organize and rename a folder of files with consistent naming patterns.

**Scenarios Covered**:
- Adding dates to filenames
- Sequential numbering
- Extracting metadata from filenames
- Preview before renaming

#### Step 4.1: Scenario A - Add Sequential Numbers to Photos

You have a folder of vacation photos with random names like `IMG_1234.jpg`, `DSC_5678.jpg` and want to rename them to `Vacation_001.jpg`, `Vacation_002.jpg`, etc.

**Preview the changes first:**

```bash
python file_renamer.py photos/*.jpg \
  --pattern "Vacation_{seq}" \
  --preview
```

**Output:**
```
Preview of renaming operations:
======================================================================
  IMG_1234.jpg          →  Vacation_001.jpg
  DSC_5678.jpg          →  Vacation_002.jpg
  PHOTO_9012.jpg        →  Vacation_003.jpg
  ...
======================================================================
Total files: 45

Preview mode - use --execute to perform renames
```

**Execute the rename:**

```bash
python file_renamer.py photos/*.jpg \
  --pattern "Vacation_{seq}" \
  --execute
```

#### Step 4.2: Scenario B - Add Dates to Documents

You want to rename PDFs with their modification date for better organization:

```bash
python file_renamer.py documents/*.pdf \
  --pattern "{date}_{original}" \
  --date-source modified \
  --preview
```

**Output:**
```
Preview of renaming operations:
======================================================================
  Invoice.pdf           →  20240115_Invoice.pdf
  Contract.pdf          →  20240118_Contract.pdf
  Report.pdf            →  20240120_Report.pdf
======================================================================
```

**Pattern variables available:**
- `{original}` - Original filename (without extension)
- `{seq}` - Sequential number (001, 002, 003...)
- `{date}` - Full date (20240115)
- `{year}` - Year only (2024)
- `{month}` - Month only (01)
- `{day}` - Day only (15)
- `{ext}` - File extension (pdf, jpg, etc.)

#### Step 4.3: Scenario C - Complex Pattern with Date and Sequence

Combine multiple patterns:

```bash
python file_renamer.py invoices/*.pdf \
  --pattern "Invoice_{year}{month}_{seq}" \
  --date-source modified \
  --preview
```

**Output:**
```
Invoice-Jan.pdf       →  Invoice_202401_001.pdf
Invoice-Feb.pdf       →  Invoice_202402_002.pdf
```

#### Step 4.4: Configure via YAML for Repeated Use

If you rename files frequently with the same pattern, save it in `config.yaml`:

```yaml
file_renamer:
  pattern:
    prefix: "CLIENT_"
    suffix: "_final"
    use_sequential: true
    sequential_start: 1
    sequential_padding: 3  # 001, 002, etc.
    use_date: true
    date_format: "%Y%m%d"
    date_source: "modified"
    custom_pattern: "{prefix}{date}_{original}_{seq}{suffix}"

  safety:
    preview_mode: true
    create_backup_list: true
    avoid_overwrite: true
```

Then simply run:

```bash
python file_renamer.py *.xlsx --config config.yaml --execute
```

Result: `data.xlsx` → `CLIENT_20240115_data_001_final.xlsx`

#### Step 4.5: Extract Metadata from Filenames

You have files like `Invoice-12345-ClientA.pdf` and want to extract the invoice number and client to a spreadsheet:

```bash
python file_renamer.py "Invoice-*.pdf" \
  --extract-pattern "Invoice-(\\d+)-(\\w+)" \
  --metadata invoice_data.xlsx \
  --execute
```

This creates `invoice_data.xlsx`:

| Original Filename | Invoice Number | Client | New Filename |
|-------------------|----------------|---------|--------------|
| Invoice-12345-ClientA.pdf | 12345 | ClientA | Invoice-12345-ClientA.pdf |
| Invoice-67890-ClientB.pdf | 67890 | ClientB | Invoice-67890-ClientB.pdf |

#### Step 4.6: Rollback if Something Goes Wrong

The renamer creates a backup file automatically. To undo:

```bash
python file_renamer.py --rollback rename_backup_20240115_103045.json
```

This restores all filenames to their original state.

#### Step 4.7: Advanced Configuration

For complex scenarios, configure in `config.yaml`:

```yaml
file_renamer:
  pattern:
    custom_pattern: "{year}-{month}-{day}_{original}_{seq}"
    use_sequential: true
    sequential_start: 100
    sequential_padding: 4  # 0100, 0101, etc.
    use_date: true
    date_format: "%Y%m%d"
    date_source: "created"  # Use creation date instead of modified

  metadata:
    extract_to_spreadsheet: true
    output_file: "file_metadata.xlsx"
    extract_patterns:
      invoice_number:
        pattern: "INV-(\\d+)"
      client_code:
        pattern: "([A-Z]{3})-"

  safety:
    preview_mode: true  # Always preview first
    create_backup_list: true  # Save backup for rollback
    avoid_overwrite: true  # Don't overwrite existing files
```

---

## Configuration Guide

### Understanding the Configuration File

The `config.yaml` file controls how all utilities behave. Think of it as your recipe book for data processing.

### Configuration File Structure

```yaml
# config.yaml - Master configuration

# Data Cleaner Settings
data_cleaner:
  duplicate_key_fields: ["email"]
  text_standardization:
    trim_whitespace: true
    fix_capitalization: "title"
  # ... more settings ...

# Data Validator Settings
data_validator:
  required_fields: ["name", "email"]
  validations:
    email_fields: ["email"]
  # ... more settings ...

# Data Merger Settings
data_merger:
  merge:
    key_fields: ["id"]
    join_type: "outer"
  # ... more settings ...

# File Renamer Settings
file_renamer:
  pattern:
    custom_pattern: "{date}_{original}"
  # ... more settings ...

# Logging Settings
logging:
  level: "INFO"
  format: "detailed"
```

### Creating Client-Specific Configurations

For different clients or projects, create separate config files:

```bash
# Copy the example
cp example_config.yaml client_acme_config.yaml
```

Edit for ACME Corp's specific requirements:

```yaml
# client_acme_config.yaml
data_cleaner:
  duplicate_key_fields: ["customer_id", "account_number"]
  text_standardization:
    fix_capitalization: "upper"  # ACME wants ALL CAPS
  missing_data:
    required_fields: ["customer_id", "contract_date", "status"]

data_validator:
  custom_rules:
    contract_value:
      type: "range"
      min: 1000
      max: 1000000
    status:
      type: "allowed_list"
      values: ["Active", "Pending", "Closed"]
```

Use it:

```bash
python data_utils.py clean acme_data.xlsx \
  --output acme_cleaned.xlsx \
  --config client_acme_config.yaml
```

### Common Configuration Patterns

#### Pattern 1: Strict Data Validation

```yaml
data_validator:
  required_fields: ["customer_id", "name", "email", "phone", "status"]

  validations:
    email_fields: ["email", "billing_email"]
    phone_fields: ["phone", "mobile"]

  custom_rules:
    customer_id:
      type: "regex"
      pattern: "^CUST-\\d{5}$"
    age:
      type: "range"
      min: 18
      max: 120
    status:
      type: "allowed_list"
      values: ["active", "inactive", "pending"]
```

#### Pattern 2: Aggressive Data Cleaning

```yaml
data_cleaner:
  duplicate_key_fields: ["email", "phone", "customer_id"]

  text_standardization:
    trim_whitespace: true
    fix_capitalization: "proper"
    remove_special_chars: true
    special_chars_to_keep: "@.-_"

  date_formatting:
    enabled: true
    output_format: "%Y-%m-%d"

  phone_formatting:
    enabled: true
    country_code: "US"

  missing_data:
    required_fields: ["name", "email"]
    fill_strategy: "remove"  # Delete rows with missing required data
```

#### Pattern 3: Safe Data Merging

```yaml
data_merger:
  merge:
    key_fields: ["customer_id", "email"]
    join_type: "outer"  # Keep all records
    conflict_strategy: "flag"  # Don't auto-resolve, flag for review

  fuzzy_matching:
    enabled: true
    fields: ["name", "company"]
    threshold: 0.90  # High threshold for safety

  output:
    include_source_info: true  # Track where data came from
```

---

## Advanced Usage

### Using Python API Directly

For custom workflows, you can use the utilities in your own Python scripts:

#### Example: Automated Data Pipeline

```python
#!/usr/bin/env python3
"""
custom_pipeline.py - Automated data processing pipeline
"""

from data_cleaner import DataCleaner
from data_validator import DataValidator
from data_merger import DataMerger
import yaml

# Load configuration
with open('config.yaml') as f:
    config = yaml.safe_load(f)

# Step 1: Merge data from multiple sources
print("Step 1: Merging data sources...")
merger = DataMerger(config)
merged_df = merger.merge_multiple(
    ['source1.csv', 'source2.xlsx', 'source3.csv'],
    key_fields=['customer_id'],
    join_type='outer',
    conflict_strategy='keep_first'
)
merger.save_data(merged_df, 'merged_data.xlsx')
print("✓ Data merged")

# Step 2: Clean the merged data
print("Step 2: Cleaning data...")
cleaner = DataCleaner(config)
cleaned_df = cleaner.clean(merged_df, duplicate_keys=['customer_id', 'email'])
cleaner.save_data(cleaned_df, 'cleaned_data.xlsx')
cleaner.generate_report('cleaning_report.txt')
print("✓ Data cleaned")

# Step 3: Validate the cleaned data
print("Step 3: Validating data...")
validator = DataValidator(config)
is_valid, errors_df = validator.validate(cleaned_df)

if is_valid:
    print("✓ Validation passed - data ready for import")
    cleaner.save_data(cleaned_df, 'final_output.xlsx')
else:
    print("✗ Validation failed")
    validator.save_errors(errors_df, 'validation_errors.xlsx')
    validator.generate_report(errors_df, 'validation_report.txt')
    print("Please review errors and fix before importing")

print("\nPipeline complete!")
```

Run it:

```bash
python custom_pipeline.py
```

#### Example: Scheduled Data Processing

Create a script that runs daily via cron or Task Scheduler:

```python
#!/usr/bin/env python3
"""
daily_data_refresh.py - Runs daily to process new data
"""

import os
from datetime import datetime
from data_cleaner import DataCleaner
from data_validator import DataValidator
import yaml

# Setup
today = datetime.now().strftime('%Y-%m-%d')
input_dir = '/data/raw'
output_dir = '/data/processed'
archive_dir = '/data/archive'

# Load config
with open('config.yaml') as f:
    config = yaml.safe_load(f)

# Find today's data file
input_file = f"{input_dir}/daily_export_{today}.xlsx"

if not os.path.exists(input_file):
    print(f"No data file found for {today}")
    exit(1)

# Clean
cleaner = DataCleaner(config)
df = cleaner.read_data(input_file)
cleaned_df = cleaner.clean(df)

# Validate
validator = DataValidator(config)
is_valid, errors_df = validator.validate(cleaned_df)

if is_valid:
    # Save processed data
    output_file = f"{output_dir}/processed_{today}.xlsx"
    cleaner.save_data(cleaned_df, output_file)

    # Archive original
    os.rename(input_file, f"{archive_dir}/raw_{today}.xlsx")

    print(f"✓ Successfully processed {today} data")
else:
    # Save errors for review
    validator.save_errors(errors_df, f"{output_dir}/errors_{today}.xlsx")
    print(f"✗ Validation failed for {today} - check errors file")
    exit(1)
```

Schedule it (Linux/Mac):

```bash
# Edit crontab
crontab -e

# Add line to run daily at 6 AM
0 6 * * * /usr/bin/python3 /path/to/daily_data_refresh.py
```

### Combining Multiple Operations

Chain operations together for complex workflows:

```bash
# 1. Merge multiple sources
python data_merger.py source*.csv \
  --keys customer_id \
  --output merged.xlsx

# 2. Clean the merged data
python data_cleaner.py merged.xlsx \
  --output cleaned.xlsx \
  --duplicates customer_id,email \
  --report cleaning.txt

# 3. Validate the cleaned data
python data_validator.py cleaned.xlsx \
  --config validation_rules.yaml \
  --errors errors.xlsx \
  --report validation.txt

# 4. If validation passes, rename for import
if [ $? -eq 0 ]; then
    cp cleaned.xlsx "ready_for_import_$(date +%Y%m%d).xlsx"
    echo "Data ready for import!"
else
    echo "Please fix errors before importing"
fi
```

Save as a bash script:

```bash
#!/bin/bash
# full_pipeline.sh

python data_merger.py source*.csv --keys customer_id --output merged.xlsx
python data_cleaner.py merged.xlsx --output cleaned.xlsx --duplicates customer_id,email
python data_validator.py cleaned.xlsx --config validation_rules.yaml --errors errors.xlsx

if [ $? -eq 0 ]; then
    cp cleaned.xlsx "ready_for_import_$(date +%Y%m%d).xlsx"
    echo "✓ Data ready for import!"
else
    echo "✗ Please fix validation errors before importing"
    exit 1
fi
```

Make executable and run:

```bash
chmod +x full_pipeline.sh
./full_pipeline.sh
```

---

## Troubleshooting

### Common Issues and Solutions

#### Issue 1: "ModuleNotFoundError: No module named 'pandas'"

**Problem**: Required dependencies not installed.

**Solution**:
```bash
pip install -r requirements.txt
```

If you're using Python 3:
```bash
pip3 install -r requirements.txt
```

#### Issue 2: "Permission denied" when running scripts

**Problem**: Script doesn't have execute permissions.

**Solution** (Linux/Mac):
```bash
chmod +x data_utils.py
python data_utils.py --help
```

Or always run with `python`:
```bash
python data_utils.py --help
```

#### Issue 3: Config file not found

**Problem**:
```
Error: Config file 'config.yaml' not found
```

**Solution**:
```bash
# Copy example config
cp example_config.yaml config.yaml

# Or specify full path
python data_utils.py clean input.csv \
  --output output.csv \
  --config /full/path/to/config.yaml
```

#### Issue 4: Excel file won't open

**Problem**:
```
Error: No module named 'openpyxl'
```

**Solution**:
```bash
pip install openpyxl
```

#### Issue 5: Fuzzy matching is slow

**Problem**: Merging with fuzzy matching takes a long time.

**Solution**: Install the faster C implementation:
```bash
pip install python-Levenshtein
```

#### Issue 6: Date formats not recognized

**Problem**: Dates are not being formatted correctly.

**Solution**: Add your date format to the config:

```yaml
data_cleaner:
  date_formatting:
    input_formats:
      - "%m/%d/%Y"      # US format
      - "%d/%m/%Y"      # European format
      - "%Y-%m-%d"      # ISO format
      - "%d-%b-%Y"      # 15-Jan-2024
      - "%B %d, %Y"     # January 15, 2024
```

#### Issue 7: Phone number validation fails

**Problem**: Valid phone numbers are marked as invalid.

**Solution**: Check the country code in config:

```yaml
data_cleaner:
  phone_formatting:
    enabled: true
    country_code: "UK"  # Change to your country
```

Supported country codes: US, UK, CA, AU, etc.

#### Issue 8: Validation is too strict

**Problem**: Too many validation errors for valid-looking data.

**Solution**: Adjust validation rules in config:

```yaml
data_validator:
  custom_rules:
    age:
      type: "range"
      min: 0    # Lower minimum
      max: 150  # Raise maximum
```

Or remove strict validations temporarily:

```yaml
data_validator:
  validations:
    # email_fields: ["email"]  # Comment out to disable
    phone_fields: ["phone"]
```

#### Issue 9: Merge creates too many orphan records

**Problem**: Many records don't match when merging.

**Solution**:

1. Check if you're using the right key field:
```bash
# Try different keys
python data_merger.py file1.csv file2.csv \
  --keys email \  # Instead of customer_id
  --output merged.xlsx
```

2. Enable fuzzy matching for approximate matches:
```bash
python data_merger.py file1.csv file2.csv \
  --keys email \
  --fuzzy name,company \
  --threshold 0.80 \
  --output merged.xlsx
```

3. Use a lower threshold (more lenient):
```bash
--threshold 0.70  # 70% similarity
```

#### Issue 10: File renaming didn't work as expected

**Problem**: Files were renamed incorrectly.

**Solution**: Always use `--preview` first!

```bash
# ALWAYS preview first
python file_renamer.py *.jpg --pattern "photo_{seq}" --preview

# Review the preview
# If it looks good, add --execute
python file_renamer.py *.jpg --pattern "photo_{seq}" --execute
```

If you already renamed and need to undo:
```bash
# Find the backup file (created automatically)
ls rename_backup_*.json

# Rollback
python file_renamer.py --rollback rename_backup_20240115_103045.json
```

#### Issue 11: Special characters in filenames

**Problem**: Files with spaces or special characters cause errors.

**Solution**: Quote the pattern:

```bash
# Wrong
python file_renamer.py My Documents/*.pdf

# Right
python file_renamer.py "My Documents"/*.pdf

# Or escape spaces
python file_renamer.py My\ Documents/*.pdf
```

#### Issue 12: Out of memory with large files

**Problem**: Processing very large Excel files (100MB+) causes memory errors.

**Solution**:

1. Convert to CSV first (more memory efficient):
```bash
# Open in Excel and save as CSV, then:
python data_cleaner.py large_file.csv --output cleaned.csv
```

2. Process in chunks (requires Python API):

```python
import pandas as pd
from data_cleaner import DataCleaner

cleaner = DataCleaner(config)

# Read in chunks
chunk_size = 10000
chunks = []

for chunk in pd.read_csv('large_file.csv', chunksize=chunk_size):
    cleaned_chunk = cleaner.clean(chunk)
    chunks.append(cleaned_chunk)

# Combine and save
final_df = pd.concat(chunks, ignore_index=True)
cleaner.save_data(final_df, 'cleaned.xlsx')
```

### Getting Help

If you're still stuck:

1. **Check the detailed help**:
   ```bash
   python data_utils.py clean --help
   python data_utils.py validate --help
   python data_utils.py merge --help
   python data_utils.py rename --help
   ```

2. **Review log files**:
   ```bash
   cat data_processing.log
   ```

3. **Enable debug logging** in `config.yaml`:
   ```yaml
   logging:
     level: "DEBUG"  # More detailed output
   ```

4. **Check the README.md** for reference documentation

---

## Best Practices

### 1. Always Preview Before Executing

Especially with file renaming and data merging:

```bash
# Preview first
python file_renamer.py *.jpg --pattern "photo_{seq}" --preview

# Review the output
# If satisfied, execute
python file_renamer.py *.jpg --pattern "photo_{seq}" --execute
```

### 2. Keep Backups

Before processing important data:

```bash
# Create a backup
cp important_data.xlsx important_data_backup.xlsx

# Or use the backup feature
python data_cleaner.py important_data.xlsx \
  --output cleaned.xlsx \
  --config config.yaml  # backup_original: true in config
```

### 3. Start Small

Test your configuration on a small sample before processing everything:

```bash
# Create a sample
head -100 large_file.csv > sample.csv

# Test on sample
python data_cleaner.py sample.csv \
  --output sample_cleaned.csv \
  --config config.yaml

# Review results
# If good, process the full file
python data_cleaner.py large_file.csv \
  --output large_file_cleaned.csv \
  --config config.yaml
```

### 4. Use Configuration Files

Don't rely on command-line arguments for complex operations. Use config files:

```bash
# Hard to maintain
python data_validator.py data.csv \
  --required name,email,phone \
  --emails email \
  --phones phone \
  --urls website

# Better - use config file
python data_validator.py data.csv --config config.yaml
```

### 5. Generate Reports

Always generate reports to understand what changed:

```bash
python data_cleaner.py input.xlsx \
  --output cleaned.xlsx \
  --report cleaning_report.txt  # Always include this

# Review the report
cat cleaning_report.txt
```

### 6. Version Control Your Configs

Keep configuration files in git or version control:

```bash
git add config.yaml client_acme_config.yaml
git commit -m "Add data processing configurations"
```

### 7. Document Custom Rules

Add comments to your config files:

```yaml
data_validator:
  custom_rules:
    # ACME Corp requires customer IDs in format: ACME-12345
    customer_id:
      type: "regex"
      pattern: "^ACME-\\d{5}$"

    # Contract values must be between $1K and $1M
    contract_value:
      type: "range"
      min: 1000
      max: 1000000
```

### 8. Test Validation Rules

Before using strict validation, test with known good and bad data:

```bash
# Create test file with intentional errors
# Run validation
python data_validator.py test_data.csv \
  --config config.yaml \
  --errors test_errors.xlsx

# Verify it catches the errors you expect
```

### 9. Use Consistent File Naming

Develop a naming convention for processed files:

```bash
# Good naming pattern
original_file.xlsx
original_file_cleaned.xlsx
original_file_validated.xlsx
original_file_merged.xlsx
original_file_final_20240115.xlsx

# With dates
customer_data_20240115.xlsx
customer_data_20240115_cleaned.xlsx
customer_data_20240115_final.xlsx
```

### 10. Automate Repeated Tasks

If you do the same process regularly, create a script:

```bash
#!/bin/bash
# weekly_data_process.sh

DATE=$(date +%Y%m%d)
INPUT_DIR="/data/raw"
OUTPUT_DIR="/data/processed"

# Merge weekly files
python data_merger.py ${INPUT_DIR}/weekly_*.csv \
  --keys customer_id \
  --output ${OUTPUT_DIR}/merged_${DATE}.xlsx

# Clean
python data_cleaner.py ${OUTPUT_DIR}/merged_${DATE}.xlsx \
  --output ${OUTPUT_DIR}/cleaned_${DATE}.xlsx \
  --config weekly_config.yaml \
  --report ${OUTPUT_DIR}/report_${DATE}.txt

echo "Weekly processing complete for ${DATE}"
```

---

## Summary

You now have a complete guide to using the Data Processing Utilities! Here's a quick recap:

### Quick Reference

**Clean Data:**
```bash
python data_utils.py clean input.xlsx --output cleaned.xlsx
```

**Validate Data:**
```bash
python data_utils.py validate input.csv --config config.yaml
```

**Merge Files:**
```bash
python data_utils.py merge file1.xlsx file2.csv --keys id --output merged.xlsx
```

**Rename Files:**
```bash
python data_utils.py rename *.jpg --pattern "photo_{seq}" --preview
```

### Next Steps

1. **Try the Quick Start Tutorial** - Get hands-on experience
2. **Create your own config file** - Customize for your needs
3. **Process a real dataset** - Apply what you've learned
4. **Automate your workflow** - Create scripts for repeated tasks

### Additional Resources

- **README.md** - Reference documentation for all features
- **example_config.yaml** - Template configuration with all options
- **config.yaml** - Your customized configuration

---

**Happy Data Processing!**

*Version 1.0 - Last Updated: 2024-01-15*
