# Data Processing Utilities

A comprehensive suite of production-ready Python utilities for data processing, designed for automation consulting businesses. These tools are flexible enough to handle various client scenarios while being opinionated enough to be immediately useful.

## 🚀 Features

- **Data Cleaner**: Clean and standardize CSV/Excel data with duplicate removal, text formatting, and data standardization
- **Data Validator**: Comprehensive data validation with email, phone, URL, date validation and custom rules
- **Data Merger**: Merge data from multiple sources with fuzzy matching and conflict resolution
- **File Renamer**: Batch rename files with patterns, metadata extraction, and preview mode

## 📦 Installation

```bash
# Clone or download this repository
git clone <repository-url>
cd data-processing-templates

# Install dependencies
pip install -r requirements.txt
```

## 🎯 Quick Start

### Using the Unified Interface

```bash
# Clean data
python data_utils.py clean input.xlsx --output cleaned.xlsx

# Validate data
python data_utils.py validate input.csv --required name,email

# Merge files
python data_utils.py merge file1.xlsx file2.csv --keys id --output merged.xlsx

# Rename files
python data_utils.py rename *.jpg --pattern "photo_{seq}" --preview
```

### Using Individual Utilities

Each utility can also be used standalone:

```bash
python data_cleaner.py input.xlsx --output cleaned.xlsx
python data_validator.py input.csv --config validation_config.yaml
python data_merger.py file1.csv file2.csv --keys email --output merged.xlsx
python file_renamer.py *.pdf --pattern "{date}_{original}"
```

## 📚 Detailed Documentation

### 1. Data Cleaner (data_cleaner.py)

Clean and standardize CSV/Excel data files.

**Features:**
- Remove duplicate rows based on configurable key fields
- Standardize text (trim whitespace, fix capitalization, remove special characters)
- Format dates, phone numbers, and currency values
- Handle missing data in required fields
- Generate comprehensive cleaning reports

**Examples:**

```bash
# Basic cleaning with default settings
python data_cleaner.py input.xlsx --output cleaned.xlsx

# Remove duplicates based on specific columns
python data_cleaner.py contacts.csv --output clean_contacts.csv \
    --duplicates email,phone

# Use custom configuration
python data_cleaner.py data.xlsx --output clean.xlsx \
    --config my_config.yaml --report cleaning_report.txt

# Generate detailed report
python data_cleaner.py messy_data.csv --output clean_data.csv \
    --report --duplicates id
```

**Configuration Options:**

```yaml
data_cleaner:
  duplicate_key_fields: ["email", "phone"]  # Fields to check for duplicates
  text_standardization:
    trim_whitespace: true
    fix_capitalization: "title"  # title, upper, lower, proper, none
    remove_special_chars: false
  date_formatting:
    enabled: true
    output_format: "%Y-%m-%d"
  phone_formatting:
    enabled: true
    country_code: "US"
  missing_data:
    required_fields: ["name", "email"]
    fill_strategy: "flag"  # flag, remove, fill_default
```

**Python API:**

```python
from data_cleaner import DataCleaner

cleaner = DataCleaner(config)
df = cleaner.read_data('input.xlsx')
cleaned_df = cleaner.clean(df, duplicate_keys=['email'])
cleaner.save_data(cleaned_df, 'output.xlsx')
report = cleaner.generate_report('report.txt')
```

---

### 2. Data Validator (data_validator.py)

Validate data with comprehensive built-in and custom rules.

**Features:**
- Validate email addresses, phone numbers, URLs, dates
- Check required fields and data types
- Custom validation rules (regex patterns, value ranges, allowed lists)
- Export detailed validation error reports
- Support for CSV and Excel files

**Examples:**

```bash
# Validate with configuration file
python data_validator.py input.xlsx --config validation_config.yaml

# Validate specific field types
python data_validator.py contacts.csv \
    --required name,email,phone \
    --emails email \
    --phones phone

# Generate error report
python data_validator.py data.xlsx \
    --config config.yaml \
    --errors validation_errors.xlsx \
    --report validation_report.txt

# Validate URLs and dates
python data_validator.py websites.csv \
    --urls website,blog_url \
    --dates created_date,updated_date
```

**Configuration Options:**

```yaml
data_validator:
  required_fields: ["name", "email"]

  validations:
    email_fields: ["email", "alternate_email"]
    phone_fields: ["phone", "mobile"]
    url_fields: ["website"]
    date_fields: ["birth_date", "signup_date"]

  custom_rules:
    age:
      type: "range"
      min: 0
      max: 120
    status:
      type: "allowed_list"
      values: ["active", "inactive", "pending"]
    product_code:
      type: "regex"
      pattern: "^[A-Z]{3}-\\d{4}$"

  type_validations:
    quantity:
      type: "integer"
    price:
      type: "float"
```

**Python API:**

```python
from data_validator import DataValidator

validator = DataValidator(config)
df = validator.read_data('input.csv')
is_valid, errors_df = validator.validate(df)

if not is_valid:
    validator.save_errors(errors_df, 'errors.xlsx')
    report = validator.generate_report(errors_df, 'report.txt')
```

---

### 3. Data Merger (data_merger.py)

Merge data from multiple CSV/Excel files with advanced matching.

**Features:**
- Merge multiple files based on key fields
- Multiple join types: inner, outer, left, right
- Conflict resolution strategies
- Fuzzy matching for inexact matches
- Generate detailed merge reports
- Track data sources

**Examples:**

```bash
# Basic merge on single key
python data_merger.py file1.xlsx file2.csv \
    --keys id \
    --output merged.xlsx

# Outer join with conflict flagging
python data_merger.py customers_*.csv \
    --keys customer_id \
    --join outer \
    --conflict flag \
    --output all_customers.xlsx

# Fuzzy matching on name fields
python data_merger.py contacts1.xlsx contacts2.xlsx \
    --keys email \
    --fuzzy name,company \
    --threshold 0.85 \
    --output merged_contacts.xlsx

# Use glob patterns
python data_merger.py sales/2024/*.csv \
    --keys order_id \
    --join outer \
    --output sales_2024.xlsx \
    --report merge_report.txt
```

**Configuration Options:**

```yaml
data_merger:
  merge:
    key_fields: ["id", "email"]
    join_type: "inner"  # inner, outer, left, right
    conflict_strategy: "keep_first"  # keep_first, keep_last, flag

  fuzzy_matching:
    enabled: true
    fields: ["name", "company"]
    threshold: 0.85  # 0-1 similarity score
    algorithm: "token_sort_ratio"  # ratio, partial_ratio, token_sort_ratio

  output:
    include_source_info: true  # Add column showing source file
```

**Python API:**

```python
from data_merger import DataMerger

merger = DataMerger(config)
merged_df = merger.merge_multiple(
    ['file1.csv', 'file2.xlsx'],
    key_fields=['email'],
    join_type='outer',
    conflict_strategy='flag'
)
merger.save_data(merged_df, 'output.xlsx')
report = merger.generate_report('report.txt')
```

---

### 4. File Renamer (file_renamer.py)

Batch rename files with patterns and metadata extraction.

**Features:**
- Rename files using customizable patterns
- Sequential numbering with padding
- Date-based naming (created, modified, or current)
- Extract metadata from filenames using regex
- Preview mode before actual renaming
- Rollback capability

**Pattern Variables:**
- `{original}` - Original filename (without extension)
- `{seq}` - Sequential number
- `{date}` - File date
- `{year}` - Year from file date
- `{month}` - Month from file date
- `{day}` - Day from file date
- `{ext}` - File extension (without dot)

**Examples:**

```bash
# Add sequential numbers (preview mode)
python file_renamer.py photos/*.jpg \
    --pattern "photo_{seq}" \
    --preview

# Date-based renaming
python file_renamer.py documents/*.pdf \
    --pattern "{date}_{original}" \
    --date-format "%Y%m%d" \
    --date-source modified

# Execute rename with custom pattern
python file_renamer.py invoices/*.pdf \
    --pattern "Invoice_{year}{month}_{seq}" \
    --sequential \
    --execute

# Extract metadata to spreadsheet
python file_renamer.py "Invoice-*.pdf" \
    --extract-pattern "Invoice-(\\d+)" \
    --extract-field invoice_number \
    --metadata invoice_data.xlsx \
    --execute

# Rollback previous rename
python file_renamer.py --rollback rename_backup.json
```

**Configuration Options:**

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
    date_source: "modified"  # created, modified, current
    custom_pattern: "{date}_{original}"

  metadata:
    extract_to_spreadsheet: true
    output_file: "file_metadata.xlsx"
    extract_patterns:
      invoice_number:
        pattern: "INV-(\\d+)"
      client_code:
        pattern: "([A-Z]{3})-"

  safety:
    preview_mode: true
    create_backup_list: true
    avoid_overwrite: true
```

**Python API:**

```python
from file_renamer import FileRenamer

renamer = FileRenamer(config)
files = renamer.get_files(['*.jpg'])
rename_plan = renamer.create_rename_plan(files)

# Preview
preview = renamer.preview_rename(rename_plan)
print(preview)

# Execute
count = renamer.execute_rename(rename_plan)
renamer.save_backup_list('backup.json')
```

---

## 🔧 Configuration File

All utilities can use a single unified configuration file:

```yaml
# config.yaml - Unified configuration for all utilities

data_cleaner:
  duplicate_key_fields: ["email"]
  text_standardization:
    trim_whitespace: true
    fix_capitalization: "title"
  missing_data:
    required_fields: ["name", "email"]

data_validator:
  required_fields: ["name", "email", "phone"]
  validations:
    email_fields: ["email"]
    phone_fields: ["phone"]
  custom_rules:
    age:
      type: "range"
      min: 18
      max: 100

data_merger:
  merge:
    key_fields: ["id"]
    join_type: "outer"
    conflict_strategy: "flag"
  fuzzy_matching:
    enabled: true
    threshold: 0.85

file_renamer:
  pattern:
    custom_pattern: "{date}_{original}"
    use_date: true
  safety:
    preview_mode: true

logging:
  level: "INFO"
  format: "detailed"
```

Usage:

```bash
python data_utils.py clean input.xlsx --output cleaned.xlsx --config config.yaml
python data_validator.py input.csv --config config.yaml
```

---

## 💡 Common Use Cases

### Client Data Cleanup Workflow

```bash
# 1. Clean the data
python data_cleaner.py client_data.xlsx \
    --output cleaned_data.xlsx \
    --duplicates email,phone \
    --report cleaning_report.txt

# 2. Validate the cleaned data
python data_validator.py cleaned_data.xlsx \
    --config validation_rules.yaml \
    --errors validation_errors.xlsx

# 3. Fix errors and re-validate
# ... manual fixes ...
python data_validator.py fixed_data.xlsx --config validation_rules.yaml
```

### Merging Multiple Data Sources

```bash
# Merge customer data from multiple sources
python data_merger.py \
    crm_export.csv \
    email_list.xlsx \
    purchases.csv \
    --keys email \
    --join outer \
    --fuzzy name,company \
    --threshold 0.80 \
    --conflict flag \
    --output master_customer_list.xlsx \
    --report merge_report.txt
```

### Organizing Client Files

```bash
# Rename client documents with dates and sequential numbers
python file_renamer.py "client_docs/*.pdf" \
    --pattern "{year}{month}{day}_Doc_{seq}" \
    --sequential \
    --seq-start 1 \
    --preview

# After reviewing preview, execute
python file_renamer.py "client_docs/*.pdf" \
    --pattern "{year}{month}{day}_Doc_{seq}" \
    --sequential \
    --execute
```

---

## 🔍 Error Handling

All utilities include comprehensive error handling and logging:

- **Input validation**: Checks for file existence and format
- **Data validation**: Validates column names and data types
- **Conflict detection**: Warns about potential issues before execution
- **Detailed logging**: Configurable log levels and formats
- **Error reports**: Detailed reports of all issues encountered

### Logging Configuration

```yaml
logging:
  level: "INFO"  # DEBUG, INFO, WARNING, ERROR, CRITICAL
  format: "detailed"  # simple, detailed
  output:
    console: true
    file: true
    log_file: "processing.log"
```

---

## 📊 Output Reports

Each utility can generate detailed reports:

### Data Cleaner Report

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
Currency Values Formatted: 89
Missing Data Handled: 12

Detailed Changes:
----------------------------------------------------------------------
  - Removed 45 duplicate rows
  - Standardized 234 text values across 5 columns
  - Formatted 567 date values
```

### Data Validator Report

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
  OUT_OF_RANGE.................................      9
```

### Data Merger Report

```
======================================================================
DATA MERGE REPORT
======================================================================
Generated: 2024-01-15 10:40:15

Total Files Merged: 3
Total Input Rows: 2500
Total Output Rows: 1850

Exact Matches: 1200
Fuzzy Matches: 150
Orphan Records: 500
Conflicts Detected: 75
```

---

## 🛠️ Customization for Client Projects

These utilities are designed to be easily customized:

### 1. Create Client-Specific Config

```yaml
# client_acme_config.yaml
data_cleaner:
  duplicate_key_fields: ["customer_id", "account_number"]
  text_standardization:
    fix_capitalization: "upper"  # ACME wants all caps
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

### 2. Create Client-Specific Script

```python
#!/usr/bin/env python3
# acme_data_pipeline.py

from data_cleaner import DataCleaner
from data_validator import DataValidator
import yaml

# Load ACME-specific config
with open('client_acme_config.yaml') as f:
    config = yaml.safe_load(f)

# Clean
cleaner = DataCleaner(config)
df = cleaner.read_data('acme_data.xlsx')
cleaned_df = cleaner.clean(df)
cleaner.save_data(cleaned_df, 'acme_cleaned.xlsx')

# Validate
validator = DataValidator(config)
is_valid, errors = validator.validate(cleaned_df)

if not is_valid:
    validator.save_errors(errors, 'acme_errors.xlsx')
    print("Validation failed - please review errors")
else:
    print("ACME data ready for import")
```

---

## 🤝 Contributing

These utilities are designed for internal use but can be extended:

1. **Add custom validators**: Extend `DataValidator` class
2. **Add custom cleaners**: Extend `DataCleaner` class
3. **Add fuzzy algorithms**: Add to `DataMerger._fuzzy_match_score()`
4. **Add rename patterns**: Extend `FileRenamer.generate_new_name()`

---

## 📝 License

Proprietary - For internal use in automation consulting projects.

---

## 🆘 Support

For issues or questions:

1. Check the detailed help: `python data_utils.py <command> --help`
2. Review log files in the working directory
3. Check configuration syntax in `config.yaml`
4. Review error reports generated by each utility

---

## 🎓 Tips & Best Practices

1. **Always use preview mode first** - Especially with file renaming and merging
2. **Keep backups** - All utilities can create backup files
3. **Start with small datasets** - Test your configuration on a subset
4. **Use configuration files** - Easier to reproduce and document
5. **Review reports** - Check detailed reports to understand what changed
6. **Version control configs** - Keep client configs in version control
7. **Test validation rules** - Validate with known good and bad data
8. **Document custom rules** - Comment your configuration files

---

## 📚 Additional Resources

- [Pandas Documentation](https://pandas.pydata.org/docs/)
- [Regular Expressions Guide](https://docs.python.org/3/library/re.html)
- [YAML Syntax](https://yaml.org/spec/1.2/spec.html)
- [Date Format Codes](https://strftime.org/)

---

**Version**: 1.0.0
**Last Updated**: 2024-01-15
**Python Version**: 3.8+
