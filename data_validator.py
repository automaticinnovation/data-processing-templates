#!/usr/bin/env python3
"""
Universal Data Validator
========================

A production-ready utility for validating data in CSV and Excel files.

Features:
- Validate email addresses, phone numbers, URLs, dates
- Check for required fields and proper data types
- Custom validation rules (regex patterns, value ranges, allowed lists)
- Export validation errors to detailed report files
- Support for both CSV and Excel files

Usage:
    python data_validator.py input.xlsx --config validation_config.yaml
    python data_validator.py input.csv --required name,email --emails email
    python data_validator.py input.xlsx --report errors.xlsx
"""

import pandas as pd
import numpy as np
import argparse
import logging
import yaml
import sys
import re
from pathlib import Path
from datetime import datetime
from typing import Dict, List, Tuple, Optional, Any
from urllib.parse import urlparse
import phonenumbers
from email_validator import validate_email, EmailNotValidError


class DataValidator:
    """Validate data in CSV/Excel files with comprehensive rule support."""

    def __init__(self, config: Optional[Dict[str, Any]] = None):
        """
        Initialize the DataValidator.

        Args:
            config: Configuration dictionary (optional)
        """
        self.config = config or self._default_config()
        self.validation_errors = []
        self.validation_stats = {
            'total_rows': 0,
            'valid_rows': 0,
            'invalid_rows': 0,
            'errors_by_type': {},
            'errors_by_field': {}
        }
        self._setup_logging()

    def _default_config(self) -> Dict[str, Any]:
        """Return default configuration."""
        return {
            'data_validator': {
                'validations': {
                    'email_fields': [],
                    'phone_fields': [],
                    'url_fields': [],
                    'date_fields': []
                },
                'custom_rules': {},
                'required_fields': [],
                'type_validations': {},
                'output': {
                    'error_report_format': 'excel',
                    'include_valid_rows': False,
                    'max_errors_per_field': 100
                }
            },
            'logging': {
                'level': 'INFO',
                'format': 'detailed',
                'output': {
                    'console': True,
                    'file': True,
                    'log_file': 'data_validation.log'
                }
            }
        }

    def _setup_logging(self):
        """Configure logging based on settings."""
        log_config = self.config.get('logging', {})
        level = getattr(logging, log_config.get('level', 'INFO'))

        if log_config.get('format') == 'detailed':
            log_format = '%(asctime)s - %(name)s - %(levelname)s - %(message)s'
        else:
            log_format = '%(levelname)s - %(message)s'

        handlers = []
        if log_config.get('output', {}).get('console', True):
            handlers.append(logging.StreamHandler(sys.stdout))

        if log_config.get('output', {}).get('file', True):
            log_file = log_config.get('output', {}).get('log_file', 'data_validation.log')
            handlers.append(logging.FileHandler(log_file))

        logging.basicConfig(level=level, format=log_format, handlers=handlers, force=True)
        self.logger = logging.getLogger(__name__)

    def read_data(self, file_path: str) -> pd.DataFrame:
        """
        Read data from CSV or Excel file.

        Args:
            file_path: Path to the input file

        Returns:
            DataFrame containing the data
        """
        file_path = Path(file_path)
        self.logger.info(f"Reading data from {file_path}")

        try:
            if file_path.suffix.lower() in ['.xlsx', '.xls']:
                df = pd.read_excel(file_path)
            elif file_path.suffix.lower() == '.csv':
                df = pd.read_csv(file_path)
            else:
                raise ValueError(f"Unsupported file format: {file_path.suffix}")

            self.logger.info(f"Successfully read {len(df)} rows and {len(df.columns)} columns")
            self.validation_stats['total_rows'] = len(df)
            return df

        except Exception as e:
            self.logger.error(f"Error reading file: {e}")
            raise

    def _add_error(self, row_num: int, field: str, value: Any, error_type: str, message: str):
        """
        Add a validation error to the error list.

        Args:
            row_num: Row number (0-indexed)
            field: Field name
            value: The invalid value
            error_type: Type of validation error
            message: Error message
        """
        self.validation_errors.append({
            'row': row_num + 2,  # +2 for 1-indexed and header row
            'field': field,
            'value': str(value) if not pd.isna(value) else '',
            'error_type': error_type,
            'message': message
        })

        # Update statistics
        if error_type not in self.validation_stats['errors_by_type']:
            self.validation_stats['errors_by_type'][error_type] = 0
        self.validation_stats['errors_by_type'][error_type] += 1

        if field not in self.validation_stats['errors_by_field']:
            self.validation_stats['errors_by_field'][field] = 0
        self.validation_stats['errors_by_field'][field] += 1

    def validate_required_fields(self, df: pd.DataFrame, required_fields: List[str]):
        """
        Validate that required fields are not empty.

        Args:
            df: Input DataFrame
            required_fields: List of required field names
        """
        self.logger.info(f"Validating {len(required_fields)} required fields...")

        for field in required_fields:
            if field not in df.columns:
                self.logger.warning(f"Required field '{field}' not found in data")
                continue

            # Check for missing values
            missing_mask = df[field].isna() | (df[field].astype(str).str.strip() == '')

            for idx in df[missing_mask].index:
                self._add_error(
                    idx, field, df.at[idx, field],
                    'REQUIRED_FIELD',
                    f"Required field '{field}' is empty"
                )

    def validate_email(self, df: pd.DataFrame, email_fields: List[str]):
        """
        Validate email addresses.

        Args:
            df: Input DataFrame
            email_fields: List of column names containing emails
        """
        self.logger.info(f"Validating email addresses in {len(email_fields)} fields...")

        for field in email_fields:
            if field not in df.columns:
                self.logger.warning(f"Email field '{field}' not found in data")
                continue

            for idx, value in df[field].items():
                if pd.isna(value) or value == '':
                    continue

                try:
                    # Validate email
                    validate_email(str(value), check_deliverability=False)
                except EmailNotValidError as e:
                    self._add_error(
                        idx, field, value,
                        'INVALID_EMAIL',
                        f"Invalid email address: {str(e)}"
                    )

    def validate_phone(self, df: pd.DataFrame, phone_fields: List[str], country_code: str = 'US'):
        """
        Validate phone numbers.

        Args:
            df: Input DataFrame
            phone_fields: List of column names containing phone numbers
            country_code: Default country code for parsing
        """
        self.logger.info(f"Validating phone numbers in {len(phone_fields)} fields...")

        for field in phone_fields:
            if field not in df.columns:
                self.logger.warning(f"Phone field '{field}' not found in data")
                continue

            for idx, value in df[field].items():
                if pd.isna(value) or value == '':
                    continue

                try:
                    phone = phonenumbers.parse(str(value), country_code)
                    if not phonenumbers.is_valid_number(phone):
                        self._add_error(
                            idx, field, value,
                            'INVALID_PHONE',
                            f"Invalid phone number for {country_code}"
                        )
                except phonenumbers.NumberParseException as e:
                    self._add_error(
                        idx, field, value,
                        'INVALID_PHONE',
                        f"Could not parse phone number: {str(e)}"
                    )

    def validate_url(self, df: pd.DataFrame, url_fields: List[str]):
        """
        Validate URLs.

        Args:
            df: Input DataFrame
            url_fields: List of column names containing URLs
        """
        self.logger.info(f"Validating URLs in {len(url_fields)} fields...")

        for field in url_fields:
            if field not in df.columns:
                self.logger.warning(f"URL field '{field}' not found in data")
                continue

            for idx, value in df[field].items():
                if pd.isna(value) or value == '':
                    continue

                try:
                    result = urlparse(str(value))
                    if not all([result.scheme, result.netloc]):
                        self._add_error(
                            idx, field, value,
                            'INVALID_URL',
                            "URL must have scheme (http/https) and domain"
                        )
                    elif result.scheme not in ['http', 'https', 'ftp']:
                        self._add_error(
                            idx, field, value,
                            'INVALID_URL',
                            f"Invalid URL scheme: {result.scheme}"
                        )
                except Exception as e:
                    self._add_error(
                        idx, field, value,
                        'INVALID_URL',
                        f"Could not parse URL: {str(e)}"
                    )

    def validate_date(self, df: pd.DataFrame, date_fields: List[str], date_formats: Optional[List[str]] = None):
        """
        Validate date values.

        Args:
            df: Input DataFrame
            date_fields: List of column names containing dates
            date_formats: List of acceptable date formats
        """
        self.logger.info(f"Validating dates in {len(date_fields)} fields...")

        if date_formats is None:
            date_formats = ['%Y-%m-%d', '%m/%d/%Y', '%d/%m/%Y', '%Y/%m/%d']

        for field in date_fields:
            if field not in df.columns:
                self.logger.warning(f"Date field '{field}' not found in data")
                continue

            for idx, value in df[field].items():
                if pd.isna(value) or value == '':
                    continue

                # Skip if already datetime
                if isinstance(value, (pd.Timestamp, datetime)):
                    continue

                # Try to parse with specified formats
                parsed = False
                for fmt in date_formats:
                    try:
                        datetime.strptime(str(value), fmt)
                        parsed = True
                        break
                    except ValueError:
                        continue

                # Try pandas auto-parse as fallback
                if not parsed:
                    try:
                        pd.to_datetime(str(value))
                        parsed = True
                    except:
                        pass

                if not parsed:
                    self._add_error(
                        idx, field, value,
                        'INVALID_DATE',
                        f"Could not parse date. Expected formats: {', '.join(date_formats)}"
                    )

    def validate_data_type(self, df: pd.DataFrame, field: str, expected_type: str):
        """
        Validate data type of a field.

        Args:
            df: Input DataFrame
            field: Field name
            expected_type: Expected type ('integer', 'float', 'boolean', 'string')
        """
        self.logger.info(f"Validating data type for field '{field}': {expected_type}")

        if field not in df.columns:
            self.logger.warning(f"Field '{field}' not found in data")
            return

        for idx, value in df[field].items():
            if pd.isna(value) or value == '':
                continue

            is_valid = False

            try:
                if expected_type == 'integer':
                    int(value)
                    is_valid = True
                elif expected_type == 'float':
                    float(value)
                    is_valid = True
                elif expected_type == 'boolean':
                    if str(value).lower() in ['true', 'false', '1', '0', 'yes', 'no']:
                        is_valid = True
                elif expected_type == 'string':
                    is_valid = True
            except (ValueError, TypeError):
                pass

            if not is_valid:
                self._add_error(
                    idx, field, value,
                    'INVALID_TYPE',
                    f"Expected {expected_type}, got {type(value).__name__}"
                )

    def validate_range(self, df: pd.DataFrame, field: str, min_value: Optional[float] = None,
                       max_value: Optional[float] = None):
        """
        Validate that numeric values are within a range.

        Args:
            df: Input DataFrame
            field: Field name
            min_value: Minimum allowed value
            max_value: Maximum allowed value
        """
        self.logger.info(f"Validating range for field '{field}': [{min_value}, {max_value}]")

        if field not in df.columns:
            self.logger.warning(f"Field '{field}' not found in data")
            return

        for idx, value in df[field].items():
            if pd.isna(value) or value == '':
                continue

            try:
                numeric_value = float(value)

                if min_value is not None and numeric_value < min_value:
                    self._add_error(
                        idx, field, value,
                        'OUT_OF_RANGE',
                        f"Value {numeric_value} is below minimum {min_value}"
                    )

                if max_value is not None and numeric_value > max_value:
                    self._add_error(
                        idx, field, value,
                        'OUT_OF_RANGE',
                        f"Value {numeric_value} is above maximum {max_value}"
                    )
            except (ValueError, TypeError):
                self._add_error(
                    idx, field, value,
                    'INVALID_TYPE',
                    f"Cannot validate range - value is not numeric"
                )

    def validate_allowed_list(self, df: pd.DataFrame, field: str, allowed_values: List[str],
                               case_sensitive: bool = False):
        """
        Validate that values are in an allowed list.

        Args:
            df: Input DataFrame
            field: Field name
            allowed_values: List of allowed values
            case_sensitive: Whether comparison is case-sensitive
        """
        self.logger.info(f"Validating allowed values for field '{field}'")

        if field not in df.columns:
            self.logger.warning(f"Field '{field}' not found in data")
            return

        # Prepare allowed values for comparison
        if not case_sensitive:
            allowed_set = {str(v).lower() for v in allowed_values}
        else:
            allowed_set = {str(v) for v in allowed_values}

        for idx, value in df[field].items():
            if pd.isna(value) or value == '':
                continue

            check_value = str(value).lower() if not case_sensitive else str(value)

            if check_value not in allowed_set:
                self._add_error(
                    idx, field, value,
                    'INVALID_VALUE',
                    f"Value not in allowed list: {allowed_values}"
                )

    def validate_regex(self, df: pd.DataFrame, field: str, pattern: str):
        """
        Validate that values match a regex pattern.

        Args:
            df: Input DataFrame
            field: Field name
            pattern: Regex pattern to match
        """
        self.logger.info(f"Validating regex pattern for field '{field}': {pattern}")

        if field not in df.columns:
            self.logger.warning(f"Field '{field}' not found in data")
            return

        try:
            compiled_pattern = re.compile(pattern)
        except re.error as e:
            self.logger.error(f"Invalid regex pattern: {e}")
            return

        for idx, value in df[field].items():
            if pd.isna(value) or value == '':
                continue

            if not compiled_pattern.match(str(value)):
                self._add_error(
                    idx, field, value,
                    'PATTERN_MISMATCH',
                    f"Value does not match pattern: {pattern}"
                )

    def validate(self, df: pd.DataFrame) -> Tuple[bool, pd.DataFrame]:
        """
        Perform full validation pipeline on DataFrame.

        Args:
            df: Input DataFrame

        Returns:
            Tuple of (is_valid, errors_dataframe)
        """
        self.logger.info(f"Starting data validation pipeline on {len(df)} rows")

        # Clear previous errors
        self.validation_errors = []
        self.validation_stats['total_rows'] = len(df)

        # Get configuration
        config = self.config['data_validator']
        validations = config.get('validations', {})

        # Validate required fields
        required_fields = config.get('required_fields', [])
        if required_fields:
            self.validate_required_fields(df, required_fields)

        # Validate emails
        email_fields = validations.get('email_fields', [])
        if email_fields:
            self.validate_email(df, email_fields)

        # Validate phone numbers
        phone_fields = validations.get('phone_fields', [])
        if phone_fields:
            self.validate_phone(df, phone_fields)

        # Validate URLs
        url_fields = validations.get('url_fields', [])
        if url_fields:
            self.validate_url(df, url_fields)

        # Validate dates
        date_fields = validations.get('date_fields', [])
        if date_fields:
            self.validate_date(df, date_fields)

        # Validate data types
        type_validations = config.get('type_validations', {})
        for field, type_spec in type_validations.items():
            if isinstance(type_spec, dict):
                expected_type = type_spec.get('type')
            else:
                expected_type = type_spec

            self.validate_data_type(df, field, expected_type)

        # Apply custom rules
        custom_rules = config.get('custom_rules', {})
        for field, rule in custom_rules.items():
            if isinstance(rule, dict):
                rule_type = rule.get('type')

                if rule_type == 'range':
                    self.validate_range(df, field, rule.get('min'), rule.get('max'))
                elif rule_type == 'allowed_list':
                    self.validate_allowed_list(df, field, rule.get('values', []),
                                                rule.get('case_sensitive', False))
                elif rule_type == 'regex':
                    self.validate_regex(df, field, rule.get('pattern'))

        # Calculate statistics
        if self.validation_errors:
            error_rows = set(err['row'] for err in self.validation_errors)
            self.validation_stats['invalid_rows'] = len(error_rows)
            self.validation_stats['valid_rows'] = len(df) - len(error_rows)
        else:
            self.validation_stats['valid_rows'] = len(df)
            self.validation_stats['invalid_rows'] = 0

        # Create errors DataFrame
        errors_df = pd.DataFrame(self.validation_errors) if self.validation_errors else pd.DataFrame()

        is_valid = len(self.validation_errors) == 0
        self.logger.info(f"Validation complete. Valid: {is_valid}, Errors: {len(self.validation_errors)}")

        return is_valid, errors_df

    def generate_report(self, errors_df: pd.DataFrame, output_path: Optional[str] = None) -> str:
        """
        Generate a validation report.

        Args:
            errors_df: DataFrame containing validation errors
            output_path: Optional path for report file

        Returns:
            Report as formatted string
        """
        report = []
        report.append("=" * 70)
        report.append("DATA VALIDATION REPORT")
        report.append("=" * 70)
        report.append(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        report.append("")
        report.append(f"Total Rows: {self.validation_stats['total_rows']}")
        report.append(f"Valid Rows: {self.validation_stats['valid_rows']}")
        report.append(f"Invalid Rows: {self.validation_stats['invalid_rows']}")
        report.append(f"Total Errors: {len(self.validation_errors)}")
        report.append("")

        if self.validation_stats['errors_by_type']:
            report.append("Errors by Type:")
            report.append("-" * 70)
            for error_type, count in sorted(self.validation_stats['errors_by_type'].items(),
                                            key=lambda x: x[1], reverse=True):
                report.append(f"  {error_type:.<40} {count:>5}")
            report.append("")

        if self.validation_stats['errors_by_field']:
            report.append("Errors by Field:")
            report.append("-" * 70)
            for field, count in sorted(self.validation_stats['errors_by_field'].items(),
                                       key=lambda x: x[1], reverse=True):
                report.append(f"  {field:.<40} {count:>5}")
            report.append("")

        if len(errors_df) > 0:
            report.append("Sample Errors (first 10):")
            report.append("-" * 70)
            for idx, row in errors_df.head(10).iterrows():
                report.append(f"  Row {row['row']}, Field '{row['field']}': {row['message']}")

        report_text = "\n".join(report)

        if output_path:
            with open(output_path, 'w') as f:
                f.write(report_text)
            self.logger.info(f"Report saved to {output_path}")

        return report_text

    def save_errors(self, errors_df: pd.DataFrame, output_path: str):
        """
        Save validation errors to file.

        Args:
            errors_df: DataFrame containing errors
            output_path: Path for output file
        """
        if len(errors_df) == 0:
            self.logger.info("No errors to save")
            return

        output_path = Path(output_path)

        try:
            if output_path.suffix.lower() in ['.xlsx', '.xls']:
                errors_df.to_excel(output_path, index=False)
            elif output_path.suffix.lower() == '.csv':
                errors_df.to_csv(output_path, index=False)
            elif output_path.suffix.lower() == '.json':
                errors_df.to_json(output_path, orient='records', indent=2)
            else:
                raise ValueError(f"Unsupported output format: {output_path.suffix}")

            self.logger.info(f"Saved {len(errors_df)} errors to {output_path}")

        except Exception as e:
            self.logger.error(f"Error saving file: {e}")
            raise


def main():
    """Command-line interface for DataValidator."""
    parser = argparse.ArgumentParser(
        description='Validate data in CSV/Excel files',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Validate with configuration file
  python data_validator.py input.xlsx --config validation_config.yaml

  # Validate required fields
  python data_validator.py input.csv --required name,email,phone

  # Validate specific field types
  python data_validator.py input.xlsx --emails email_address --phones phone_number

  # Generate error report
  python data_validator.py input.csv --config config.yaml --errors errors.xlsx
        """
    )

    parser.add_argument('input', help='Input CSV or Excel file')
    parser.add_argument('--config', '-c', help='Configuration YAML file')
    parser.add_argument('--required', '-r', help='Comma-separated list of required fields')
    parser.add_argument('--emails', '-e', help='Comma-separated list of email fields')
    parser.add_argument('--phones', '-p', help='Comma-separated list of phone fields')
    parser.add_argument('--urls', '-u', help='Comma-separated list of URL fields')
    parser.add_argument('--dates', '-d', help='Comma-separated list of date fields')
    parser.add_argument('--errors', help='Output file for validation errors')
    parser.add_argument('--report', nargs='?', const='validation_report.txt', help='Generate validation report')

    args = parser.parse_args()

    # Load configuration
    config = None
    if args.config:
        try:
            with open(args.config, 'r') as f:
                config = yaml.safe_load(f)
        except Exception as e:
            print(f"Error loading config file: {e}")
            sys.exit(1)
    else:
        # Build config from command-line arguments
        config = {'data_validator': {'validations': {}, 'required_fields': []}}

        if args.required:
            config['data_validator']['required_fields'] = [f.strip() for f in args.required.split(',')]

        if args.emails:
            config['data_validator']['validations']['email_fields'] = [f.strip() for f in args.emails.split(',')]

        if args.phones:
            config['data_validator']['validations']['phone_fields'] = [f.strip() for f in args.phones.split(',')]

        if args.urls:
            config['data_validator']['validations']['url_fields'] = [f.strip() for f in args.urls.split(',')]

        if args.dates:
            config['data_validator']['validations']['date_fields'] = [f.strip() for f in args.dates.split(',')]

    # Initialize validator
    validator = DataValidator(config)

    try:
        # Read input data
        df = validator.read_data(args.input)

        # Validate data
        is_valid, errors_df = validator.validate(df)

        # Save errors if requested
        if args.errors and len(errors_df) > 0:
            validator.save_errors(errors_df, args.errors)
            print(f"\nValidation errors saved to: {args.errors}")

        # Generate report
        if args.report:
            report = validator.generate_report(errors_df, args.report)
            print("\n" + report)
        else:
            # Print summary
            print("\nValidation Summary:")
            print(f"  Total rows: {validator.validation_stats['total_rows']}")
            print(f"  Valid rows: {validator.validation_stats['valid_rows']}")
            print(f"  Invalid rows: {validator.validation_stats['invalid_rows']}")
            print(f"  Total errors: {len(errors_df)}")

        # Exit with appropriate code
        sys.exit(0 if is_valid else 1)

    except Exception as e:
        print(f"Error: {e}")
        sys.exit(1)


if __name__ == '__main__':
    main()
