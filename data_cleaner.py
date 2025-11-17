#!/usr/bin/env python3
"""
CSV/Excel Data Cleaner
======================

A production-ready utility for cleaning and standardizing data in CSV and Excel files.

Features:
- Remove duplicate rows with configurable key fields
- Standardize text (trim whitespace, fix capitalization, remove special characters)
- Handle common formatting issues (dates, phone numbers, currency)
- Fill or flag missing required fields
- Generate comprehensive cleaning reports

Usage:
    python data_cleaner.py input.xlsx --output cleaned.xlsx --config config.yaml
    python data_cleaner.py input.csv --duplicates name,email --report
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
import phonenumbers
from email_validator import validate_email, EmailNotValidError


class DataCleaner:
    """Clean and standardize data from CSV/Excel files."""

    def __init__(self, config: Optional[Dict[str, Any]] = None):
        """
        Initialize the DataCleaner.

        Args:
            config: Configuration dictionary (optional)
        """
        self.config = config or self._default_config()
        self.cleaning_report = {
            'duplicates_removed': 0,
            'text_standardized': 0,
            'dates_formatted': 0,
            'phones_formatted': 0,
            'currency_formatted': 0,
            'missing_data_handled': 0,
            'total_rows_processed': 0,
            'changes_detail': []
        }
        self._setup_logging()

    def _default_config(self) -> Dict[str, Any]:
        """Return default configuration."""
        return {
            'data_cleaner': {
                'duplicate_key_fields': [],
                'text_standardization': {
                    'trim_whitespace': True,
                    'fix_capitalization': 'title',
                    'remove_special_chars': False,
                    'special_chars_to_keep': '-_@.'
                },
                'date_formatting': {
                    'enabled': True,
                    'input_formats': ['%m/%d/%Y', '%Y-%m-%d', '%d-%m-%Y', '%m-%d-%Y'],
                    'output_format': '%Y-%m-%d'
                },
                'phone_formatting': {
                    'enabled': True,
                    'country_code': 'US',
                    'output_format': '(XXX) XXX-XXXX'
                },
                'currency_formatting': {
                    'enabled': True,
                    'remove_symbols': True,
                    'decimal_places': 2
                },
                'missing_data': {
                    'required_fields': [],
                    'fill_strategy': 'flag',
                    'default_fill_value': 'N/A'
                },
                'output': {
                    'generate_report': True,
                    'report_format': 'excel',
                    'backup_original': True
                }
            },
            'logging': {
                'level': 'INFO',
                'format': 'detailed',
                'output': {
                    'console': True,
                    'file': True,
                    'log_file': 'data_cleaning.log'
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
            log_file = log_config.get('output', {}).get('log_file', 'data_cleaning.log')
            handlers.append(logging.FileHandler(log_file))

        logging.basicConfig(level=level, format=log_format, handlers=handlers)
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
            return df

        except Exception as e:
            self.logger.error(f"Error reading file: {e}")
            raise

    def remove_duplicates(self, df: pd.DataFrame, key_fields: Optional[List[str]] = None) -> pd.DataFrame:
        """
        Remove duplicate rows from DataFrame.

        Args:
            df: Input DataFrame
            key_fields: List of column names to check for duplicates (None = all columns)

        Returns:
            DataFrame with duplicates removed
        """
        self.logger.info("Removing duplicates...")
        original_count = len(df)

        if key_fields:
            # Validate key fields exist
            missing_fields = [f for f in key_fields if f not in df.columns]
            if missing_fields:
                self.logger.warning(f"Key fields not found: {missing_fields}")
                key_fields = [f for f in key_fields if f in df.columns]

            if key_fields:
                df = df.drop_duplicates(subset=key_fields, keep='first')
            else:
                self.logger.warning("No valid key fields found, checking all columns")
                df = df.drop_duplicates(keep='first')
        else:
            df = df.drop_duplicates(keep='first')

        duplicates_removed = original_count - len(df)
        self.cleaning_report['duplicates_removed'] = duplicates_removed

        if duplicates_removed > 0:
            self.logger.info(f"Removed {duplicates_removed} duplicate rows")
            self.cleaning_report['changes_detail'].append(
                f"Removed {duplicates_removed} duplicate rows"
            )

        return df

    def standardize_text(self, df: pd.DataFrame, columns: Optional[List[str]] = None) -> pd.DataFrame:
        """
        Standardize text in specified columns or all object columns.

        Args:
            df: Input DataFrame
            columns: List of column names to standardize (None = all text columns)

        Returns:
            DataFrame with standardized text
        """
        config = self.config['data_cleaner']['text_standardization']
        self.logger.info("Standardizing text...")

        if columns is None:
            columns = df.select_dtypes(include=['object']).columns.tolist()

        changes_count = 0

        for col in columns:
            if col not in df.columns:
                continue

            original_values = df[col].copy()

            # Trim whitespace
            if config.get('trim_whitespace', True):
                df[col] = df[col].astype(str).str.strip()

            # Fix capitalization
            cap_style = config.get('fix_capitalization', 'none')
            if cap_style == 'title':
                df[col] = df[col].astype(str).str.title()
            elif cap_style == 'upper':
                df[col] = df[col].astype(str).str.upper()
            elif cap_style == 'lower':
                df[col] = df[col].astype(str).str.lower()
            elif cap_style == 'proper':
                df[col] = df[col].astype(str).apply(lambda x: x.capitalize() if isinstance(x, str) else x)

            # Remove special characters
            if config.get('remove_special_chars', False):
                keep_chars = config.get('special_chars_to_keep', '')
                pattern = f"[^a-zA-Z0-9\\s{re.escape(keep_chars)}]"
                df[col] = df[col].astype(str).str.replace(pattern, '', regex=True)

            # Count changes
            changes = (original_values != df[col]).sum()
            if changes > 0:
                changes_count += changes
                self.logger.debug(f"Standardized {changes} values in column '{col}'")

        self.cleaning_report['text_standardized'] = changes_count
        if changes_count > 0:
            self.cleaning_report['changes_detail'].append(
                f"Standardized {changes_count} text values across {len(columns)} columns"
            )

        return df

    def format_dates(self, df: pd.DataFrame, date_columns: Optional[List[str]] = None) -> pd.DataFrame:
        """
        Standardize date formatting.

        Args:
            df: Input DataFrame
            date_columns: List of column names containing dates (None = auto-detect)

        Returns:
            DataFrame with standardized dates
        """
        if not self.config['data_cleaner']['date_formatting'].get('enabled', True):
            return df

        config = self.config['data_cleaner']['date_formatting']
        self.logger.info("Formatting dates...")

        if date_columns is None:
            # Auto-detect date columns
            date_columns = []
            for col in df.columns:
                if 'date' in col.lower() or df[col].dtype == 'datetime64[ns]':
                    date_columns.append(col)

        changes_count = 0
        input_formats = config.get('input_formats', ['%m/%d/%Y', '%Y-%m-%d'])
        output_format = config.get('output_format', '%Y-%m-%d')

        for col in date_columns:
            if col not in df.columns:
                continue

            original_values = df[col].copy()

            for idx, value in df[col].items():
                if pd.isna(value) or value == '':
                    continue

                # Try to parse the date
                parsed_date = None

                # If already datetime, just format it
                if isinstance(value, (pd.Timestamp, datetime)):
                    parsed_date = pd.to_datetime(value)
                else:
                    # Try each input format
                    for fmt in input_formats:
                        try:
                            parsed_date = pd.to_datetime(str(value), format=fmt)
                            break
                        except:
                            continue

                    # If no format worked, try pandas auto-parse
                    if parsed_date is None:
                        try:
                            parsed_date = pd.to_datetime(str(value))
                        except:
                            self.logger.warning(f"Could not parse date: {value} in column {col}")
                            continue

                if parsed_date:
                    df.at[idx, col] = parsed_date.strftime(output_format)

            changes = (original_values.astype(str) != df[col].astype(str)).sum()
            changes_count += changes

        self.cleaning_report['dates_formatted'] = changes_count
        if changes_count > 0:
            self.cleaning_report['changes_detail'].append(
                f"Formatted {changes_count} date values"
            )

        return df

    def format_phone_numbers(self, df: pd.DataFrame, phone_columns: Optional[List[str]] = None) -> pd.DataFrame:
        """
        Standardize phone number formatting.

        Args:
            df: Input DataFrame
            phone_columns: List of column names containing phone numbers

        Returns:
            DataFrame with standardized phone numbers
        """
        if not self.config['data_cleaner']['phone_formatting'].get('enabled', True):
            return df

        config = self.config['data_cleaner']['phone_formatting']
        self.logger.info("Formatting phone numbers...")

        if phone_columns is None:
            # Auto-detect phone columns
            phone_columns = [col for col in df.columns if 'phone' in col.lower() or 'tel' in col.lower()]

        changes_count = 0
        country_code = config.get('country_code', 'US')

        for col in phone_columns:
            if col not in df.columns:
                continue

            for idx, value in df[col].items():
                if pd.isna(value) or value == '':
                    continue

                try:
                    # Parse phone number
                    phone = phonenumbers.parse(str(value), country_code)

                    if phonenumbers.is_valid_number(phone):
                        # Format based on country
                        if country_code == 'US':
                            formatted = phonenumbers.format_number(
                                phone, phonenumbers.PhoneNumberFormat.NATIONAL
                            )
                        else:
                            formatted = phonenumbers.format_number(
                                phone, phonenumbers.PhoneNumberFormat.INTERNATIONAL
                            )

                        if str(value) != formatted:
                            df.at[idx, col] = formatted
                            changes_count += 1
                except:
                    # If parsing fails, try basic cleanup
                    cleaned = re.sub(r'[^\d]', '', str(value))
                    if len(cleaned) == 10:  # US number
                        formatted = f"({cleaned[:3]}) {cleaned[3:6]}-{cleaned[6:]}"
                        df.at[idx, col] = formatted
                        changes_count += 1

        self.cleaning_report['phones_formatted'] = changes_count
        if changes_count > 0:
            self.cleaning_report['changes_detail'].append(
                f"Formatted {changes_count} phone numbers"
            )

        return df

    def format_currency(self, df: pd.DataFrame, currency_columns: Optional[List[str]] = None) -> pd.DataFrame:
        """
        Standardize currency formatting.

        Args:
            df: Input DataFrame
            currency_columns: List of column names containing currency values

        Returns:
            DataFrame with standardized currency
        """
        if not self.config['data_cleaner']['currency_formatting'].get('enabled', True):
            return df

        config = self.config['data_cleaner']['currency_formatting']
        self.logger.info("Formatting currency...")

        if currency_columns is None:
            # Auto-detect currency columns
            currency_columns = [col for col in df.columns
                                if any(k in col.lower() for k in ['price', 'cost', 'amount', 'salary', 'revenue'])]

        changes_count = 0
        decimal_places = config.get('decimal_places', 2)

        for col in currency_columns:
            if col not in df.columns:
                continue

            for idx, value in df[col].items():
                if pd.isna(value) or value == '':
                    continue

                try:
                    # Remove currency symbols and commas
                    cleaned = re.sub(r'[$,£€¥]', '', str(value))
                    cleaned = cleaned.strip()

                    # Convert to float
                    numeric_value = float(cleaned)

                    # Format with specified decimal places
                    formatted = f"{numeric_value:.{decimal_places}f}"

                    if str(value) != formatted:
                        df.at[idx, col] = formatted
                        changes_count += 1
                except:
                    self.logger.warning(f"Could not parse currency value: {value} in column {col}")

        self.cleaning_report['currency_formatted'] = changes_count
        if changes_count > 0:
            self.cleaning_report['changes_detail'].append(
                f"Formatted {changes_count} currency values"
            )

        return df

    def handle_missing_data(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        Handle missing data according to configuration.

        Args:
            df: Input DataFrame

        Returns:
            DataFrame with missing data handled
        """
        config = self.config['data_cleaner']['missing_data']
        self.logger.info("Handling missing data...")

        required_fields = config.get('required_fields', [])
        fill_strategy = config.get('fill_strategy', 'flag')
        default_value = config.get('default_fill_value', 'N/A')

        changes_count = 0

        # Check required fields
        for field in required_fields:
            if field not in df.columns:
                self.logger.warning(f"Required field '{field}' not found in data")
                continue

            missing_count = df[field].isna().sum()

            if missing_count > 0:
                self.logger.warning(f"Found {missing_count} missing values in required field '{field}'")

                if fill_strategy == 'flag':
                    df[f'{field}_MISSING'] = df[field].isna()
                    df[field].fillna(default_value, inplace=True)
                elif fill_strategy == 'remove':
                    df = df.dropna(subset=[field])
                elif fill_strategy == 'fill_default':
                    df[field].fillna(default_value, inplace=True)

                changes_count += missing_count

        self.cleaning_report['missing_data_handled'] = changes_count
        if changes_count > 0:
            self.cleaning_report['changes_detail'].append(
                f"Handled {changes_count} missing values in required fields"
            )

        return df

    def clean(self, df: pd.DataFrame, duplicate_keys: Optional[List[str]] = None) -> pd.DataFrame:
        """
        Perform full cleaning pipeline on DataFrame.

        Args:
            df: Input DataFrame
            duplicate_keys: Optional list of columns to check for duplicates

        Returns:
            Cleaned DataFrame
        """
        self.logger.info(f"Starting data cleaning pipeline on {len(df)} rows")
        self.cleaning_report['total_rows_processed'] = len(df)

        # Get configuration
        config = self.config['data_cleaner']

        # Use provided duplicate keys or get from config
        if duplicate_keys is None:
            duplicate_keys = config.get('duplicate_key_fields', [])

        # Execute cleaning steps
        df = self.remove_duplicates(df, duplicate_keys)
        df = self.standardize_text(df)
        df = self.format_dates(df)
        df = self.format_phone_numbers(df)
        df = self.format_currency(df)
        df = self.handle_missing_data(df)

        self.logger.info(f"Cleaning complete. Final row count: {len(df)}")
        return df

    def generate_report(self, output_path: Optional[str] = None) -> str:
        """
        Generate a cleaning report.

        Args:
            output_path: Optional path for report file

        Returns:
            Report as formatted string
        """
        report = []
        report.append("=" * 60)
        report.append("DATA CLEANING REPORT")
        report.append("=" * 60)
        report.append(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        report.append("")
        report.append(f"Total Rows Processed: {self.cleaning_report['total_rows_processed']}")
        report.append(f"Duplicates Removed: {self.cleaning_report['duplicates_removed']}")
        report.append(f"Text Values Standardized: {self.cleaning_report['text_standardized']}")
        report.append(f"Dates Formatted: {self.cleaning_report['dates_formatted']}")
        report.append(f"Phone Numbers Formatted: {self.cleaning_report['phones_formatted']}")
        report.append(f"Currency Values Formatted: {self.cleaning_report['currency_formatted']}")
        report.append(f"Missing Data Handled: {self.cleaning_report['missing_data_handled']}")
        report.append("")
        report.append("Detailed Changes:")
        report.append("-" * 60)

        for change in self.cleaning_report['changes_detail']:
            report.append(f"  - {change}")

        report_text = "\n".join(report)

        if output_path:
            with open(output_path, 'w') as f:
                f.write(report_text)
            self.logger.info(f"Report saved to {output_path}")

        return report_text

    def save_data(self, df: pd.DataFrame, output_path: str, backup_original: bool = True):
        """
        Save cleaned data to file.

        Args:
            df: DataFrame to save
            output_path: Path for output file
            backup_original: Whether to create a backup of original file
        """
        output_path = Path(output_path)

        try:
            if output_path.suffix.lower() in ['.xlsx', '.xls']:
                df.to_excel(output_path, index=False)
            elif output_path.suffix.lower() == '.csv':
                df.to_csv(output_path, index=False)
            else:
                raise ValueError(f"Unsupported output format: {output_path.suffix}")

            self.logger.info(f"Saved cleaned data to {output_path}")

        except Exception as e:
            self.logger.error(f"Error saving file: {e}")
            raise


def main():
    """Command-line interface for DataCleaner."""
    parser = argparse.ArgumentParser(
        description='Clean and standardize CSV/Excel data files',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Clean a file with default settings
  python data_cleaner.py input.xlsx --output cleaned.xlsx

  # Remove duplicates based on specific columns
  python data_cleaner.py input.csv --output clean.csv --duplicates name,email

  # Use custom configuration file
  python data_cleaner.py input.xlsx --output clean.xlsx --config my_config.yaml

  # Generate a cleaning report
  python data_cleaner.py input.csv --output clean.csv --report report.txt
        """
    )

    parser.add_argument('input', help='Input CSV or Excel file')
    parser.add_argument('--output', '-o', required=True, help='Output file path')
    parser.add_argument('--config', '-c', help='Configuration YAML file')
    parser.add_argument('--duplicates', '-d', help='Comma-separated list of columns to check for duplicates')
    parser.add_argument('--report', '-r', nargs='?', const='cleaning_report.txt', help='Generate cleaning report')
    parser.add_argument('--no-backup', action='store_true', help='Do not backup original file')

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

    # Initialize cleaner
    cleaner = DataCleaner(config)

    try:
        # Read input data
        df = cleaner.read_data(args.input)

        # Parse duplicate keys if provided
        duplicate_keys = None
        if args.duplicates:
            duplicate_keys = [k.strip() for k in args.duplicates.split(',')]

        # Clean data
        cleaned_df = cleaner.clean(df, duplicate_keys)

        # Save output
        cleaner.save_data(cleaned_df, args.output)

        # Generate report if requested
        if args.report:
            report = cleaner.generate_report(args.report)
            print("\n" + report)
        else:
            # Print summary
            print("\nCleaning Summary:")
            print(f"  Rows processed: {cleaner.cleaning_report['total_rows_processed']}")
            print(f"  Duplicates removed: {cleaner.cleaning_report['duplicates_removed']}")
            print(f"  Total changes: {sum([
                cleaner.cleaning_report['text_standardized'],
                cleaner.cleaning_report['dates_formatted'],
                cleaner.cleaning_report['phones_formatted'],
                cleaner.cleaning_report['currency_formatted'],
                cleaner.cleaning_report['missing_data_handled']
            ])}")

        print(f"\nCleaned data saved to: {args.output}")

    except Exception as e:
        print(f"Error: {e}")
        sys.exit(1)


if __name__ == '__main__':
    main()
