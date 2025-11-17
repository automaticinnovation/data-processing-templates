#!/usr/bin/env python3
"""
Data Processing Utilities - Main Wrapper
=========================================

A unified interface to all data processing utilities for automation consulting.

This wrapper provides easy access to:
- DataCleaner: Clean and standardize CSV/Excel data
- DataValidator: Validate data with comprehensive rules
- DataMerger: Merge data from multiple sources
- FileRenamer: Batch rename files with patterns

Usage:
    python data_utils.py clean input.xlsx --output cleaned.xlsx
    python data_utils.py validate input.csv --required name,email
    python data_utils.py merge file1.xlsx file2.csv --keys id --output merged.xlsx
    python data_utils.py rename *.jpg --pattern "photo_{seq}"
"""

import argparse
import sys
import yaml
from pathlib import Path
from typing import Optional, Dict, Any

# Import all utilities
from data_cleaner import DataCleaner
from data_validator import DataValidator
from data_merger import DataMerger
from file_renamer import FileRenamer


class DataProcessingUtils:
    """Unified interface to all data processing utilities."""

    def __init__(self, config_file: Optional[str] = None):
        """
        Initialize the utilities wrapper.

        Args:
            config_file: Optional path to configuration file
        """
        self.config = self._load_config(config_file)

    def _load_config(self, config_file: Optional[str]) -> Dict[str, Any]:
        """
        Load configuration from file or use defaults.

        Args:
            config_file: Path to configuration file

        Returns:
            Configuration dictionary
        """
        if config_file and Path(config_file).exists():
            with open(config_file, 'r') as f:
                return yaml.safe_load(f)
        return {}

    def clean(self, input_file: str, output_file: str, **kwargs) -> bool:
        """
        Clean and standardize data.

        Args:
            input_file: Input CSV/Excel file
            output_file: Output file path
            **kwargs: Additional cleaning options

        Returns:
            True if successful
        """
        cleaner = DataCleaner(self.config)
        df = cleaner.read_data(input_file)

        duplicate_keys = kwargs.get('duplicate_keys')
        cleaned_df = cleaner.clean(df, duplicate_keys)

        cleaner.save_data(cleaned_df, output_file)

        if kwargs.get('report'):
            cleaner.generate_report(kwargs['report'])

        return True

    def validate(self, input_file: str, **kwargs) -> bool:
        """
        Validate data.

        Args:
            input_file: Input CSV/Excel file
            **kwargs: Validation options

        Returns:
            True if data is valid
        """
        validator = DataValidator(self.config)
        df = validator.read_data(input_file)

        is_valid, errors_df = validator.validate(df)

        if kwargs.get('errors') and len(errors_df) > 0:
            validator.save_errors(errors_df, kwargs['errors'])

        if kwargs.get('report'):
            validator.generate_report(errors_df, kwargs['report'])

        return is_valid

    def merge(self, files: list, output_file: str, key_fields: list, **kwargs) -> bool:
        """
        Merge data from multiple files.

        Args:
            files: List of input files
            output_file: Output file path
            key_fields: Fields to merge on
            **kwargs: Merge options

        Returns:
            True if successful
        """
        merger = DataMerger(self.config)

        join_type = kwargs.get('join_type', 'inner')
        conflict_strategy = kwargs.get('conflict_strategy', 'keep_first')

        merged_df = merger.merge_multiple(
            files,
            key_fields=key_fields,
            join_type=join_type,
            conflict_strategy=conflict_strategy
        )

        merger.save_data(merged_df, output_file)

        if kwargs.get('report'):
            merger.generate_report(kwargs['report'])

        return True

    def rename(self, files: list, **kwargs) -> int:
        """
        Batch rename files.

        Args:
            files: List of files to rename
            **kwargs: Rename options

        Returns:
            Number of files renamed
        """
        renamer = FileRenamer(self.config)
        file_list = renamer.get_files(files)

        rename_plan = renamer.create_rename_plan(file_list)

        if kwargs.get('preview', True):
            preview = renamer.preview_rename(rename_plan)
            print(preview)
            return 0
        else:
            return renamer.execute_rename(rename_plan)


def main():
    """Command-line interface for data processing utilities."""
    parser = argparse.ArgumentParser(
        description='Data Processing Utilities - Unified Interface',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Available Commands:
  clean     - Clean and standardize data files
  validate  - Validate data with comprehensive rules
  merge     - Merge data from multiple sources
  rename    - Batch rename files with patterns

Examples:
  # Clean data
  python data_utils.py clean input.xlsx --output cleaned.xlsx --duplicates id

  # Validate data
  python data_utils.py validate input.csv --required name,email --emails email

  # Merge files
  python data_utils.py merge file1.xlsx file2.csv --keys id --output merged.xlsx

  # Rename files
  python data_utils.py rename photos/*.jpg --pattern "photo_{seq}" --preview

For detailed help on each command:
  python data_utils.py clean --help
  python data_utils.py validate --help
  python data_utils.py merge --help
  python data_utils.py rename --help
        """
    )

    parser.add_argument('--config', '-c', help='Configuration file (YAML)')

    # Create subparsers for each utility
    subparsers = parser.add_subparsers(dest='command', help='Command to execute')

    # Clean command
    clean_parser = subparsers.add_parser('clean', help='Clean and standardize data')
    clean_parser.add_argument('input', help='Input CSV or Excel file')
    clean_parser.add_argument('--output', '-o', required=True, help='Output file path')
    clean_parser.add_argument('--duplicates', '-d', help='Comma-separated list of duplicate key fields')
    clean_parser.add_argument('--report', '-r', help='Generate cleaning report to file')

    # Validate command
    validate_parser = subparsers.add_parser('validate', help='Validate data')
    validate_parser.add_argument('input', help='Input CSV or Excel file')
    validate_parser.add_argument('--required', help='Comma-separated list of required fields')
    validate_parser.add_argument('--emails', '-e', help='Comma-separated list of email fields')
    validate_parser.add_argument('--phones', '-p', help='Comma-separated list of phone fields')
    validate_parser.add_argument('--urls', '-u', help='Comma-separated list of URL fields')
    validate_parser.add_argument('--dates', help='Comma-separated list of date fields')
    validate_parser.add_argument('--errors', help='Output file for validation errors')
    validate_parser.add_argument('--report', '-r', help='Generate validation report to file')

    # Merge command
    merge_parser = subparsers.add_parser('merge', help='Merge data from multiple sources')
    merge_parser.add_argument('files', nargs='+', help='Input CSV or Excel files')
    merge_parser.add_argument('--output', '-o', required=True, help='Output file path')
    merge_parser.add_argument('--keys', '-k', required=True, help='Comma-separated list of key fields')
    merge_parser.add_argument('--join', '-j', choices=['inner', 'outer', 'left', 'right'],
                              default='inner', help='Join type (default: inner)')
    merge_parser.add_argument('--conflict', choices=['keep_first', 'keep_last', 'flag'],
                              default='keep_first', help='Conflict resolution strategy')
    merge_parser.add_argument('--fuzzy', '-f', help='Comma-separated list of fields for fuzzy matching')
    merge_parser.add_argument('--threshold', '-t', type=float, default=0.85,
                              help='Fuzzy match threshold 0-1 (default: 0.85)')
    merge_parser.add_argument('--report', '-r', help='Generate merge report to file')

    # Rename command
    rename_parser = subparsers.add_parser('rename', help='Batch rename files')
    rename_parser.add_argument('files', nargs='+', help='Files to rename (supports glob)')
    rename_parser.add_argument('--pattern', '-p', help='Rename pattern (e.g., "photo_{seq}")')
    rename_parser.add_argument('--prefix', help='Prefix to add to filenames')
    rename_parser.add_argument('--suffix', help='Suffix to add to filenames')
    rename_parser.add_argument('--sequential', '-s', action='store_true', help='Use sequential numbering')
    rename_parser.add_argument('--date', '-d', action='store_true', help='Include date in filename')
    rename_parser.add_argument('--preview', action='store_true', default=True,
                               help='Preview changes (default)')
    rename_parser.add_argument('--execute', action='store_true', help='Execute rename operations')
    rename_parser.add_argument('--metadata', '-m', help='Output file for metadata spreadsheet')

    args = parser.parse_args()

    if not args.command:
        parser.print_help()
        sys.exit(1)

    # Initialize utilities
    utils = DataProcessingUtils(args.config)

    try:
        if args.command == 'clean':
            duplicate_keys = [k.strip() for k in args.duplicates.split(',')] if args.duplicates else None
            utils.clean(
                args.input,
                args.output,
                duplicate_keys=duplicate_keys,
                report=args.report
            )
            print(f"\nData cleaned and saved to: {args.output}")

        elif args.command == 'validate':
            # Build config from arguments if not using config file
            if not args.config:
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

                utils.config = config

            is_valid = utils.validate(
                args.input,
                errors=args.errors,
                report=args.report
            )

            if is_valid:
                print("\n✓ Data validation passed")
                sys.exit(0)
            else:
                print("\n✗ Data validation failed")
                if args.errors:
                    print(f"Errors saved to: {args.errors}")
                sys.exit(1)

        elif args.command == 'merge':
            # Build config from arguments if not using config file
            if not args.config:
                key_fields = [k.strip() for k in args.keys.split(',')]
                config = {
                    'data_merger': {
                        'merge': {
                            'key_fields': key_fields,
                            'join_type': args.join,
                            'conflict_strategy': args.conflict
                        },
                        'fuzzy_matching': {
                            'enabled': bool(args.fuzzy),
                            'fields': [f.strip() for f in args.fuzzy.split(',')] if args.fuzzy else [],
                            'threshold': args.threshold
                        }
                    }
                }
                utils.config = config

            key_fields = [k.strip() for k in args.keys.split(',')]
            utils.merge(
                args.files,
                args.output,
                key_fields,
                join_type=args.join,
                conflict_strategy=args.conflict,
                report=args.report
            )
            print(f"\nData merged and saved to: {args.output}")

        elif args.command == 'rename':
            # Build config from arguments if not using config file
            if not args.config:
                pattern = args.pattern or '{original}'
                config = {
                    'file_renamer': {
                        'pattern': {
                            'prefix': args.prefix or '',
                            'suffix': args.suffix or '',
                            'use_sequential': args.sequential,
                            'use_date': args.date,
                            'custom_pattern': pattern
                        },
                        'metadata': {
                            'extract_to_spreadsheet': bool(args.metadata),
                            'output_file': args.metadata or 'file_metadata.xlsx'
                        },
                        'safety': {
                            'preview_mode': not args.execute
                        }
                    }
                }
                utils.config = config

            count = utils.rename(
                args.files,
                preview=not args.execute
            )

            if args.execute:
                print(f"\nRenamed {count} files")
            else:
                print("\nPreview mode - use --execute to perform renames")

    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
