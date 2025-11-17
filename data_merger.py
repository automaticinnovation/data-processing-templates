#!/usr/bin/env python3
"""
Multi-Source Data Merger
=========================

A production-ready utility for merging data from multiple CSV/Excel files.

Features:
- Merge data from multiple CSV/Excel files based on key fields
- Handle conflicts (keep first, keep last, flag for review, custom logic)
- Support for multiple join types: inner, outer, left, right
- Generate detailed merge reports showing matches/conflicts/orphans
- Support for fuzzy matching on text fields

Usage:
    python data_merger.py file1.xlsx file2.csv --keys id --output merged.xlsx
    python data_merger.py *.csv --keys email --join outer --report
    python data_merger.py file1.xlsx file2.xlsx --fuzzy name --threshold 0.85
"""

import pandas as pd
import numpy as np
import argparse
import logging
import yaml
import sys
import glob
from pathlib import Path
from datetime import datetime
from typing import Dict, List, Tuple, Optional, Any
from fuzzywuzzy import fuzz, process


class DataMerger:
    """Merge data from multiple CSV/Excel files with advanced matching."""

    def __init__(self, config: Optional[Dict[str, Any]] = None):
        """
        Initialize the DataMerger.

        Args:
            config: Configuration dictionary (optional)
        """
        self.config = config or self._default_config()
        self.merge_report = {
            'total_files': 0,
            'total_rows_input': 0,
            'total_rows_output': 0,
            'matches': 0,
            'conflicts': 0,
            'orphans': 0,
            'fuzzy_matches': 0,
            'files_processed': [],
            'merge_details': []
        }
        self._setup_logging()

    def _default_config(self) -> Dict[str, Any]:
        """Return default configuration."""
        return {
            'data_merger': {
                'merge': {
                    'key_fields': [],
                    'join_type': 'inner',
                    'conflict_strategy': 'keep_first'
                },
                'fuzzy_matching': {
                    'enabled': False,
                    'fields': [],
                    'threshold': 0.85,
                    'algorithm': 'token_sort_ratio'
                },
                'output': {
                    'generate_report': True,
                    'report_format': 'excel',
                    'include_source_info': True
                }
            },
            'logging': {
                'level': 'INFO',
                'format': 'detailed',
                'output': {
                    'console': True,
                    'file': True,
                    'log_file': 'data_merging.log'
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
            log_file = log_config.get('output', {}).get('log_file', 'data_merging.log')
            handlers.append(logging.FileHandler(log_file))

        logging.basicConfig(level=level, format=log_format, handlers=handlers, force=True)
        self.logger = logging.getLogger(__name__)

    def read_file(self, file_path: str) -> Tuple[pd.DataFrame, str]:
        """
        Read data from CSV or Excel file.

        Args:
            file_path: Path to the input file

        Returns:
            Tuple of (DataFrame, filename)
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

            self.logger.info(f"Successfully read {len(df)} rows from {file_path.name}")
            return df, file_path.name

        except Exception as e:
            self.logger.error(f"Error reading file {file_path}: {e}")
            raise

    def read_files(self, file_paths: List[str]) -> List[Tuple[pd.DataFrame, str]]:
        """
        Read multiple files.

        Args:
            file_paths: List of file paths (supports glob patterns)

        Returns:
            List of tuples (DataFrame, filename)
        """
        all_files = []

        # Expand glob patterns
        for pattern in file_paths:
            expanded = glob.glob(pattern)
            if expanded:
                all_files.extend(expanded)
            else:
                all_files.append(pattern)

        # Remove duplicates
        all_files = list(set(all_files))

        self.logger.info(f"Found {len(all_files)} files to merge")
        self.merge_report['total_files'] = len(all_files)

        dataframes = []
        for file_path in all_files:
            df, filename = self.read_file(file_path)
            dataframes.append((df, filename))
            self.merge_report['files_processed'].append(filename)
            self.merge_report['total_rows_input'] += len(df)

        return dataframes

    def _fuzzy_match_score(self, str1: str, str2: str, algorithm: str = 'token_sort_ratio') -> int:
        """
        Calculate fuzzy match score between two strings.

        Args:
            str1: First string
            str2: Second string
            algorithm: Matching algorithm to use

        Returns:
            Match score (0-100)
        """
        if pd.isna(str1) or pd.isna(str2):
            return 0

        str1 = str(str1).lower().strip()
        str2 = str(str2).lower().strip()

        if algorithm == 'ratio':
            return fuzz.ratio(str1, str2)
        elif algorithm == 'partial_ratio':
            return fuzz.partial_ratio(str1, str2)
        elif algorithm == 'token_sort_ratio':
            return fuzz.token_sort_ratio(str1, str2)
        else:
            return fuzz.ratio(str1, str2)

    def _prepare_merge_keys(self, df: pd.DataFrame, key_fields: List[str],
                             filename: str) -> pd.DataFrame:
        """
        Prepare DataFrame for merging by creating composite key.

        Args:
            df: Input DataFrame
            key_fields: List of key field names
            filename: Source filename

        Returns:
            DataFrame with merge key added
        """
        # Validate key fields exist
        missing_keys = [k for k in key_fields if k not in df.columns]
        if missing_keys:
            raise ValueError(f"Key fields {missing_keys} not found in {filename}")

        # Create composite key
        if len(key_fields) == 1:
            df['_merge_key'] = df[key_fields[0]].astype(str)
        else:
            df['_merge_key'] = df[key_fields].astype(str).agg('_'.join, axis=1)

        return df

    def _find_fuzzy_matches(self, df1: pd.DataFrame, df2: pd.DataFrame,
                             fuzzy_fields: List[str], threshold: float,
                             algorithm: str) -> Dict[str, str]:
        """
        Find fuzzy matches between two DataFrames.

        Args:
            df1: First DataFrame
            df2: Second DataFrame
            fuzzy_fields: Fields to use for fuzzy matching
            threshold: Minimum similarity score (0-1)
            algorithm: Matching algorithm

        Returns:
            Dictionary mapping df2 keys to df1 keys
        """
        self.logger.info(f"Performing fuzzy matching on fields: {fuzzy_fields}")

        matches = {}
        threshold_score = int(threshold * 100)

        # Get unique keys from df2 that don't match exactly with df1
        df1_keys = set(df1['_merge_key'].unique())
        df2_unmatched = df2[~df2['_merge_key'].isin(df1_keys)]

        for idx2, row2 in df2_unmatched.iterrows():
            best_match = None
            best_score = 0

            # Create comparison string from fuzzy fields
            compare_str2 = ' '.join([str(row2.get(f, '')) for f in fuzzy_fields if f in row2.index])

            for idx1, row1 in df1.iterrows():
                compare_str1 = ' '.join([str(row1.get(f, '')) for f in fuzzy_fields if f in row1.index])

                score = self._fuzzy_match_score(compare_str1, compare_str2, algorithm)

                if score > best_score and score >= threshold_score:
                    best_score = score
                    best_match = row1['_merge_key']

            if best_match:
                matches[row2['_merge_key']] = best_match
                self.merge_report['fuzzy_matches'] += 1
                self.logger.debug(f"Fuzzy match found: {row2['_merge_key']} -> {best_match} (score: {best_score})")

        return matches

    def _apply_fuzzy_matches(self, df: pd.DataFrame, match_map: Dict[str, str]) -> pd.DataFrame:
        """
        Apply fuzzy match mappings to DataFrame.

        Args:
            df: DataFrame to update
            match_map: Dictionary mapping original keys to matched keys

        Returns:
            Updated DataFrame
        """
        if not match_map:
            return df

        # Replace merge keys based on fuzzy matches
        df['_merge_key'] = df['_merge_key'].replace(match_map)
        return df

    def _handle_conflicts(self, merged_df: pd.DataFrame, suffix_x: str, suffix_y: str,
                          strategy: str) -> pd.DataFrame:
        """
        Handle conflicting values in merged DataFrame.

        Args:
            merged_df: Merged DataFrame
            suffix_x: Suffix for left DataFrame columns
            suffix_y: Suffix for right DataFrame columns
            strategy: Conflict resolution strategy

        Returns:
            DataFrame with conflicts resolved
        """
        # Find conflicting columns
        conflict_cols = []
        for col in merged_df.columns:
            if col.endswith(suffix_x):
                base_col = col[:-len(suffix_x)]
                y_col = base_col + suffix_y

                if y_col in merged_df.columns:
                    conflict_cols.append(base_col)

        self.logger.info(f"Found {len(conflict_cols)} columns with potential conflicts")

        for base_col in conflict_cols:
            x_col = base_col + suffix_x
            y_col = base_col + suffix_y

            if strategy == 'keep_first':
                # Keep values from first file (x), fill with second if missing
                merged_df[base_col] = merged_df[x_col].fillna(merged_df[y_col])

            elif strategy == 'keep_last':
                # Keep values from second file (y), fill with first if missing
                merged_df[base_col] = merged_df[y_col].fillna(merged_df[x_col])

            elif strategy == 'flag':
                # Create new column and flag conflicts
                merged_df[base_col] = merged_df[x_col]
                conflicts = (merged_df[x_col] != merged_df[y_col]) & \
                            merged_df[x_col].notna() & merged_df[y_col].notna()

                if conflicts.any():
                    merged_df[f'{base_col}_CONFLICT'] = conflicts
                    merged_df[f'{base_col}_ALT_VALUE'] = merged_df[y_col]
                    self.merge_report['conflicts'] += conflicts.sum()

            # Drop the suffixed columns
            merged_df = merged_df.drop(columns=[x_col, y_col])

        return merged_df

    def merge_two(self, df1: pd.DataFrame, df2: pd.DataFrame,
                   key_fields: List[str], join_type: str = 'inner',
                   conflict_strategy: str = 'keep_first',
                   source1: str = 'file1', source2: str = 'file2') -> pd.DataFrame:
        """
        Merge two DataFrames.

        Args:
            df1: First DataFrame
            df2: Second DataFrame
            key_fields: List of key field names
            join_type: Type of join (inner, outer, left, right)
            conflict_strategy: How to handle conflicts
            source1: Name of first source
            source2: Name of second source

        Returns:
            Merged DataFrame
        """
        self.logger.info(f"Merging {source1} and {source2} on keys: {key_fields}")

        # Prepare merge keys
        df1 = self._prepare_merge_keys(df1.copy(), key_fields, source1)
        df2 = self._prepare_merge_keys(df2.copy(), key_fields, source2)

        # Apply fuzzy matching if enabled
        fuzzy_config = self.config['data_merger']['fuzzy_matching']
        if fuzzy_config.get('enabled', False):
            fuzzy_fields = fuzzy_config.get('fields', [])
            threshold = fuzzy_config.get('threshold', 0.85)
            algorithm = fuzzy_config.get('algorithm', 'token_sort_ratio')

            if fuzzy_fields:
                matches = self._find_fuzzy_matches(df1, df2, fuzzy_fields, threshold, algorithm)
                df2 = self._apply_fuzzy_matches(df2, matches)

        # Add source information if configured
        if self.config['data_merger']['output'].get('include_source_info', True):
            df1['_source'] = source1
            df2['_source'] = source2

        # Perform merge
        how = join_type.lower()
        merged = pd.merge(df1, df2, on='_merge_key', how=how,
                          suffixes=('_LEFT', '_RIGHT'), indicator=True)

        # Track merge statistics
        self.merge_report['matches'] += (merged['_merge'] == 'both').sum()
        self.merge_report['orphans'] += (merged['_merge'] != 'both').sum()

        # Handle conflicts
        merged = self._handle_conflicts(merged, '_LEFT', '_RIGHT', conflict_strategy)

        # Consolidate source information
        if '_source_LEFT' in merged.columns and '_source_RIGHT' in merged.columns:
            merged['_source'] = merged.apply(
                lambda row: f"{row['_source_LEFT']},{row['_source_RIGHT']}"
                if pd.notna(row['_source_LEFT']) and pd.notna(row['_source_RIGHT'])
                else (row['_source_LEFT'] if pd.notna(row['_source_LEFT']) else row['_source_RIGHT']),
                axis=1
            )
            merged = merged.drop(columns=['_source_LEFT', '_source_RIGHT'])

        # Clean up merge columns
        merged = merged.drop(columns=['_merge_key', '_merge'])

        self.logger.info(f"Merge complete: {len(merged)} rows")
        self.merge_report['merge_details'].append({
            'source1': source1,
            'source2': source2,
            'rows': len(merged)
        })

        return merged

    def merge_multiple(self, file_paths: List[str], key_fields: List[str],
                        join_type: str = 'inner',
                        conflict_strategy: str = 'keep_first') -> pd.DataFrame:
        """
        Merge multiple files.

        Args:
            file_paths: List of file paths to merge
            key_fields: List of key field names
            join_type: Type of join (inner, outer, left, right)
            conflict_strategy: How to handle conflicts

        Returns:
            Merged DataFrame
        """
        # Read all files
        dataframes = self.read_files(file_paths)

        if len(dataframes) < 2:
            raise ValueError("Need at least 2 files to merge")

        # Start with first DataFrame
        result_df, first_name = dataframes[0]
        self.logger.info(f"Starting with {first_name}: {len(result_df)} rows")

        # Merge each subsequent DataFrame
        for i, (df, filename) in enumerate(dataframes[1:], 1):
            self.logger.info(f"Merging file {i+1}/{len(dataframes)}: {filename}")
            result_df = self.merge_two(
                result_df, df,
                key_fields=key_fields,
                join_type=join_type,
                conflict_strategy=conflict_strategy,
                source1='merged' if i > 1 else first_name,
                source2=filename
            )

        self.merge_report['total_rows_output'] = len(result_df)
        self.logger.info(f"Final merged result: {len(result_df)} rows")

        return result_df

    def generate_report(self, output_path: Optional[str] = None) -> str:
        """
        Generate a merge report.

        Args:
            output_path: Optional path for report file

        Returns:
            Report as formatted string
        """
        report = []
        report.append("=" * 70)
        report.append("DATA MERGE REPORT")
        report.append("=" * 70)
        report.append(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        report.append("")
        report.append(f"Total Files Merged: {self.merge_report['total_files']}")
        report.append(f"Total Input Rows: {self.merge_report['total_rows_input']}")
        report.append(f"Total Output Rows: {self.merge_report['total_rows_output']}")
        report.append("")
        report.append(f"Exact Matches: {self.merge_report['matches']}")
        report.append(f"Fuzzy Matches: {self.merge_report['fuzzy_matches']}")
        report.append(f"Orphan Records: {self.merge_report['orphans']}")
        report.append(f"Conflicts Detected: {self.merge_report['conflicts']}")
        report.append("")

        if self.merge_report['files_processed']:
            report.append("Files Processed:")
            report.append("-" * 70)
            for i, filename in enumerate(self.merge_report['files_processed'], 1):
                report.append(f"  {i}. {filename}")
            report.append("")

        if self.merge_report['merge_details']:
            report.append("Merge Details:")
            report.append("-" * 70)
            for detail in self.merge_report['merge_details']:
                report.append(f"  {detail['source1']} + {detail['source2']} = {detail['rows']} rows")

        report_text = "\n".join(report)

        if output_path:
            with open(output_path, 'w') as f:
                f.write(report_text)
            self.logger.info(f"Report saved to {output_path}")

        return report_text

    def save_data(self, df: pd.DataFrame, output_path: str):
        """
        Save merged data to file.

        Args:
            df: DataFrame to save
            output_path: Path for output file
        """
        output_path = Path(output_path)

        try:
            if output_path.suffix.lower() in ['.xlsx', '.xls']:
                df.to_excel(output_path, index=False)
            elif output_path.suffix.lower() == '.csv':
                df.to_csv(output_path, index=False)
            else:
                raise ValueError(f"Unsupported output format: {output_path.suffix}")

            self.logger.info(f"Saved merged data to {output_path}")

        except Exception as e:
            self.logger.error(f"Error saving file: {e}")
            raise


def main():
    """Command-line interface for DataMerger."""
    parser = argparse.ArgumentParser(
        description='Merge data from multiple CSV/Excel files',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Merge two files on a single key
  python data_merger.py file1.xlsx file2.csv --keys id --output merged.xlsx

  # Merge multiple files with outer join
  python data_merger.py data/*.csv --keys email --join outer --output all_data.csv

  # Merge with fuzzy matching
  python data_merger.py file1.xlsx file2.xlsx --keys id --fuzzy name,company \\
      --threshold 0.85 --output merged.xlsx

  # Use configuration file
  python data_merger.py *.csv --config merge_config.yaml --output merged.xlsx
        """
    )

    parser.add_argument('files', nargs='+', help='Input CSV or Excel files (supports glob patterns)')
    parser.add_argument('--output', '-o', required=True, help='Output file path')
    parser.add_argument('--config', '-c', help='Configuration YAML file')
    parser.add_argument('--keys', '-k', help='Comma-separated list of key fields for merging')
    parser.add_argument('--join', '-j', choices=['inner', 'outer', 'left', 'right'],
                        default='inner', help='Type of join (default: inner)')
    parser.add_argument('--conflict', choices=['keep_first', 'keep_last', 'flag'],
                        default='keep_first', help='Conflict resolution strategy')
    parser.add_argument('--fuzzy', '-f', help='Comma-separated list of fields for fuzzy matching')
    parser.add_argument('--threshold', '-t', type=float, default=0.85,
                        help='Fuzzy match threshold 0-1 (default: 0.85)')
    parser.add_argument('--report', '-r', nargs='?', const='merge_report.txt',
                        help='Generate merge report')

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
        if not args.keys:
            print("Error: --keys is required when not using a config file")
            sys.exit(1)

        config = {
            'data_merger': {
                'merge': {
                    'key_fields': [k.strip() for k in args.keys.split(',')],
                    'join_type': args.join,
                    'conflict_strategy': args.conflict
                },
                'fuzzy_matching': {
                    'enabled': bool(args.fuzzy),
                    'fields': [f.strip() for f in args.fuzzy.split(',')] if args.fuzzy else [],
                    'threshold': args.threshold,
                    'algorithm': 'token_sort_ratio'
                },
                'output': {
                    'generate_report': bool(args.report),
                    'include_source_info': True
                }
            }
        }

    # Initialize merger
    merger = DataMerger(config)

    try:
        # Get merge parameters
        key_fields = config['data_merger']['merge']['key_fields']
        join_type = config['data_merger']['merge']['join_type']
        conflict_strategy = config['data_merger']['merge']['conflict_strategy']

        # Merge files
        merged_df = merger.merge_multiple(
            args.files,
            key_fields=key_fields,
            join_type=join_type,
            conflict_strategy=conflict_strategy
        )

        # Save output
        merger.save_data(merged_df, args.output)

        # Generate report if requested
        if args.report:
            report = merger.generate_report(args.report)
            print("\n" + report)
        else:
            # Print summary
            print("\nMerge Summary:")
            print(f"  Files merged: {merger.merge_report['total_files']}")
            print(f"  Input rows: {merger.merge_report['total_rows_input']}")
            print(f"  Output rows: {merger.merge_report['total_rows_output']}")
            print(f"  Matches: {merger.merge_report['matches']}")
            print(f"  Fuzzy matches: {merger.merge_report['fuzzy_matches']}")
            print(f"  Conflicts: {merger.merge_report['conflicts']}")

        print(f"\nMerged data saved to: {args.output}")

    except Exception as e:
        print(f"Error: {e}")
        sys.exit(1)


if __name__ == '__main__':
    main()
