#!/usr/bin/env python3
"""
Batch File Renamer
==================

A production-ready utility for batch renaming files with metadata extraction.

Features:
- Rename files based on customizable patterns
- Extract metadata from filenames and add to spreadsheet
- Sequential numbering with custom formatting
- Date-based naming from file creation/modification dates
- Preview mode before actual renaming
- Undo/rollback capability

Usage:
    python file_renamer.py /path/to/files/*.jpg --pattern "photo_{seq}" --preview
    python file_renamer.py /path/to/files/*.pdf --pattern "{date}_{original}" --date-format "%Y%m%d"
    python file_renamer.py /path/to/files/* --extract "Invoice-(\\d+)" --metadata output.xlsx
"""

import os
import re
import shutil
import argparse
import logging
import yaml
import sys
import glob
import pandas as pd
from pathlib import Path
from datetime import datetime
from typing import Dict, List, Tuple, Optional, Any


class FileRenamer:
    """Batch rename files with pattern support and metadata extraction."""

    def __init__(self, config: Optional[Dict[str, Any]] = None):
        """
        Initialize the FileRenamer.

        Args:
            config: Configuration dictionary (optional)
        """
        self.config = config or self._default_config()
        self.rename_history = []
        self.metadata_records = []
        self._setup_logging()

    def _default_config(self) -> Dict[str, Any]:
        """Return default configuration."""
        return {
            'file_renamer': {
                'pattern': {
                    'prefix': '',
                    'suffix': '',
                    'use_sequential': False,
                    'sequential_start': 1,
                    'sequential_padding': 3,
                    'use_date': False,
                    'date_format': '%Y%m%d',
                    'date_source': 'modified',
                    'custom_pattern': '{original}'
                },
                'metadata': {
                    'extract_to_spreadsheet': False,
                    'output_file': 'file_metadata.xlsx',
                    'extract_patterns': {}
                },
                'safety': {
                    'preview_mode': True,
                    'create_backup_list': True,
                    'avoid_overwrite': True
                }
            },
            'logging': {
                'level': 'INFO',
                'format': 'detailed',
                'output': {
                    'console': True,
                    'file': True,
                    'log_file': 'file_renaming.log'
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
            log_file = log_config.get('output', {}).get('log_file', 'file_renaming.log')
            handlers.append(logging.FileHandler(log_file))

        logging.basicConfig(level=level, format=log_format, handlers=handlers, force=True)
        self.logger = logging.getLogger(__name__)

    def get_files(self, patterns: List[str]) -> List[Path]:
        """
        Get list of files matching patterns.

        Args:
            patterns: List of file patterns (supports glob)

        Returns:
            List of Path objects
        """
        all_files = []

        for pattern in patterns:
            # Expand glob pattern
            matches = glob.glob(pattern, recursive=False)

            for match in matches:
                path = Path(match)
                if path.is_file():
                    all_files.append(path)

        # Remove duplicates and sort
        all_files = sorted(list(set(all_files)))

        self.logger.info(f"Found {len(all_files)} files to process")
        return all_files

    def get_file_date(self, file_path: Path, date_source: str = 'modified') -> datetime:
        """
        Get file date based on source.

        Args:
            file_path: Path to file
            date_source: Source of date (created, modified, current)

        Returns:
            datetime object
        """
        if date_source == 'created':
            timestamp = file_path.stat().st_ctime
        elif date_source == 'modified':
            timestamp = file_path.stat().st_mtime
        else:  # current
            return datetime.now()

        return datetime.fromtimestamp(timestamp)

    def extract_metadata(self, filename: str, patterns: Dict[str, str]) -> Dict[str, Any]:
        """
        Extract metadata from filename using regex patterns.

        Args:
            filename: Filename to extract from
            patterns: Dictionary of {field_name: regex_pattern}

        Returns:
            Dictionary of extracted metadata
        """
        metadata = {}

        for field, pattern in patterns.items():
            try:
                match = re.search(pattern, filename)
                if match:
                    # If pattern has groups, use first group, otherwise use full match
                    if match.groups():
                        metadata[field] = match.group(1)
                    else:
                        metadata[field] = match.group(0)
                else:
                    metadata[field] = None
            except re.error as e:
                self.logger.warning(f"Invalid regex pattern for {field}: {e}")
                metadata[field] = None

        return metadata

    def generate_new_name(self, file_path: Path, index: int,
                           pattern_config: Dict[str, Any]) -> str:
        """
        Generate new filename based on pattern.

        Args:
            file_path: Path to file
            index: File index (for sequential numbering)
            pattern_config: Pattern configuration

        Returns:
            New filename (without directory)
        """
        # Get components
        original_stem = file_path.stem
        extension = file_path.suffix

        # Start with custom pattern
        pattern = pattern_config.get('custom_pattern', '{original}')

        # Replace pattern variables
        replacements = {
            '{original}': original_stem,
            '{ext}': extension.lstrip('.'),
        }

        # Add sequential number if enabled
        if pattern_config.get('use_sequential', False):
            seq_start = pattern_config.get('sequential_start', 1)
            seq_padding = pattern_config.get('sequential_padding', 3)
            seq_num = str(index + seq_start - 1).zfill(seq_padding)
            replacements['{seq}'] = seq_num

        # Add date if enabled
        if pattern_config.get('use_date', False):
            date_source = pattern_config.get('date_source', 'modified')
            date_format = pattern_config.get('date_format', '%Y%m%d')
            file_date = self.get_file_date(file_path, date_source)
            replacements['{date}'] = file_date.strftime(date_format)
            replacements['{year}'] = file_date.strftime('%Y')
            replacements['{month}'] = file_date.strftime('%m')
            replacements['{day}'] = file_date.strftime('%d')

        # Apply replacements
        new_name = pattern
        for placeholder, value in replacements.items():
            new_name = new_name.replace(placeholder, value)

        # Add prefix and suffix
        prefix = pattern_config.get('prefix', '')
        suffix = pattern_config.get('suffix', '')

        if prefix:
            new_name = prefix + new_name

        if suffix:
            new_name = new_name + suffix

        # Add extension back
        new_name = new_name + extension

        return new_name

    def check_conflicts(self, rename_plan: List[Tuple[Path, str]]) -> List[str]:
        """
        Check for naming conflicts in rename plan.

        Args:
            rename_plan: List of (old_path, new_name) tuples

        Returns:
            List of conflict messages
        """
        conflicts = []
        new_names = {}

        for old_path, new_name in rename_plan:
            new_path = old_path.parent / new_name

            # Check if new name already used in plan
            if new_name in new_names:
                conflicts.append(
                    f"Duplicate new name: {new_name} for {old_path.name} and {new_names[new_name]}"
                )

            # Check if file already exists
            if new_path.exists() and new_path != old_path:
                conflicts.append(
                    f"File already exists: {new_path}"
                )

            new_names[new_name] = old_path.name

        return conflicts

    def create_rename_plan(self, files: List[Path],
                            pattern_config: Optional[Dict[str, Any]] = None) -> List[Tuple[Path, str]]:
        """
        Create rename plan for files.

        Args:
            files: List of file paths
            pattern_config: Pattern configuration (optional)

        Returns:
            List of (old_path, new_name) tuples
        """
        if pattern_config is None:
            pattern_config = self.config['file_renamer']['pattern']

        rename_plan = []

        for index, file_path in enumerate(files, 1):
            new_name = self.generate_new_name(file_path, index, pattern_config)
            rename_plan.append((file_path, new_name))

            # Extract metadata if configured
            metadata_config = self.config['file_renamer']['metadata']
            if metadata_config.get('extract_to_spreadsheet', False):
                extract_patterns = metadata_config.get('extract_patterns', {})
                metadata = self.extract_metadata(file_path.name, extract_patterns)
                metadata.update({
                    'original_filename': file_path.name,
                    'new_filename': new_name,
                    'directory': str(file_path.parent),
                    'size_bytes': file_path.stat().st_size,
                    'modified_date': datetime.fromtimestamp(file_path.stat().st_mtime).strftime('%Y-%m-%d %H:%M:%S'),
                    'extension': file_path.suffix
                })
                self.metadata_records.append(metadata)

        return rename_plan

    def preview_rename(self, rename_plan: List[Tuple[Path, str]]) -> str:
        """
        Generate preview of rename operations.

        Args:
            rename_plan: List of (old_path, new_name) tuples

        Returns:
            Formatted preview string
        """
        preview = []
        preview.append("=" * 80)
        preview.append("RENAME PREVIEW")
        preview.append("=" * 80)
        preview.append("")

        # Check for conflicts
        conflicts = self.check_conflicts(rename_plan)
        if conflicts:
            preview.append("CONFLICTS DETECTED:")
            preview.append("-" * 80)
            for conflict in conflicts:
                preview.append(f"  ⚠ {conflict}")
            preview.append("")

        preview.append(f"Total files to rename: {len(rename_plan)}")
        preview.append("")
        preview.append("Rename Operations:")
        preview.append("-" * 80)

        for old_path, new_name in rename_plan:
            if old_path.name != new_name:
                preview.append(f"  {old_path.name}")
                preview.append(f"    → {new_name}")
            else:
                preview.append(f"  {old_path.name} (no change)")

        preview.append("")
        preview.append("=" * 80)

        return "\n".join(preview)

    def execute_rename(self, rename_plan: List[Tuple[Path, str]],
                        avoid_overwrite: bool = True) -> int:
        """
        Execute rename operations.

        Args:
            rename_plan: List of (old_path, new_name) tuples
            avoid_overwrite: Whether to avoid overwriting existing files

        Returns:
            Number of files renamed
        """
        # Check for conflicts
        conflicts = self.check_conflicts(rename_plan)
        if conflicts and avoid_overwrite:
            self.logger.error("Cannot proceed due to conflicts")
            for conflict in conflicts:
                self.logger.error(conflict)
            raise ValueError("Rename conflicts detected")

        renamed_count = 0

        for old_path, new_name in rename_plan:
            if old_path.name == new_name:
                self.logger.debug(f"Skipping {old_path.name} (no change)")
                continue

            new_path = old_path.parent / new_name

            try:
                # Rename file
                old_path.rename(new_path)

                # Record in history
                self.rename_history.append({
                    'old_path': str(old_path),
                    'new_path': str(new_path),
                    'timestamp': datetime.now().isoformat()
                })

                renamed_count += 1
                self.logger.info(f"Renamed: {old_path.name} → {new_name}")

            except Exception as e:
                self.logger.error(f"Error renaming {old_path.name}: {e}")

        return renamed_count

    def save_metadata(self, output_path: Optional[str] = None):
        """
        Save extracted metadata to spreadsheet.

        Args:
            output_path: Path for output file
        """
        if not self.metadata_records:
            self.logger.info("No metadata to save")
            return

        if output_path is None:
            output_path = self.config['file_renamer']['metadata'].get(
                'output_file', 'file_metadata.xlsx'
            )

        df = pd.DataFrame(self.metadata_records)

        output_path = Path(output_path)
        if output_path.suffix.lower() in ['.xlsx', '.xls']:
            df.to_excel(output_path, index=False)
        elif output_path.suffix.lower() == '.csv':
            df.to_csv(output_path, index=False)
        else:
            raise ValueError(f"Unsupported output format: {output_path.suffix}")

        self.logger.info(f"Saved metadata for {len(df)} files to {output_path}")

    def save_backup_list(self, output_path: str = 'rename_backup.json'):
        """
        Save rename history for potential rollback.

        Args:
            output_path: Path for backup file
        """
        if not self.rename_history:
            return

        import json

        with open(output_path, 'w') as f:
            json.dump(self.rename_history, f, indent=2)

        self.logger.info(f"Saved rename history to {output_path}")

    def rollback(self, backup_file: str):
        """
        Rollback renames using backup file.

        Args:
            backup_file: Path to backup JSON file
        """
        import json

        try:
            with open(backup_file, 'r') as f:
                history = json.load(f)

            rollback_count = 0

            # Reverse the history
            for record in reversed(history):
                old_path = Path(record['old_path'])
                new_path = Path(record['new_path'])

                if new_path.exists():
                    new_path.rename(old_path)
                    rollback_count += 1
                    self.logger.info(f"Rolled back: {new_path.name} → {old_path.name}")

            self.logger.info(f"Rollback complete: {rollback_count} files restored")

        except Exception as e:
            self.logger.error(f"Error during rollback: {e}")
            raise


def main():
    """Command-line interface for FileRenamer."""
    parser = argparse.ArgumentParser(
        description='Batch rename files with pattern support',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Pattern Variables:
  {original}  - Original filename (without extension)
  {seq}       - Sequential number
  {date}      - File date
  {year}      - Year from file date
  {month}     - Month from file date
  {day}       - Day from file date
  {ext}       - File extension (without dot)

Examples:
  # Add sequential numbers
  python file_renamer.py photos/*.jpg --pattern "photo_{seq}" --preview

  # Add date prefix
  python file_renamer.py docs/*.pdf --pattern "{date}_{original}" \\
      --date-format "%Y%m%d" --date-source modified

  # Extract metadata
  python file_renamer.py invoices/*.pdf --extract-pattern "Invoice-(\\d+)" \\
      --extract-field invoice_number --metadata output.xlsx

  # Rollback previous rename
  python file_renamer.py --rollback rename_backup.json
        """
    )

    parser.add_argument('files', nargs='*', help='Files to rename (supports glob patterns)')
    parser.add_argument('--config', '-c', help='Configuration YAML file')
    parser.add_argument('--pattern', '-p', help='Rename pattern (e.g., "photo_{seq}")')
    parser.add_argument('--prefix', help='Prefix to add to filenames')
    parser.add_argument('--suffix', help='Suffix to add to filenames')
    parser.add_argument('--sequential', '-s', action='store_true', help='Use sequential numbering')
    parser.add_argument('--seq-start', type=int, default=1, help='Sequential number start (default: 1)')
    parser.add_argument('--seq-padding', type=int, default=3, help='Sequential number padding (default: 3)')
    parser.add_argument('--date', '-d', action='store_true', help='Include date in filename')
    parser.add_argument('--date-format', default='%Y%m%d', help='Date format (default: %%Y%%m%%d)')
    parser.add_argument('--date-source', choices=['created', 'modified', 'current'],
                        default='modified', help='Date source (default: modified)')
    parser.add_argument('--extract-pattern', help='Regex pattern to extract metadata')
    parser.add_argument('--extract-field', help='Field name for extracted metadata')
    parser.add_argument('--metadata', '-m', help='Output file for metadata spreadsheet')
    parser.add_argument('--preview', action='store_true', help='Preview changes without renaming')
    parser.add_argument('--execute', action='store_true', help='Execute rename (skip preview)')
    parser.add_argument('--rollback', help='Rollback using backup file')

    args = parser.parse_args()

    # Handle rollback
    if args.rollback:
        renamer = FileRenamer()
        renamer.rollback(args.rollback)
        return

    # Validate input
    if not args.files:
        parser.error("No files specified")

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
        pattern = args.pattern or '{original}'

        config = {
            'file_renamer': {
                'pattern': {
                    'prefix': args.prefix or '',
                    'suffix': args.suffix or '',
                    'use_sequential': args.sequential,
                    'sequential_start': args.seq_start,
                    'sequential_padding': args.seq_padding,
                    'use_date': args.date,
                    'date_format': args.date_format,
                    'date_source': args.date_source,
                    'custom_pattern': pattern
                },
                'metadata': {
                    'extract_to_spreadsheet': bool(args.metadata),
                    'output_file': args.metadata or 'file_metadata.xlsx',
                    'extract_patterns': {}
                },
                'safety': {
                    'preview_mode': not args.execute,
                    'create_backup_list': True,
                    'avoid_overwrite': True
                }
            }
        }

        # Add extraction pattern if provided
        if args.extract_pattern and args.extract_field:
            config['file_renamer']['metadata']['extract_patterns'] = {
                args.extract_field: args.extract_pattern
            }

    # Initialize renamer
    renamer = FileRenamer(config)

    try:
        # Get files
        files = renamer.get_files(args.files)

        if not files:
            print("No files found matching the pattern")
            sys.exit(1)

        # Create rename plan
        rename_plan = renamer.create_rename_plan(files)

        # Preview
        preview = renamer.preview_rename(rename_plan)
        print(preview)

        # Execute if not in preview mode
        if args.execute or not config['file_renamer']['safety']['preview_mode']:
            print("\nExecuting rename operations...")
            renamed_count = renamer.execute_rename(rename_plan)
            print(f"\nSuccessfully renamed {renamed_count} files")

            # Save backup list
            if config['file_renamer']['safety']['create_backup_list']:
                renamer.save_backup_list()
                print("Backup list saved to: rename_backup.json")

            # Save metadata if configured
            if config['file_renamer']['metadata']['extract_to_spreadsheet']:
                renamer.save_metadata()
                print(f"Metadata saved to: {config['file_renamer']['metadata']['output_file']}")
        else:
            print("\nPreview mode - no files were renamed")
            print("Use --execute to perform the rename operations")

    except Exception as e:
        print(f"Error: {e}")
        sys.exit(1)


if __name__ == '__main__':
    main()
