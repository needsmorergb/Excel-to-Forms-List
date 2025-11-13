#!/usr/bin/env python3
"""
Excel to SharePoint List Importer
Reads data from an Excel file and imports it into a SharePoint List using SharePoint REST API.
No Azure or Graph API required - uses direct SharePoint authentication.
"""

import os
import sys
import json
import requests
import pandas as pd
from requests_ntlm import HttpNtlmAuth
from urllib.parse import quote
import argparse
from datetime import datetime


class SharePointListImporter:
    """Import Excel data to SharePoint List using REST API"""

    def __init__(self, site_url, list_name, username, password):
        """
        Initialize the SharePoint connection

        Args:
            site_url: SharePoint site URL (e.g., https://yourtenant.sharepoint.com/sites/yoursite)
            list_name: Name of the SharePoint List
            username: SharePoint username (user@domain.com)
            password: SharePoint password
        """
        self.site_url = site_url.rstrip('/')
        self.list_name = list_name
        self.username = username
        self.password = password
        self.session = requests.Session()
        self.session.auth = (username, password)
        self.form_digest = None

    def get_form_digest(self):
        """Get form digest value for authentication"""
        url = f"{self.site_url}/_api/contextinfo"
        headers = {
            'Accept': 'application/json;odata=verbose',
            'Content-Type': 'application/json;odata=verbose'
        }

        try:
            response = self.session.post(url, headers=headers)
            response.raise_for_status()
            data = response.json()
            self.form_digest = data['d']['GetContextWebInformation']['FormDigestValue']
            print("✓ Successfully authenticated to SharePoint")
            return self.form_digest
        except Exception as e:
            print(f"✗ Error getting form digest: {e}")
            raise

    def get_list_fields(self):
        """Get SharePoint List field information"""
        url = f"{self.site_url}/_api/web/lists/getbytitle('{self.list_name}')/fields"
        headers = {
            'Accept': 'application/json;odata=verbose'
        }

        try:
            response = self.session.get(url, headers=headers)
            response.raise_for_status()
            data = response.json()
            fields = {}
            for field in data['d']['results']:
                if not field['Hidden'] and not field['ReadOnlyField']:
                    fields[field['Title']] = {
                        'InternalName': field['InternalName'],
                        'TypeAsString': field['TypeAsString']
                    }
            return fields
        except Exception as e:
            print(f"✗ Error getting list fields: {e}")
            raise

    def create_list_item(self, item_data):
        """
        Create a single item in SharePoint List

        Args:
            item_data: Dictionary of field values
        """
        if not self.form_digest:
            self.get_form_digest()

        url = f"{self.site_url}/_api/web/lists/getbytitle('{self.list_name}')/items"
        headers = {
            'Accept': 'application/json;odata=verbose',
            'Content-Type': 'application/json;odata=verbose',
            'X-RequestDigest': self.form_digest
        }

        # Prepare the item payload
        payload = {
            '__metadata': {'type': f'SP.Data.{self.list_name}ListItem'}
        }
        payload.update(item_data)

        try:
            response = self.session.post(url, headers=headers, json=payload)
            response.raise_for_status()
            return True
        except requests.exceptions.HTTPError as e:
            print(f"✗ Error creating item: {e}")
            if response.text:
                print(f"  Response: {response.text}")
            return False

    def import_from_excel(self, excel_file, sheet_name=None, column_mapping=None):
        """
        Import data from Excel file to SharePoint List

        Args:
            excel_file: Path to Excel file
            sheet_name: Name of sheet to import (default: first sheet)
            column_mapping: Dictionary mapping Excel columns to SharePoint fields
                           e.g., {'Excel Column': 'SharePointField'}
        """
        print(f"\n📊 Reading Excel file: {excel_file}")

        try:
            # Read Excel file
            if sheet_name:
                df = pd.read_excel(excel_file, sheet_name=sheet_name)
            else:
                df = pd.read_excel(excel_file)

            print(f"✓ Found {len(df)} rows to import")
            print(f"✓ Columns: {', '.join(df.columns.tolist())}")

            # Get SharePoint List fields
            print(f"\n🔍 Checking SharePoint List: {self.list_name}")
            sp_fields = self.get_list_fields()
            print(f"✓ Available SharePoint fields: {', '.join(sp_fields.keys())}")

            # Import each row
            success_count = 0
            error_count = 0

            print(f"\n📤 Starting import...")
            for index, row in df.iterrows():
                item_data = {}

                # Map columns
                for excel_col in df.columns:
                    # Skip empty values
                    if pd.isna(row[excel_col]):
                        continue

                    # Determine SharePoint field name
                    if column_mapping and excel_col in column_mapping:
                        sp_field = column_mapping[excel_col]
                    else:
                        sp_field = excel_col

                    # Convert value to appropriate type
                    value = row[excel_col]
                    if isinstance(value, pd.Timestamp):
                        value = value.isoformat()
                    elif isinstance(value, (int, float)):
                        value = float(value) if pd.notna(value) else None
                    else:
                        value = str(value)

                    item_data[sp_field] = value

                # Create item
                if self.create_list_item(item_data):
                    success_count += 1
                    print(f"  ✓ Row {index + 1}/{len(df)} imported")
                else:
                    error_count += 1
                    print(f"  ✗ Row {index + 1}/{len(df)} failed")

            print(f"\n{'='*60}")
            print(f"Import Summary:")
            print(f"  Total rows: {len(df)}")
            print(f"  Successful: {success_count}")
            print(f"  Failed: {error_count}")
            print(f"{'='*60}\n")

            return success_count, error_count

        except Exception as e:
            print(f"✗ Error importing Excel file: {e}")
            raise


def load_config(config_file='config.json'):
    """Load configuration from JSON file"""
    try:
        with open(config_file, 'r') as f:
            return json.load(f)
    except FileNotFoundError:
        print(f"✗ Configuration file '{config_file}' not found")
        print("  Create a config.json file with your SharePoint details")
        return None
    except json.JSONDecodeError as e:
        print(f"✗ Error parsing configuration file: {e}")
        return None


def main():
    parser = argparse.ArgumentParser(
        description='Import Excel data to SharePoint List',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''
Examples:
  # Using configuration file
  python excel_to_sharepoint_list.py -e data.xlsx

  # Specifying parameters directly
  python excel_to_sharepoint_list.py -e data.xlsx -s https://tenant.sharepoint.com/sites/mysite -l MyList -u user@domain.com -p password

  # Using specific sheet
  python excel_to_sharepoint_list.py -e data.xlsx --sheet "Sheet2"

  # With column mapping
  python excel_to_sharepoint_list.py -e data.xlsx -m mapping.json
        '''
    )

    parser.add_argument('-e', '--excel', required=True, help='Path to Excel file')
    parser.add_argument('-s', '--site', help='SharePoint site URL')
    parser.add_argument('-l', '--list', help='SharePoint List name')
    parser.add_argument('-u', '--username', help='SharePoint username')
    parser.add_argument('-p', '--password', help='SharePoint password')
    parser.add_argument('--sheet', help='Excel sheet name (default: first sheet)')
    parser.add_argument('-c', '--config', default='config.json', help='Configuration file (default: config.json)')
    parser.add_argument('-m', '--mapping', help='JSON file with column mappings')

    args = parser.parse_args()

    # Load configuration
    config = load_config(args.config) if os.path.exists(args.config) else {}

    # Get parameters (command line overrides config file)
    site_url = args.site or config.get('sharepoint_site_url')
    list_name = args.list or config.get('list_name')
    username = args.username or config.get('username') or os.environ.get('SP_USERNAME')
    password = args.password or config.get('password') or os.environ.get('SP_PASSWORD')

    # Validate required parameters
    if not all([site_url, list_name, username, password]):
        print("✗ Missing required parameters. Provide via:")
        print("  1. Command line arguments (-s, -l, -u, -p)")
        print("  2. Configuration file (config.json)")
        print("  3. Environment variables (SP_USERNAME, SP_PASSWORD)")
        sys.exit(1)

    # Load column mapping if specified
    column_mapping = None
    if args.mapping:
        try:
            with open(args.mapping, 'r') as f:
                column_mapping = json.load(f)
        except Exception as e:
            print(f"✗ Error loading column mapping: {e}")
            sys.exit(1)

    # Verify Excel file exists
    if not os.path.exists(args.excel):
        print(f"✗ Excel file not found: {args.excel}")
        sys.exit(1)

    print("="*60)
    print("Excel to SharePoint List Importer")
    print("="*60)
    print(f"Site: {site_url}")
    print(f"List: {list_name}")
    print(f"Excel: {args.excel}")
    print(f"User: {username}")
    print("="*60)

    # Create importer and run
    try:
        importer = SharePointListImporter(site_url, list_name, username, password)
        importer.import_from_excel(args.excel, args.sheet, column_mapping)
    except Exception as e:
        print(f"\n✗ Import failed: {e}")
        sys.exit(1)


if __name__ == '__main__':
    main()
