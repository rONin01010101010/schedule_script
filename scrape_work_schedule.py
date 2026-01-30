#!/usr/bin/env python3
"""
Microsoft Excel Work Schedule Scraper
======================================
This script authenticates with Microsoft Graph API, fetches your work schedule
from an Excel file in your Microsoft account, extracts working days, and
generates a README file for weekly schedule generation.

Prerequisites:
1. Register an app in Azure Portal (https://portal.azure.com)
2. Grant Microsoft Graph API permissions: Files.Read, Files.Read.All
3. Create config.json with your credentials (see config.example.json)

Usage:
    python scrape_work_schedule.py
"""

import json
import os
import sys
from datetime import datetime
from typing import Dict, List, Optional

try:
    import requests
    from msal import ConfidentialClientApplication, PublicClientApplication
except ImportError:
    print("Error: Required packages not installed.")
    print("Please run: pip install requests msal")
    sys.exit(1)


class WorkScheduleScraper:
    """Scrapes work schedule from Microsoft Excel using Graph API."""

    def __init__(self, config_path: str = "config.json"):
        """
        Initialize the scraper with configuration.

        Args:
            config_path: Path to configuration file
        """
        self.config = self._load_config(config_path)
        self.access_token = None
        self.graph_endpoint = "https://graph.microsoft.com/v1.0"

    def _load_config(self, config_path: str) -> Dict:
        """Load configuration from JSON file."""
        if not os.path.exists(config_path):
            print(f"Error: Configuration file '{config_path}' not found.")
            print("Please create config.json based on config.example.json")
            sys.exit(1)

        with open(config_path, 'r') as f:
            return json.load(f)

    def authenticate(self) -> bool:
        """
        Authenticate with Microsoft Graph API using OAuth 2.0.
        Supports both device code flow (interactive) and client credentials.

        Returns:
            True if authentication successful, False otherwise
        """
        auth_type = self.config.get('auth_type', 'device_code')

        try:
            if auth_type == 'device_code':
                return self._authenticate_device_code()
            elif auth_type == 'client_credentials':
                return self._authenticate_client_credentials()
            else:
                print(f"Error: Unknown auth_type '{auth_type}'")
                return False
        except Exception as e:
            print(f"Authentication error: {e}")
            return False

    def _authenticate_device_code(self) -> bool:
        """Authenticate using device code flow (recommended for personal use)."""
        app = PublicClientApplication(
            client_id=self.config['client_id'],
            authority=f"https://login.microsoftonline.com/{self.config.get('tenant_id', 'common')}"
        )

        # Define scopes needed
        scopes = ["Files.Read", "Files.Read.All", "User.Read"]

        # Try to get token from cache first
        accounts = app.get_accounts()
        if accounts:
            print("Found existing account, attempting silent authentication...")
            result = app.acquire_token_silent(scopes, account=accounts[0])
            if result and 'access_token' in result:
                self.access_token = result['access_token']
                print("✓ Authentication successful (from cache)")
                return True

        # If no cache, do device code flow
        flow = app.initiate_device_flow(scopes=scopes)

        if 'user_code' not in flow:
            print("Error: Failed to create device flow")
            return False

        print("\n" + "="*60)
        print(flow['message'])
        print("="*60 + "\n")

        # Wait for user to authenticate
        result = app.acquire_token_by_device_flow(flow)

        if 'access_token' in result:
            self.access_token = result['access_token']
            print("✓ Authentication successful")
            return True
        else:
            print(f"Authentication failed: {result.get('error_description', 'Unknown error')}")
            return False

    def _authenticate_client_credentials(self) -> bool:
        """Authenticate using client credentials (for app-only access)."""
        app = ConfidentialClientApplication(
            client_id=self.config['client_id'],
            client_credential=self.config['client_secret'],
            authority=f"https://login.microsoftonline.com/{self.config['tenant_id']}"
        )

        result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])

        if 'access_token' in result:
            self.access_token = result['access_token']
            print("✓ Authentication successful")
            return True
        else:
            print(f"Authentication failed: {result.get('error_description', 'Unknown error')}")
            return False

    def _make_graph_request(self, endpoint: str, method: str = "GET") -> Optional[Dict]:
        """
        Make a request to Microsoft Graph API.

        Args:
            endpoint: API endpoint (without base URL)
            method: HTTP method

        Returns:
            Response JSON or None if error
        """
        if not self.access_token:
            print("Error: Not authenticated")
            return None

        headers = {
            'Authorization': f'Bearer {self.access_token}',
            'Content-Type': 'application/json'
        }

        url = f"{self.graph_endpoint}/{endpoint}"

        try:
            response = requests.request(method, url, headers=headers)
            response.raise_for_status()
            return response.json()
        except requests.exceptions.HTTPError as e:
            print(f"HTTP Error: {e}")
            if response.status_code == 401:
                print("Token may have expired. Please re-authenticate.")
            return None
        except Exception as e:
            print(f"Request error: {e}")
            return None

    def find_excel_file(self, filename: Optional[str] = None) -> Optional[str]:
        """
        Find Excel file in OneDrive/SharePoint.

        Args:
            filename: Specific filename to search for (from config if not provided)

        Returns:
            File ID if found, None otherwise
        """
        if filename is None:
            filename = self.config.get('excel_filename', 'schedule.xlsx')

        print(f"Searching for Excel file: {filename}")

        # Search in OneDrive
        search_endpoint = f"me/drive/root/search(q='{filename}')"
        result = self._make_graph_request(search_endpoint)

        if result and 'value' in result and len(result['value']) > 0:
            file_id = result['value'][0]['id']
            file_name = result['value'][0]['name']
            print(f"✓ Found file: {file_name} (ID: {file_id})")
            return file_id
        else:
            print(f"Error: Could not find file '{filename}' in your OneDrive")
            print("Please check:")
            print("  1. The file exists in your OneDrive")
            print("  2. The filename in config.json is correct")
            print("  3. You have permission to access the file")
            return None

    def get_excel_data(self, file_id: str) -> Optional[List[List]]:
        """
        Fetch data from Excel file.

        Args:
            file_id: ID of the Excel file

        Returns:
            2D list of cell values or None if error
        """
        worksheet_name = self.config.get('worksheet_name', 'Sheet1')
        cell_range = self.config.get('cell_range', 'A1:H50')

        print(f"Fetching data from worksheet '{worksheet_name}', range '{cell_range}'")

        endpoint = f"me/drive/items/{file_id}/workbook/worksheets/{worksheet_name}/range(address='{cell_range}')"
        result = self._make_graph_request(endpoint)

        if result and 'values' in result:
            print(f"✓ Retrieved {len(result['values'])} rows of data")
            return result['values']
        else:
            print("Error: Could not retrieve Excel data")
            return None

    def parse_work_schedule(self, data: List[List]) -> Dict[str, List[str]]:
        """
        Parse Excel data to extract work schedule.

        Expected format: First row should be day names (Monday, Tuesday, etc.)
        Subsequent rows contain schedule data, with work shifts marked.

        Args:
            data: 2D list of Excel cell values

        Returns:
            Dictionary mapping day names to work details
        """
        if not data or len(data) < 2:
            print("Error: Excel data is empty or too short")
            return {}

        print("Parsing work schedule...")

        # Find the header row with day names
        day_names = ['monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday']
        header_row_idx = -1

        for i, row in enumerate(data):
            row_lower = [str(cell).lower().strip() for cell in row]
            if any(day in ' '.join(row_lower) for day in day_names):
                header_row_idx = i
                break

        if header_row_idx == -1:
            print("Error: Could not find header row with day names")
            return {}

        # Extract column indices for each day
        header_row = data[header_row_idx]
        day_columns = {}

        for idx, cell in enumerate(header_row):
            cell_str = str(cell).lower().strip()
            for day in day_names:
                if day in cell_str:
                    day_columns[day.capitalize()] = idx
                    break

        print(f"✓ Found {len(day_columns)} day columns")

        # Scan for work indicators
        work_indicators = ['work', 'shift', 'evening shift', 'computer lab', 'technician']
        work_schedule = {day: [] for day in day_columns.keys()}

        # Look for the evening shift time (around 6:30 PM - 10:30 PM)
        for row_idx in range(header_row_idx + 1, len(data)):
            row = data[row_idx]

            # Check if this row is in the evening time slot (look for time indicators)
            time_cell = str(row[0]).lower() if len(row) > 0 else ""

            # Check if this is the evening shift time (6:30 PM onwards)
            is_evening_time = any(time in time_cell for time in ['6:30', '6:00', '7:00', '7:30', '8:00', '8:30', '9:00', '9:30', '10:00', '10:30'])

            if not is_evening_time:
                continue

            # Check each day column for work indicators
            for day, col_idx in day_columns.items():
                if col_idx < len(row):
                    cell_value = str(row[col_idx]).lower()

                    # Check if this cell indicates work
                    if any(indicator in cell_value for indicator in work_indicators):
                        time_info = time_cell if time_cell else "Evening"
                        if time_info not in work_schedule[day]:
                            work_schedule[day].append(time_info)

        # Filter to only days with work scheduled
        working_days = {day: times for day, times in work_schedule.items() if times}

        print(f"✓ Extracted work schedule for {len(working_days)} days")

        return working_days

    def generate_readme(self, work_schedule: Dict[str, List[str]], output_path: str = "WORK_SCHEDULE.md"):
        """
        Generate README file with work schedule information.

        Args:
            work_schedule: Dictionary of working days and times
            output_path: Path to output README file
        """
        print(f"Generating README: {output_path}")

        # Generate timestamp
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        # Build README content
        content = f"""# Work Schedule - Computer Lab Technician

**Last Updated:** {timestamp}

## Current Week Work Schedule

This file is auto-generated from your Microsoft Excel work schedule.
Use this data to generate your weekly schedule with work shifts properly placed.

### Working Days (Evening Shift 6:30 PM - 10:30 PM)

"""

        all_days = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday']

        for day in all_days:
            if day in work_schedule and work_schedule[day]:
                content += f"- **{day}**: WORKING (Evening Shift)\n"
                for time in work_schedule[day]:
                    content += f"  - Time: {time}\n"
            else:
                content += f"- **{day}**: OFF (Available for Gym/Boxing/Study)\n"

        content += """
## Schedule Generation Instructions

When generating the weekly LaTeX schedule:

### For WORKING days (listed above as WORKING):
- **6:30 PM - 10:30 PM:** Replace with `\\cellcolor{work}\\textbf{Evening Shift}` (Computer Lab Technician)
- No gym or boxing during these hours
- Evening shift continues through 10:30 PM slot

### For OFF days (listed above as OFF):
- **Monday/Tuesday evenings (if OFF):** `\\cellcolor{gym}\\textbf{GYM}` (6:30-7:30 PM) - Upper/Lower body
- **Sunday evenings:** Optional `\\cellcolor{gym}\\textbf{GYM}` or rest/study
- Use the free time for focused study sessions or athletic training

## Data Source

This schedule is extracted from: `{}`

To update this file, run:
```bash
python scrape_work_schedule.py
```

## Integration with LaTeX Schedule

The main schedule template (`schedule.tex`) should reference this file to:
1. Determine which days have evening work shifts
2. Replace the 6:30 PM - 10:30 PM slots accordingly
3. Adjust gym/boxing schedule based on availability
4. Optimize study time around work commitments

---

*Generated by Work Schedule Scraper v1.0*
""".format(self.config.get('excel_filename', 'schedule.xlsx'))

        # Write to file
        try:
            with open(output_path, 'w', encoding='utf-8') as f:
                f.write(content)
            print(f"✓ README generated successfully: {output_path}")

            # Also generate a JSON version for programmatic access
            json_path = output_path.replace('.md', '.json')
            json_data = {
                'last_updated': timestamp,
                'work_schedule': work_schedule,
                'working_days': list(work_schedule.keys()),
                'off_days': [day for day in all_days if day not in work_schedule or not work_schedule[day]]
            }

            with open(json_path, 'w', encoding='utf-8') as f:
                json.dump(json_data, f, indent=2)
            print(f"✓ JSON data generated: {json_path}")

        except Exception as e:
            print(f"Error writing README: {e}")

    def run(self):
        """Main execution flow."""
        print("\n" + "="*60)
        print("Microsoft Excel Work Schedule Scraper")
        print("="*60 + "\n")

        # Step 1: Authenticate
        print("[1/4] Authenticating with Microsoft...")
        if not self.authenticate():
            return False

        # Step 2: Find Excel file
        print("\n[2/4] Finding Excel file...")
        file_id = self.find_excel_file()
        if not file_id:
            return False

        # Step 3: Get Excel data
        print("\n[3/4] Fetching Excel data...")
        data = self.get_excel_data(file_id)
        if not data:
            return False

        # Step 4: Parse and generate README
        print("\n[4/4] Parsing work schedule...")
        work_schedule = self.parse_work_schedule(data)

        if not work_schedule:
            print("Warning: No work schedule found. Generating README anyway...")

        self.generate_readme(work_schedule)

        print("\n" + "="*60)
        print("✓ Schedule extraction completed successfully!")
        print("="*60 + "\n")

        print("Next steps:")
        print("1. Review WORK_SCHEDULE.md for accuracy")
        print("2. Use this data to generate your weekly LaTeX schedule")
        print("3. Run this script weekly to keep schedule updated")

        return True


def main():
    """Entry point for the script."""
    scraper = WorkScheduleScraper()
    success = scraper.run()
    sys.exit(0 if success else 1)


if __name__ == "__main__":
    main()
