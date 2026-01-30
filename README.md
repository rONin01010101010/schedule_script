# Microsoft Excel Work Schedule Scraper

Automatically extracts your work schedule from Microsoft Excel (OneDrive) and generates a formatted README for weekly schedule generation.

## Overview

This Python script:
1. Authenticates with your Microsoft account using OAuth 2.0
2. Finds and accesses your Excel work schedule file in OneDrive
3. Extracts days you're working (Computer Lab Technician evening shifts)
4. Generates `WORK_SCHEDULE.md` with your work days clearly marked
5. Creates `WORK_SCHEDULE.json` for programmatic integration

## Features

- ✅ Secure Microsoft authentication (device code flow)
- ✅ Automatic Excel file discovery in OneDrive
- ✅ Intelligent work schedule parsing
- ✅ Generates both Markdown and JSON output
- ✅ Integration-ready for LaTeX schedule generation
- ✅ No manual Excel exports needed - direct API access

## Prerequisites

### 1. Python Environment
- Python 3.7 or higher
- pip (Python package manager)

### 2. Microsoft Azure App Registration

You need to register an app in Azure Portal to get API access:

#### Step-by-Step Azure Setup:

1. **Go to Azure Portal**: https://portal.azure.com
2. **Navigate to**: Azure Active Directory → App registrations → New registration
3. **Fill in**:
   - Name: "Work Schedule Scraper" (or any name)
   - Supported account types: "Accounts in any organizational directory and personal Microsoft accounts"
   - Redirect URI: Leave blank for device code flow
4. **Click "Register"**
5. **Copy your Client ID**: Found on the Overview page (you'll need this)
6. **Set API Permissions**:
   - Click "API permissions" → "Add a permission"
   - Choose "Microsoft Graph" → "Delegated permissions"
   - Add these permissions:
     - `Files.Read`
     - `Files.Read.All`
     - `User.Read`
   - Click "Add permissions"
   - **Important**: Click "Grant admin consent" (if available) or ask your admin
7. **Enable public client flows** (for device code auth):
   - Go to "Authentication" → "Advanced settings"
   - Set "Allow public client flows" to **Yes**
   - Click "Save"

### 3. Excel File in OneDrive

Your work schedule Excel file should:
- Be stored in your OneDrive (personal or work)
- Have a clear header row with day names (Monday, Tuesday, etc.)
- Mark work shifts with keywords like "work", "shift", "Evening Shift", etc.
- Ideally follow a similar format to your LaTeX schedule

**Example Excel Structure:**
```
| Time          | Monday | Tuesday | Wednesday | Thursday | Friday | Saturday | Sunday |
|---------------|--------|---------|-----------|----------|--------|----------|--------|
| 6:30 - 7:30   | Work   | Work    | Free      | Work     | Free   | Free     | Free   |
| 8:00 - 9:00   | Shift  | Shift   | Study     | Shift    | Study  | Social   | Relax  |
```

## Installation

### 1. Clone or Download this Repository

```bash
cd /mnt/c/Users/jkena/Schedule
```

### 2. Install Python Dependencies

```bash
pip install -r requirements.txt
```

This installs:
- `msal` - Microsoft Authentication Library
- `requests` - HTTP library for API calls

### 3. Create Configuration File

```bash
cp config.example.json config.json
```

Edit `config.json` with your details:

```json
{
  "auth_type": "device_code",
  "client_id": "YOUR_CLIENT_ID_FROM_AZURE",
  "tenant_id": "common",
  "excel_filename": "schedule.xlsx",
  "worksheet_name": "Sheet1",
  "cell_range": "A1:H50"
}
```

**Configuration Parameters:**

- `auth_type`: Use `"device_code"` (recommended for personal use)
- `client_id`: Your Azure app's Client ID (from step 2 above)
- `tenant_id`: Use `"common"` for personal Microsoft accounts
- `excel_filename`: Name of your Excel file in OneDrive
- `worksheet_name`: Name of the worksheet/tab with your schedule
- `cell_range`: Range of cells to read (adjust to your schedule size)

## Usage

### Run the Scraper

```bash
python scrape_work_schedule.py
```

### First Time Authentication

On first run, you'll see:

```
============================================================
To sign in, use a web browser to open the page:
https://microsoft.com/devicelogin

And enter the code: ABCD-1234
============================================================
```

**Steps:**
1. Open the URL in your browser
2. Enter the code shown
3. Sign in with your Microsoft account
4. Grant permissions to the app
5. Return to terminal - authentication will complete automatically

**Subsequent runs**: Token is cached, no re-authentication needed (unless expired).

### Output

After successful run, you'll get:

1. **`WORK_SCHEDULE.md`** - Human-readable schedule with working days marked
2. **`WORK_SCHEDULE.json`** - Machine-readable data for scripts

Example `WORK_SCHEDULE.md`:
```markdown
# Work Schedule - Computer Lab Technician

**Last Updated:** 2026-01-30 14:30:00

## Working Days (Evening Shift 6:30 PM - 10:30 PM)

- **Monday**: WORKING (Evening Shift)
- **Tuesday**: WORKING (Evening Shift)
- **Wednesday**: WORKING (Evening Shift)
- **Thursday**: WORKING (Evening Shift)
- **Friday**: OFF (Available for Gym/Boxing/Study)
- **Saturday**: OFF (Available for Gym/Boxing/Study)
- **Sunday**: OFF (Available for Gym/Boxing/Study)
```

## Integration with LaTeX Schedule

The generated `WORK_SCHEDULE.md` and `.json` files are designed to integrate with your LaTeX schedule generator.

### Schedule Generation Logic:

**For WORKING days:**
```latex
\cellcolor{work}\textbf{Evening Shift} (Computer Lab Technician)
% Applied to 6:30 PM - 10:30 PM time slots
```

**For OFF days:**
```latex
\cellcolor{gym}\textbf{GYM} (6:30-7:30 PM)
% Or: \cellcolor{boxing}\textbf{BOXING}
% Or: \cellcolor{study}\textbf{Focused Study}
```

### Automated Schedule Generation (Future Enhancement)

You can create a Python script that:
1. Reads `WORK_SCHEDULE.json`
2. Loads your LaTeX template
3. Replaces evening time slots based on work schedule
4. Compiles the final schedule PDF

## Troubleshooting

### "Required packages not installed"
```bash
pip install requests msal
```

### "Configuration file not found"
```bash
cp config.example.json config.json
# Then edit config.json with your details
```

### "Could not find file in OneDrive"
- Check the filename in `config.json` matches exactly
- Ensure file is in your OneDrive (not local disk)
- Verify you have permission to access the file
- Try searching for the file manually in OneDrive web interface

### "Authentication failed"
- Verify Client ID is correct
- Check that API permissions are granted in Azure Portal
- Ensure "Allow public client flows" is enabled
- Try deleting token cache and re-authenticating

### "No work schedule found"
- Check your Excel format has day names in header row
- Verify work shifts are marked with keywords: "work", "shift", "evening"
- Adjust `cell_range` in config.json to include all relevant data
- Review the Excel data structure matches expected format

## Advanced Configuration

### Using Client Credentials (App-Only Access)

If you prefer app-only access (no interactive login):

1. In Azure Portal → Your App → Certificates & secrets
2. Create a new client secret → Copy the value
3. In Azure Portal → API permissions
   - Use "Application permissions" instead of "Delegated"
   - Add: `Files.Read.All`
4. Update `config.json`:
```json
{
  "auth_type": "client_credentials",
  "client_id": "YOUR_CLIENT_ID",
  "client_secret": "YOUR_CLIENT_SECRET",
  "tenant_id": "YOUR_TENANT_ID"
}
```

**Note**: This requires organizational admin approval and may not work with personal Microsoft accounts.

## Security Best Practices

- ✅ **Never commit `config.json` to git** - Add to `.gitignore`
- ✅ Keep your Client ID and Secret private
- ✅ Use device code flow for personal use (no secrets stored)
- ✅ Regularly review app permissions in Azure Portal
- ✅ Revoke app access when no longer needed

## Automation

### Weekly Schedule Update (Cron Job)

Add to crontab (Linux/WSL/Mac):
```bash
# Run every Sunday at 10:00 AM
0 10 * * 0 cd /mnt/c/Users/jkena/Schedule && python3 scrape_work_schedule.py
```

Windows Task Scheduler:
1. Open Task Scheduler
2. Create Basic Task → Weekly trigger (Sunday 10:00 AM)
3. Action: Start a program
   - Program: `python`
   - Arguments: `scrape_work_schedule.py`
   - Start in: `C:\Users\jkena\Schedule`

## Files in This Project

- `scrape_work_schedule.py` - Main Python script
- `requirements.txt` - Python dependencies
- `config.example.json` - Configuration template
- `config.json` - Your configuration (create from example)
- `README.md` - This documentation
- `WORK_SCHEDULE.md` - Generated output (human-readable)
- `WORK_SCHEDULE.json` - Generated output (machine-readable)

## Future Enhancements

Potential features for future versions:

- [ ] Direct LaTeX schedule generation from extracted data
- [ ] Support for multiple Excel files/worksheets
- [ ] Email notifications when schedule changes
- [ ] Web dashboard for schedule visualization
- [ ] Integration with Google Calendar
- [ ] Support for SharePoint Excel files
- [ ] Conflict detection (boxing vs work shifts)
- [ ] Historical schedule tracking

## Support & Troubleshooting

### Common Issues:

**Token expired:**
- Delete cached tokens (location depends on OS)
- Re-run script to re-authenticate

**Excel parsing errors:**
- Run with debug mode to see raw Excel data
- Adjust parsing logic in `parse_work_schedule()` method

**API rate limits:**
- Microsoft Graph has rate limits (rare for personal use)
- If hit, script will show error - wait and retry

### Getting Help:

1. Check Azure Portal → Your App → Overview for status
2. Review Microsoft Graph API documentation: https://docs.microsoft.com/en-us/graph/
3. Test authentication at: https://developer.microsoft.com/en-us/graph/graph-explorer

## Version History

- **v1.0** (2026-01-30) - Initial release
  - Microsoft authentication (device code flow)
  - Excel data extraction from OneDrive
  - Work schedule parsing
  - Markdown and JSON output generation

## License

This project is provided as-is for personal use. Modify and distribute freely.

## Author

Created for Kenan's Winter 2026 Schedule Management
Integrates with comprehensive study schedule (ML, Backend Dev, LeetCode, Capstone)

---

**Next Steps:**
1. ✅ Set up Azure app registration
2. ✅ Install dependencies: `pip install -r requirements.txt`
3. ✅ Configure `config.json` with your credentials
4. ✅ Run script: `python scrape_work_schedule.py`
5. ✅ Review `WORK_SCHEDULE.md` output
6. ✅ Integrate with LaTeX schedule generation
7. ✅ Automate weekly runs (optional)

Happy scheduling! 🚀
