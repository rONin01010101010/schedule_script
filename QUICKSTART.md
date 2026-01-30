# Quick Start Guide - Work Schedule Scraper

Get up and running in 5 minutes!

## Prerequisites Checklist

- [ ] Python 3.7+ installed
- [ ] Excel file with work schedule in OneDrive
- [ ] Microsoft account (personal or work/school)

## Step-by-Step Setup

### 1. Install Dependencies (2 minutes)

```bash
cd /mnt/c/Users/jkena/Schedule
pip install -r requirements.txt
```

Expected output:
```
Successfully installed msal-1.24.0 requests-2.31.0
```

### 2. Register Azure App (3 minutes)

**Quick Steps:**

1. Go to: https://portal.azure.com
2. Navigate: **Azure Active Directory** → **App registrations** → **New registration**
3. Fill form:
   - **Name**: "Work Schedule Scraper"
   - **Account types**: "Accounts in any organizational directory and personal Microsoft accounts"
   - Click **Register**
4. Copy **Application (client) ID** (you'll need this)
5. Click **API permissions** → **Add a permission** → **Microsoft Graph** → **Delegated permissions**
6. Add permissions:
   - ✅ `Files.Read`
   - ✅ `Files.Read.All`
   - ✅ `User.Read`
7. Click **Add permissions**
8. Click **Authentication** → **Advanced settings** → Set "Allow public client flows" to **Yes** → **Save**

**Done!** You now have your Client ID.

### 3. Create Config File (1 minute)

```bash
cp config.example.json config.json
nano config.json  # or use any text editor
```

Update these fields:

```json
{
  "auth_type": "device_code",
  "client_id": "PASTE_YOUR_CLIENT_ID_HERE",
  "tenant_id": "common",
  "excel_filename": "schedule.xlsx",
  "worksheet_name": "Sheet1",
  "cell_range": "A1:H50"
}
```

**Important**: Replace `PASTE_YOUR_CLIENT_ID_HERE` with your actual Client ID from Azure.

### 4. Prepare Excel File

Make sure your Excel file in OneDrive has this structure:

**Minimum Requirements:**
- Header row with day names: Monday, Tuesday, Wednesday, etc.
- Time column (6:30 PM, 7:00 PM, etc.)
- Work shifts marked with keywords: "work", "shift", "Evening Shift"

**Example:**
```
| Time    | Monday | Tuesday | Wednesday | Thursday | Friday |
|---------|--------|---------|-----------|----------|--------|
| 6:30 PM | Work   | Work    | Free      | Work     | Gym    |
| 8:00 PM | Shift  | Shift   | Study     | Shift    | Free   |
```

### 5. Run the Scraper! (30 seconds)

```bash
python scrape_work_schedule.py
```

**First run - you'll see:**
```
To sign in, use a web browser to open:
https://microsoft.com/devicelogin

And enter the code: ABCD-1234
```

**Do this:**
1. Open the URL in your browser
2. Enter the code
3. Sign in with your Microsoft account
4. Grant permissions
5. Return to terminal → Done!

**Output files created:**
- ✅ `WORK_SCHEDULE.md` - Your weekly work schedule
- ✅ `WORK_SCHEDULE.json` - Data for automation

### 6. Verify Output

```bash
cat WORK_SCHEDULE.md
```

You should see your working days clearly marked!

## Troubleshooting

### "Module not found: msal"
```bash
pip install msal requests
```

### "Configuration file not found"
```bash
# Make sure you created config.json from the example
ls -la config.json
```

### "Could not find file in OneDrive"
- Check filename matches exactly (case-sensitive)
- Verify file is in OneDrive (not local disk)
- Try opening file in OneDrive web to confirm access

### "Authentication failed"
- Double-check Client ID in config.json
- Ensure "Allow public client flows" is enabled in Azure
- Try re-doing the device code authentication

## What's Next?

### Option 1: Manual Schedule Update
1. Open `WORK_SCHEDULE.md`
2. See which days you're working
3. Manually update your LaTeX schedule accordingly

### Option 2: Automated Schedule Generation
```bash
python generate_schedule.py
```
This shows you the exact LaTeX code to use for each day.

### Option 3: Weekly Automation
Set up a cron job to run this script every Sunday:

```bash
# Open crontab
crontab -e

# Add this line (runs every Sunday at 10 AM)
0 10 * * 0 cd /mnt/c/Users/jkena/Schedule && python3 scrape_work_schedule.py
```

## Testing Your Setup

### Quick Test Checklist:

1. **Dependencies installed?**
   ```bash
   python -c "import msal; import requests; print('✓ All dependencies installed')"
   ```

2. **Config file exists?**
   ```bash
   test -f config.json && echo "✓ Config file found" || echo "✗ Config file missing"
   ```

3. **Client ID configured?**
   ```bash
   grep -q "YOUR_CLIENT_ID_HERE" config.json && echo "✗ Update Client ID" || echo "✓ Client ID configured"
   ```

4. **Excel file in OneDrive?**
   - Open OneDrive in browser
   - Search for your schedule file
   - Confirm name matches config.json

All checks pass? **Run the scraper!**

## Common Workflows

### Weekly Schedule Update
```bash
# Every Sunday or whenever schedule changes:
cd /mnt/c/Users/jkena/Schedule
python scrape_work_schedule.py
# Review WORK_SCHEDULE.md
# Update LaTeX schedule if needed
```

### Check Current Work Schedule
```bash
cat WORK_SCHEDULE.md
```

### Generate LaTeX Code
```bash
python generate_schedule.py
```

### Update Config (New Excel File)
```bash
nano config.json
# Change excel_filename to new file
python scrape_work_schedule.py
```

## Success! 🎉

You're all set! Your work schedule scraper is ready to use.

**Remember:**
- ✅ Run weekly to keep schedule updated
- ✅ Keep config.json private (never commit to git)
- ✅ Re-authenticate if token expires (just run script again)
- ✅ Update Excel file in OneDrive whenever your shifts change

**Need help?** Check the full `README.md` for detailed documentation.

---

**Total Setup Time:** ~5-10 minutes
**Maintenance:** Run script weekly (or automate it!)

Happy scheduling! 📅
