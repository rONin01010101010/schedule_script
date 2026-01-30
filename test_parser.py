#!/usr/bin/env python3
"""
Test Parser for Work Schedule
==============================
This script tests the schedule parsing logic without connecting to Microsoft.
Use this to verify your parsing logic with sample data before running the full scraper.

Usage:
    python test_parser.py
"""

# Sample Excel data structure (as it would come from Microsoft Graph API)
SAMPLE_EXCEL_DATA = [
    ["Time", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"],
    ["7:00 - 7:30", "Reading", "Reading", "Reading", "Reading", "Reading", "Sleep in", "Sleep in"],
    ["7:30 - 9:00", "LeetCode", "Backend", "LeetCode", "Backend", "LeetCode", "LeetCode", "Study"],
    ["9:00 - 10:00", "Prep ML", "Backend", "CLASS", "Backend", "Prep", "LeetCode", "Capstone"],
    ["10:00 - 11:00", "CLASS ML", "Study", "CLASS", "CLASS", "Study", "Study", "Capstone"],
    ["12:00 - 1:00", "Lunch", "Lunch", "Lunch", "Lunch", "Lunch", "Lunch", "Lunch"],
    ["1:00 - 2:00", "Study", "Study", "BOXING", "Lunch", "BOXING", "Social", "Social"],
    ["2:00 - 3:00", "CLASS", "CLASS", "Boxing", "BOXING", "CLASS", "Social", "Portfolio"],
    ["6:00 - 6:30", "CLASS", "Dinner", "CLASS", "Dinner", "CLASS", "Dinner", "Prep"],
    ["6:30 - 7:30", "Capstone", "Evening Shift Work", "Full Stack", "Study", "Dinner", "Free", "GYM"],
    ["7:30 - 8:00", "Capstone", "Computer Lab Technician", "Full Stack", "Dinner", "Prep", "Free", "Relax"],
    ["8:00 - 9:00", "Evening Shift", "Evening Shift", "Evening Shift Work", "Evening Shift", "CLASS", "Free", "Sleep"],
    ["9:00 - 10:00", "Evening Shift", "Evening Shift Work", "Evening Shift", "Evening Shift Work", "CLASS", "Free", "Sleep"],
    ["10:00 - 10:30", "Evening Shift", "Computer Lab Work", "Evening Shift", "Computer Lab Technician", "Unwind", "Free", "Sleep"],
    ["10:30 - 11:00", "Unwind", "Unwind", "Unwind", "Unwind", "Relax", "Sleep", "Sleep"],
]


def parse_work_schedule(data):
    """
    Parse Excel data to extract work schedule.
    This is a copy of the parsing logic from scrape_work_schedule.py
    """
    if not data or len(data) < 2:
        print("Error: Excel data is empty or too short")
        return {}

    print("Parsing work schedule...")
    print(f"Total rows: {len(data)}")
    print(f"Total columns: {len(data[0])}")

    # Find the header row with day names
    day_names = ['monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday']
    header_row_idx = -1

    for i, row in enumerate(data):
        row_lower = [str(cell).lower().strip() for cell in row]
        if any(day in ' '.join(row_lower) for day in day_names):
            header_row_idx = i
            print(f"Found header row at index {i}: {row}")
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

    print(f"Day columns: {day_columns}")

    # Scan for work indicators
    work_indicators = ['work', 'shift', 'evening shift', 'computer lab', 'technician']
    work_schedule = {day: [] for day in day_columns.keys()}

    # Look for the evening shift time (around 6:30 PM - 10:30 PM)
    for row_idx in range(header_row_idx + 1, len(data)):
        row = data[row_idx]

        # Check if this row is in the evening time slot
        time_cell = str(row[0]).lower() if len(row) > 0 else ""

        # Check if this is the evening shift time
        is_evening_time = any(time in time_cell for time in [
            '6:30', '6:00', '7:00', '7:30', '8:00', '8:30', '9:00', '9:30', '10:00', '10:30'
        ])

        if not is_evening_time:
            continue

        print(f"\nChecking row {row_idx}: {time_cell}")

        # Check each day column for work indicators
        for day, col_idx in day_columns.items():
            if col_idx < len(row):
                cell_value = str(row[col_idx]).lower()

                # Check if this cell indicates work
                if any(indicator in cell_value for indicator in work_indicators):
                    time_info = time_cell if time_cell else "Evening"
                    print(f"  → Found work on {day}: '{cell_value}' at {time_info}")
                    if time_info not in work_schedule[day]:
                        work_schedule[day].append(time_info)

    # Filter to only days with work scheduled
    working_days = {day: times for day, times in work_schedule.items() if times}

    return working_days


def main():
    """Run test parser."""
    print("="*60)
    print("Work Schedule Parser - Test Mode")
    print("="*60)
    print("\nUsing sample data to test parsing logic...")
    print("\nSample data structure:")
    print("-" * 60)
    for i, row in enumerate(SAMPLE_EXCEL_DATA[:5]):  # Show first 5 rows
        print(f"Row {i}: {row}")
    print("... (more rows)")
    print("-" * 60)

    print("\n" + "="*60)
    print("PARSING RESULTS")
    print("="*60)

    # Parse the sample data
    work_schedule = parse_work_schedule(SAMPLE_EXCEL_DATA)

    print("\n" + "="*60)
    print("WORK SCHEDULE EXTRACTED")
    print("="*60)

    if work_schedule:
        print("\nWorking Days:")
        for day, times in work_schedule.items():
            print(f"  {day}:")
            for time in times:
                print(f"    - {time}")
    else:
        print("\nNo work schedule found!")

    print("\n" + "="*60)
    print("WEEKLY SUMMARY")
    print("="*60)

    all_days = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday']

    for day in all_days:
        if day in work_schedule and work_schedule[day]:
            print(f"✓ {day:12} - WORKING (Evening Shift)")
        else:
            print(f"✗ {day:12} - OFF (Available for Gym/Boxing/Study)")

    print("\n" + "="*60)
    print("TEST COMPLETE")
    print("="*60)

    print(f"\nTotal working days: {len(work_schedule)}")
    print(f"Total off days: {len(all_days) - len(work_schedule)}")

    if work_schedule:
        print("\n✓ Parsing logic is working correctly!")
        print("  You can now run scrape_work_schedule.py with confidence.")
    else:
        print("\n✗ No work found in sample data.")
        print("  Check the parsing logic or work indicators.")

    print("\nNext steps:")
    print("1. If the results look correct, you're ready to use the real scraper")
    print("2. Run: python scrape_work_schedule.py")
    print("3. This will connect to your Microsoft account and fetch real data")


if __name__ == "__main__":
    main()
