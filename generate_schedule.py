#!/usr/bin/env python3
"""
LaTeX Schedule Generator
========================
Generates a LaTeX weekly schedule by integrating work schedule data
from WORK_SCHEDULE.json into your schedule template.

This script reads the extracted work schedule and automatically updates
the evening time slots (6:30 PM - 10:30 PM) based on whether you're
working or available for gym/boxing/study.

Usage:
    python generate_schedule.py
    python generate_schedule.py --template custom_template.tex --output weekly_schedule.tex
"""

import json
import argparse
import sys
from datetime import datetime
from typing import Dict, List


class ScheduleGenerator:
    """Generates LaTeX schedule with work shifts integrated."""

    def __init__(self, work_schedule_path: str = "WORK_SCHEDULE.json"):
        """Initialize with work schedule data."""
        self.work_data = self._load_work_schedule(work_schedule_path)

    def _load_work_schedule(self, path: str) -> Dict:
        """Load work schedule from JSON file."""
        try:
            with open(path, 'r') as f:
                return json.load(f)
        except FileNotFoundError:
            print(f"Error: {path} not found.")
            print("Please run scrape_work_schedule.py first.")
            sys.exit(1)
        except json.JSONDecodeError:
            print(f"Error: {path} is not valid JSON.")
            sys.exit(1)

    def is_working_day(self, day: str) -> bool:
        """Check if a given day is a working day."""
        return day.capitalize() in self.work_data.get('working_days', [])

    def get_evening_activity(self, day: str, time_slot: str) -> Dict[str, str]:
        """
        Determine what activity should be scheduled for evening time slot.

        Args:
            day: Day of week (Monday, Tuesday, etc.)
            time_slot: Time range (e.g., "6:30 - 7:30")

        Returns:
            Dictionary with 'color', 'activity', and 'description'
        """
        day = day.capitalize()

        # Check if working this day
        if self.is_working_day(day):
            return {
                'color': 'work',
                'activity': 'Evening Shift',
                'description': '(Computer Lab Technician)'
            }

        # Not working - schedule alternative activities
        # Based on your original schedule preferences

        # Monday/Tuesday: Gym if not working
        if day in ['Monday', 'Tuesday']:
            if '6:30' in time_slot or '7:00' in time_slot:
                workout_type = 'Upper body + Core' if day == 'Monday' else 'Lower body + Cardio'
                return {
                    'color': 'gym',
                    'activity': 'GYM',
                    'description': f'({workout_type})'
                }

        # Sunday: Optional gym or rest
        if day == 'Sunday':
            if '6:30' in time_slot or '7:00' in time_slot:
                return {
                    'color': 'gym',
                    'activity': 'GYM (optional)',
                    'description': 'or Relax'
                }

        # Default: Free time or study
        return {
            'color': 'social',
            'activity': 'Free Time',
            'description': 'Study / Rest / Personal'
        }

    def generate_latex_cell(self, day: str, time_slot: str) -> str:
        """
        Generate LaTeX cell content for a given day and time.

        Args:
            day: Day of week
            time_slot: Time range

        Returns:
            LaTeX formatted cell content
        """
        activity = self.get_evening_activity(day, time_slot)

        return f"\\cellcolor{{{activity['color']}}}\\textbf{{{activity['activity']}}} {activity['description']}"

    def generate_schedule_summary(self) -> str:
        """Generate a summary report of the weekly schedule."""
        summary = "\n" + "="*60 + "\n"
        summary += "Weekly Schedule Summary\n"
        summary += "="*60 + "\n\n"

        summary += f"Last Updated: {self.work_data.get('last_updated', 'Unknown')}\n\n"

        summary += "Work Schedule (Evening Shift 6:30-10:30 PM):\n"
        summary += "-" * 60 + "\n"

        working_days = self.work_data.get('working_days', [])
        off_days = self.work_data.get('off_days', [])

        for day in ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday']:
            if day in working_days:
                summary += f"  {day:12} → WORKING (Evening Shift)\n"
            else:
                activity = self.get_evening_activity(day, "6:30-7:30")
                summary += f"  {day:12} → OFF ({activity['activity']})\n"

        summary += "\n" + "="*60 + "\n"

        # Calculate totals
        work_hours = len(working_days) * 4  # 4 hours per evening shift
        free_hours = len(off_days) * 4

        summary += f"\nTotal Work Hours: {work_hours} hours/week\n"
        summary += f"Total Free Evening Hours: {free_hours} hours/week\n"

        return summary

    def update_template(self, template_path: str, output_path: str):
        """
        Update LaTeX template with work schedule.

        This is a placeholder - you would need to implement the actual
        LaTeX parsing and replacement logic based on your specific template.

        Args:
            template_path: Path to LaTeX template file
            output_path: Path to output LaTeX file
        """
        print("Template update feature coming soon!")
        print("For now, use the work schedule data to manually update your LaTeX file.")
        print("\nUse these replacements for evening slots (6:30-10:30 PM):\n")

        for day in ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday']:
            activity = self.get_evening_activity(day, "6:30-7:30")
            latex_code = self.generate_latex_cell(day, "6:30-7:30")
            print(f"\n{day}:")
            print(f"  {latex_code}")


def main():
    """Main entry point."""
    parser = argparse.ArgumentParser(
        description='Generate LaTeX schedule with work shifts integrated'
    )
    parser.add_argument(
        '--work-schedule',
        default='WORK_SCHEDULE.json',
        help='Path to work schedule JSON file'
    )
    parser.add_argument(
        '--template',
        default='schedule_template.tex',
        help='Path to LaTeX template file'
    )
    parser.add_argument(
        '--output',
        default='weekly_schedule.tex',
        help='Path to output LaTeX file'
    )

    args = parser.parse_args()

    # Create generator
    generator = ScheduleGenerator(args.work_schedule)

    # Generate and display summary
    print(generator.generate_schedule_summary())

    # Show LaTeX replacements
    print("\nLaTeX Evening Slot Replacements:")
    print("="*60)

    evening_times = [
        "6:30 - 7:30",
        "7:30 - 8:00",
        "8:00 - 9:00",
        "9:00 - 10:00",
        "10:00 - 10:30"
    ]

    for day in ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday']:
        print(f"\n{day}:")
        for time in evening_times:
            latex_cell = generator.generate_latex_cell(day, time)
            print(f"  {time:15} → {latex_cell}")

    print("\n" + "="*60)
    print("\nNext Steps:")
    print("1. Copy the LaTeX replacements above")
    print("2. Update your schedule.tex file with the appropriate cells")
    print("3. Compile your LaTeX document")
    print("4. Or wait for automatic template updating feature (coming soon)")


if __name__ == "__main__":
    main()
