"""Practical 2: Generate Excel spreadsheets using Python (AI Student Mark Analysis System)."""

import argparse
import json
from pathlib import Path
import re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from gemini_helper import generate_text, resolve_api_key

PROJECT_DIR = Path(__file__).resolve().parent

PROMPT = """
Generate 5 students' marks.

Return ONLY valid JSON in this format:
[
  {
    "name": "Arun",
    "python": 85,
    "java": 90,
    "database": 80
  }
]

Use different student names and marks between 0 and 100.
""".strip()

SAMPLE_STUDENTS = [
    {"name": "Arun", "python": 85, "java": 90, "database": 80},
    {"name": "Divya", "python": 92, "java": 88, "database": 94},
    {"name": "Karthik", "python": 78, "java": 82, "database": 76},
    {"name": "Meera", "python": 95, "java": 91, "database": 89},
    {"name": "Rahul", "python": 70, "java": 75, "database": 72},
]


def parse_students_json(raw_text: str) -> list[dict]:
    """Parse JSON student records, stripping markdown code fences if present."""
    cleaned = raw_text.strip()
    fence_match = re.search(r"```(?:json)?\s*(.*?)```", cleaned, flags=re.DOTALL | re.IGNORECASE)
    if fence_match:
        cleaned = fence_match.group(1).strip()

    data = json.loads(cleaned)
    if not isinstance(data, list) or not data:
        raise ValueError("Expected a non-empty JSON list of student records.")

    required_keys = ("name", "python", "java", "database")
    validated: list[dict] = []
    for item in data:
        if not isinstance(item, dict):
            raise ValueError("Each student record must be a JSON object.")
        missing = [key for key in required_keys if key not in item]
        if missing:
            raise ValueError(f"Student record missing keys: {', '.join(missing)}")
        validated.append(
            {
                "name": str(item["name"]).strip(),
                "python": int(item["python"]),
                "java": int(item["java"]),
                "database": int(item["database"]),
            }
        )
    return validated


def create_workbook(students: list[dict], output_path: Path) -> Path:
    """Create a formatted Excel workbook with live SUM and AVERAGE formulas."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Student Marks"

    headers = ["Name", "Python", "Java", "Database", "Total", "Average"]
    ws.append(headers)

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="2563EB")
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill

    for student in students:
        row = ws.max_row + 1
        ws.append(
            [
                student["name"],
                student["python"],
                student["java"],
                student["database"],
                f"=SUM(B{row}:D{row})",
                f"=AVERAGE(B{row}:D{row})",
            ]
        )
        ws.cell(row=row, column=6).number_format = "0.00"

    for column in ws.columns:
        ws.column_dimensions[column[0].column_letter].width = 18

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(output_path))
    return output_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Practical 2: AI Student Mark Analysis System")
    parser.add_argument(
        "--output",
        default=str(PROJECT_DIR / "AI_Student_Marks.xlsx"),
        help="Output .xlsx file path",
    )
    parser.add_argument(
        "--offline",
        action="store_true",
        help="Run using built-in sample student data without calling Gemini API",
    )
    args = parser.parse_args()

    api_key = resolve_api_key(offline=args.offline)
    if api_key:
        print("Generating student marks with Gemini...")
        raw_json = generate_text(
            PROMPT,
            api_key,
            response_mime_type="application/json",
        )
        students = parse_students_json(raw_json)
    else:
        print("Running in offline demo mode with sample student marks...")
        students = SAMPLE_STUDENTS

    saved_path = create_workbook(students, Path(args.output))
    print(f"Excel spreadsheet created successfully ({len(students)} students): {saved_path}")


if __name__ == "__main__":
    main()
