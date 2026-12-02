from __future__ import annotations

import csv
import io
import json
import math
import os
import re
import sqlite3
import random
from collections import defaultdict
from datetime import date, datetime, timedelta
from functools import lru_cache
from typing import Any

from flask import Flask, flash, redirect, render_template, request, send_file, url_for
from openpyxl import load_workbook
from werkzeug.utils import secure_filename

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
DB_PATH = os.path.join(BASE_DIR, "exam_management.db")
ALLOWED_EXTENSIONS = {"csv", "xlsx", "xlsm"}

app = Flask(__name__)
app.secret_key = os.environ.get("EXAM_APP_SECRET", "local-smart-exam-management-secret")
app.config["MAX_CONTENT_LENGTH"] = 12 * 1024 * 1024  # 12 MB local upload limit


# -----------------------------------------------------------------------------
# SQLite helpers
# -----------------------------------------------------------------------------
def get_db() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db() -> None:
    with get_db() as conn:
        conn.execute(
            """CREATE TABLE IF NOT EXISTS saved_results (
                result_type TEXT PRIMARY KEY,
                payload TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )"""
        )


def save_result(result_type: str, payload: dict[str, Any]) -> None:
    with get_db() as conn:
        conn.execute(
            "INSERT INTO saved_results(result_type, payload, updated_at) VALUES (?, ?, ?) "
            "ON CONFLICT(result_type) DO UPDATE SET payload=excluded.payload, updated_at=excluded.updated_at",
            (result_type, json.dumps(payload, ensure_ascii=False), datetime.now().isoformat(timespec="seconds")),
        )


def load_result(result_type: str) -> dict[str, Any] | None:
    with get_db() as conn:
        row = conn.execute("SELECT payload FROM saved_results WHERE result_type=?", (result_type,)).fetchone()
    return json.loads(row["payload"]) if row else None


# -----------------------------------------------------------------------------
# General helpers and data import
# -----------------------------------------------------------------------------
def allowed_file(filename: str) -> bool:
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


def normalize_header(value: Any) -> str:
    text = str(value or "").strip().lower()
    text = re.sub(r"[^a-z0-9]+", "_", text)
    return text.strip("_")


def read_uploaded_rows(file_storage) -> list[dict[str, Any]]:
    """Read CSV/XLSX rows and return dictionaries keyed by normalized headers."""
    if not file_storage or not file_storage.filename:
        raise ValueError("Please choose a CSV or Excel file first.")
    filename = secure_filename(file_storage.filename)
    if not allowed_file(filename):
        raise ValueError("Unsupported file type. Please upload a .csv or .xlsx file.")
    extension = filename.rsplit(".", 1)[1].lower()
    file_storage.stream.seek(0)

    if extension == "csv":
        raw = file_storage.stream.read()
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw.decode("latin-1")
        reader = csv.DictReader(io.StringIO(text))
        if not reader.fieldnames:
            raise ValueError("The CSV file is empty or has no header row.")
        rows = []
        for row in reader:
            rows.append({normalize_header(k): v for k, v in row.items() if k is not None})
        return rows

    workbook = load_workbook(file_storage.stream, read_only=True, data_only=True)
    sheet = workbook.active
    values = sheet.iter_rows(values_only=True)
    try:
        headers_raw = next(values)
    except StopIteration:
        raise ValueError("The Excel file is empty.")
    headers = [normalize_header(value) for value in headers_raw]
    if not any(headers):
        raise ValueError("The first row of the Excel file must contain column headers.")
    rows = []
    for values_row in values:
        if not any(value is not None and str(value).strip() for value in values_row):
            continue
        row = {}
        for index, header in enumerate(headers):
            if header:
                row[header] = values_row[index] if index < len(values_row) else None
        rows.append(row)
    workbook.close()
    return rows


def find_column(headers: set[str], candidates: list[str]) -> str | None:
    for candidate in candidates:
        normalized = normalize_header(candidate)
        if normalized in headers:
            return normalized
    return None


def clean_student_rows(rows: list[dict[str, Any]]) -> tuple[list[dict[str, str]], list[str]]:
    if not rows:
        raise ValueError("No student records were found in the uploaded file.")
    headers = set().union(*(row.keys() for row in rows))
    id_col = find_column(headers, ["student_id", "studentid", "roll_no", "roll_number", "roll", "registration_no", "id"])
    name_col = find_column(headers, ["name", "student_name", "full_name", "student"])
    year_col = find_column(headers, ["year", "academic_year", "class_year", "study_year", "year_of_study", "batch_year"])
    if not name_col or not year_col:
        raise ValueError("Student file must contain a Name column and a Year column. Student ID is optional.")

    students: list[dict[str, str]] = []
    warnings: list[str] = []
    seen_ids: set[str] = set()
    for row_number, row in enumerate(rows, start=2):
        name = str(row.get(name_col) or "").strip()
        year = str(row.get(year_col) or "").strip()
        student_id = str(row.get(id_col) or "").strip() if id_col else ""
        if not name or not year:
            warnings.append(f"Row {row_number}: skipped because Name or Year is blank.")
            continue
        if not student_id:
            student_id = f"STU{len(students) + 1:04d}"
        if student_id in seen_ids:
            warnings.append(f"Row {row_number}: duplicate Student ID '{student_id}' was skipped.")
            continue
        seen_ids.add(student_id)
        students.append({"student_id": student_id, "name": name, "year": year})
    if not students:
        raise ValueError("No valid student records remain after checking the file.")
    return students, warnings


def clean_marks_rows(rows: list[dict[str, Any]], max_marks: float) -> tuple[list[dict[str, Any]], list[str]]:
    """Validate marks and create an independent ranking inside every year."""
    if not rows:
        raise ValueError("No marks records were found in the uploaded file.")
    headers = set().union(*(row.keys() for row in rows))
    id_col = find_column(headers, ["student_id", "studentid", "roll_no", "roll_number", "roll", "registration_no", "id"])
    name_col = find_column(headers, ["name", "student_name", "full_name", "student"])
    marks_col = find_column(headers, ["marks", "score", "total_marks", "obtained_marks", "marks_obtained", "mark"])
    year_col = find_column(headers, ["year", "academic_year", "class_year", "study_year", "year_of_study", "batch_year"])
    if not name_col or not marks_col or not year_col:
        raise ValueError("Marks file must contain Year, Name and Marks columns. Student ID is optional.")

    records: list[dict[str, Any]] = []
    warnings: list[str] = []
    seen_ids: set[str] = set()
    for row_number, row in enumerate(rows, start=2):
        name = str(row.get(name_col) or "").strip()
        raw_marks = row.get(marks_col)
        student_id = str(row.get(id_col) or "").strip() if id_col else ""
        year = str(row.get(year_col) or "").strip() if year_col else ""
        if not name or not year or raw_marks is None or str(raw_marks).strip() == "":
            warnings.append(f"Row {row_number}: skipped because Year, Name or Marks is blank.")
            continue
        try:
            marks = float(str(raw_marks).replace(",", "").strip())
        except (TypeError, ValueError):
            warnings.append(f"Row {row_number}: skipped because Marks is not a number.")
            continue
        if marks < 0 or marks > max_marks:
            warnings.append(f"Row {row_number}: skipped because {marks:g} is outside 0 to {max_marks:g}.")
            continue
        if not student_id:
            student_id = f"STU{len(records) + 1:04d}"
        if student_id in seen_ids:
            warnings.append(f"Row {row_number}: duplicate Student ID '{student_id}' was skipped.")
            continue
        seen_ids.add(student_id)
        records.append({"student_id": student_id, "name": name, "year": year, "marks": marks})
    if not records:
        raise ValueError("No valid marks records remain after checking the file.")

    # Keep year groups in the order they first appear in the uploaded dataset.
    # Rank values restart from 1 in each year, so different years are never
    # compared against one another. Equal marks within the same year share rank.
    grouped: dict[str, list[dict[str, Any]]] = {}
    display_years: dict[str, str] = {}
    for record in records:
        year_key = record["year"].strip().casefold()
        grouped.setdefault(year_key, []).append(record)
        display_years.setdefault(year_key, record["year"])

    ranked_records: list[dict[str, Any]] = []
    for year_key, year_records in grouped.items():
        year_records.sort(key=lambda item: (-item["marks"], item["name"].casefold(), item["student_id"].casefold()))
        previous_marks = None
        current_rank = 0
        for position, record in enumerate(year_records, start=1):
            if previous_marks is None or record["marks"] != previous_marks:
                current_rank = position
            record["rank"] = current_rank
            previous_marks = record["marks"]
        ranked_records.extend(year_records)

    return ranked_records, warnings


# -----------------------------------------------------------------------------
# Timetable generation
# -----------------------------------------------------------------------------
def parse_subjects(raw: str) -> list[str]:
    # Accept one subject per line, or comma-separated names.
    pieces = re.split(r"[\n,;]+", raw or "")
    subjects = []
    seen = set()
    for piece in pieces:
        subject = piece.strip()
        key = subject.casefold()
        if subject and key not in seen:
            subjects.append(subject)
            seen.add(key)
    return subjects


def weekdays_between(start: date, end: date) -> list[date]:
    days = []
    current = start
    while current <= end:
        if current.weekday() < 5:  # Monday=0 ... Friday=4
            days.append(current)
        current += timedelta(days=1)
    return days


def choose_exam_dates(candidates: list[date], count: int, preferred_gap: int) -> tuple[list[date], int]:
    """Choose evenly spaced weekdays while preserving a minimum calendar-day gap."""
    if count > len(candidates):
        raise ValueError(
            f"There are only {len(candidates)} weekdays in the selected date range, but {count} subjects were entered. "
            "Extend the date range or reduce the number of subjects."
        )

    for gap in range(preferred_gap, -1, -1):
        min_difference = gap + 1
        targets = [
            (i * (len(candidates) - 1) / (count - 1)) if count > 1 else (len(candidates) - 1) / 2
            for i in range(count)
        ]

        @lru_cache(maxsize=None)
        def solve(subject_index: int, previous_index: int) -> tuple[float, tuple[int, ...]] | None:
            if subject_index == count:
                return 0.0, tuple()
            best: tuple[float, tuple[int, ...]] | None = None
            first = previous_index + 1
            remaining = count - subject_index - 1
            for candidate_index in range(first, len(candidates) - remaining):
                if previous_index >= 0 and (candidates[candidate_index] - candidates[previous_index]).days < min_difference:
                    continue
                tail = solve(subject_index + 1, candidate_index)
                if tail is None:
                    continue
                cost = (candidate_index - targets[subject_index]) ** 2 + tail[0]
                result = (cost, (candidate_index,) + tail[1])
                if best is None or result[0] < best[0]:
                    best = result
            return best

        solution = solve(0, -1)
        if solution is not None:
            return [candidates[index] for index in solution[1]], gap
    raise ValueError("Could not place all exams in the selected date range. Please extend the range.")


# -----------------------------------------------------------------------------
# Seating arrangement generation
# -----------------------------------------------------------------------------
def parse_room_inputs(form) -> tuple[list[dict[str, Any]], list[str]]:
    names = form.getlist("room_name[]")
    types = form.getlist("room_type[]")
    lengths = form.getlist("room_length[]")
    breadths = form.getlist("room_breadth[]")
    units = form.getlist("room_unit[]")
    rooms = []
    errors = []

    for index, raw_name in enumerate(names):
        if index >= len(lengths) or index >= len(breadths):
            continue
        name = (raw_name or "").strip() or f"Room {index + 1}"
        room_type = types[index] if index < len(types) else "hall"
        try:
            length = float(lengths[index])
            breadth = float(breadths[index])
        except (TypeError, ValueError):
            errors.append(f"{name}: enter valid room length and breadth.")
            continue
        if length <= 0 or breadth <= 0:
            errors.append(f"{name}: room dimensions must be greater than zero.")
            continue
        unit = units[index] if index < len(units) else "m"
        if unit == "ft":
            length *= 0.3048
            breadth *= 0.3048
        capacity_per_table = 1 if room_type == "hall" else 3
        rooms.append({
            "name": name,
            "type": "Hall" if room_type == "hall" else "Classroom",
            "capacity_per_table": capacity_per_table,
            "length_m": length,
            "breadth_m": breadth,
        })
    if not rooms and not errors:
        errors.append("Add at least one room with its length and breadth.")
    return rooms, errors


def calculate_room_layout(room: dict[str, Any], table_depth: float, hall_table_width: float,
                           classroom_table_width: float, horizontal_gap: float,
                           vertical_gap: float) -> dict[str, Any]:
    table_width = hall_table_width if room["type"] == "Hall" else classroom_table_width
    rows = int(math.floor((room["length_m"] + vertical_gap) / (table_depth + vertical_gap)))
    tables_per_row = int(math.floor((room["breadth_m"] + horizontal_gap) / (table_width + horizontal_gap)))
    rows = max(0, rows)
    tables_per_row = max(0, tables_per_row)
    total_tables = rows * tables_per_row
    total_seats = total_tables * room["capacity_per_table"]
    result = dict(room)
    result.update({
        "table_depth_m": table_depth,
        "table_width_m": table_width,
        "rows": rows,
        "tables_per_row": tables_per_row,
        "total_tables": total_tables,
        "total_seats": total_seats,
    })
    return result


def build_year_count_groups(form) -> dict[str, int]:
    years = form.getlist("year_name[]")
    counts = form.getlist("year_count[]")
    groups: dict[str, int] = {}
    for index, raw_year in enumerate(years):
        name = (raw_year or "").strip()
        if not name:
            continue
        raw_count = counts[index] if index < len(counts) else "0"
        try:
            number = int(raw_count)
        except (TypeError, ValueError):
            raise ValueError(f"Enter a whole-number student count for {name}.")
        if number < 0:
            raise ValueError(f"Student count for {name} cannot be negative.")
        if number > 0:
            groups[name] = groups.get(name, 0) + number
    if not groups:
        raise ValueError("Enter at least one year with a student count, or upload a student dataset.")
    return groups


def make_students_from_counts(groups: dict[str, int]) -> list[dict[str, str]]:
    students = []
    for year, count in groups.items():
        for number in range(1, count + 1):
            students.append({
                "student_id": f"{normalize_header(year).upper() or 'YEAR'}-{number:04d}",
                "name": f"{year} Student {number:04d}",
                "year": year,
            })
    return students


def distribute_students_to_rooms(students: list[dict[str, str]], rooms: list[dict[str, Any]]) -> list[list[dict[str, str]]]:
    room_students: list[list[dict[str, str]]] = [[] for _ in rooms]
    capacities = [room["total_seats"] for room in rooms]
    if len(students) > sum(capacities):
        raise ValueError(
            f"Not enough seats. Uploaded/entered students: {len(students)}; calculated room capacity: {sum(capacities)}. "
            "Increase room dimensions, add rooms, reduce table gaps, or change the room setup."
        )

    year_groups: dict[str, list[dict[str, str]]] = defaultdict(list)
    for student in students:
        year_groups[student["year"]].append(student)

    # Spread every year over rooms instead of putting one whole year in a single room.
    for year in sorted(year_groups, key=lambda value: value.casefold()):
        group = year_groups[year]
        cursor = 0
        for student in group:
            possible = [i for i in range(len(rooms)) if len(room_students[i]) < capacities[i]]
            if not possible:
                raise ValueError("The room capacity was exceeded while assigning students.")
            chosen = min(possible, key=lambda i: ((i - cursor) % len(rooms), len(room_students[i])))
            room_students[chosen].append(student)
            cursor = (chosen + 1) % len(rooms)
    return room_students


def select_year_partition(year_counts: dict[str, int], even_capacity: int, odd_capacity: int) -> set[str] | None:
    """Find a whole-year split across checkerboard seat colors, if one exists."""
    total = sum(year_counts.values())
    low = max(0, total - odd_capacity)
    high = min(even_capacity, total)
    if low > high:
        return None
    items = list(year_counts.items())
    reachable: dict[int, tuple[int, ...]] = {0: tuple()}
    for index, (_, count) in enumerate(items):
        additions = {}
        for subtotal, selected in list(reachable.items()):
            new_total = subtotal + count
            if new_total <= high and new_total not in reachable and new_total not in additions:
                additions[new_total] = selected + (index,)
        reachable.update(additions)
    feasible = [subtotal for subtotal in reachable if low <= subtotal <= high]
    if not feasible:
        return None
    best_total = min(feasible, key=lambda value: abs(value - (even_capacity / (even_capacity + odd_capacity or 1)) * total))
    selected_indexes = set(reachable[best_total])
    return {year for index, (year, _) in enumerate(items) if index in selected_indexes}


def evenly_spaced_positions(positions: list[tuple[int, int]], count: int) -> list[tuple[int, int]]:
    if count <= 0:
        return []
    if count >= len(positions):
        return positions[:count]
    if count == 1:
        return [positions[len(positions) // 2]]
    indexes = [round(i * (len(positions) - 1) / (count - 1)) for i in range(count)]
    return [positions[index] for index in indexes]


def create_room_seating(room: dict[str, Any], students: list[dict[str, str]]) -> tuple[dict[str, Any], int]:
    rows = room["rows"]
    tables_per_row = room["tables_per_row"]
    seats_per_table = room["capacity_per_table"]
    seat_columns = tables_per_row * seats_per_table
    if not students:
        room_result = dict(room)
        room_result.update({"students_assigned": 0, "tables": [], "seat_rows": [], "adjacent_same_year_pairs": 0})
        return room_result, 0

    # Every physical seat has a logical grid coordinate. A checkerboard split keeps
    # same-year students away from immediate left/right/front/back neighbours.
    color_positions = {0: [], 1: []}
    for row in range(rows):
        for seat_col in range(seat_columns):
            color_positions[(row + seat_col) % 2].append((row, seat_col))

    year_counts: dict[str, int] = defaultdict(int)
    grouped_students: dict[str, list[dict[str, str]]] = defaultdict(list)
    for student in students:
        year_counts[student["year"]] += 1
        grouped_students[student["year"]].append(student)

    year_split = select_year_partition(dict(year_counts), len(color_positions[0]), len(color_positions[1]))
    assigned: dict[tuple[int, int], dict[str, str]] = {}
    conflict_fallback = False

    if year_split is not None:
        for year, group in grouped_students.items():
            color = 0 if year in year_split else 1
            chosen_positions = evenly_spaced_positions(color_positions[color], len(group))
            for position, student in zip(chosen_positions, group):
                assigned[position] = student
    else:
        # For uneven cohort sizes, try several deterministic greedy layouts.
        # Random tie-breaking helps find a proper grid colouring without changing
        # cohort counts. Keep the layout with the fewest unavoidable collisions.
        conflict_fallback = True
        best_assignment = None
        best_conflicts = None
        for attempt in range(96):
            rng = random.Random(20261129 + attempt)
            remaining = {year: list(group) for year, group in grouped_students.items()}
            trial_assignment: dict[tuple[int, int], dict[str, str]] = {}
            for row in range(rows):
                for seat_col in range(seat_columns):
                    left = trial_assignment.get((row, seat_col - 1)) if seat_col > 0 else None
                    above = trial_assignment.get((row - 1, seat_col)) if row > 0 else None
                    forbidden = {s["year"] for s in (left, above) if s}
                    choices = [year for year, group in remaining.items() if group and year not in forbidden]
                    if not choices:
                        choices = [year for year, group in remaining.items() if group]
                    if not choices:
                        break
                    largest = max(len(remaining[year]) for year in choices)
                    near_largest = [year for year in choices if len(remaining[year]) >= largest - 1]
                    chosen_year = rng.choice(near_largest)
                    trial_assignment[(row, seat_col)] = remaining[chosen_year].pop(0)
            conflicts = 0
            for (row, seat_col), student in trial_assignment.items():
                left = trial_assignment.get((row, seat_col - 1)) if seat_col > 0 else None
                above = trial_assignment.get((row - 1, seat_col)) if row > 0 else None
                if left and left["year"] == student["year"]:
                    conflicts += 1
                if above and above["year"] == student["year"]:
                    conflicts += 1
            if best_conflicts is None or conflicts < best_conflicts:
                best_assignment = trial_assignment
                best_conflicts = conflicts
            if conflicts == 0:
                break
        assigned = best_assignment or {}

    # Convert logical seats into tables, rows and a flat export-friendly list.
    tables: dict[tuple[int, int], dict[str, Any]] = {}
    seat_rows = []
    adjacency_conflicts = 0
    for row in range(rows):
        row_cells = []
        for seat_col in range(seat_columns):
            student = assigned.get((row, seat_col))
            table_col = seat_col // seats_per_table
            seat_number = (seat_col % seats_per_table) + 1
            table_key = (row, table_col)
            if table_key not in tables:
                tables[table_key] = {
                    "table_id": f"R{row + 1}-T{table_col + 1}",
                    "row": row + 1,
                    "column": table_col + 1,
                    "seats": [],
                }
            seat_data = {
                "seat": seat_number,
                "student_id": student["student_id"] if student else "",
                "name": student["name"] if student else "",
                "year": student["year"] if student else "",
            }
            tables[table_key]["seats"].append(seat_data)
            row_cells.append({"seat_col": seat_col + 1, "student": student, "table_id": tables[table_key]["table_id"]})
            if student:
                for neighbor_coord in [(row, seat_col - 1), (row - 1, seat_col)]:
                    neighbor = assigned.get(neighbor_coord)
                    if neighbor and neighbor["year"] == student["year"]:
                        adjacency_conflicts += 1
        seat_rows.append(row_cells)

    room_result = dict(room)
    room_result.update({
        "students_assigned": len(students),
        "tables": list(tables.values()),
        "seat_rows": seat_rows,
        "adjacent_same_year_pairs": adjacency_conflicts,
        "used_greedy_fallback": conflict_fallback,
    })
    return room_result, adjacency_conflicts


def generate_seating(students: list[dict[str, str]], room_layouts: list[dict[str, Any]]) -> dict[str, Any]:
    room_students = distribute_students_to_rooms(students, room_layouts)
    room_results = []
    total_conflicts = 0
    for room, assigned_students in zip(room_layouts, room_students):
        room_result, conflicts = create_room_seating(room, assigned_students)
        room_results.append(room_result)
        total_conflicts += conflicts

    seat_list = []
    for room in room_results:
        for table in room["tables"]:
            for seat in table["seats"]:
                if seat["student_id"]:
                    seat_list.append({
                        "room": room["name"],
                        "table_id": table["table_id"],
                        "row": table["row"],
                        "table_column": table["column"],
                        "seat": seat["seat"],
                        "student_id": seat["student_id"],
                        "name": seat["name"],
                        "year": seat["year"],
                    })

    year_counts: dict[str, int] = defaultdict(int)
    for student in students:
        year_counts[student["year"]] += 1
    warnings = []
    if total_conflicts:
        warnings.append(
            f"{total_conflicts} same-year neighbouring seat pair(s) could not be avoided with the current cohort sizes and room layout. "
            "Add more space/rooms or adjust the room layout to improve separation."
        )
    return {
        "rooms": room_results,
        "seat_list": seat_list,
        "total_students": len(students),
        "total_capacity": sum(room["total_seats"] for room in room_layouts),
        "total_tables": sum(room["total_tables"] for room in room_layouts),
        "year_counts": dict(year_counts),
        "adjacent_same_year_pairs": total_conflicts,
        "warnings": warnings,
    }


# -----------------------------------------------------------------------------
# Routes
# -----------------------------------------------------------------------------
def upgrade_saved_ranking(result: dict[str, Any] | None) -> dict[str, Any] | None:
    """Upgrade rankings saved by older versions so ranks are year-specific."""
    if not result or result.get("year_groups"):
        return result
    records = result.get("records", [])
    grouped: dict[str, list[dict[str, Any]]] = {}
    display_years: dict[str, str] = {}
    for record in records:
        year = str(record.get("year") or "Unspecified Year").strip() or "Unspecified Year"
        key = year.casefold()
        record["year"] = year
        grouped.setdefault(key, []).append(record)
        display_years.setdefault(key, year)

    year_groups = []
    upgraded_records = []
    for key, year_records in grouped.items():
        year_records.sort(key=lambda item: (-float(item.get("marks", 0)), str(item.get("name", "")).casefold()))
        previous_marks = None
        current_rank = 0
        for position, record in enumerate(year_records, start=1):
            marks = float(record.get("marks", 0))
            if previous_marks is None or marks != previous_marks:
                current_rank = position
            record["rank"] = current_rank
            previous_marks = marks
        upgraded_records.extend(year_records)
        year_groups.append({
            "year": display_years[key],
            "count": len(year_records),
            "top_scorer": year_records[0],
            "records": year_records,
        })

    result["records"] = upgraded_records
    result["year_groups"] = year_groups
    result["year_count"] = len(year_groups)
    result["count"] = len(upgraded_records)
    save_result("ranking", result)
    return result


@app.route("/")
def index():
    return render_template(
        "index.html",
        timetable=load_result("timetable"),
        seating=load_result("seating"),
        ranking=upgrade_saved_ranking(load_result("ranking")),
    )


@app.route("/generate-timetable", methods=["POST"])
def generate_timetable_route():
    try:
        subjects = parse_subjects(request.form.get("subject_names", ""))
        if not subjects:
            raise ValueError("Enter at least one subject name.")
        try:
            subject_count = int(request.form.get("subject_count", "0"))
        except (TypeError, ValueError):
            raise ValueError("Enter a valid number of subjects.")
        if subject_count < 1:
            raise ValueError("The number of subjects must be at least 1.")
        if subject_count != len(subjects):
            raise ValueError(f"You entered {subject_count} as the subject count, but {len(subjects)} unique subject name(s) were found. Please make them match.")
        start = date.fromisoformat(request.form.get("start_date", ""))
        end = date.fromisoformat(request.form.get("end_date", ""))
        if end < start:
            raise ValueError("Exam end date cannot be earlier than the start date.")
        preferred_gap = int(request.form.get("preferred_gap", "2"))
        if preferred_gap not in (1, 2):
            preferred_gap = 2
        candidate_days = weekdays_between(start, end)
        selected_dates, actual_gap = choose_exam_dates(candidate_days, len(subjects), preferred_gap)
        entries = []
        for subject, exam_date in zip(subjects, selected_dates):
            entries.append({
                "subject": subject,
                "date": exam_date.isoformat(),
                "day": exam_date.strftime("%A"),
                "display_date": exam_date.strftime("%d %b %Y"),
            })
        notice = (
            f"The timetable uses {actual_gap} full preparation day(s) between exams."
            if actual_gap == preferred_gap
            else f"The preferred {preferred_gap}-day break did not fit, so the system used {actual_gap} full preparation day(s) between exams."
        )
        save_result("timetable", {
            "entries": entries,
            "start_date": start.isoformat(),
            "end_date": end.isoformat(),
            "preferred_gap": preferred_gap,
            "actual_gap": actual_gap,
            "notice": notice,
            "generated_at": datetime.now().strftime("%d %b %Y, %I:%M %p"),
        })
        flash(f"Timetable generated successfully. {notice}", "success")
    except ValueError as exc:
        flash(str(exc) or "Please check the timetable form.", "error")
    except Exception:
        flash("Something went wrong while generating the timetable. Check the entered dates and subjects.", "error")
    return redirect(url_for("index") + "#timetable")


@app.route("/generate-seating", methods=["POST"])
def generate_seating_route():
    try:
        rooms, room_errors = parse_room_inputs(request.form)
        if room_errors:
            raise ValueError(" ".join(room_errors))

        try:
            table_depth = float(request.form.get("table_depth", "0.6"))
            hall_table_width = float(request.form.get("hall_table_width", "0.75"))
            classroom_table_width = float(request.form.get("classroom_table_width", "1.8"))
            horizontal_gap = float(request.form.get("horizontal_gap", "0.9"))
            vertical_gap = float(request.form.get("vertical_gap", "1.0"))
        except (TypeError, ValueError):
            raise ValueError("Table dimensions and gaps must be valid numbers.")
        if min(table_depth, hall_table_width, classroom_table_width) <= 0:
            raise ValueError("Table dimensions must be greater than zero.")
        if min(horizontal_gap, vertical_gap) < 0:
            raise ValueError("Table gaps cannot be negative.")

        room_layouts = [
            calculate_room_layout(room, table_depth, hall_table_width, classroom_table_width,
                                  horizontal_gap, vertical_gap)
            for room in rooms
        ]
        if any(room["total_seats"] == 0 for room in room_layouts):
            too_small = [room["name"] for room in room_layouts if room["total_seats"] == 0]
            raise ValueError(
                "No tables fit in: " + ", ".join(too_small) + ". Increase the room dimensions or reduce table dimensions/gaps."
            )

        uploaded = request.files.get("student_file")
        import_warnings: list[str] = []
        if uploaded and uploaded.filename:
            raw_rows = read_uploaded_rows(uploaded)
            students, import_warnings = clean_student_rows(raw_rows)
            source = f"Uploaded dataset ({len(students)} valid students)"
        else:
            groups = build_year_count_groups(request.form)
            students = make_students_from_counts(groups)
            source = "Manually entered year-wise student counts"

        seating_result = generate_seating(students, room_layouts)
        seating_result.update({
            "source": source,
            "generated_at": datetime.now().strftime("%d %b %Y, %I:%M %p"),
            "table_spacing": {
                "horizontal_gap_m": horizontal_gap,
                "vertical_gap_m": vertical_gap,
            },
            "import_warnings": import_warnings[:30],
        })
        save_result("seating", seating_result)
        note = " Seating generated with no same-year neighbouring seats." if seating_result["adjacent_same_year_pairs"] == 0 else " Review the seating warning shown in the result."
        flash(f"Seating arrangement generated for {len(students)} students.{note}", "success")
        if import_warnings:
            flash(f"The uploaded file had {len(import_warnings)} skipped/duplicate row warning(s). Review the result panel.", "warning")
    except ValueError as exc:
        flash(str(exc) or "Please check the seating form.", "error")
    except Exception as exc:
        app.logger.exception("Seating generation failed")
        flash(f"Could not generate the seating arrangement: {exc}", "error")
    return redirect(url_for("index") + "#seating")


@app.route("/generate-ranking", methods=["POST"])
def generate_ranking_route():
    try:
        max_marks = float(request.form.get("max_marks", "100"))
        if max_marks <= 0:
            raise ValueError("Maximum marks must be greater than zero.")
        uploaded = request.files.get("marks_file")
        rows = read_uploaded_rows(uploaded)
        records, warnings = clean_marks_rows(rows, max_marks)
        year_groups_map: dict[str, list[dict[str, Any]]] = {}
        display_years: dict[str, str] = {}
        for record in records:
            year_key = record["year"].strip().casefold()
            year_groups_map.setdefault(year_key, []).append(record)
            display_years.setdefault(year_key, record["year"])
        year_groups = [
            {
                "year": display_years[year_key],
                "count": len(year_records),
                "top_scorer": year_records[0],
                "records": year_records,
            }
            for year_key, year_records in year_groups_map.items()
        ]
        save_result("ranking", {
            "records": records,
            "year_groups": year_groups,
            "year_count": len(year_groups),
            "count": len(records),
            "max_marks": max_marks,
            "warnings": warnings[:30],
            "generated_at": datetime.now().strftime("%d %b %Y, %I:%M %p"),
        })
        flash(
            f"Marks processed successfully. {len(records)} students ranked independently across {len(year_groups)} year(s).",
            "success",
        )
        if warnings:
            flash(f"The marks file had {len(warnings)} skipped/duplicate row warning(s). Review the result panel.", "warning")
    except ValueError as exc:
        flash(str(exc) or "Please check the marks upload.", "error")
    except Exception as exc:
        app.logger.exception("Marks processing failed")
        flash(f"Could not process the marks file: {exc}", "error")
    return redirect(url_for("index") + "#ranking")


def export_csv(result_type: str, filename: str, headers: list[str], rows: list[list[Any]]):
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(headers)
    writer.writerows(rows)
    output.seek(0)
    mem = io.BytesIO(output.getvalue().encode("utf-8-sig"))
    return send_file(mem, mimetype="text/csv", as_attachment=True, download_name=filename)


@app.route("/export/<result_type>.csv")
def export_result(result_type: str):
    result = load_result(result_type)
    if not result:
        flash("There is no generated result to export yet.", "error")
        return redirect(url_for("index"))
    if result_type == "timetable":
        entries = result.get("entries", [])
        return export_csv(result_type, "exam_timetable.csv", ["Subject", "Exam Date", "Day"],
                          [[item["subject"], item["date"], item["day"]] for item in entries])
    if result_type == "seating":
        fields = ["room", "table_id", "row", "table_column", "seat", "student_id", "name", "year"]
        return export_csv(result_type, "exam_seating_arrangement.csv", [field.replace("_", " ").title() for field in fields],
                          [[item.get(field, "") for field in fields] for item in result.get("seat_list", [])])
    if result_type == "ranking":
        fields = ["rank", "student_id", "name", "year", "marks"]
        return export_csv(result_type, "student_marks_ranking.csv", [field.replace("_", " ").title() for field in fields],
                          [[item.get(field, "") for field in fields] for item in result.get("records", [])])
    flash("Unknown export type.", "error")
    return redirect(url_for("index"))


@app.route("/template/<template_name>.csv")
def download_template(template_name: str):
    if template_name == "students":
        return export_csv("", "students_template.csv", ["student_id", "name", "year"], [
            ["AI001", "Aarav Sharma", "1st Year"],
            ["AI002", "Meera Singh", "2nd Year"],
            ["AI003", "Kabir Khan", "3rd Year"],
        ])
    if template_name == "marks":
        return export_csv("", "marks_template.csv", ["student_id", "name", "year", "marks"], [
            ["AI001", "Aarav Sharma", "1st Year", 86],
            ["AI002", "Meera Singh", "2nd Year", 94],
            ["AI003", "Kabir Khan", "3rd Year", 78],
        ])
    flash("Unknown template.", "error")
    return redirect(url_for("index"))


@app.errorhandler(413)
def file_too_large(_error):
    flash("The uploaded file is too large. Maximum file size is 12 MB.", "error")
    return redirect(url_for("index"))


init_db()

if __name__ == "__main__":
    print("\nSmart Examination Management System is starting...")
    print("Open http://127.0.0.1:5000 in your browser.\n")
    app.run(host="127.0.0.1", port=5000, debug=True)
