"""Quick local verification for the Smart Examination Management System.

Run after installing requirements:
    python verify.py
"""
from datetime import date
from io import BytesIO

from werkzeug.datastructures import MultiDict
import app


def main() -> None:
    # Timetable helper: weekdays only and preparation break respected.
    weekdays = app.weekdays_between(date(2026, 12, 1), date(2026, 12, 31))
    exam_dates, actual_gap = app.choose_exam_dates(weekdays, 5, 2)
    assert len(exam_dates) == 5
    assert all(day.weekday() < 5 for day in exam_dates)
    assert all((exam_dates[i + 1] - exam_dates[i]).days >= actual_gap + 1 for i in range(4))

    # Student ranking: descending marks and ranks restart independently per year.
    ranked, warnings = app.clean_marks_rows([
        {"student_id": "S1", "name": "Asha", "year": "1st Year", "marks": "90"},
        {"student_id": "S2", "name": "Bilal", "year": "2nd Year", "marks": "95"},
        {"student_id": "S3", "name": "Charu", "year": "1st Year", "marks": "95"},
        {"student_id": "S4", "name": "Danish", "year": "2nd Year", "marks": "80"},
        {"student_id": "S5", "name": "Esha", "year": "1st Year", "marks": "90"},
    ], 100)
    rank_by_id = {row["student_id"]: row["rank"] for row in ranked}
    assert rank_by_id == {"S3": 1, "S1": 2, "S5": 2, "S2": 1, "S4": 2}
    assert [row["year"] for row in ranked] == ["1st Year", "1st Year", "1st Year", "2nd Year", "2nd Year"]

    # Seating helper: the system can separate year groups in a roomy hall.
    room = {"name": "Hall A", "type": "Hall", "capacity_per_table": 1,
            "length_m": 12, "breadth_m": 12}
    layout = app.calculate_room_layout(room, 0.6, 0.75, 1.8, 0.5, 0.5)
    students = app.make_students_from_counts({"1st Year": 20, "2nd Year": 20})
    room_result, conflicts = app.create_room_seating(layout, students)
    assert room_result["students_assigned"] == 40
    assert conflicts == 0

    # Basic web page and all three processing routes.
    client = app.app.test_client()
    assert client.get("/").status_code == 200

    timetable_response = client.post("/generate-timetable", data={
        "subject_count": "2",
        "subject_names": "Mathematics\nPhysics",
        "start_date": "2026-12-01",
        "end_date": "2026-12-18",
        "preferred_gap": "2",
    }, follow_redirects=True)
    assert timetable_response.status_code == 200
    assert b"Generated timetable" in timetable_response.data

    seating_data = MultiDict([
        ("room_name[]", "Main Hall"), ("room_type[]", "hall"),
        ("room_length[]", "12"), ("room_breadth[]", "12"), ("room_unit[]", "m"),
        ("year_name[]", "1st Year"), ("year_count[]", "20"),
        ("year_name[]", "2nd Year"), ("year_count[]", "20"),
        ("table_depth", "0.6"), ("hall_table_width", "0.75"),
        ("classroom_table_width", "1.8"), ("horizontal_gap", "0.5"),
        ("vertical_gap", "0.5"),
    ])
    seating_response = client.post("/generate-seating", data=seating_data, follow_redirects=True)
    assert seating_response.status_code == 200
    assert b"Generated seating plan" in seating_response.data

    marks_csv = b"student_id,name,year,marks\nS1,Asha,1st Year,90\nS2,Bilal,2nd Year,95\n"
    marks_data = MultiDict([
        ("max_marks", "100"),
        ("marks_file", (BytesIO(marks_csv), "marks.csv")),
    ])
    ranking_response = client.post("/generate-ranking", data=marks_data,
                                   content_type="multipart/form-data", follow_redirects=True)
    assert ranking_response.status_code == 200
    assert b"Year-wise student ranking" in ranking_response.data

    print("All verification checks passed.")
    print("Timetable dates:", ", ".join(day.isoformat() for day in exam_dates))
    print("Hall seating same-year neighbouring pairs:", conflicts)
    print("Year-wise ranking:", " | ".join(f'{row["year"]}: {row["name"]} #{row["rank"]}' for row in ranked))


if __name__ == "__main__":
    main()
