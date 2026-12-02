# Smart Examination Management System

A local web application with three modules:

1. **Exam timetable generation** — enter the subject count, subject names and an exam start/end date. The planner skips Saturday and Sunday, tries to preserve a two-day preparation break, and automatically reduces the break to one day or zero only when the date range cannot fit all subjects otherwise.
2. **Student seating arrangement** — upload a CSV/Excel student list or enter student counts by year. Add one or more halls/classrooms, room dimensions, table dimensions and gaps. Hall tables seat one student; classroom tables seat up to three. The system calculates how many tables fit and tries to keep immediate left/right/front/back neighbouring seats in different years.
3. **Marks and ranking** — upload a CSV/Excel marks sheet with a Year column. The app creates a separate ranking for each academic year: First Year is compared only with First Year, Second Year only with Second Year, and each year starts again at Rank 1. Equal marks within the same year receive the same competition rank (for example, 1, 1, 3).

Generated results are saved in a local SQLite database (`exam_management.db`) and remain available after closing/restarting the app. Each module has a CSV export button. In the timetable form, the number of unique subject names must match the subject count field.

## Requirements

- Windows, macOS or Linux
- Python 3.10 or newer
- Internet connection for the first installation, so `Flask` and `openpyxl` can be installed. The application itself runs locally and does not need an internet connection after installation.

## Run on Windows

1. Extract the ZIP file to a folder.
2. Open the folder.
3. Double-click **`run.bat`**.
4. The first run creates a virtual environment and installs the required packages.
5. When the terminal says the server is running, open **http://127.0.0.1:5000** in Chrome or Edge.
6. Keep the terminal window open while using the website. Press `Ctrl + C` in that window to stop the server.

You can also open Command Prompt in the extracted folder and run:

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python app.py
```

## Run on macOS / Linux

In a terminal inside the extracted folder:

```bash
chmod +x run.sh
./run.sh
```

Then visit **http://127.0.0.1:5000**.

After installing dependencies, you can run `python verify.py` to execute the included basic verification checks.

## Upload file formats

CSV (`.csv`) and Excel (`.xlsx` / `.xlsm`) files are accepted. The first worksheet is read for Excel files. The first row must contain column names. Column matching is case-insensitive and accepts common alternatives such as `roll_no` for Student ID, `student_name` for Name, and `score` for Marks.

### Student dataset

Required columns: `name`, `year`  
Optional column: `student_id`

A starter file is included at `sample_data/students_sample.csv`. You can also download a template from the website.

### Marks dataset

Required columns: `name`, `year`, `marks`  
Optional column: `student_id`

A starter file is included at `sample_data/marks_sample.csv`. The maximum marks can be changed in the website before processing. The exported CSV contains a separate rank for each year; ranks restart at 1 whenever the year changes.

## Seating calculation notes

- Room dimensions can be entered in metres or feet.
- Table dimensions and table-to-table gaps are entered in metres.
- Default hall table width: 0.75 m; default classroom bench width: 1.8 m; default table depth: 0.6 m.
- The number of rows and tables per row is calculated from the room dimensions and the selected gaps. These defaults are planning estimates; confirm actual furniture and aisle clearances at the venue before the exam.
- The seating rule applies to immediate left/right/front/back neighbouring seats. A classroom table may seat up to three students, so the two end seats of a three-seat bench can have the same year when a different-year student sits between them.
- If the cohort sizes or room layout make perfect year separation impossible, the application still generates a seating plan and reports the number of same-year neighbouring pairs that remain.

## Data and privacy

The application binds to `127.0.0.1` (your own computer). Uploaded files are processed by the local app; the original upload files are not copied into a cloud service. Generated results are stored in the `exam_management.db` SQLite file in this folder. Keep the database file to preserve results, or back it up with the project folder.

This is a starter project for local institutional use. Before deploying on a shared network or using it for a live exam, add user authentication, role permissions, formal audit logs, tested fire/occupancy limits, and backups. Always verify the generated timetable and seating plan before publishing them.
