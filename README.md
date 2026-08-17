# Face Recognition Based Attendance System

A Python attendance system that uses a webcam, MediaPipe for face detection, and the
`face_recognition` library for identity matching. Attendance is logged to a monthly
Excel sheet, absentee parents get an email alert, and a summary report is emailed out
at the end of the run.

## How it works

1. Face images of each student are stored in `students_faces/`, named
   `FirstLast,Class.jpg` (e.g. `Vihan_Goenka,12B.jpg`).
2. On startup, all known faces are loaded and encoded.
3. The webcam feed is scanned frame-by-frame; detected faces are matched against the
   known encodings.
4. Matched students are marked "Present" in `attendance_logs/attendance_<Month>_<Year>.xlsx`
   for today's date column.
5. Press `q` or `x` to stop the camera loop.
6. Any student not marked present is marked "Absent", and an email alert is sent to
   their parent (from `parent_emails.xlsx`).
7. A summary attendance report (`attendance_report_<Month>_<Year>.xlsx`) is generated
   and emailed to the teacher.

## Setup

1. Clone the repo and install dependencies:
   ```bash
   pip install -r requirements.txt
   ```
   Note: `face_recognition` depends on `dlib`, which can be slow/tricky to build on
   Windows — installing via `conda install -c conda-forge dlib` first is often easier.

2. Copy `config.py.example` to `config.py` and fill in your real values:
   ```bash
   cp config.py.example config.py
   ```
   Use a Gmail [App Password](https://support.google.com/accounts/answer/185833), not
   your normal account password. `config.py` is git-ignored, so it stays local.

3. Create the required folders/files (these are git-ignored, so you set them up locally):
   - `students_faces/` — one photo per student, named `Name,Class.jpg`
   - `parent_emails.xlsx` — columns: `Student Name`, `Class`, `Parent Email`

4. Run:
   ```bash
   python main.py
   ```

## Files in this repo

| File | Purpose |
|---|---|
| `main.py` | Main application |
| `requirements.txt` | Python dependencies |
| `.gitignore` | Excludes secrets and generated/personal data from git |


