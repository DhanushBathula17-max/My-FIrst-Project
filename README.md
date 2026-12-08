# ExamFlow — Smart Examination Timetable Generator

A local Flask + SQLite application for managing departments, student groups, subjects, holidays and generating examination timetables.

## Requirements
- Python 3.10 or newer
- VS Code (recommended)

## Run on Windows (PowerShell, without activating a virtual environment)

Open PowerShell in this project folder and run:

```powershell
py -m pip install -r requirements.txt
py app.py
```

Open this address in your browser:

`http://127.0.0.1:5000`

If `py` is unavailable, use `python` instead.

## Admin sign-in
- Default local username: `admin`
- Default local password: `ExamFlow@123`
- For a custom password in PowerShell before starting, set `$env:EXAMFLOW_ADMIN_USER="admin"` and `$env:EXAMFLOW_ADMIN_PASSWORD="your-strong-password"`.
- Set `EXAMFLOW_SECRET_KEY` to a long random value before deployment. Do not use the default secret key on a public server.

## Reference timetable data
On a fresh database, the app seeds the nine branches and first-semester subjects visible in the supplied VVIT B.Tech I Semester makeup timetable (CSM, CAI, CAD, CIC, CIV, CSE, ECE, EEE, MEC). It creates one initial student group per branch. Review/edit the subject data and durations before generating a real timetable. Existing databases are not overwritten.

## Next-stage features
- Admin login (credentials configurable with environment variables)
- Examination hall management and automatic capacity-aware hall assignment
- Manual timetable edit with group/hall overlap validation
- Excel subject import using the downloadable template
- English/Telugu label toggle (initial UI translation coverage)
- SMTP email notifications configured through `EXAMFLOW_SMTP_HOST`, `EXAMFLOW_SMTP_PORT` (default 587), `EXAMFLOW_SMTP_USER`, `EXAMFLOW_SMTP_PASSWORD`, and `EXAMFLOW_SMTP_FROM`

## First-time workflow
1. Open **Academic setup** and add departments.
2. Open **Subjects & groups** and create student groups.
3. Add subjects to each group. Set each subject's duration in minutes.
4. Open **Holiday management** and add unavailable dates.
5. Open **Generate timetable**, choose the exam date range, working days and daily sessions.
6. Generate and review the timetable.
7. Export to PDF or Excel from the timetable page.

## Important scheduling model
A student group is the conflict boundary. Subjects assigned to the same group cannot be placed in the same session. Different groups can sit examinations simultaneously. The generator skips configured holidays and non-working days, and verifies that each selected session can contain the subject duration.

## Database
SQLite database is created automatically at first run in the Flask instance folder. Data remains saved between application restarts.

## Notes
- This starter release provides a functional local application and core scheduling workflow.
- Hall allocation, authentication, email notifications, bulk Excel import and Telugu translations are planned extensions, not implemented in this release.
- The timetable engine uses deterministic greedy scheduling. For complex institutional constraints, a constraint solver and manual review are recommended.

## Easiest Windows launch
1. Extract the ZIP completely.
2. Double-click `Run_ExamFlow_Windows.bat`.
3. Wait for dependencies to install, then open `http://127.0.0.1:5000`.
4. Keep the terminal window open while using the app.

If you already have an old local database and want the sample timetable departments/subjects loaded, back up your database first. The initial seed runs only when the database has no departments; it will not overwrite an existing academic setup.


## Timetable presentation updates
- Generated timetable view and PDF export now use a branch-by-date/session matrix inspired by the supplied VVIT reference.
- The generator includes an **Alternate eligible examination days** option. When enabled, it schedules on every other date remaining after weekday and holiday filtering.
- On the Timetable page, use **College logo** to upload a PNG, JPG, or WEBP logo. The selected logo is used in the PDF and timetable preview.
