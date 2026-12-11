# Building and maintaining the app

This guide is for whoever maintains the app: running it from source, building the `.exe`, and preparing the folder that office staff receive. For using the app, see [README.md](README.md).

---

## Running from source

Requires Python 3.14+ and [uv](https://docs.astral.sh/uv/).

```
uv sync
uv run app.py
```

The app needs a `.env` file in the project folder (see [Keys](#keys-the-env-file)). Console output shows each step, and the same lines are written to `AthleticAttendance.log`.

---

## Keys: the `.env` file

The app reads its Populi keys from a file named `.env` next to `app.py`, or next to the `.exe` when packaged:

```
API_KEY=...          # live Populi key; the app only reads with it
SANDBOX_URL=https://<sandbox site>/api2/
SANDBOX_TOKEN=sk_sandbox_...
```

| Key | Used for | Populi roles its account needs |
|---|---|---|
| `API_KEY` | Terms, course lists and instructors, student enrollments, meeting times, team rosters | Staff, plus a role that can read enrollments (Academic Auditor, Academic Admin, or Registrar) |
| `SANDBOX_URL` / `SANDBOX_TOKEN` | Attendance updates (sandbox only) | Academic Admin or Registrar |

- `.env` is listed in `.gitignore`. Never commit it, and never add it to the `.spec` file's `datas`: anything bundled into the `.exe` can be extracted from it.
- Give staff their copy in person or through a secure channel, not by email.
- `uv run sandbox_check.py --student-id <student ID>` checks that the sandbox key can reach every endpoint the attendance feature needs. Add `--write` to also test marking one session excused.

---

## Building the `.exe`

```
uv run pyinstaller --noconfirm AthleticAttendance.spec
```

The result is `dist\AthleticAttendance.exe`: a single file with no console window. The build takes about 30 seconds. `build\` and `dist\` are in `.gitignore`.

If the build fails with "Permission denied", close any running copy of the app and try again. Antivirus scanning the new file can also cause a brief retry, which is harmless.

## Preparing the folder for staff

Create a folder named **Athletic Attendance** containing:

```
Athletic Attendance\
├── AthleticAttendance.exe      (from dist\)
├── .env                        (the keys above)
└── RosterCSVs\                 (copy the whole folder)
```

Give staff that folder together with `README.md`. When you release a new version, they only need the new `AthleticAttendance.exe`; their `.env`, rosters, and saved data stay as they are.

### Files the app creates in its folder

| File | Contents | Safe to delete? |
|---|---|---|
| `course_meetings.json` | Each course's name and weekly meeting times. Each course is re-checked after 7 days. | Yes; it's rebuilt, but the next run is slower |
| `term_courses.json` | The term's full course list with instructor emails. Refreshed daily. | Yes |
| `AthleticAttendance.log` | Every step of the latest run. Contains student names. | Yes; replaced on each run |

---

## How the pieces fit

| File | Role |
|---|---|
| `app.py` | The window: loading trips, review, the Finish step, the attendance window, the Tools menu |
| `FormImport.py` | Reads the Microsoft Forms `.xlsx` export into trips |
| `ConflictEmailGenerator.py` | Matches schedules to the trip window and builds one email per professor; Outlook drafts and sending |
| `PopuliPuller.py` | Read-only calls to the live Populi site, caching, `APP_DIR`, and `log()` |
| `attendanceUpdater.py` | Attendance: finds Populi's class sessions in the trip window, marks them excused, and reads them back to confirm (sandbox only) |
| `RefreshRosterCSVs.py` | Downloads full team rosters (Tools menu, or `uv run RefreshRosterCSVs.py [team]`) |
| `sandbox_check.py` | Command-line check of the sandbox key's access |

All file locations are based on `PopuliPuller.APP_DIR`: the folder containing the `.exe` when packaged, or the project folder when run from source. This lets the app work from a shortcut or any starting folder.

---

## Known limits and settings

- **Attendance writes go only to the sandbox.** `attendanceUpdater.py` refuses to write unless the server reports `"sandbox": true`. Moving to the live site needs a live key with Academic Admin or Registrar, and a deliberate change to that module.
- **Requests are paced** with a 1.3-second pause after each call (`time.sleep(1.3)` in `PopuliPuller._get` and `attendanceUpdater._request`), to stay under Populi's rate limit.
- **Long trips:** trips over `MAX_TRIP_DAYS` (7, in `app.py`) ask for confirmation before loading.
- **Time zone:** Populi gives class sessions in UTC. They're converted to Pacific time if the `tzdata` package is installed (`uv add tzdata`); otherwise the computer's own time zone is used, which is correct on Pacific-time machines.
- **Skipped courses:** Chapel (`SKIP_COURSES` in `ConflictEmailGenerator.py`) and courses with no listed meeting time are left out of both the emails and attendance.
