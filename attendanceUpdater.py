"""
attendanceUpdater.py

Marks athletes as excused in Populi for the class sessions they miss on a trip,
then reads Populi back to confirm each change was saved.

PROTOTYPE: this talks only to the Populi sandbox (SANDBOX_URL and SANDBOX_TOKEN
in .env), and it refuses to write unless the server says it is a sandbox.

Used by app.py in three steps:
    plan_updates(courses, start, end, predicted)
                                  reads only: finds every Populi class session in
                                  the trip window, plus its current status
    apply_updates(updates)        marks each planned session excused, then re-reads
                                  Populi to confirm the change
    export_report(updates, path)  saves the results as a CSV

Which sessions get marked: Populi's own dated sessions that overlap the trip,
for every course the athletes are in. These are the records attendance is
stored on, so they also catch moved or extra classes. The weekly schedule the
emails use ("MWF 1:00 PM") is only a cross-check: a class it predicts that
Populi has no session for is listed as "Check manually".
"""

import csv
import os
import time
from dataclasses import dataclass
from datetime import datetime

import requests

# PopuliPuller loads the API keys from .env (next to the app) when imported,
# and its log() also writes to AthleticAttendance.log.
from PopuliPuller import log

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

BASE_URL = (os.getenv("SANDBOX_URL") or "").rstrip("/") + "/"   # e.g. https://<sandbox>/api2/
TOKEN = os.getenv("SANDBOX_TOKEN") or ""
HEADERS = {"Authorization": f"Bearer {TOKEN}"}

STATUS = "excused"
NOTE = "Athletic travel (set by the athletic attendance tool)"

# Which ID goes in courseofferings/<offering>/students/<ID>/... addresses.
# Confirmed in the sandbox: the enrollment ID works; the person ID returns 404.
STUDENT_PATH_ID = "enrollment"

# Populi gives session times in UTC; the app's class times are Corban's local time.
try:
    from zoneinfo import ZoneInfo
    SCHOOL_TZ = ZoneInfo("America/Los_Angeles")
except Exception:      # no time zone data on this computer (fix: uv add tzdata)
    SCHOOL_TZ = None   # falls back to this computer's own time zone


# ---------------------------------------------------------------------------
# Data
# ---------------------------------------------------------------------------

@dataclass(frozen=True)
class StudentCourse:
    """One course a traveling athlete is enrolled in."""
    person_id: str          # Populi person ID
    student_name: str
    offering_id: int        # Populi course offering (section) ID
    course_name: str


@dataclass(frozen=True)
class MissedSession:
    """One class session an athlete misses: predicted by app.py, or found in Populi."""
    person_id: str          # Populi person ID
    student_name: str
    offering_id: int        # Populi course offering (section) ID
    course_name: str
    start: datetime         # session start, local time, no time zone attached


@dataclass
class Update:
    """What happens to one missed session in Populi."""
    session: MissedSession
    meeting_id: int | None = None       # Populi's ID for this dated class session
    enrollment_id: int | None = None    # the student's enrollment in this course
    before: str = ""                    # attendance status before updating ("" = none recorded)
    after: str = ""                     # status read back after updating
    result: str = "Planned"             # Planned, Already excused, Check manually, Skipped,
                                        # Confirmed, Not confirmed, Failed
    detail: str = ""                    # why something was skipped or failed
    reply: str = ""                     # Populi's response to the update, kept for troubleshooting

    @property
    def ready(self):
        """True if this session can be updated."""
        return self.result == "Planned"


# ---------------------------------------------------------------------------
# API helpers
# ---------------------------------------------------------------------------

def print_progress(text, done=None, total=None):
    """Default progress reporter: just log the message. app.py passes one that also moves a progress bar."""
    log(text)


request_count = 0   # sandbox requests made this run, shown in the console


def _request(method, endpoint, **kwargs):
    """Send one request to the sandbox and return the parsed JSON. Raises on errors."""
    global request_count
    if not TOKEN or BASE_URL == "/":
        raise RuntimeError("SANDBOX_URL and SANDBOX_TOKEN must be set in .env")
    request_count += 1
    log(f"  Populi (sandbox) #{request_count}: {method} {endpoint}")
    response = requests.request(method, BASE_URL + endpoint, headers=HEADERS, timeout=60, **kwargs)
    time.sleep(1.3)   # stay under Populi's rate limit
    if not response.ok:
        raise RuntimeError(f"HTTP {response.status_code} from {endpoint}: {response.text[:300]}")
    return response.json() if response.content else {}


_sandbox_confirmed = False

def ensure_sandbox():
    """Stop unless the server reports that it is a sandbox. Checked once per run."""
    global _sandbox_confirmed
    if not _sandbox_confirmed:
        data = _request("GET", "academicterms/current")
        if data.get("sandbox") is not True:
            raise RuntimeError("The server did not confirm it is a sandbox, so nothing was changed.")
        _sandbox_confirmed = True


def _to_local(utc_text):
    """'2026-08-24T19:00:00+00:00' -> local datetime with no time zone, to the minute."""
    dt = datetime.fromisoformat(utc_text)
    dt = dt.astimezone(SCHOOL_TZ) if SCHOOL_TZ else dt.astimezone()
    return dt.replace(tzinfo=None, second=0, microsecond=0)


_meetings = {}      # offering_id -> [(local start, local end, meeting_id), ...]
_enrollments = {}   # person_id -> {offering_id: enrollment_id}


def _course_meetings(offering_id):
    """Dated sessions of one course as (start, end, meeting_id), local times, in date order."""
    if offering_id in _meetings:
        log(f"  Sessions for course {offering_id}: already loaded this run")
    else:
        found, page = [], 1
        while True:   # Populi splits long lists into pages
            data = _request("GET", f"courseofferings/{offering_id}/coursemeetings", json={"page": page})
            for m in data.get("data", []):
                if m.get("status") != "deleted" and m.get("start_at"):
                    start = _to_local(m["start_at"])
                    end = _to_local(m["end_at"]) if m.get("end_at") else start
                    found.append((start, end, int(m["id"])))
            if not data.get("has_more"):
                break
            page += 1
        _meetings[offering_id] = sorted(found)
        log(f"  Sessions for course {offering_id}: {len(found)} in Populi")
    return _meetings[offering_id]


_enrollment_status = {}   # (person_id, offering_id) -> enrollment status, e.g. "enrolled", "withdrawn"


def _student_enrollments(person_id):
    """The student's enrollment ID for each course offering."""
    if person_id not in _enrollments:
        data = _request("GET", f"people/{person_id}/enrollments")
        _enrollments[person_id] = {}
        for e in data.get("data", []):
            oid = int(e["course_offering_id"])
            _enrollments[person_id][oid] = e["id"]
            _enrollment_status[(person_id, oid)] = e.get("status")
    return _enrollments[person_id]


def _student_path(person_id, enrollment_id):
    """The student part of courseofferings/<offering>/students/<ID>/... addresses."""
    return enrollment_id if STUDENT_PATH_ID == "enrollment" else person_id


def _attendance(offering_id, student_path_id):
    """{meeting_id: status} for one student in one course.

    Uses the per-enrollment route rather than the attendance/detail report,
    whose filter was accepted but never matched anything.
    """
    data = _request("GET", f"courseofferings/{offering_id}/students/{student_path_id}/attendance")
    rows = data if isinstance(data, list) else data.get("data", [])
    # This route gives session IDs as text ("16781419"); coursemeetings gives numbers. Compare as numbers.
    return {int(row["course_meeting_id"]): row.get("status") or ""
            for row in rows if row.get("course_meeting_id") is not None}


def _closest_session_note(meetings, start):
    """Explain a predicted class Populi has no session for, naming Populi's nearest one."""
    head = "Weekly schedule has class then, but Populi has no session."
    if not meetings:
        return f"{head} Populi has no sessions for this course at all."
    nearest = min((m[0] for m in meetings), key=lambda t: abs(t - start))
    hours = (nearest - start).total_seconds() / 3600
    days = round(abs(hours) / 24)
    gap = f"{days} day{'' if days == 1 else 's'}" if abs(hours) >= 24 else f"{abs(hours):.1f} h"
    when = "later" if hours > 0 else "earlier"
    return f"{head} Nearest: {nearest:%a %b %d %I:%M %p} ({gap} {when})"


def _groups(updates):
    """Group updates by (student, course), since attendance is read per student per course."""
    groups = {}
    for u in updates:
        groups.setdefault((u.session.person_id, u.session.offering_id), []).append(u)
    return groups


# ---------------------------------------------------------------------------
# Step 1: plan (reads only)
# ---------------------------------------------------------------------------

def plan_updates(courses, trip_start, trip_end, predicted=(), progress=print_progress):
    """Find every Populi class session the athletes miss. Changes nothing.

    courses:    list of StudentCourse, every course each traveling athlete is in
    trip_start, trip_end: the trip window (local times)
    predicted:  list of MissedSession from the weekly schedule, used as a cross-check
    progress:   called as progress(message, done, total) as work goes on
    Returns a list of Update, one per session, sorted by student then time.
    """
    ensure_sandbox()
    guesses = {}
    for m in predicted:
        guesses.setdefault((m.person_id, m.offering_id), []).append(m)

    updates = []
    unique = list(dict.fromkeys(courses))      # a course with a lecture and a lab appears once
    for n, c in enumerate(unique, start=1):
        progress(f"Checking {n} of {len(unique)}: {c.student_name}, {c.course_name}", n - 1, len(unique))
        predicted_here = guesses.get((c.person_id, c.offering_id), [])

        def row(start, **fields):
            session = MissedSession(c.person_id, c.student_name, c.offering_id, c.course_name, start)
            return Update(session, **fields)

        try:
            # Sessions first: they're shared by every student in the course, so usually already loaded
            meetings = _course_meetings(c.offering_id)
            # Populi's own sessions that overlap the trip: these are what get marked
            in_trip = [(s, e, mid) for s, e, mid in meetings if s < trip_end and e > trip_start]
            if not in_trip and not predicted_here:
                log(f"  {c.course_name}: no class during the trip, skipping")
                continue
            enrollment_id = _student_enrollments(c.person_id).get(c.offering_id)
            current = {}
            if enrollment_id is not None and in_trip:
                current = _attendance(c.offering_id, _student_path(c.person_id, enrollment_id))
        except Exception as e:
            for g in predicted_here or [None]:
                updates.append(row(g.start if g else trip_start,
                                   result="Failed", detail=f"lookup error: {e}"))
            continue

        if enrollment_id is None:
            for g in predicted_here:
                updates.append(row(g.start, result="Skipped",
                                   detail="student not enrolled in this course in the sandbox"))
            continue

        predicted_starts = {g.start.replace(second=0, microsecond=0) for g in predicted_here}
        for s, _e, mid in in_trip:
            u = row(s, meeting_id=mid, enrollment_id=enrollment_id, before=current.get(mid, ""))
            if u.before == STATUS:
                u.result = "Already excused"
            if s not in predicted_starts:
                u.detail = "In Populi but not on the weekly schedule (moved or extra class)"
            updates.append(u)

        # Classes the weekly schedule predicts that Populi has no session for
        found_starts = {s for s, _e, _mid in in_trip}
        for g in predicted_here:
            if g.start.replace(second=0, microsecond=0) not in found_starts:
                updates.append(row(g.start, result="Check manually",
                                   detail=_closest_session_note(meetings, g.start)))

    updates.sort(key=lambda u: (u.session.student_name.lower(), u.session.start))
    log(f"Preview ready: {len(updates)} session(s); {request_count} sandbox request(s) so far this run")
    progress(summary(updates), len(unique), len(unique))
    return updates


# ---------------------------------------------------------------------------
# Step 2: write, then confirm by reading back
# ---------------------------------------------------------------------------

def apply_updates(updates, progress=print_progress):
    """Mark every ready session excused, then re-read Populi to confirm each one."""
    ensure_sandbox()
    todo = [u for u in updates if u.ready]

    for n, u in enumerate(todo, start=1):
        s = u.session
        progress(f"Updating {n} of {len(todo)}: {s.student_name}, {s.course_name}, {s.start:%b %d %I:%M %p}",
                 n - 1, len(todo))
        student = _student_path(s.person_id, u.enrollment_id)
        try:
            reply = _request("PUT", f"courseofferings/{s.offering_id}/students/{student}/attendance/update",
                             json={"status": STATUS, "course_meeting_id": u.meeting_id, "note": NOTE})
            u.result, u.reply = "Sent", str(reply)[:300]
        except Exception as e:
            u.result, u.detail = "Failed", str(e)

    sent = [u for u in todo if u.result == "Sent"]
    groups = _groups(sent)
    for n, ((person_id, offering_id), group) in enumerate(groups.items(), start=1):
        progress(f"Confirming {n} of {len(groups)}: {group[0].session.student_name}", n - 1, len(groups))
        try:
            current = _attendance(offering_id, _student_path(person_id, group[0].enrollment_id))
        except Exception as e:
            for u in group:
                u.result, u.detail = "Not confirmed", f"could not read back: {e}"
            continue
        for u in group:
            u.after = current.get(u.meeting_id, "")
            if u.after == STATUS:
                u.result = "Confirmed"
            else:
                # Populi accepted the write but didn't save it: include what might explain why
                status = _enrollment_status.get((person_id, offering_id)) or "unknown"
                u.result = "Not confirmed"
                u.detail = (f"Populi shows {u.after or 'no record'} after the update. "
                            f"Enrollment status: {status}. "
                            f"Attendance records for this student in this course: {len(current)}. "
                            f"Populi's reply to the update: {u.reply or 'empty'}")

    log(f"Update finished; {request_count} sandbox request(s) so far this run")
    progress(summary(updates), 1, 1)
    return updates


# ---------------------------------------------------------------------------
# Reporting
# ---------------------------------------------------------------------------

def summary(updates):
    """One line counting each result, e.g. '12 Confirmed, 1 Skipped'."""
    counts = {}
    for u in updates:
        counts[u.result] = counts.get(u.result, 0) + 1
    return ", ".join(f"{n} {result}" for result, n in counts.items()) or "No missed classes"


def export_report(updates, path):
    """Save one row per missed session to a CSV file (contains student names: keep it private)."""
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Student", "Populi ID", "Course", "Session", "Status before",
                    "Status after", "Result", "Detail"])
        for u in updates:
            s = u.session
            w.writerow([s.student_name, s.person_id, s.course_name, f"{s.start:%Y-%m-%d %I:%M %p}",
                        u.before or "none", u.after,
                        u.result, u.detail])
