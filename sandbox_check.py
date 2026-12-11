"""
sandbox_check.py

Checks that the Populi sandbox key can reach every API endpoint this project
needs, and reports which ones fail and why.

Usage:
    python sandbox_check.py --student-id 000012345
    python sandbox_check.py --student-id 000012345 --term "Fall 2026"
    python sandbox_check.py --student-id 000012345 --write   # also tests marking attendance

Needs in your environment file:
    SANDBOX_TOKEN = the sandbox API key (starts with sk_sandbox_)
    SANDBOX_URL   = the sandbox site's address + /api2/, e.g. https://<sandbox-host>/api2/
                    (use the address of the sandbox site you log into)

By default every check only reads data. --write sends one attendance update,
and only after confirming the server says it is a sandbox.
"""

import argparse
import os
import sys
import time

import requests
from dotenv import load_dotenv

load_dotenv()

PRODUCTION_URL = "https://corban.populiweb.com/api2/"
TOKEN = os.getenv("SANDBOX_TOKEN") or ""
BASE = (os.getenv("SANDBOX_URL") or "").rstrip("/") + "/"
HEADERS = {"Authorization": f"Bearer {TOKEN}"}

# Roles Populi's docs list for each endpoint, shown when a check gets a 403
ROLE_HINTS = {
    "people/by_student_id": "Staff",
    "attendance/detail": "Academic Admin, Registrar, or Academic Auditor",
    "coursemeetings": "Academic Admin or Registrar",
    "attendance/update": "Academic Admin or Registrar",
}

results = []  # (name, passed, detail)


def record(name, passed, detail=""):
    results.append((name, passed, detail))
    print(f"[{'PASS' if passed else 'FAIL'}] {name}" + (f": {detail}" if detail else ""))


def call(method, endpoint, timeout=30, **kwargs):
    """Send one request. Returns (json or None, error string or None)."""
    try:
        r = requests.request(method, BASE + endpoint, headers=HEADERS, timeout=timeout, **kwargs)
    except requests.RequestException as e:
        return None, f"network error: {e}"
    finally:
        time.sleep(1.3)  # stay under Populi's rate limit

    if r.ok:
        return (r.json() if r.content else {}), None

    hint = next((role for key, role in ROLE_HINTS.items() if key in endpoint), None)
    msg = f"HTTP {r.status_code}"
    if r.status_code == 401:
        msg += " (key rejected: wrong key, or a sandbox key used on the live site)"
    elif r.status_code == 403:
        msg += " (key is missing a role" + (f": needs {hint}" if hint else "") + ")"
    try:
        msg += f" | {r.json()}"
    except ValueError:
        msg += f" | {r.text[:200]}"
    return None, msg


def check(name, method, endpoint, **kwargs):
    data, err = call(method, endpoint, **kwargs)
    record(name, err is None, err or "")
    return data


def read_attendance(offering_id, person_id):
    """Read attendance for one student in one course.

    Populi's docs show how a filter is laid out but not the exact value format
    for course and student, so this tries {"id": "..."} first, then a bare
    number, and reports which one Populi accepted.
    """
    formats = {
        'value as {"id": "..."}': lambda v: {"id": str(v)},
        "value as a bare number": lambda v: v,
    }
    errors = []
    for label, fmt in formats.items():
        body = {
            "filter": {"0": {"logic": "ALL", "fields": [
                {"name": "course", "value": fmt(offering_id), "positive": 1},
                {"name": "student", "value": fmt(person_id), "positive": 1},
            ]}},
            "page": 1,
            "limit": 50,
        }
        data, err = call("GET", "attendance/detail", timeout=60, json=body)
        if err is None:
            rows = data.get("data", [])
            # If the filter was ignored, rows for other courses or students would come back
            ignored = any(r.get("course_offering_id") not in (None, offering_id)
                          or r.get("student_id") not in (None, person_id) for r in rows)
            record("Read attendance for this student and course (attendance/detail)", not ignored,
                   f"{len(rows)} records, {label}"
                   + ("; filter seems ignored, other students/courses returned" if ignored else ""))
            return
        errors.append(f"{label}: {err}")
        if "HTTP 403" in err or "network error" in err:
            break  # trying another value format won't fix a permission problem or timeout
    record("Read attendance for this student and course (attendance/detail)", False,
           " || ".join(errors))


def debug_attendance(offering_id, person_id, term_id):
    """Try each attendance filter condition on its own and show a sample record.

    Used to find out which condition fails to match when the combined
    course + student filter returns nothing.
    """
    print("\n== Attendance filter diagnostics ==")
    print(f"       course offering id: {offering_id}, person id: {person_id}, term id: {term_id}")
    variants = {
        "course only": [("course", offering_id)],
        "student only": [("student", person_id)],
        "term only": [("academic_term", term_id)],
        "term + student": [("academic_term", term_id), ("student", person_id)],
    }
    for label, conditions in variants.items():
        body = {
            "filter": {"0": {"logic": "ALL", "fields": [
                {"name": name, "value": {"id": str(value)}, "positive": 1}
                for name, value in conditions
            ]}},
            "page": 1,
            "limit": 5,
        }
        data, err = call("GET", "attendance/detail", timeout=60, json=body)
        if err:
            print(f"   {label}: {err}")
            continue
        rows = data.get("data", [])
        total = data.get("results", data.get("count", "?"))
        print(f"   {label}: {len(rows)} on this page, total reported: {total}")
        if rows:
            print(f"      first record: {rows[0]}")


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--student-id", required=True, help="visible student ID of a test athlete")
    p.add_argument("--term", default="Current Term", help='term name, e.g. "Fall 2026"')
    p.add_argument("--write", action="store_true", help="also test updating attendance")
    p.add_argument("--debug-attendance", action="store_true",
                   help="try each attendance filter condition separately")
    args = p.parse_args()

    # --- 1. Configuration ------------------------------------------------
    print("\n== Configuration ==")
    record("SANDBOX_TOKEN is set", bool(TOKEN))
    record("Token has sandbox prefix (sk_sandbox_)", TOKEN.startswith("sk_sandbox_"))
    record("SANDBOX_URL is set", BASE != "/")
    record("SANDBOX_URL is not the live site", BASE != PRODUCTION_URL,
           "" if BASE != PRODUCTION_URL else "sandbox keys do not work on the live site")
    url_ok = (BASE.startswith("https://") and BASE.endswith("/api2/")
              and "<" not in BASE and " " not in BASE)
    record("SANDBOX_URL looks like https://<real host>/api2/", url_ok,
           "" if url_ok else f"got {BASE!r}; copy the host from your browser's address bar")
    if not TOKEN or BASE == "/" or not url_ok:
        return

    # --- 2. Key works, and the server is a sandbox ------------------------
    print("\n== Connection ==")
    current = check("Key accepted (academicterms/current)", "GET", "academicterms/current")
    if current is None:
        return
    is_sandbox = current.get("sandbox") is True
    record("Server reports it is a sandbox", is_sandbox,
           "" if is_sandbox else f"'sandbox' field was {current.get('sandbox')!r}")

    # --- 3. Term lookup --------------------------------------------------
    print("\n== Term ==")
    if args.term == "Current Term":
        term_id = current.get("id")
        record("Current term found", term_id is not None, f"{current.get('name')} (id {term_id})")
    else:
        terms = check("List terms (academicterms)", "GET", "academicterms") or {}
        term_id = next((t["id"] for t in terms.get("data", []) if t.get("name") == args.term), None)
        record(f"Term '{args.term}' found", term_id is not None)
    if term_id is None:
        return

    offerings = check("Term course list (courseofferings)", "GET",
                      f"academicterms/{term_id}/courseofferings", json={"page": 1})
    term_offering_ids = {c["id"] for c in (offerings or {}).get("data", [])}
    has_faculty = any((c.get("report_data") or {}).get("primary_faculty_email_address")
                      for c in (offerings or {}).get("data", []))
    record("Instructor emails present in course list", has_faculty)

    # --- 4. Student lookup ----------------------------------------------
    print("\n== Student ==")
    person = check("Find student by student ID (people/by_student_id)", "GET",
                   "people/by_student_id", json={"student_id": args.student_id})
    if not person:
        return
    pid = person.get("id")
    print(f"       Populi person ID: {pid}")

    enrollments = check("Student enrollments", "GET", f"people/{pid}/enrollments")
    enrollments = (enrollments or {}).get("data", [])
    # Only page 1 of the term course list was fetched, so this match can miss some courses
    this_term = [e for e in enrollments if e.get("course_offering_id") in term_offering_ids]
    record("Student has enrollments this term (first page of courses only)", bool(this_term),
           f"{len(this_term)} found")
    if not this_term:
        return

    # --- 5. One course's schedule and attendance -------------------------
    print("\n== Course meetings & attendance ==")
    enrollment = this_term[0]
    oid = enrollment["course_offering_id"]
    course = check("Course details", "GET", f"courseofferings/{oid}") or {}
    names = [c.get("name") for c in course.get("catalog_courses", [])]
    abbrevs = [c.get("abbrv") for c in course.get("catalog_courses", []) if c.get("abbrv")]
    print(f"       Course used for tests: {', '.join(filter(None, abbrevs + names))} "
          f"(offering id {oid})")
    check("Weekly meeting times (meetingtimes)", "GET", f"courseofferings/{oid}/meetingtimes")
    meetings = check("Dated class sessions (coursemeetings)", "GET",
                     f"courseofferings/{oid}/coursemeetings")
    meetings = [m for m in (meetings or {}).get("data", []) if m.get("status") != "deleted"]
    record("Course has dated sessions", bool(meetings), f"{len(meetings)} found")
    read_attendance(oid, pid)
    if args.debug_attendance:
        debug_attendance(oid, pid, term_id)

    # --- 6. Optional write test -------------------------------------------
    if args.write:
        print("\n== Write test ==")
        if not is_sandbox:
            record("Attendance update", False, "skipped: server did not confirm it is a sandbox")
        elif not meetings:
            record("Attendance update", False, "skipped: no course session to mark")
        else:
            m = meetings[0]
            body = {"status": "excused", "course_meeting_id": m["id"],
                    "note": "sandbox_check.py test"}
            print(f"       enrollment record used: {enrollment}")
            result = check(f"Mark excused for session {m['id']} ({m.get('start_at')})", "PUT",
                           f"courseofferings/{oid}/students/{enrollment['id']}/attendance/update",
                           json=body)
            if result is not None:
                print(f"       Populi's response: {result}")


if __name__ == "__main__":
    main()
    failed = [r for r in results if not r[1]]
    print(f"\n{len(results) - len(failed)} passed, {len(failed)} failed")
    sys.exit(1 if failed else 0)
