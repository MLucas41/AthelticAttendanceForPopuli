"""
Important numbers:

TERM_ID for Fall 2026: 287408

app.py

Window for generating professor emails about athletes' trip absences.

Two ways to say who is traveling and when:
  1. Load a Microsoft Forms export (.xlsx) by dropping it on the box or
     clicking Browse. The players and dates come from the file.
  2. Leave the file empty, pick a team, and type the dates by hand.

Run with:  uv run app.py
"""

import os
import threading
import tkinter as tk
import webbrowser
import json
import subprocess
from datetime import datetime
from tkinter import filedialog, messagebox, ttk
from urllib.parse import quote

import ConflictEmailGenerator as core
import FormImport
import attendanceUpdater as attendance
import RefreshRosterCSVs as rosters
from PopuliPuller import APP_DIR, log

_Base = tk.Tk

FMT = "%Y-%m-%d %H:%M"   # manual date entry, 24-hour, e.g. 2026-10-23 13:00

# Trips longer than this ask for confirmation first: a mistyped date range can
# mean hundreds of Populi requests.
MAX_TRIP_DAYS = 7

# What the main button does with the emails. Only one can be picked, so the
# confirmation always matches what actually happens.
EMAIL_MODES = {
    "drafts": "Create drafts only",
    "luke": "Send to Luke (test)",
    "profs": "Send to professors",
}
EMAIL_BUTTON_TEXT = {
    "drafts": "create drafts in Outlook",
    "luke": "send emails to Luke",
    "profs": "send emails to professors",
}


class App(_Base):
    def __init__(self):
        super().__init__()
        ensure_outlook_running()
        self.title("Athletic Absence Emails")
        self.drafts = []
        self.trips = []      # every response found in the loaded file
        self.trip = None     # the response currently selected (None = manual mode)
        self.players = []    # Player objects (with schedules) from the last Generate
        self.window = None   # (start, end) that the last Generate used
        self._players_win = None
        self.email_mode = tk.StringVar(master=self, value="drafts")   # a key of EMAIL_MODES
        self.updateAttendance = tk.BooleanVar(master=self, value=False)
        self._attendance_win = None
        self._refreshing_rosters = False

        # Occasional maintenance lives in a menu, out of the everyday flow
        menubar = tk.Menu(self)
        tools = tk.Menu(menubar, tearoff=False)
        tools.add_command(label="Refresh team rosters (once a semester)...", command=self.refresh_rosters)
        menubar.add_cascade(label="Tools", menu=tools)
        self.config(menu=menubar)

        self._build_file_box()        # row 0
        self._build_manual_form()     # row 1

        status_row = ttk.Frame(self, padding=(10, 0))
        status_row.grid(row=2, column=0, sticky="ew")
        status_row.columnconfigure(0, weight=1)
        self.status = ttk.Label(status_row, text="Load a trip file, or pick a team and dates.")
        self.status.grid(row=0, column=0, sticky="w")
        # Fills as each player's schedule loads during Generate
        self.bar = ttk.Progressbar(status_row, mode="determinate", length=260)
        self.bar.grid(row=0, column=1, sticky="e")

        body = ttk.Frame(self, padding=10)
        body.grid(row=3, column=0, sticky="nsew")
        self.listbox = tk.Listbox(body, width=38, height=18, exportselection=False)
        self.listbox.grid(row=0, column=0, sticky="ns")
        self.listbox.bind("<<ListboxSelect>>", self.show_draft)
        self.preview = tk.Text(body, width=70, height=18, wrap="word")
        self.preview.grid(row=0, column=1, padx=(10, 0))

        self._build_action_bar()      # row 4

    # --- layout ------------------------------------------------------------

    def _build_file_box(self):
        box = ttk.LabelFrame(self, text="Trip request (Microsoft Forms export)", padding=8)
        box.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 0))
        box.columnconfigure(0, weight=1)

        hint = "Click Browse to pick the .xlsx file"
        self.drop = tk.Label(box, text=hint, relief="groove", height=3)
        self.drop.grid(row=0, column=0, columnspan=3, sticky="ew")

        ttk.Button(box, text="Browse...", command=self.browse).grid(row=1, column=1, padx=5, pady=(6, 0))
        ttk.Button(box, text="Clear", command=self.clear_trip).grid(row=1, column=2, pady=(6, 0))

        self.trip_pick = ttk.Combobox(box, state="disabled", width=60)
        self.trip_pick.grid(row=1, column=0, sticky="ew", pady=(6, 0))
        self.trip_pick.bind("<<ComboboxSelected>>", self._trip_selected)

        self.trip_info = ttk.Label(box, text="", wraplength=520, justify="left")
        self.trip_info.grid(row=2, column=0, columnspan=3, sticky="w", pady=(4, 0))

    def _build_manual_form(self):
        form = ttk.LabelFrame(self, text="Or enter a trip by hand", padding=8)
        form.grid(row=1, column=0, sticky="ew", padx=10, pady=10)

        ttk.Label(form, text="Team").grid(row=0, column=0, sticky="w")
        self.team = ttk.Combobox(form, values=core.list_teams(), state="readonly", width=22)
        self.team.grid(row=0, column=1, padx=5, pady=2)

        ttk.Label(form, text="Leaves (YYYY-MM-DD HH:MM)").grid(row=1, column=0, sticky="w")
        self.start = ttk.Entry(form, width=24)
        self.start.grid(row=1, column=1, padx=5, pady=2)

        ttk.Label(form, text="Returns (YYYY-MM-DD HH:MM)").grid(row=2, column=0, sticky="w")
        self.end = ttk.Entry(form, width=24)
        self.end.grid(row=2, column=1, padx=5, pady=2)

        self.go = ttk.Button(form, text="Generate drafts", command=self.generate)
        self.go.grid(row=3, column=1, sticky="e", pady=5)

    def _build_action_bar(self):
        """Bottom of the window: review buttons on the left, the finishing step on the right."""
        bar = ttk.Frame(self, padding=(10, 0, 10, 10))
        bar.grid(row=4, column=0, sticky="ew")
        bar.columnconfigure(1, weight=1)

        # Looking things over before finishing
        review = ttk.LabelFrame(bar, text="Review", padding=8)
        review.grid(row=0, column=0, sticky="nsw")
        self.players_btn = ttk.Button(review, text="View players", command=self.show_players)
        self.players_btn.grid(row=0, column=0, sticky="ew", pady=(0, 5))
        self.open_btn = ttk.Button(review, text="Open selected in mail app", command=self.open_mail)
        self.open_btn.grid(row=1, column=0, sticky="ew")

        # Finishing, in the order it happens: attendance first, then the emails
        finish = ttk.LabelFrame(bar, text="Finish", padding=8)
        finish.grid(row=0, column=2, sticky="nse")
        self.attendance_check = ttk.Checkbutton(
            finish, text="1. Update attendance in Populi (sandbox) first",
            variable=self.updateAttendance, command=self._update_main_button,
        )
        self.attendance_check.grid(row=0, column=0, columnspan=3, sticky="w")
        self.attendance_check.state(["!alternate"])   # start as a plain unchecked box
        ttk.Label(finish, text="2. Emails:").grid(row=1, column=0, columnspan=3, sticky="w", pady=(6, 0))
        for i, (mode, text) in enumerate(EMAIL_MODES.items()):
            ttk.Radiobutton(
                finish, text=text, value=mode, variable=self.email_mode, command=self._update_main_button,
            ).grid(row=2, column=i, sticky="w", padx=(0, 12))
        self.draft_btn = ttk.Button(finish, command=self.create_drafts)
        self.draft_btn.grid(row=3, column=0, columnspan=3, sticky="e", pady=(8, 0))
        self._update_main_button()

    def _update_main_button(self):
        """Label the main button with exactly what it will do."""
        action = EMAIL_BUTTON_TEXT[self.email_mode.get()]
        if self.updateAttendance.get():
            text = f"Update attendance, then {action}"
        else:
            text = action[0].upper() + action[1:]
        self.draft_btn.config(text=text)

    # --- loading the trip file --------------------------------------------

    def _on_drop(self, event):
        # event.data wraps paths containing spaces in {braces}; splitlist unwraps them
        paths = self.tk.splitlist(event.data)
        if paths:
            self.load_file(paths[0])

    def browse(self):
        path = filedialog.askopenfilename(
            title="Select the Forms export",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
        )
        if path:
            self.load_file(path)

    def load_file(self, path):
        if not path.lower().endswith(".xlsx"):
            messagebox.showerror("Wrong file type", "Please use the .xlsx file exported from Microsoft Forms.")
            return
        try:
            trips = FormImport.load_trips(path)
        except Exception as e:
            messagebox.showerror("Could not read the file", str(e))
            return
        if not trips:
            messagebox.showwarning("Empty file", "That file has no responses in it.")
            return

        self.trips = trips
        self.trip_pick.config(state="readonly", values=[t.label for t in trips])
        self.trip_pick.current(len(trips) - 1)    # newest response is last
        self.drop.config(text=os.path.basename(path))
        self._set_manual_state(False)
        self._trip_selected()

    def _trip_selected(self, _event=None):
        self.trip = self.trips[self.trip_pick.current()]
        self.players, self.window = [], None      # schedules loaded earlier belong to a different trip
        t = self.trip
        info = (
            f"{len(t.players)} players, {t.start.strftime('%a %b %d')} through "
            f"{t.end.strftime('%a %b %d')} (whole days). Click Generate drafts."
        )
        if t.warnings:
            info += "\nWarnings: " + "; ".join(t.warnings)
        self.trip_info.config(text=info)
        self.status.config(text="Trip loaded.")

    def clear_trip(self):
        self.trips, self.trip = [], None
        self.players, self.window = [], None
        self.trip_pick.config(state="disabled", values=[])
        self.trip_pick.set("")
        self.trip_info.config(text="")
        self.drop.config(text="Click Browse to pick the .xlsx file")
        self._set_manual_state(True)

    # --- rosters ----------------------------------------------------------

    def refresh_rosters(self):
        """Tools menu: download every team's full roster from Populi, replacing the files in RosterCSVs.

        The full rosters change rarely, so this is only needed about once a semester.
        (Who travels on a given trip comes from the Forms file, not these rosters.)
        """
        if self._refreshing_rosters:
            return
        if not messagebox.askyesno(
            "Refresh team rosters",
            f"Download the full rosters for all {len(rosters.TEAMS)} teams from Populi?\n\n"
            f"This is only needed about once a semester, when teams change.\n"
            f"It usually takes under a minute.",
        ):
            return
        log("Rosters: refreshing all teams")
        self._refreshing_rosters = True
        self.go.config(state="disabled")
        self.bar.config(value=0, maximum=1)
        self.status.config(text="Refreshing rosters...")

        def progress(done, total, team):
            def show():
                self.bar.config(maximum=total, value=done)
                self.status.config(text=f"Refreshing rosters: {team} ({done + 1} of {total})..."
                                   if team else "Rosters refreshed.")
            self.after(0, show)

        def work():
            try:
                result, error = rosters.update_rosters(progress=progress), None
            except Exception as e:
                result, error = None, e
            self.after(0, self._rosters_done, result, error)
        threading.Thread(target=work, daemon=True).start()

    def _rosters_done(self, results, error):
        self._refreshing_rosters = False
        self.go.config(state="normal")
        if error:
            log(f"Rosters: failed: {error}")
            self.status.config(text="Roster refresh failed.")
            messagebox.showerror("Roster refresh failed", str(error))
            return
        core._player_cache.clear()      # schedules loaded from the old rosters are out of date
        self.team.config(values=core.list_teams())
        updated = [t for t, r in results.items() if isinstance(r, int)]
        problems = [f"{t}: {r}" for t, r in results.items() if not isinstance(r, int)]
        log(f"Rosters: {len(updated)} updated, {len(problems)} problem(s)")
        self.status.config(text=f"Rosters refreshed: {len(updated)} of {len(results)} teams updated.")
        msg = "\n".join(f"{t}: {results[t]} players" for t in updated)
        if problems:
            msg += "\n\nNot updated (the old roster was kept):\n" + "\n".join(problems)
        messagebox.showinfo("Rosters refreshed", msg)

    def _set_manual_state(self, enabled):
        self.team.config(state="readonly" if enabled else "disabled")
        self.start.config(state="normal" if enabled else "disabled")
        self.end.config(state="normal" if enabled else "disabled")

    # --- actions -----------------------------------------------------------

    def create_drafts(self):
        """Main button. If the attendance box is checked, attendance is updated first,
        because the emails tell professors it already has been."""
        if not self.updateAttendance.get():
            self._create_drafts_now()
            return
        if not self.players or not self.window:
            messagebox.showinfo("Generate first", "Click Generate drafts first, so the missed classes are known.")
            return
        if self._attendance_win is not None and self._attendance_win.winfo_exists():
            self._attendance_win.lift()
            return
        courses, predicted = self._attendance_inputs()
        log(f"Attendance: checking {len(set(courses))} course enrollment(s); "
            f"weekly schedule predicts {len(predicted)} missed session(s)")
        self._attendance_win = AttendanceWindow(
            self, courses, self.window, predicted, on_continue=self._create_drafts_now
        )

    def _attendance_inputs(self):
        """What attendanceUpdater needs: every course each traveling player is in,
        and the sessions the weekly schedule predicts they miss (a cross-check).

        Left out, as in the emails: courses in core.SKIP_COURSES (Chapel) and
        courses with no listed meeting time.
        """
        start, end = self.window
        courses, predicted = [], []
        for p in self.players:
            for c in p.courses:
                if not c.has_meetings or c.name.lower() in core.SKIP_COURSES:
                    continue
                courses.append(attendance.StudentCourse(
                    str(p.populi_id), p.full_name, int(c.offering_id), c.name
                ))
                for s, _e in c.missed_between(start, end):
                    predicted.append(attendance.MissedSession(
                        str(p.populi_id), p.full_name, int(c.offering_id), c.name, s
                    ))
        return courses, predicted

    def _create_drafts_now(self):
        """The email step: create drafts, or send to Luke or to professors, per the chosen option."""
        if not self.drafts:
            log("Emails: no drafts to create (click Generate drafts first)")
            return
        mode = self.email_mode.get()
        with_email = sum(1 for d in self.drafts if d["to"])
        no_email = len(self.drafts) - with_email

        question = {
            "drafts": f"This will create {with_email} draft(s) in Outlook.",
            "luke": f"This will SEND {with_email} email(s) to Luke (test).\nDo you wish to proceed?",
            "profs": f"This will SEND {with_email} email(s) to professors.\nAre you absolutely sure you wish to proceed?",
        }[mode]
        if no_email:
            question += f"\n\n{no_email} have no professor email and will be skipped."
        if not messagebox.askyesno("Send / Create", question):
            log("Emails: cancelled")
            return

        log(f"Emails: {EMAIL_MODES[mode].lower()} for {with_email} draft(s)...")
        try:
            created, skipped = core.create_outlook_drafts(
                self.drafts, send=(mode == "profs"), sendtoLuke=(mode == "luke")
            )
        except Exception as e:
            log(f"Emails: Outlook error: {e}")
            messagebox.showerror("Outlook error", str(e))
            return
        self.draft_btn.config(state="disabled")   # prevents accidental duplicates; re-enabled on next Generate

        msg = {
            "drafts": f"Created {created} drafts in Outlook.",
            "luke": f"Sent {created} emails to Luke.",
            "profs": f"Sent {created} emails to professors.",
        }[mode]
        log(f"Emails: {msg}")
        if skipped:
            msg += "\n\nNo email found for:\n" + "\n".join(skipped)
        messagebox.showinfo("Done", msg)

    def _confirm_trip_length(self, start, end):
        """Ask before loading a trip longer than MAX_TRIP_DAYS (likely a mistyped date)."""
        days = (end - start).total_seconds() / 86400
        if days <= MAX_TRIP_DAYS:
            return True
        log(f"Long trip: {days:.1f} days, asking for confirmation")
        ok = messagebox.askyesno(
            "Long trip",
            f"This trip is {days:.1f} days long:\n"
            f"{start:%a %b %d, %Y} to {end:%a %b %d, %Y}\n\n"
            f"Trips are usually {MAX_TRIP_DAYS} days or less, and a long range can mean "
            f"hundreds of Populi requests.\n\nAre these dates correct?",
            icon="warning",
        )
        log("Long trip: confirmed" if ok else "Long trip: cancelled")
        return ok

    # --- generating drafts ------------------------------------------------

    def generate(self):
        if self.trip:
            trip = self.trip
            if not self._confirm_trip_length(trip.start, trip.end):
                return
            log(f"Generate: trip from file, {len(trip.players)} players, "
                f"{trip.start:%a %b %d %H:%M} to {trip.end:%a %b %d %H:%M}")

            def job():
                drafts = core.generate_drafts_for_trip(trip, progress=self._load_progress)
                # Schedules are cached by now, so this second call is instant
                return drafts, core.load_players_from_trip(trip), (trip.start, trip.end)

            msg = f"Loading schedules for {len(trip.players)} players from Populi..."
        else:
            try:
                start = datetime.strptime(self.start.get().strip(), FMT)
                end = datetime.strptime(self.end.get().strip(), FMT)
            except ValueError:
                messagebox.showerror("Bad date", f"Use the format {FMT}, e.g. 2026-10-23 13:00")
                return
            if end <= start:
                messagebox.showerror("Bad range", "The return time must be after the departure time.")
                return
            team = self.team.get()
            if not team:
                messagebox.showerror("No team", "Pick a team, or load a trip file.")
                return
            if not self._confirm_trip_length(start, end):
                return
            log(f"Generate: {team}, {start:%a %b %d %H:%M} to {end:%a %b %d %H:%M}")

            def job():
                drafts = core.generate_drafts_for_players(team, start, end, progress=self._load_progress)
                return drafts, core.load_players(team), (start, end)

            msg = "Loading schedules from Populi (the first run for a team is slow)..."

        self.players, self.window = [], None      # don't show old results if this run fails
        self.go.config(state="disabled")
        self.status.config(text=msg)
        self.bar.config(value=0, maximum=1)
        # Run the slow Populi calls off the UI thread so the window doesn't freeze
        threading.Thread(target=self._work, args=(job,), daemon=True).start()

    def _load_progress(self, done, total):
        """Called from the background thread after each player's schedule loads."""
        def show():
            self.bar.config(maximum=total, value=done)
            if done < total:
                self.status.config(text=f"Loading schedules from Populi: {done} of {total} players...")
            else:
                self.status.config(text="Schedules loaded. Matching classes and building emails...")
        self.after(0, show)

    def _work(self, job):
        try:
            self.after(0, self._done, job(), None)
        except Exception as e:
            self.after(0, self._done, None, e)

    def _done(self, result, error):
        self.go.config(state="normal")
        if error:
            log(f"Generate: failed: {error}")
            self.bar.config(value=0)
            self.status.config(text="Failed.")
            messagebox.showerror("Error", str(error))
            return
        drafts, self.players, self.window = result
        self.bar.config(maximum=1, value=1)   # full: done
        no_email = sum(1 for d in drafts if not d["to"])
        log(f"Generate: done. {len(self.players)} players, {len(drafts)} draft(s)"
            + (f", {no_email} with no professor email" if no_email else ""))
        self.drafts = drafts
        self.draft_btn.config(state="normal")     # a fresh set of drafts can be created again
        self.listbox.delete(0, tk.END)
        for d in drafts:
            flag = "" if d["to"] else "  [NO EMAIL]"
            self.listbox.insert(tk.END, d["course"] + flag)
        self.preview.delete("1.0", tk.END)
        self.status.config(text=f"{len(drafts)} email(s) to review.")

    # --- reviewing ---------------------------------------------------------

    def show_players(self):
        if self.players:        # drafts were generated, so schedules are loaded
            entries = [{"id": p.populi_id, "first": p.first, "last": p.last, "player": p}
                       for p in self.players]
            window = self.window
        elif self.trip:         # file loaded but not generated yet: names and IDs only
            entries = [{**e, "player": None} for e in self.trip.players]
            window = None
        else:
            messagebox.showinfo("No players yet", "Load a trip file, or generate drafts first.")
            return
        if self._players_win is not None and self._players_win.winfo_exists():
            self._players_win.destroy()               # one players window at a time
        self._players_win = PlayersWindow(self, entries, window)

    def show_draft(self, _event=None):
        sel = self.listbox.curselection()
        if not sel:
            return
        d = self.drafts[sel[0]]
        self.preview.delete("1.0", tk.END)
        self.preview.insert(
            tk.END, f"To: {d['to'] or 'NO EMAIL FOUND'}\nSubject: {d['subject']}\n\n{d['body']}"
        )

    def open_mail(self):
        sel = self.listbox.curselection()
        if not sel:
            return
        d = self.drafts[sel[0]]
        if not d["to"]:
            messagebox.showwarning("No email", "Populi has no email for this professor. Send it manually.")
            return
        core.openSelectedInMailApp(d['to'], d['subject'], d['body'])
        #webbrowser.open(f"mailto:{d['to']}?subject={quote(d['subject'])}&body={quote(d['body'])}")


def missed_sessions(player, window):
    """(start, course name) for every class the player misses in the (start, end) window.

    Skips the same courses as the emails do (Chapel), so the counts here match them.
    """
    if not window:
        return []
    return [(s, name) for s, name, _end in player.missed_classes(*window)
            if name.lower() not in core.SKIP_COURSES]


def unscheduled_courses(player):
    """Courses with no meeting time. They can never appear as a conflict, so flag them for a manual check."""
    return sorted({c.name for c in player.courses if not c.has_meetings})


class PlayersWindow(tk.Toplevel):
    """The traveling players. Once drafts are generated, also each player's missed classes."""

    def __init__(self, parent, entries, window):
        # entries: [{"id", "first", "last", "player"}], where "player" is a Player or None
        super().__init__(parent)
        self.title("Players")
        self.entries = sorted(entries, key=lambda e: (e["last"].lower(), e["first"].lower()))
        self.window = window

        if window:
            head = f"{len(entries)} players - classes missed {window[0]:%a %b %d} to {window[1]:%a %b %d}"
        else:
            head = f"{len(entries)} players - generate drafts to see their missed classes"
        ttk.Label(self, text=head, padding=10).grid(row=0, column=0, sticky="w")

        self.tree = ttk.Treeview(self, columns=("name", "id", "missed"), show="headings", height=12)
        for col, text, width in (("name", "Name", 220), ("id", "Populi ID", 90), ("missed", "Classes missed", 110)):
            self.tree.heading(col, text=text)
            self.tree.column(col, width=width, anchor="w")
        self.tree.grid(row=1, column=0, sticky="nsew", padx=10)
        self.tree.bind("<<TreeviewSelect>>", self._show_detail)

        self.detail = tk.Text(self, width=60, height=10, wrap="word")
        self.detail.grid(row=2, column=0, sticky="ew", padx=10, pady=10)

        for i, e in enumerate(self.entries):
            p = e["player"]
            missed = len(missed_sessions(p, window)) if p and window else "-"
            self.tree.insert("", "end", iid=str(i), values=(f'{e["last"]}, {e["first"]}', e["id"], missed))

    def _show_detail(self, _event=None):
        sel = self.tree.selection()
        if not sel:
            return
        e = self.entries[int(sel[0])]
        p = e["player"]
        self.detail.delete("1.0", tk.END)
        if not p or not self.window:
            self.detail.insert(tk.END, "Generate drafts to load this player's schedule.")
            return
        lines = [f"{s:%a %b %d  %I:%M%p}  {name}" for s, name in missed_sessions(p, self.window)]
        lines = lines or ["No classes missed."]
        extra = unscheduled_courses(p)
        if extra:
            lines += ["", "No meeting time listed (check manually):"] + [f"  {n}" for n in extra]
        self.detail.insert(tk.END, "\n".join(lines))


class AttendanceWindow(tk.Toplevel):
    """Preview, update and confirm attendance for every missed session.

    1. Opens and looks up each session in Populi (reads only) to show a preview.
    2. "Mark excused in Populi" writes the changes, then reads them back to confirm.
    3. "Continue to emails" goes on to the normal draft/send step.
    """

    COLORS = {"Confirmed": "#d8f0d8", "Already excused": "#d8f0d8", "Not confirmed": "#fbe8c8",
              "Failed": "#f6d0d0", "Skipped": "#eeeeee", "Check manually": "#fff3b0"}

    def __init__(self, parent, courses, window, predicted, on_continue):
        super().__init__(parent)
        self.title("Update attendance (Populi sandbox)")
        self.on_continue = on_continue
        self.updates = []

        top = ttk.Frame(self, padding=10)
        top.grid(row=0, column=0, sticky="ew")
        top.columnconfigure(0, weight=1)
        self.status = ttk.Label(top, text="Looking up sessions in Populi...")
        self.status.grid(row=0, column=0, sticky="w")
        self.bar = ttk.Progressbar(top, mode="determinate", length=260)
        self.bar.grid(row=0, column=1, sticky="e")

        cols = (("student", "Student", 150), ("course", "Course", 250), ("session", "Session", 150),
                ("before", "Before", 70), ("result", "Result", 100), ("detail", "Detail", 380))
        self.tree = ttk.Treeview(self, columns=[c[0] for c in cols], show="headings", height=14)
        for key, text, width in cols:
            self.tree.heading(key, text=text)
            # Only the Detail column grows when the window is widened
            self.tree.column(key, width=width, anchor="w", stretch=(key == "detail"))
        for result, color in self.COLORS.items():
            self.tree.tag_configure(result, background=color)
        self.tree.grid(row=1, column=0, sticky="nsew", padx=10)
        self.tree.bind("<<TreeviewSelect>>", self._show_detail)
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        # Full text of the selected row, for details too long for the column
        self.detail = tk.Text(self, height=3, wrap="word", state="disabled")
        self.detail.grid(row=2, column=0, sticky="ew", padx=10, pady=(8, 0))

        bar = ttk.Frame(self, padding=10)
        bar.grid(row=3, column=0, sticky="e")
        self.update_btn = ttk.Button(bar, text="Mark excused in Populi", command=self._apply, state="disabled")
        self.update_btn.grid(row=0, column=0, padx=(0, 5))
        self.export_btn = ttk.Button(bar, text="Export report...", command=self._export, state="disabled")
        self.export_btn.grid(row=0, column=1, padx=(0, 5))
        self.continue_btn = ttk.Button(bar, text="Continue to emails", command=self._continue, state="disabled")
        self.continue_btn.grid(row=0, column=2, padx=(0, 5))
        ttk.Button(bar, text="Close", command=self.destroy).grid(row=0, column=3)

        if not courses:
            self.status.config(text="None of these players have scheduled courses, so there is nothing to update.")
            self.continue_btn.config(state="normal")
            return
        start, end = window
        self._run(lambda: attendance.plan_updates(courses, start, end, predicted, progress=self._progress),
                  self._planned)

    # --- background work ---------------------------------------------------

    def _run(self, job, done):
        """Run a slow Populi job off the UI thread, then call done(result, error) on it."""
        def work():
            try:
                result, error = job(), None
            except Exception as e:
                result, error = None, e
            self.after(0, lambda: self.winfo_exists() and done(result, error))
        threading.Thread(target=work, daemon=True).start()

    def _progress(self, text, done=None, total=None):
        """Called from the background job: log the step, update the status line and the bar."""
        log(f"Attendance: {text}")

        def show():
            if not self.winfo_exists():
                return
            self.status.config(text=text)
            if total:
                self.bar.config(maximum=total, value=done)
        try:
            self.after(0, show)
        except (tk.TclError, RuntimeError):
            pass   # window was closed; let the background job finish anyway

    # --- steps ---------------------------------------------------------------

    def _planned(self, updates, error):
        if error:
            self.status.config(text="Could not look up sessions.")
            messagebox.showerror("Populi error", str(error), parent=self)
            return
        self.updates = updates
        self._fill()
        ready = sum(u.ready for u in updates)
        self.status.config(text=f"Preview: {attendance.summary(updates)}. Nothing has been changed yet.")
        self.update_btn.config(text=f"Mark {ready} session(s) excused in Populi",
                               state="normal" if ready else "disabled")
        self.export_btn.config(state="normal")
        if not ready:
            self.continue_btn.config(state="normal")

    def _apply(self):
        ready = sum(u.ready for u in self.updates)
        if not messagebox.askyesno(
            "Update attendance",
            f"This will mark {ready} class session(s) as excused in the Populi SANDBOX.\nProceed?",
            parent=self,
        ):
            return
        self.update_btn.config(state="disabled")
        self._run(lambda: attendance.apply_updates(self.updates, progress=self._progress), self._applied)

    def _applied(self, updates, error):
        if error:
            self.status.config(text="Update stopped.")
            messagebox.showerror("Populi error", str(error), parent=self)
        self._fill()
        if not error:
            self.status.config(text=f"Done: {attendance.summary(self.updates)}.")
        self.continue_btn.config(state="normal")

    def _fill(self):
        self.tree.delete(*self.tree.get_children())
        # The rows are rebuilt, so the selection is gone; clear its detail text too
        self.detail.config(state="normal")
        self.detail.delete("1.0", tk.END)
        self.detail.config(state="disabled")
        for u in self.updates:
            s = u.session
            self.tree.insert("", "end", tags=(u.result,), values=(
                s.student_name, s.course_name, f"{s.start:%a %b %d %I:%M %p}",
                u.before or "none", u.result, u.detail,
            ))

    def _show_detail(self, _event=None):
        sel = self.tree.selection()
        if not sel:
            return
        u = self.updates[self.tree.index(sel[0])]
        s = u.session
        text = (f"{s.student_name} - {s.course_name} - {s.start:%a %b %d %I:%M %p}\n"
                f"{u.result}" + (f": {u.detail}" if u.detail else ""))
        self.detail.config(state="normal")
        self.detail.delete("1.0", tk.END)
        self.detail.insert(tk.END, text)
        self.detail.config(state="disabled")

    def _export(self):
        path = filedialog.asksaveasfilename(
            parent=self, title="Save attendance report", defaultextension=".csv",
            initialfile=f"attendance_report_{datetime.now():%Y-%m-%d_%H%M}.csv",
            filetypes=[("CSV files", "*.csv")],
        )
        if path:
            attendance.export_report(self.updates, path)
            self.status.config(text=f"Report saved: {os.path.basename(path)}")

    def _continue(self):
        self.destroy()
        self.on_continue()


def ensure_outlook_running():
    """Start classic Outlook if it isn't already open."""
    result = subprocess.run(
        ["tasklist", "/FI", "IMAGENAME eq OUTLOOK.EXE"],
        capture_output=True, text=True,
    )
    if "OUTLOOK.EXE" not in result.stdout.upper():
        # "start" finds outlook.exe through Windows' registered app paths
        subprocess.Popen(["cmd", "/c", "start", "", "outlook.exe"])


if __name__ == "__main__":
    log(f"App started. Files are read from and saved to: {APP_DIR}")
    App().mainloop()