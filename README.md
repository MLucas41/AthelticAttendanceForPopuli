# Athletic Absence Emails

This app takes a team's travel dates, finds every class each athlete will miss, and writes one email to each affected professor in Outlook. It can also mark those classes as excused in Populi.

You don't need any technical knowledge to use it. This guide covers setting it up on your computer and using it for a trip.

---

## What you need

- A Windows computer
- **Classic Outlook**, installed and signed in to your work email. The app does not work with "new Outlook" or Outlook on the web.
- An internet connection
- The **Athletic Attendance** folder, from whoever maintains the app

---

## Setting it up (one time)

### 1. Put the folder somewhere permanent

Copy the **Athletic Attendance** folder to your **Documents** folder, or anywhere it won't get deleted. It should contain:

| Item | What it is |
|---|---|
| `AthleticAttendance.exe` | The app itself |
| `.env` | The app's Populi passwords. **Don't open, edit, or share this file.** |
| `RosterCSVs` folder | Every team's full roster |

Keep these three together in the same folder. The app looks for them next to itself.

> **The `.env` file works like a password.** Never email it or copy it anywhere else. If you think it has been shared, tell the app's maintainer so the keys can be replaced.

### 2. Make a desktop shortcut (optional)

Right-click `AthleticAttendance.exe` and choose **Send to → Desktop (create shortcut)**.

### 3. Open it the first time

Double-click `AthleticAttendance.exe`. The window may take a few seconds to appear.

**If Windows shows "Windows protected your PC":** this appears because the app isn't from a big software company, not because something is wrong. Click **More info**, then **Run anyway**. You only have to do this once.

**If your antivirus blocks or deletes the app,** contact IT and show them this guide.

---

## Using it for a trip

### Step 1: Load the trip

Use **one** of these:

**From the trip request form (usual way)**
1. In Microsoft Forms, open the trip request form, go to **Responses**, and click **Open results in Excel**. Save the `.xlsx` file.
2. In the app, click **Browse...** and pick that file.
3. Each response in the file appears in the drop-down list, and the newest one is picked for you. Choose the trip you want.
4. Check the line underneath: it shows how many players are traveling and the dates.

The form only asks for dates, not times, so the app treats the trip as **whole days**: every class on the leaving day and the returning day counts as missed.

**By hand** (when there's no form response)
1. Click **Clear** if a file is loaded.
2. Pick the **Team**. Everyone on that team's full roster is included.
3. Type when they **leave** and **return**, as year-month-day and 24-hour time. For example, `2026-10-23 13:00` means October 23, 2026 at 1:00 PM.

### Step 2: Click "Generate drafts"

The app looks up each player's class schedule in Populi. A progress bar shows how far along it is. The first run of the day takes longer; later runs are faster because the app remembers what it already looked up.

If the trip is longer than **7 days**, the app asks you to confirm the dates first, since a long range is usually a typing mistake.

### Step 3: Review

- The list on the left has **one email per professor**. Click one to read it on the right.
- **[NO EMAIL]** means Populi has no email address for that professor. Those emails are skipped, so contact those professors yourself.
- **View players** lists each traveling player and the classes they'll miss. Click a player for details. Courses under **"No meeting time listed (check manually)"** have no set class time in Populi, so the app can't tell whether the trip conflicts with them. Check those yourself.
- **Open selected in mail app** opens the selected email in Outlook so you can edit it before sending.

Chapel is never included in the emails, because everyone takes it.

### Step 4: Finish

In the **Finish** box at the bottom right:

1. **Update attendance in Populi (sandbox) first.** *This is still being tested:* it only changes Populi's test copy, not real attendance records. Leave it unchecked unless you've been asked to test it (see [Updating attendance](#updating-attendance-in-testing) below).
2. **Emails:** pick one:
   - **Create drafts only** (recommended): saves the emails in your Outlook **Drafts** folder so you can look them over and send them yourself.
   - **Send to Luke (test)**: sends every email to the app's developer instead of the professors. For testing only.
   - **Send to professors**: sends the emails to professors right away.
3. Click the button below them. Its label always says exactly what it will do. You'll be asked to confirm first.

If you chose **Create drafts only**, open Outlook, go to **Drafts**, read through the emails, and send them.

---

## Updating attendance (in testing)

When **Update attendance in Populi (sandbox) first** is checked, a window opens before the emails are made. It lists every class session the athletes miss:

| Color | Result | Meaning |
|---|---|---|
| White | **Planned** | Will be marked excused when you click the button |
| Green | **Already excused** | Already excused in Populi; nothing to do |
| Green | **Confirmed** | Marked excused, and the app checked that Populi saved it |
| Yellow | **Check manually** | The class schedule says there's class, but Populi has no session that day. Check with the professor. |
| Orange | **Not confirmed** | The app sent the change, but Populi didn't save it. Fix it by hand in Populi. |
| Red | **Failed** | Something went wrong. Click the row to read why. |
| Grey | **Skipped** | The student isn't enrolled in that course |

Click any row to see its full details in the box under the table.

1. Look over the list. **Nothing has changed yet.**
2. Click **Mark _N_ session(s) excused in Populi** and confirm.
3. When it finishes, click **Export report...** to save a spreadsheet of what was done (optional).
4. Click **Continue to emails** to go on to Step 4's email option.

---

## Once a semester: refresh team rosters

The **full** team rosters (used when you enter a trip by hand) only change when teams change. At the start of each semester, choose **Tools → Refresh team rosters (once a semester)...** from the menu at the top of the window. It takes under a minute and shows which teams were updated.

You don't need to do this for trips loaded from the form, because the form already lists who is traveling.

---

## If something goes wrong

| What you see | What to do |
|---|---|
| "Windows protected your PC" | Click **More info**, then **Run anyway**. |
| The app won't open, or vanishes | Make sure `.env` and `RosterCSVs` are in the same folder as the app. Contact IT if antivirus removed it. |
| An error mentioning **401** or **403** | The Populi passwords in `.env` are wrong or expired. Contact the app's maintainer. |
| **Outlook error** | Open classic Outlook, make sure you're signed in, and try again. |
| The progress bar stops moving for several minutes | Check your internet connection. If it's still stuck, close the app and try again. |
| A team is missing from the Team list | Use **Tools → Refresh team rosters**. |

**Getting help:** each time it runs, the app writes a file called `AthleticAttendance.log` in its folder, describing every step it took. If something goes wrong, send that file to the app's maintainer along with what you were doing.

---

## Protecting student information

This app handles student names and class schedules, which are protected by FERPA.

- Keep exported reports and `AthleticAttendance.log` on your work computer, and share them only with staff who need them.
- Never share the `.env` file.
- Delete old trip spreadsheets and reports when you no longer need them.

---

*Developed by Luke Mertlich, Corban University. If you maintain or build the app, see [BUILDING.md](BUILDING.md).*
