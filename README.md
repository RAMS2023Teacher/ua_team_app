# Unified Arts team app

One web app for the team, sitting on top of a Google Sheet.

- **Meetings.** A small calendar of team meetings. Add one, or a run of every-other-Monday meetings in one go.
  Everyone gets a reminder email with the agenda and their own open tasks.
  They can also go on everyone's Google Calendar as invites.
- **Meeting notes.** Each meeting has a page: who was there, goals, team leader notes, an agenda you tick off,
  minutes, and what to carry to next time. One button emails the notes to the team.
- **Tasks.** Action items from a meeting (or on their own), assigned to one person, several, or everyone.
  People tick off their own part. Reminder emails go to whoever still has something open, and the team leader
  gets a summary.
- **Student concerns.** A teacher raises a concern privately to the team leader. The team leader can draft an
  email to the right counselor or administrator from it, then open it in Gmail to check and send.
- **Student of the Week / Month.** Everything from the earlier app, unchanged.
- **Documents.** Pinned links, plus a searchable list of what is in the team's shared Drive folder.

The Google Sheet stays the source of truth, so anything can still be fixed by hand.

## Files

| File | What it is |
| --- | --- |
| `Code.gs` | The shared core (sign-in, settings, the morning timer) and Student of the Week / Month. |
| `Team.gs` | Meetings, notes, tasks, student concerns, contacts, documents, and their emails. |
| `Index.html` | The page everyone sees. |
| `appsscript.json` | Optional project settings (time zone, permissions). |
| `test/` | Checks that run on a computer with Node: `node --test test/*.test.js`. `node test/preview.js` runs the whole app locally with made-up data. |

## Setting it up (about 15 minutes, once)

Install it in the **same Google Sheet the Student of the Week app already lives in**. The team list, settings and
the web app link all carry over. (It also works in a brand-new sheet; the Student of the Week section simply
stays hidden until that sheet has `SOTW` / `SOTM` tabs.)

1. Open the sheet. Choose **Extensions → Apps Script**.
2. Replace what is in `Code.gs` with this repo's `Code.gs`.
3. Click **+ → Script**, name it `Team`, and paste in this repo's `Team.gs`.
4. Open `Index.html` (or **+ → HTML**, named `Index`, if it is not there) and replace it with this repo's `Index.html`.
5. Save. In the function dropdown pick **setup** and click **Run**. Google asks for permission again, because
   the app now also reads the shared Drive folder and can add meetings to your calendar. Setup:
   - adds **Meetings**, **Tasks**, **Contacts** and **Links** tabs;
   - creates a separate spreadsheet called **Unified Arts student concerns (private)** in your own Drive;
   - leaves every existing tab and setting alone. No emails are switched on.
6. **Deploy → Manage deployments → Edit → New version → Deploy**, so the existing link serves the new app.
   (First time ever: **Deploy → New deployment → Web app**, *Execute as* **Me**, *Who has access* **Anyone within
   your school's domain**.)
7. Open the app and go to **Admin**:
   - under **Settings**, paste the **Shared Drive folder link** and the **Earlier meeting notes link**, and check
     the **App link** and usual meeting room;
   - add the **counselors and administrators** with their email addresses and grades;
   - check everyone on the **Team** list has an email, and add their subject;
   - click **Send me a test email**;
   - when you are happy, tick **Meeting reminders** and **Task reminders** and save.
8. On the **Meetings** page click **Add a run of meetings**, pick the first Monday, and untick any holidays.

After changing the code later, use **Deploy → Manage deployments → Edit → New version** so the same link keeps working.

## Who can see what

- Only people on the **Teachers** tab with *Can open the app* ticked can open the app.
- **Team leaders** (role `Admin` on the Teachers tab) can schedule meetings, edit notes, assign tasks, manage
  contacts and links, and see every student concern. Everyone else can read notes, add agenda items to an
  upcoming meeting, tick off their own tasks and raise concerns.
- A teacher sees only the **student concerns** they raised themselves, plus any note the team leader writes back.

### Where student concerns are kept

Not in the team sheet. Anyone the team sheet is shared with could read them there, so setup creates a separate
spreadsheet that belongs only to the person who installed the app. **Do not share that spreadsheet.** The link to
it is at the bottom of the Admin page.

The emails the app sends about a concern ("Ana raised a concern", "there is an update") never contain the
student's name or any details, only a link back to the app. The one email that does name the student is the one
you write to a counselor, and that opens in your own Gmail for you to check and send. Its subject line uses
initials.

The form is for concerns that can wait for a conversation. It says so at the top: anything about a student's
safety goes to a counselor or administrator in person, straight away.

## When emails go out

The check runs every morning around 7. Each kind has its own switch on the Admin page.

- **Meeting reminders**: to everyone, 3 days before (the Friday before a Monday meeting) and that morning. Includes
  the agenda so far, anything carried over from last time, and that person's open tasks.
- **Task reminders**: one email a day at most, only to people with something open, and only when a task is new,
  2 days from due, due today, or overdue (the day after, then each Monday). The team leader gets a summary of
  everything open on Mondays and whenever something goes overdue.
- **Student of the Week / Month**: as before. 5 days before and the morning it is due (7 and 0 for the month),
  plus the coordinator summary.

The day counts are editable under Settings. From a meeting's page the team leader can also **Email a reminder
now**, **Email the notes**, or cancel the meeting and tell everyone. From a task: **Email a reminder**.

## Google Calendar

Tick **Put meetings on Google Calendar** on the Admin page and save. Every meeting from today on is added to your
calendar with everyone on the team invited, so Google sends them the invite. After that, adding, moving,
cancelling or deleting a meeting in the app does the same to the calendar event, and a person added to the team
is invited the next time you save settings. The first time, Google asks you to approve calendar access: run
**setup** again from the Apps Script editor to get that prompt.

If you edit the event in Google Calendar itself, the app does not see the change; change the meeting in the app.

## Writing notes

Notes are plain text with a few shortcuts, so they stay readable in the sheet too.

- Start a line with `- ` for a bullet. Two spaces in front indents it.
- `**bold**` makes bold. `# ` at the start of a line makes a heading.
- Paste links as they are, or write `[the plan](https://…)`.
- On the notes page, the team leader ticks agenda items off as they are covered.

Anything written under **For next meeting** shows up on the next meeting's page and in its reminder email, with a
button to add it to that agenda.

## Editing the sheet by hand

- **Meetings**: one row each. A row typed straight in (date, start, end, location) is picked up and given an ID.
  Put `Cancelled` in Status to cancel.
- **Tasks**: `Assigned to` is names separated by commas, exactly as on the Teachers tab, or `Everyone`.
  `Done by` is who has finished. `Status` is `Done` once everyone has.
- **Contacts** and **Links**: one row each.
- **SOTW / SOTM, Students, Past Nominees**: as before. See the notes in the app's Admin page.

## Student of the Week and Month

Unchanged from the earlier app: reminder emails with a button straight to the pick, a warning when a student has
already been chosen, the tap-to-draft write-up, the pre-filled weekly Google Form (**Collect & submit** tab), and
**Add to school sheet** for the monthly pick. The form template and school sheet link are under
**Admin → Settings**.

To pre-fill the weekly form: open the form, **⋮ → Get pre-filled link**, answer with the exact words `STUDENT`,
`WRITEUP`, `TEACHER` (and `GRADE`, or pick the **6th grade** option), click **Get link**, and paste it into
**SOTW form pre-filled template**.

## Privacy

The sheets and everything in them stay in your Google account. This repository is public and holds code only:
no student names, no staff names or addresses, no links to school documents. Those all live in the sheet's
Settings, Teachers and Contacts tabs. Do not commit spreadsheets (`.gitignore` blocks `.xlsx` and `.csv`).
