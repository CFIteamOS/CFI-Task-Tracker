# MoM Task Tracker

Replaces the old Sheet + reply-parsing MoM tracker with a web checklist.
MoM emails still get `@Name`-tagged action items; Apps Script parses them into
a Google Sheet, then each owner gets **one permanent link** to a checklist they
can update themselves. You get a password-gated admin dashboard.

## How it works

1. `scanMoMEmails` scans for MoM emails and parses their `[Actions]` section,
   writing new tasks to the `Tracker` sheet. Each bullet line looks like:
   ```
   [Actions]

   - [Category] Task text @Full Name @Another Person
   ```
   Any leading `[Category]` tag is left as plain text at the start of the
   task (nothing is parsed out of it). Tagging multiple people on one line
   creates a separate copy of that task on each of their checklists. Works
   with a plainly typed `@Name`, Gmail's auto-inserted contact chip
   (`@Full Name <email@x.com>`), or a raw email address typed as the tag
   (`@person@domain.com` is read as one tag, not split at the embedded `@`) —
   `resolveOwner_` matches an email-shaped tag against the Owners sheet's
   Email column too, not just Name. A tag that starts with a digit (e.g.
   `@99` used as informal price shorthand, not a real mention) is ignored
   rather than logged to Unmatched as a fake person.
   By default it searches your own Sent Mail (`in:sent subject:MoM`). If MoM
   emails instead arrive in your mailbox from a separate address (e.g. an
   automated `updates@yourcompany.com`), set that with `setMomSender` (see
   setup below) and it'll search `from:that-address subject:MoM` instead.
2. `notifyOwners` emails each owner the same day they get a task (controlled
   by `NOTIFY_DELAY_DAYS`, default 0 — raise it if you'd rather batch up
   same-day MoM edits before emailing). The **first** task an owner ever gets
   triggers a welcome email with their permanent checklist link. Any task
   after that — from a new MoM, an admin assignment, or a reassignment —
   triggers a shorter "New tasks have been added!" nudge instead, listing
   just the new items, since they already have their link. It also backfills:
   anyone who already has tasks on file but was never actually welcomed (e.g.
   rows brought in by the legacy migration) gets caught and emailed their
   link on the next run, using their full current task list. Since Apps
   Script triggers aren't real-time, run this trigger frequently (e.g. every
   hour) if same-day/near-instant delivery matters.

   You can also trigger this manually, for specific people, straight from the
   Google Sheet: a **Task Tracker** menu appears in the Sheet's menu bar
   (added automatically whenever you open it) with a **Send welcome
   email...** item. It opens a dialog listing everyone in the `Owners`
   sheet — tick whoever you want (or "Select all") and it emails each of
   them their permanent link plus their current task list immediately,
   regardless of whether they were auto-welcomed already. Handy right after
   a bulk migration, or if someone lost their original email.

   **One-click "Mark done".** In every email (welcome, new tasks, weekly
   reminder) each task has its own *Mark done* link. It opens
   `site/done.html`, which marks that one task done, says how many other items
   are open, and offers **Undo** (restores the exact previous status). The
   update is made by the page's own JavaScript rather than by the link, so a
   mail scanner that merely fetches the link — Outlook Safe Links and the like
   — can't mark tasks done by accident. The plain-text fallback of each email
   has no such links; only the HTML part does.
3. Owners open their link, check tasks off or mark them In Progress / Blocked /
   Revised Timeline — this calls the Apps Script Web App directly and updates
   the Sheet live. Opening the checklist (or a Mark-done link) stamps a
   `LastSeen` column on the `Owners` sheet — at most once per 10 minutes per
   person — which is what lets the adoption report tell "never opened it" from
   "opened it and went quiet".
4. `sendReminders` runs every 7 days and nags anyone not Done/Blocked (honoring
   revised timelines), linking to the same permanent checklist.
5. You open `admin.html`, enter your password, and see every owner's status in
   one table, filterable by all / not-done / blocked / revised timeline, plus
   an overall completion bar. From here you can:
   - Assign a new task to one or several existing owners at once (pick from
     the multi-select owner list) — creates one copy per person, each
     appearing on their checklist immediately and flowing through the same
     notification/reminder logic as MoM-parsed tasks.
   - Edit or delete any existing task (click Edit on a row to load it into
     the same form, restricted to a single owner while editing; changing the
     owner re-flags it as unnotified so they get
     a heads-up about the reassignment).
   - View (but not add or delete) comments on any task. The Comments column
     shows just the latest comment plus how long ago it landed (no author
     name), and any task with a comment added since your last visit to the
     dashboard gets a "New" badge, a highlighted row, and is counted in a
     banner + a "New comments" filter pill — tracked per browser (via
     localStorage), not per person, since there's no separate login per
     admin.
   - See who's actually using it: **Task Tracker → Build adoption report** in
     the Sheet writes an `Adoption` tab, one row per person who has tasks,
     worst first — *Never opened* (invited, link never opened), *Gone quiet*
     (last opened over 14 days ago), *Active*, or *Not invited yet* (no welcome
     sent or Pilot not ticked) — with their open/done/blocked counts and the
     most reminders any one task has had. Opens are only recorded from the day
     tracking went live (the tab says which), so "Never opened" means not
     since then. Tasks are matched to people by email, not name, so older
     tasks filed under a different name still count. It only rewrites its own
     tab.
6. Owners can also add their own tasks from their checklist page (no owner
   picker needed — it's always added under them), and their checklist page
   shows their own completion progress bar. They can leave comments on any of
   their own tasks — a running, timestamped log, not a single overwritable
   note — using **bold** text (a Bold button wraps the selection, or type
   `**like this**` yourself) and real line breaks (the comment box is a
   textarea, so Enter just makes a new line). They can also delete their own
   comments. Only the task's owner can add or delete a comment; the admin
   dashboard can view but not add or delete one. The full log lives in the
   `Comments` sheet (each row has its own `CommentID`); the `Tracker` sheet's
   own `Comments` column is just a synced plain-text summary for at-a-glance
   reading — feel free to drag that column next to `Task` (or anywhere else)
   in the Sheet UI, every function looks columns up by name, not position.
   On both the owner checklist and the admin table, tasks are sorted with
   anything still in play first, `Done` below that, and `Blocked` at the very
   bottom (since a blocked task needs the least day-to-day attention right
   now).

## Branding

Both pages look for `site/curefoods-logo.png` and show it in the header; if
that file doesn't exist yet, the header just shows the "Task Tracker" text on
its own (no broken image icon). Drop a PNG or SVG named exactly
`curefoods-logo.png` into the `site/` folder (GitHub web UI: Add file →
Upload files) and it'll pick it up automatically — no code change needed. If
you use an SVG instead, update the `src="curefoods-logo.png"` references in
`index.html`/`admin.html` to match the filename.

## Running a pilot with a subset of people

The Owners sheet has a **Pilot** checkbox column. While anyone's box is
unchecked, `notifyOwners` and `sendReminders` silently skip them — no welcome
email, no nudge, no reminder — even though `scanMoMEmails` keeps filing their
tasks as normal in the background. Nothing is lost or needs re-doing later:
check their box whenever you're ready to include them, and the next
automatic run picks up wherever they'd have been.

To start a pilot: check the box for your chosen 5-10 people, then use the
Sheet's **Task Tracker → Send welcome email...** menu to welcome exactly
them right away (that manual path always ignores the Pilot flag — it's an
explicit pick, not the automatic path). Everyone else's data stays exactly as
it is, untouched, ready to switch on whenever you widen the rollout.

If you're adding the Pilot column to a sheet that already existed before this
feature, run `setupPilotCheckboxes()` once from the Apps Script editor so the
column renders as real clickable checkboxes instead of blank/TRUE-FALSE text.

## Updating straight from the email

Every task in every email shows its `[ID]` and three buttons: **Done**,
**In progress** and **Blocked**. One tap opens a small confirmation page that
makes the change (with an Undo), no login or checklist needed. The update is
done by the page's own JavaScript, so mail scanners that just fetch links
can't change anything by accident. The checklist's status dropdown now also
includes **Done**.

## Teams (e.g. Krispy Kreme)

The **Teams** sheet has one row per team: `Team` and `Tags`. A task belongs
to a team when its leading bracket tag matches, e.g. `[KK] Open 3 kiosks` or
`[Krispy Kreme] ...` for `KK | KK, Krispy Kreme`. This is how MoM tasks are
already written, so nothing needs migrating. A starter KK row is created the
first time the sheet appears; edit it freely.

To put someone on a team, type the team name in their **Teams** cell in the
Owners sheet (comma-separated for more than one). They get a tab for it on
their checklist where they can see every task of the team, add a task for any
member, and reassign a team task to another member. The new owner gets the
usual "New tasks have been added!" email. All of it is checked on the server:
non-members can't read or change a team's tasks even with a crafted request.

Teams can follow the OKR sheet: **Task Tracker → Add teams from the OKR sheet...**
lists the brands and functions found there (Frozen Bottle → FB, Sharief Bhai → SB,
Finance, Expansion, Quality, ...), skips ones you already have, and adds them to
the Teams sheet after you confirm. It never changes who is on a team. A person
can be on any number of teams (comma-separated in their Teams cell).

**Task Tracker → Fill teams from OKRs...** fills the Teams cell of people who have
none yet, from the brands and functions of the OKRs they own in the latest
quarter (matched by email via the master list). It shows a preview, asks first,
and never overwrites a Teams cell that already has a value.

## Weekly team digest

Every Monday ~9:30am each member of a team gets one email with everything
still open on their team, grouped by person (their own tasks first, with the
Done / In progress / Blocked buttons). Someone on two teams gets one email with
a section per team. Only invited (Pilot) members receive it, never on a
weekend. **Task Tracker → Preview team digest (to me only)** shows it first.

## Organization tab (everyone, read-only)

Shows **ideas floated in meetings**, filterable by brand, with the decisions and
slide changes from recent MoMs underneath. Ideas are not in the MoM emails, so
they live in the *Ideas* sheet (Date | Meeting | Brand | Idea | Context; blank
Brand means company-wide) and can be typed or pasted in. Decisions and slide
changes are saved by the mail scan into the *MoM Notes* sheet. The tab shows no
totals and nobody's task lists.

## OKRs tab (read-only)

People with **AssessPilot** ticked (Owners sheet) get an **OKRs** tab showing, for every quarter in the workbook
(newest first, with a picker to narrow it), the OKRs they own (**My OKRs**) and
the other OKRs of the specific brands those belong to. Company-wide, "All
brands" and "Others" OKRs show only for their owners. It reads the
`OKR Master Sheet` tab of the PMS OKR workbook live; nothing is copied. People
are matched to Owner columns by their email through the workbook's Master
Employee List (falling back to their tracker name), so a spelling difference
between the two doesn't hide their OKRs. To switch it on: **Task Tracker → Set
OKR workbook...** and paste the link (the ID is stored as a Script property).

## OKR assessment

1. **Task Tracker → Add people from the master list to Owners** (once) gives
   everyone in the cycle a checklist link. They are not invited: tick Pilot
   when you want them to get emails.
2. **Task Tracker → Open assessment...** and pick the quarter. It creates an
   **AssessPilot** checkbox column in Owners. Only people with it ticked see an
   **Assessment** tab (managers with ticked reports also get **Team
   assessment**); everyone else sees nothing. Nobody is emailed when you open it.
3. The employee writes achievements for each of their OKRs (and may give a
   1-5 self rating), saves drafts, then submits. Their manager is emailed.
4. The manager (from the Master Employee List) opens each direct report,
   reads the submitted self-assessment, rates each OKR 1-5 with an optional
   comment, gives an overall 1-5, and submits. That sends it to the employee
   by email; they can read and print it. Drafts stay private on both sides.
5. **Task Tracker → Build assessment report** writes the *Assessment Report*
   (one row per person per OKR) and *Assessment Progress* (per manager)
   sheets. **Close assessment** stops further edits; everything stays.

Everything is enforced on the server: employees see only their own
assessment, managers only their direct reports, and people with
"To be included in the cycle?" = No are left out. Data lives in the
*Assessments* sheet (one row per person per quarter).

## PWS requests

A **PWS** tab on every checklist lets people add the PWS they want. Requests go to the **PWS** sheet and you get an
email for each. On the last working day of each month `sendMonthEndPrompt`
emails every invited person the tasks they finished this month and the ones
still open (with Mark-done links) and asks whether they want any PWS. The
sheet menu has **Preview month-end email (to me only)** to see it first.

## "What got done" draft

**Task Tracker → Draft "What got done" email...** saves a Gmail draft to you
(nothing is sent), grouped by team/brand tag: completed tasks with owner and
their comments, then progress notes on open tasks that got comments. A weekly
trigger (Fridays ~3pm) drafts the last 7 days automatically. `DoneAt` in the
Tracker records when each task was completed.

## Weekends and reminder spacing

Reminders never go out on a Saturday or Sunday. `sendReminders` runs every
day at ~9am and reminds each person only once enough **working days** have
passed since their last reminder (Owners → `LastReminded`). The default is 5
working days (one working week). To change it, add a Script property
`REMINDER_EVERY_WORKING_DAYS` (1 = every working day, 7 = seven working
days). The month-end email only ever goes out on a working day.

After deploying this update, run `setupAutomationTriggers()` once from the
editor: it replaces the old 7-day reminder trigger with the daily one and adds
the month-end and weekly-draft triggers. Re-running it is safe.

## One-time setup

### 1. Apps Script project
This can be either a standalone Apps Script project (script.google.com → New
Project) or one bound to a Sheet (Sheet → Extensions → Apps Script) — either
works, since the script is told which Sheet to use by ID rather than relying
on a container binding.

1. Create (or reuse) a Google Sheet to act as the database. Copy its ID out of
   the URL: `https://docs.google.com/spreadsheets/d/`**`THIS_PART`**`/edit`.
2. In the Apps Script editor, delete the default `Code.gs` content and paste in
   [`apps-script/Code.gs`](apps-script/Code.gs). Also update the manifest
   (Project Settings → "Show appsscript.json") with
   [`apps-script/appsscript.json`](apps-script/appsscript.json). Then add a
   new HTML file (File → New → HTML) named exactly `WelcomeDialog`, and paste
   in [`apps-script/WelcomeDialog.html`](apps-script/WelcomeDialog.html) — this
   is the dialog behind the Sheet's "Send welcome email" menu button (see
   step 2 above).
   **Note:** the "Task Tracker" menu only appears automatically if this is a
   Sheet-bound script (Sheet → Extensions → Apps Script), since `onOpen` is a
   simple trigger and those only auto-fire for bound scripts. If you're using
   a standalone project instead, you can still open the dialog by running
   `showWelcomeDialog` from the Apps Script editor directly.
3. Apps Script's Run button always calls a function with zero arguments, so
   you can't run `setSpreadsheetId('...')` directly. Instead, find the `setup`
   function near the top of the file and fill in its placeholder strings:
   your Sheet ID, a password of your choosing, and (only if MoM emails arrive
   from a separate address rather than your own Sent Mail) that sender's
   email in `setMomSender`. Leave `setMomSender`'s placeholder untouched to
   keep searching your own Sent Mail instead. Then select `setup` in the
   function dropdown and click Run once. This also runs `initializeSheets`
   (creates the `Tracker`, `Owners`, `Unmatched` sheets with headers) and
   `setAdminPassword` (stores it in Script Properties — never written to the
   Sheet or the public repo). Authorize the requested Gmail/Sheets scopes when
   prompted.
4. Open the **Owners** sheet and pre-fill `Name` + `Email` for everyone you
   might tag with `@Name` in a MoM. If `scanMoMEmails` sees a tag it can't
   match to a name here, it logs it to the `Unmatched` sheet instead of
   guessing — and emails you (once per item, naming the tag) so a missing
   person is noticed straight away. Once you've added them (Name, Email, Pilot
   ticked), run **Task Tracker → Push unmatched tasks to Tracker** in the
   Sheet: it moves every Unmatched task whose tag now matches someone into the
   Tracker and leaves everything still unmatched exactly as it was. It only
   ever runs when you click it. The moved tasks start unnotified, so the owner
   is emailed on the next notification run (or when you send their welcome
   email from the same menu).
5. Deploy → New deployment → type **Web app**. Execute as **Me**, who has
   access **Anyone**. Copy the deployment URL (ends in `/exec`).
6. Once you know your GitHub Pages URL (step 3 below), find the `setupSiteUrl`
   function, replace its placeholder with that URL, select `setupSiteUrl` in
   the dropdown, and click Run once — this is what gets embedded in the
   emailed links.
7. Triggers (clock icon in the left sidebar) → add three time-driven triggers:
   - `scanMoMEmails` — e.g. every hour, or every few hours.
   - `notifyOwners` — every hour (or as often as `scanMoMEmails`), shortly
     after it, so welcome/new-task emails go out same-day.
   - `sendReminders` — every 7 days.

### 2. Static site
1. Edit [`site/config.js`](site/config.js) and set `API_URL` to the Web App
   URL from step 1.5.

### 3. GitHub Pages
1. Push this whole project to a GitHub repo (public, unless you have GitHub
   Pro/Enterprise for private Pages) — GitHub Pages' branch-deploy source can
   only be `/(root)` or `/docs`, not an arbitrary folder like `/site`, so we
   serve the whole repo from root rather than moving `site/` around.
2. Repo Settings → Pages → Source: **Deploy from a branch** → Branch **main**,
   folder **`/ (root)`** → Save.
3. Your owner checklist lives at `https://<you>.github.io/<repo>/site/index.html`
   and the admin dashboard at `https://<you>.github.io/<repo>/site/admin.html`
   (note the `/site/` segment, since Pages is serving the repo root).
4. Go back to step 1.6 and run `setupSiteUrl` with
   `https://<you>.github.io/<repo>/site/` (the base, so the emailed link
   becomes `.../site/index.html?token=...`).

## Migrating from an older tracker

[`apps-script/migrate-legacy-tracker.gs`](apps-script/migrate-legacy-tracker.gs)
is a one-time utility for bringing tasks over from a prior Sheet-based
tracker. It's a separate file, not part of the regular scan/notify/remind
flow — paste it into the same Apps Script project, run
`migrateLegacyTracker()` once, then `sendWelcomeToMigratedOwners()` once, and
you can delete the file afterward. See the comment at the top of that file
for exactly what it does and how it avoids duplicating anything the live
system has already picked up on its own.

## Notes on security
- Per-owner tokens and the admin password are the only real secrets. Neither
  lives in the repo — tokens live in the `Owners` sheet, the admin password in
  Script Properties. `config.js`'s Web App URL is meant to be public; it's the
  API endpoint the site calls.
- The Web App runs "execute as Me," so it has your Gmail/Sheets permissions —
  don't share the deployment URL as if it were secret in itself, but there's
  no reason to publicize it either.
- Reads use GET, writes use POST with a `text/plain` body — this avoids CORS
  preflight requests, which Apps Script Web Apps can't handle (no `doOptions`).
- Concurrent checklist updates are serialized with `LockService` to avoid two
  people's edits clobbering each other in the Sheet.


## Goals tab

Sales against target by brand and quarter. Each brand opens into its cities: sales, the tasks and ideas that name the city, and issues found (behind target, sales falling, blocked, stale or ownerless tasks). City targets go in the Target column of the city rows. Visible only to people ticked in the Owners "GoalsView" column.

1. Task Tracker menu > Set up Goals tab, then tick GoalsView.
2. Import the goals CSV into the "Goals" sheet (columns Brand, City, Month, Target, Actual, AsOf; amounts in Rs lakh). Never commit the data: this repo is public.
