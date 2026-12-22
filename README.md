# DennisDo

A private To Do replacement. Installs as an app on iPhone, Android, Mac and Windows from one codebase. It has no backend. Your data lives on each device and syncs through a hidden file in **your own Google Drive**.

## What it does

| You asked for | How it works |
|---|---|
| Runs on phone, tablet, computer | Installable PWA: opens in its own window, works offline |
| Sync across devices, private | One JSON file in Drive's hidden *appDataFolder* (only this app can see it). Merges per task, so offline edits on two devices combine instead of overwriting |
| Notification reminders | In-app alerts while open/backgrounded, plus **Google Calendar mirror**: each reminder becomes a calendar event with a popup alert, delivered by the Google Calendar app even when DennisDo is closed |
| Add tasks from M365 email/calendar | **✉ button**: paste an Outlook email or invite (or drop an `.ics`). It extracts subject, time, attendees, Teams link, agenda, and proposes action items as tasks. Android/desktop also get **Share → DennisDo** |
| Prep for meetings/tasks | **Prep brief** on every task: when/where/join link, attendees, agenda, a prep checklist (editable template), related open tasks, and notes from earlier occurrences of the same meeting |
| Mass task creation | **＋≡ button**, or just paste several lines into the quick-add box |
| Dashboard | Home screen: overdue/today/week/done tiles, next meeting with countdown, focus list, work/personal colour stripe on every task (colours in Settings, set by each list's Weekly-report box), needs-scheduling list (open tasks with no due date, with Today / Tomorrow / date-picker buttons; "See all" opens the full list), coming up, list progress, 14-day completion chart |

## Quick-add language

`Send report fri 3pm #work !! @finance`

- Dates: `today`, `tomorrow`, `fri`, `next week`, `in 2 weeks`, `12/15`, `Jan 5`, `2026-12-31`, `eow`, `eom`
- Times: `3pm`, `3:30pm`, `15:00`, `noon`
- Repeat: `every day`, `every weekday`, `every week`, `every monday`, `every month`
- `#list` (created if new), `@tag`, priority `!` `!!` `!!!` or `p1`/`p2`/`p3`
- Start the box with `?` to search.

## Setup (once)

### 1. Host the files (free, static, no server logic)
A PWA must be served over https once so devices can install it. Easiest: **GitHub Pages**.
1. Create a GitHub repo, upload this folder's files (everything except `test-parse.js` and this README, if you like), enable Settings → Pages → deploy from `main`.
2. Your URL will be `https://<you>.github.io/<repo>/`. The page contains no personal data; your tasks stay on your devices and in your Drive.

(Alternatives: Netlify Drop, Cloudflare Pages, or any static host.)

### 2. Install on each device
- **iPhone/iPad**: open the URL in Safari → Share → *Add to Home Screen*.
- **Android**: Chrome → ⋮ → *Install app*.
- **Mac/Windows**: Chrome/Edge → install icon in the address bar.

### 3. Google sync + calendar reminders
In-app **Settings & sync** has the step-by-step. In short: Google Cloud Console → new project → enable *Drive API* and *Calendar API* → OAuth consent screen (External, add yourself as a test user) → OAuth client ID (Web) with your site URL as an authorized JavaScript origin. Paste the Client ID in the app on each device and press **Connect Google**.

## Honest limits

- **Reminders when the app is fully closed** rely on the Google Calendar mirror. A static web app cannot receive true background push without a server. The Google Calendar app must be installed and signed in on each phone.
- **iPhone**: notifications from the app itself require iOS 16.4+ and the app added to the Home Screen. The Calendar mirror works regardless.
- **Share → DennisDo** isn't offered by iOS for PWAs. On iPhone use copy → ✉ → Paste.
- **Microsoft 365 is paste/import only** (your choice, to avoid IT consent). A Graph sign-in could be added later if your tenant allows app registrations.
- Test-user mode on Google OAuth makes sign-in tokens expire after 7 days; the app asks you to tap *Reconnect*. Publishing the OAuth app to "In production" (no review needed for personal use with sensitive scopes under 100 users, but Google shows an "unverified" warning) removes this.
- Meeting prep is rules-based (no AI), as requested.

## Files
`index.html` `style.css` `app.js` (app) · `parse.js` (quick-add / email / ICS parsers, tested by `node test-parse.js`) · `sw.js` (offline + notification clicks) · `manifest.webmanifest` + icons.

Backups: Settings → *Export JSON backup*.

## Google Tasks sync (optional, two-way)

Settings → **Google Tasks · two-way sync**. Lists ↔ Google task lists, tasks ↔ tasks, steps ↔ subtasks.

One-time setup in your Google project: enable the **Google Tasks API**, and add the scope `https://www.googleapis.com/auth/tasks` to the OAuth consent screen. Then turn the switch on in each device's Settings and approve the extra permission.

- Syncs: title, notes, due date, done/not done, steps, list.
- Stays in this app only: due time, reminders, repeat, priority, star, tags, My Day (Google Tasks has no fields for them).
- Newest edit wins if both sides changed; deleting on one side deletes on the other. If more than ~40% of linked tasks vanish from Google at once, they are kept here and a warning is shown.
- Only open tasks and tasks finished in the last 30 days are sent/imported. The "Getting started" tips are not sent.
- The local list "Tasks" is matched to Google's "My Tasks". Tasks moved to another list in Google's app are re-created here without local-only fields.

## Other calendars in the app (read-only import)

Settings → **Google Calendar · show my other calendars**. Tick the calendars to show (main, Purdue, shared…). Each becomes a list; events appear in **Meetings**, the Next meeting card and the dashboard, with join links. Google is the source of truth; nothing is written back. Window: last 7 days to next 60 days. Ended meetings auto-complete. Non-main calendars start excluded from the Weekly report (tick it per list).

Setup: add scope `https://www.googleapis.com/auth/calendar.calendarlist.readonly` on the OAuth consent screen, turn it on per device and approve the new permission.

## Appearance
Settings → Appearance: pick a style (Classic, Calm Paper, Graphite Focus, Bold Color, Editorial Ink, The Daily, The Times). The style syncs to all your devices through Google Drive. Light / dark / auto is per device (Auto follows the device); every style has both.

**Work and personal stripe.** Every task row, the meetings list and the task editor show a thin colour stripe on the left. A task is *Work* when its list is included in the Weekly report and *Personal* when that box is unticked on the list. The stripe is read-only; change the list's box to change it. Settings → Appearance → Work and personal colours sets the two colours (Reset restores orange and blue). The colours sync through Google Drive with the rest of your settings.

**Lists and completed.** The dashboard's Lists card and the Lists page group your lists into Work and Personal sections, each with its colour stripe. Inside a list, the Completed section is collapsed until you open it (it stays open or closed while the app is open). Coming up shows a Work or Personal colour dot beside every task.

**Settings sections.** Settings & sync is split into Personalization (name, appearance, colours, notifications, defaults), Cloud sync (Drive, Google Tasks, Google Calendar), Backup, and About. On a computer there is a section bar at the top; on a phone it is a short list you tap into, with a "‹ Settings" back link. The last section you used is remembered on each device, and the dashboard's sync card or the ☁ button jumps straight to Cloud sync. A small amber dot on Cloud sync means one of the services reported an error.

**Sidebar and list pickers.** The sidebar groups lists into Work and Personal with the same colour stripe as the dashboard card. List dropdowns (task editor, Smart add, bulk add) are grouped the same way with a coloured ● for Work and Personal. Google Calendar lists no longer appear as choices, and quick-adding while looking at a calendar list puts the new task in your first normal list instead. (On iPhone and some browsers the dots in an open dropdown may show in plain black.)

**Availability.** A new Availability page (next to Weekly report) shows your week as free and busy blocks and builds a message you can paste into email, Teams or Slack. Only times are used. Event titles, people and places never appear. It uses the calendar items DennisDo already has (imported Google calendars and meetings you shared, pasted or forwarded in). Declined events and events marked "show as free" are ignored, tentative ones count as busy. Use the ‹ Prev / Next › buttons to move between weeks. "Copy as text", "Copy as table" (keeps its look in email) and "Copy busy times instead" are on the page. Options: working hours, include weekends, buffer around meetings, smallest free block to offer, whether all-day events block the day, whether tasks with a time count as busy, and which calendars or lists count. The options sync with your other settings. Google calendar events now also remember your reply and "show as free", so existing calendar items refresh once on the next calendar sync. Calendar import only reaches about 60 days ahead.

**Availability time zone.** A "Show in" menu on the Availability page switches the grid and the copied text between Eastern, Central, Mountain and Pacific time. Your working hours stay in your own time zone (this device's), and the page converts them, so 8 AM to 5 PM Central shows as 9 AM to 6 PM Eastern or 6 AM to 3 PM Pacific. The copied heading names the zone. The choice syncs with your other settings.

**Availability only looks forward.** Days that are over are left out of the copied text and faded in the grid, and today starts at the next quarter hour. Once working hours end, today counts as over too. On a weekend (or Friday evening) the page opens on next week, and ‹ Prev stops at the current week.

**Scheduled tasks count as busy.** On the Availability page, open tasks that have both a date and a time now block that time (30 minutes by default, changeable in Options). Tasks with only a date, done tasks and anything outside your working hours are ignored, and you can untick any list in Options to leave its tasks out.

**Archive.** On the Completed page, "Archive all completed" moves finished tasks into the Archive (also in the sidebar and Lists page). Completed tasks older than 30 days move there automatically. Archived tasks are read-only and keep their list, colour, notes, steps, tags and dates. They stop syncing with Google Tasks and Google Calendar, and are backed up one way to a single Google Drive file (`dennisdo-archive.json`), with ☁ / ☁✓ showing whether each one is backed up. Locally the archive is one IndexedDB database, so search stays fast. Archived tasks still count in older Weekly reports, and Export / Import includes the archive.

**Weekly reports in the archive.** The Archive has two tabs: Completed tasks and Weekly reports. Once Friday is over (from Saturday 12:00 AM), the week's report is saved as plain text in the Weekly reports tab. It never changes afterwards, can be searched and copied, and is backed up to the same Google Drive file as the archive (☁ / ☁✓). Weeks with nothing completed and no meetings are skipped. If the app wasn't opened for a few days, it catches up on up to the last 4 weeks, so those older ones reflect the data as of the day it catches up. Export / Import includes the saved reports.

**Links from Google (Keep notes, email).** When Google Tasks attaches a link to a task (for example a Google Keep note, or the email it came from), DennisDo shows it as a small chip on the task row and as an "Open Keep note" / "Open Email" button in the task card, opening in a new tab. The links are read-only and come only from Google; they are not written back. Only http(s) links are shown. Archived tasks keep them.

**Unticking a calendar removes it.** In Settings → Google Calendar, unticking a calendar now removes its list and every item imported from it (after a confirmation). Items you already archived stay in the Archive, and nothing changes in Google Calendar. Ticking it again re-imports the events. Lists you unticked before this version are cleaned up on the next sync.

**List colour shades.** List dots (sidebar, Lists, dropdowns, headings) are now shades of your Work or Personal colour, so the colour tells you the type at a glance and each list still has its own tone. Shades follow the order of the lists in each group, and they change when you change the Work/Personal colours. Turn it off in Settings → Personalization ("Use shades of these colours for each list's dot") to go back to each list's own colour. The setting syncs.

**Sync status on phones, and reconnecting.** On a phone the sync status is a round cloud button next to search: green ring = synced, spinning = syncing, red with "!" = sync stopped (tap to reconnect); hold/tap shows the time. When you reopen the app it syncs on its own. The one-hour Google sign-in token is now kept on the device (cleared by Settings → Disconnect), so reopening within the hour needs no sign-in. After an hour, browsers don't allow a silent re-sign-in without a tap, so if the silent attempt is blocked the first tap anywhere in the app reconnects and syncs.

## Faster calendar (ICS) sync — optional

Google Calendar refreshes subscribed ICS/iCal feeds (for example an Outlook calendar published as an ICS link, or a school or team calendar) only every 12–24 hours, so those events can show up in DennisDo late. DennisDo already imports your Google calendars, so the fix is to get the feed into Google Calendar faster. The open-source script **[GAS-ICS-Sync](https://github.com/derekantrican/GAS-ICS-Sync)** (a Google Apps Script, GPL-3.0) does that on a much shorter schedule. It runs in your own Google account, separately from DennisDo; nothing in DennisDo's code changes.

1. Get the calendar's ICS link (for Outlook: publish the calendar and copy the ICS link, if your organization allows publishing).
2. Open the GAS-ICS-Sync page above and follow its instructions to make your own copy of the script and add the ICS link. It copies the feed's events into a Google Calendar of your choice (a separate calendar for it is recommended).
3. In the script, set its timer trigger to run as often as you like (every 5–15 minutes is typical).
4. In DennisDo, go to Settings → Google Calendar → "Calendars to show" and tick that Google Calendar. Its events then arrive on DennisDo's normal sync, each calendar in its own list.

Notes: the script only copies events into Google Calendar, and DennisDo only reads them (nothing is written back to the feed). Google may limit access if many people use the shared copy of the script at once, so make your own copy. Unticking the calendar in DennisDo later removes its list and the imported items (archived items stay).

**Meetings on the dashboard.** In Coming up, each day's meetings collapse into one blue line ("2 meetings · first 9 AM"); tap it to expand the list with times, tap again to collapse. Tasks stay listed normally below it. Inside the Next meeting card, a thin "Later today" ticker (below a divider) shows your other meetings for today (meetings only, no tasks): it rotates every few seconds, pauses when you hover or use the ‹ › arrows, and tapping a title opens it. It hides when there are no other meetings today.

**Weekend work and the Weekly report.** A report week runs Saturday through Friday: weekend work counts toward the *following* week's report. For example, the Dec 7 – Dec 11 report includes work from Sat Dec 5 and Sun Dec 6, and Sat Dec 12 / Sun Dec 13 land in the Dec 14 – Dec 18 report. This applies to completed tasks, meetings, still-open items and "coming up next week". The saved reports in the Archive use the same rule (saved reports from before this change are rebuilt once).

**Meetings vs events.** Calendar items from your *work* lists are meetings; items from *personal* lists (the ones excluded from reports) are events, shown in the Personal colour. The dashboard keeps meetings in blue (Next meeting, "Later today" ticker, Coming up) and adds a purple **Next event** strip and a separate "🎟 N events" line per day in Coming up. By default event details are hidden on the dashboard (only the count and first time show, titles read "Personal event"); tap 👁 to reveal them for that visit. Turn this off in Settings → Personalization ("Hide personal event details on the dashboard"). The Meetings page has Meetings / Events / All tabs, and Availability has an option to count personal events as busy time. Today, the Meetings page and the Archive always show full details. The Weekly report is unchanged.

**Icons.** The emoji have been replaced by simple line icons that follow the surrounding colour: people for meetings, calendar-with-dot for events, calendar, clock, bell, pin, person, link, mail, note, sun and star elsewhere. Show/hide event details uses an eye / eye-with-slash icon.

The sidebar, phone tab bar and Lists page use the same line icons (search, dashboard, sun, star, calendar, list, check, archive, report, clock, cog, plus).

The quick-add icons (smart add, paste many, email), the sync pill and the light/dark button use the same line icons. The icons inside the quick-add box hide while you're typing there and come back when you click away.

**Google Keep notes.** A Google Task that carries a Keep link and has a long title (a whole note) is shown with a short first part as its title (the first line, or the first sentence or about 70 characters), and the rest goes into the notes. Tasks that already came in are split the next time they sync. This is applied here only: the Google task and the Keep note are left as they are unless you edit that task here.

Keep links are protected: a Keep-linked task is never rewritten on Google just because it was split or has no sync record yet, and if Google stops returning the Keep link for a task the app keeps the link it already has.

**Links stay.** Links brought in from Google (Keep notes, emails) are added to the task and stay, even if Google later stops returning them, and they sync between your devices through Drive. Links typed into the notes stay as long as the text is there. The only way a link goes away is the × next to it in the task panel, which asks you to confirm first. A removed Google link isn't added back by the next sync. Removing a link doesn't change the Google task or the Keep note.

**Google Calendar link.** The sidebar (and the Lists page on a phone) has a Google Calendar entry under Availability that opens calendar.google.com in a new tab.

**US time zones strip.** A thin strip at the very bottom of every screen (desktop and phone) shows the current time in Eastern, Central, Mountain and Pacific, with your own zone highlighted and +1 or −1 when the date differs. It ticks on the minute with no refresh and works offline. Turn it off in Settings → Personalization.

Links found in a task's notes, title or steps are now remembered on the task, so deleting the link text doesn't remove the link: it stays in the task's Links list until you click its × and confirm. Typing a removed link again brings it back. On a phone the time zones strip and the tab bar are pinned to the bottom of the screen and stay there when a task panel is open.

The time zones run west to east like a map (PT, MT, CT, ET), and the list cards no longer show a progress bar.

**Theme is per device.** The visual style (Classic, Calm Paper, Editorial Ink and so on) and light/dark are stored on each device only and don't sync. Each device keeps the style it had; the first time you open this version a device adopts the style that had been synced before. Your Work and Personal colours still sync.

Tasks that come from Google Calendar also get an Open Google Calendar event button in the Linked from Google section of the task panel (the link at the top stays).


### 2026.12.16-f
Phone layout: the time strip is a normal row directly above the tab bar again (not position:fixed), so the bars can no longer vanish after the app resumes or the keyboard changes. Open task panels stop above both bars.

### 2026.12.18-a
Personal tasks are masked on the dashboard (Focus, Important, Coming up, Needs scheduling) the same way personal events are: the title shows as "Personal task" with an eye button to reveal it. Uses the same Settings option as events (Hide personal details on the dashboard). Revealed items re-hide when you leave the dashboard. Task lists and the task panel are unchanged.

### 2026.12.18-b
Dashboard top redesigned: the big Sync card is replaced by a sync chip beside the greeting (one dot per service: Drive, Calendar, Tasks, Other calendars). On a failure the chip turns red and names the service; click it for the per-service list with the reason and a Retry/Sync now button. Stat tiles got small icons, the Overdue tile turns red when above zero, and long labels no longer spill out.

### 2026.12.18-c
The sync chip's dots are now service icons: drive (Google Drive), calendar (Google Calendar), check (Google Tasks), calendar with a circle (Other calendars). Green = fine, red = problem, grey while syncing or when a service is off. The same icons are used in the list that opens when you click the chip.

### 2026.12.18-d
When everything is green the sync chip shows the time the last sync finished (for example 8:30 AM) instead of "Synced just now". Problems and the syncing state still show their own text.

### 2026.12.19-a — Projects
A project is a layer over your lists and tasks (nothing is moved or copied).
- **Projects page** (sidebar and the phone Lists tab): cards with progress, health (On track / At risk / Blocked), due date and next milestone. Tabs: Active, Work, Personal, Completed.
- **Project page:** progress, health (automatic, or set by hand), milestone timeline, add a task, tasks grouped Blocked / Open / Completed, the project's lists, Edit, Mark complete, and **Copy status** (a short text update for a boss or team).
- **Sidebar:** once you have a project, the sidebar shows projects as the top level. Each project opens to its lists. Lists in no project sit under a collapsed **Other lists**. With no projects the sidebar is unchanged.
- **Putting things in a project:** put a whole list in a project (list page → Project, the project page, or the New project dialog), or tag a single task (task panel → Project, Milestone, Status, Waiting on). A direct tag wins over the list's project.
- **Dashboard:** a Projects card with each project's next two tasks, and a project chip, Doing/Blocked badge and "waiting on" note on tasks everywhere.
- **Personal projects** are masked on the dashboard, sidebar and project cards (eye to reveal), same setting as personal events and tasks.
- Health is automatic: Blocked if any open task is Blocked; At risk if a task or milestone is overdue or the due date has passed; otherwise On track.
- Syncs through Drive like lists and tasks (`projects` in the data file).
- Not in this version: Board and Timeline tabs, a Projects section in the Weekly report, grouping Focus by project.

### 2026.12.19-b — Projects, round two
- **Progress is measured by milestones.** Overall % is the average of the milestones: a finished milestone counts 100%, an unfinished one counts the percent you estimate for it. Tasks no longer count toward progress or health (health is automatic from late milestones and the due date, or set by hand).
- **Milestone editor:** reorder with the up/down arrows, name, date, Done, and an estimated % for unfinished ones. Edits are a draft and nothing is saved or synced until you press **Save milestones** (or discard with Cancel).
- **Notes:** add an update and it is saved as a dated comment; the history stays under Notes (newest first).
- **Copy status** opens a small dialog: tick Milestones, the latest note, and any of your open tasks to add to the text, preview it, then Copy.
- **Mark complete** moves the project to the **Archive → Projects** tab: read-only, saved to the archive first, backed up to Drive once, and no longer synced as a live project. Its lists go back to Other lists.
- Sidebar: lists keep the colour strip and the Work / Personal grouping, inside projects and under Other lists.

### 2026.12.19-c
- The sidebar **Projects** group is collapsible (chevron on its label) and starts collapsed; an **All** link opens the Projects page. It opens by itself when you're on a project or one of its lists.
- On the dashboard each project's tasks are collapsible and start collapsed (chevron beside the name). Collapsed rows still show progress, health, "N open tasks" and the next milestone.
- Fixed: the eye on a personal project row on the dashboard no longer opens the project.

### 2026.12.19-d
The dashboard Lists card no longer shows lists that belong to a project (they live under their project). Settings still lists everything.

### 2026.12.19-e
Sidebar: "Other lists" is now just **Lists**, and its **New list** button only shows while the group is open (like Projects).

### 2026.12.19-f
Phone: dashboard cards can no longer be pushed wider than the screen by a long project name or meeting title (the single column now shrinks to fit).

### 2026.12.20-a
Settings: the Backup tab is now **Data & backup** and starts with a **Storage** card showing how much space DennisDo uses on this device (tasks & settings, archive, offline app files) and in your Google Drive app folder. Counts only this app.

### 2026.12.20-b
Projects: New-project dialog cleaned up (segmented Type and Schedule controls, tidy list picker) and no lists are pre-checked. New **Continuous** schedule: an ongoing project with no dates, milestones or percentage, shown with a Continuous chip until you close it. Switch a project between dated and continuous from its Edit dialog or the health menu on the project page.

### 2026.12.20-c
Projects: calendar meetings and events can be assigned to a project (from the item panel, or **Add a meeting** on the project page). It is a local label only: the calendar item, its list and its details are untouched, nothing is written back to Google Calendar, and the label is backed up to Drive with the rest of your data. Project pages show a Meetings section (upcoming, past), meetings can be included when you Copy status, and project-assigned meetings are not auto-archived at 30 days. Archived projects keep their meeting list.

### 2026.12.20-d
Dashboard: the Projects card now lists every active project (no longer capped at 5) and sits below the Important card.

### 2026.12.21-a
Suggestions (plain rules over your own data, nothing leaves the device): a dashboard Suggestions card (heavy days with a one-tap move, projects that may be at risk, meetings tomorrow with blocked or due work, tasks you keep postponing), a Project context box on meetings assigned to a project (with Copy as agenda and Add to prep steps), a project suggestion on unassigned tasks, and an at-risk hint on the project page. Every suggestion can be dismissed and dismissals sync with your other data. Nothing changes until you tap a button.

## 2026.12.22-a: Effort logging
- Log effort on any open task without closing it or changing its due date. The task panel has an **Effort** section (day, time, note, history, total). Task rows have a small clock button: on a phone it logs 30 m for today in one tap (with Undo); on a computer it opens the Effort box.
- Optional **auto-effort**: checked steps and added notes count as effort for the day (no time, tagged Auto). Off by default; toggle it in the Effort box or Settings.
- The weekly report gains **Worked on (still open)**: grouped by day or list/project, with a Mon to Fri strip and effort per day. The copied text, Markdown and CSV include it; two checkboxes choose whether notes and times are copied. Weeks with only worked-on tasks are archived too.
- Project pages show an Effort roll-up (last 5 weeks, where it went). Percent complete still comes only from milestones. Logged effort counts as activity for the At risk suggestion, and Copy status can add "Worked 1.5 h this week on: …".
- Sidebar no longer scrolls sideways on desktop (horizontal overflow hidden, the list still scrolls vertically).

## 2026.12.22-b
- Phone Lists tab: main buttons first, then Projects, then Other lists. Projects now use the same row style as lists (colour square, name, percent and health), grouped Work / Personal.
