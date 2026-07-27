# The dashboard

```bash
python scripts/dashboard.py
```

Opens at **http://127.0.0.1:8765**. That address is the whole story: `127.0.0.1`
is your own machine. Nothing is served to the network, nothing is uploaded,
there is no account and no sign-in. Close the window and it's gone.

## Why it exists

The tracker is a spreadsheet, and a spreadsheet makes you go looking. You open
it, scroll, remember which column meant what, change a cell, save, close.
That friction is why most people stop using their own job tracker after a
fortnight.

The dashboard shows the same file as a page with buttons.

## The three stages

Your pipeline has three real stages, and the page is just those, in order.

**1. New candidates** — what the crawlers found, not yet triaged.
Each row shows its fit score (0–100 against your profile). Two buttons:
- **queue CV** — mark it for an application (sets `Gen CV = Y`)
- **skip** — hide it (sets `Status = Skip`; nothing is ever deleted)

A **min score slider** in the header hides the noise. Default 70. Drag it to 0
to see everything, back up when you want signal only. It remembers where you
left it.

**2. Ready to apply** — CV and cover letter written, **not sent yet**.
This is the stage people lose work in: you generate a package, get distracted,
and never send it. So it gets its own section instead of being hidden.
- **open folder** — opens the CV and cover letter in your file manager
- **Applied** — marks it sent; the next Sync moves it to your Applications sheet
- Rows sitting unsent for **3+ days** turn amber

**3. In play & stale** — things you've applied to.
- **in play** = Phone Screen / Interview / Offer
- **stale** = applied, no reply for 14–29 days → chase it
- **likely ghosted** = 30+ days, never acknowledged → close it out with the
  `Ghosted` status

Ghosted is a real status, deliberately separate from Rejected: a rejection is
an answer, and being ghosted isn't. The page flags it at 30 days but never sets
it for you — deciding something is dead is your call.

## Running things

Header buttons run the pipeline without a terminal: **Crawl Jobify**, **Crawl
LinkedIn**, **Generate CVs**, **Sync**. Output streams live into the page, so a
crawl that fails tells you so instead of finishing quietly.

## Two things that will bite you

**Close the tracker in Excel before changing anything.** Excel locks the file.
The page shows a red banner and refuses writes rather than corrupting it.

**Never run two crawlers at once.** They each load the whole workbook and save
it back, so the second save overwrites the first one's rows.

## Privacy, concretely

| | |
|---|---|
| Binds to | `127.0.0.1` only — never the network |
| Accounts / login | None |
| Telemetry | None |
| Data leaving your machine | Only what the crawlers already send: job text + your profile to Anthropic's API for scoring |
| Where your data lives | Your Excel file and folders, on your disk |

Writes are restricted to three specific columns (candidate Status, Gen CV,
application Status) and the runnable scripts are a fixed list, so a stray
request can't write arbitrary cells or execute arbitrary commands. The
folder-opening button resolves paths and refuses anything outside your
job-hunt folder.

## Keeping it running

It's an ordinary program: start it when you want it, Ctrl+C to stop.

To have it always available, register it to start when you log in:

**Windows**
```powershell
$py = (Get-Command pythonw).Source
$script = "$PWD\scripts\dashboard.py"
$action = New-ScheduledTaskAction -Execute $py -Argument "`"$script`" --no-browser"
$trigger = New-ScheduledTaskTrigger -AtLogOn -User $env:USERNAME
Register-ScheduledTask -TaskName "JobHuntDashboard" -Action $action -Trigger $trigger -Force
```

Then bookmark http://127.0.0.1:8765 and it's simply there.

`--no-browser` stops it popping a window every time you sign in. Change the
port with `"dashboard_port"` in `config.json` if 8765 is taken.
