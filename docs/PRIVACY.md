# Privacy & data handling

Short version: it runs in your browser, under your login, reads only job
postings, keeps everything on your machine, and sends nothing anywhere except
the job text and your profile to Anthropic for scoring. No accounts, no
telemetry, no third party.

## Your session, your machine

- **The crawlers use YOUR logged-in browser.** A real Chrome window opens and
  you log in to LinkedIn / Jobify yourself. The tool never sees, types, or
  stores your credentials — the login is yours and stays manual by design.
- **It reads job postings only.** The crawlers navigate the job-search pages
  and read the listings shown there: title, company, location, description.
  They do not read your messages, connections, feed, or any private profile
  data, and they never post, apply, message, or change anything on the site.
- **Read, then judge.** The browser fetches the job text; Claude only scores
  and (for jobs you choose) writes a CV from it. Claude never reaches into a
  site itself.

## Where your data lives

Everything the pipeline produces stays on your computer:

- your Excel tracker,
- `profile.md` / `positioning.md` (your career facts and framing),
- generated CVs and cover letters,
- `config.json`.

Nothing is uploaded to any server owned by this project. There is no project
backend, no database, no analytics, no telemetry, no "phone home".

## What leaves your machine, and to whom

Exactly two things, and only to **Anthropic's API**, only when you run a
crawl or generate a CV:

1. the **job text** (title, company, description) being scored or tailored,
2. your **`profile.md`** (so Claude can judge fit and write from real facts).

That's it. This is the same API call you'd make using Claude directly, billed
to your own key. Anthropic's data-use terms apply to it. See
[docs/API_KEY.md](API_KEY.md) for the key setup.

## Your API key

Read from the `ANTHROPIC_API_KEY` environment variable. **It is never written
to any file** — not `config.json`, not the tracker, nothing. `config.json`
stores only the *name* of the env var, never the key itself, and `config.json`
is gitignored regardless.

## In one line

Your login, your browser, your files, your API key. The only thing that
travels is the job text and your profile, to the same Claude API you'd use by
hand.
