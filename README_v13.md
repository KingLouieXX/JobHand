# Skynut v13 (Python + LibreOffice Calc + free claude.ai)

Runs on your computer. Tracker = `JobTracker.ods` (opens in LibreOffice Calc). Resume tailoring edits a copy of
your original `.docx` with python-docx, so fonts, spacing and layout are untouched. Page count is checked by
rendering through LibreOffice.

**No API key and no paid usage (since v4).** Anything that needs Claude (scoring postings, tailoring resumes) is
done on your free claude.ai account by copy and paste. The app writes the prompt, copies it to your clipboard,
opens claude.ai, and reads Claude's reply back when you paste it into the app.

## Install
1. Python 3.11+ and LibreOffice (`soffice` on PATH or in its default install folder).
2. `pip install -r requirements_v13.txt` (Linux: also `sudo apt install python3-tk`).
3. Put your resume next to `Skynut_v13.py` as `Zepeda_Luis-Resume_6-0as.docx`.
4. `python Skynut_v13.py init` creates `config.toml`, `.env`, and `JobTracker.ods`.
5. Fill in `.env`: Adzuna keys (developer.adzuna.com, free), optional USAJobs, and optional SMTP settings for email
   (Gmail needs an **app password**). No Anthropic key is needed.
6. Edit `config.toml` (queries, location, `min_score`, Greenhouse / Lever board names).
7. `python Skynut_v13.py check-master` confirms the resume renders at 2 pages.

## Daily use
1. Leave `python Skynut_v13.py daemon` running (or schedule `python Skynut_v13.py run`). Each morning it finds new
   postings and parks them on the **To score** tab, then emails you and/or pops up the window (`[notify]` in `config.toml`).
2. `python Skynut_v13.py ui` opens the window:
   - **To score** > **Score with Claude (free)**: copies a prompt with your resume and the next batch of postings (8 by default),
     opens claude.ai. Paste it into a new chat, send, copy Claude's whole reply, paste it into the app, click **Apply reply**.
     Scores at or above `min_score` go to **Awaiting approval**; the rest go to **Not a fit**.
   - **Awaiting approval** > **Approve** (or **Skip**). Approved jobs move to **Approved**.
   - **Approved** > **Tailor with Claude (free)**: same copy/paste step. If the result runs past 2 pages, the app builds a shorter-version
     prompt for the same chat automatically (up to 2 retries). If Claude asks questions, click **Answer questions**, then tailor again.
   - **Auto-fill form in browser** (Greenhouse / Lever helper, below), or **Open apply page + resume folder**.
   - **I submitted this** logs Company, Job ID, resume used, and date/time.

## What's new in v13
**Skynut** is the new name of the app (it was "Job Hunter"), and its robot mascot is **Sarah Gonner**. Your data files are unchanged (`JobTracker.ods`, `config.toml`, `.env`, `output/`); only the program file is renamed, so just run `python Skynut_v13.py ...` instead of the old file name and delete the old `JobHunter_v*.py`.

### Skins
Pick a **Skin** from the drop-down on the filter row: **Winamp Classic** (default), **Amber Terminal**, **Skynet Red**, **Cyber Purple**, **Windows 95**, **Ice Blue**, **Classic Light**. The whole window, popups and job list change colours and font style at once, and your choice is remembered (`ui_prefs.json`). Sarah Gonner sits top-left and a little spectrum visualizer bounces beside her while Skynut is working. If a skin's font isn't installed on your machine, Windows/macOS substitute a close one.

### Popups while Skynut is working
**Search for new jobs now** and **Check for taken-down jobs** each open a popup with Sarah Gonner, a progress bar, and a timer counting up from `00:00`. When the work finishes it shows `Finished in mm:ss` and the result.

### Step popups: "Don't show this step again"
- The "prompt copied", "search finished", "approved", and "resume ready" popups each have a **Don't show this step again** checkbox. Tick it and that popup never appears again (the search popup still shows its timer while working, but closes itself when done). The result always still appears in the status bar.
- Turn **Show step popups** off in the toolbar to silence all of them; turn it back on to bring every hidden step back.
- Next-step wording now names the window to paste into, for example "Paste it into the box in the 'Score postings with Claude (free)' window".

### Scoring limit is 50
One Claude chat now scores up to **50 postings** (`score_limit` in `config.toml`; each posting's description is trimmed so a 50-job prompt is about 75,000 characters). Searches stage up to 100 postings (`stage_limit`). The old `score_batch_size` and `max_stage_per_run` settings are ignored, so you don't need to edit your existing config. If claude.ai ever says a message is too long, lower `score_limit`.

### Duplicates
Skynut now blocks a posting if the same **source + Job ID** is already anywhere in the tracker, even when the company is spelled differently ("Acme" vs "Acme Inc."), and also if the same company + title + location was seen. **Remove duplicates** (toolbar, or `python Skynut_v13.py dedupe`, and automatically after every search) cleans up duplicates already in the tracker. It keeps the most advanced copy (Submitted > Approved > Not a fit > Pending > To score) and moves the others to **Taken down** with the reason. Submitted and Not a fit rows are never moved. Same Job ID from two *different* sources isn't treated as a duplicate (different sites reuse the same numbers).

### Claude's questions, numbered
When Claude asks questions while tailoring, a **"Claude's questions"** window opens: each question is numbered and easy to read, with a numbered answer box. **Save answers & continue tailoring** stores your answers paired with each question and goes straight to the next prompt. The **Answer questions** button opens the same window.

### Buttons are in the order you use them
- To score: Open posting, Remove (taken down), Skip, **Score with Claude (free)**
- Awaiting approval: Open posting, Remove (taken down), Skip, **✔ Approve**
- Approved: **Tailor with Claude (free)**, Answer questions, Auto-fill form in browser, Open apply page + folder, Copy cover note, **I submitted this**, Not a fit, Remove (taken down)

## Switching to a new master resume (v10)
v10 uses `Zepeda_Luis-Resume_6-0as.docx` as the master resume. **If you already ran `init` in an earlier version, your `config.toml` still names the old file**, and `init` never overwrites it. Open `config.toml` and change the line to:
`master_resume = "Zepeda_Luis-Resume_6-0as.docx"`
Put the new file next to `Skynut_v13.py`, then run `python Skynut_v13.py check-master` (it confirms 2 pages and how many paragraphs Claude can edit). The window title and status bar show which resume is in use, and the app says so clearly if the file isn't found.
- Scoring and tailoring use the new master from now on. Resumes already tailored from the old master are left as they are; to refresh one, select the job and click **Tailor with Claude (free)** again (it saves as the next `_v` number). The old master file isn't touched or deleted.
- Add your "Facts" for the new version on the **Facts** tab of `JobTracker.ods` if they changed.

## Salary column and filter (v9)
- **Salary column** on the To score, Awaiting approval, and Approved tabs, and a `Salary (as posted): ...` line in the detail pane. Only salaries the employer actually **posted** are shown: Adzuna's own estimates are ignored on purpose.
- **Where it comes from:** the job source's pay fields when it has them (Adzuna, USAJobs, Lever; Greenhouse boards that publish pay ranges), otherwise a pay range written in the description (for example `$120,000 - $150,000 per year`, `$135K-$165K`, `$55 - $65 per hour`). A dollar amount is only taken when pay wording is nearby, so "a $5 million budget" is ignored. Hourly pay is converted to a yearly figure (2,080 hours) for filtering and shown as posted (`$55 – $65/hr`). Non-USD pay is shown but can't be filtered.
- **Salary filter** (toolbar): **Any salary**, **Salary posted** (only jobs that state pay), or **$80,000+ ... $200,000+**. A posted range qualifies when its top end reaches the minimum you pick. Jobs with no posted salary are hidden while this filter is on (the status bar says how many). It combines with the job type, remote, and city filters.
- **Sorting:** click any column heading (Score, Title, Company, Location, Type, Salary) to sort; click again to reverse, a third time to turn sorting off.
- The tracker has three new columns: **Salary** (as posted), **Salary Min**, **Salary Max** (yearly numbers). Type your own into them in Calc if a posting's pay is missing (put plain numbers in Min/Max). Postings staged by earlier versions have no salary until they're found again.
- The window is wider and the job list has a horizontal scrollbar so every column fits.

## Taken-down postings (v8)
- **Automatic:** Once a day (with the daily search; also `python Skynut_v13.py cleanup`, or the **Check for taken-down jobs** button) the app opens the link of every job you haven't submitted yet. Greenhouse and Lever postings are checked through their public job APIs; other links are opened like a browser would. A job is removed only on a **definite** signal: the page is gone (404/410), it redirects to a "closed/expired" page, or the page says things like "this job is no longer available" or "position has been filled". Links that can't be reached or that block the check are left alone and retried later.
- **Manual:** On the To score, Awaiting approval, and Approved tabs, select jobs and click **Remove (taken down)** when the link tells you the job is no longer available. Use **Open posting** to look first.
- **Where they go:** a **Taken down** tab (not deleted), so a stale posting doesn't come back in later searches. If a removal was wrong, select it there and click **Restore (still open)**; it returns to the tab it came from.
- Tune it in `[cleanup]` in `config.toml`: `auto_remove`, `recheck_hours`, `max_checks_per_run`. Submitted jobs are never checked or removed.

## Scores and approving (v7)
- **Scores are shown everywhere.** After you paste Claude's reply, a **Scores** window lists every job with its score and where it went (Awaiting approval, or Not a fit if below `min_score`). The Score column now appears on the Awaiting approval, Approved, Submitted, and Not a fit tabs, the detail pane starts with `MATCH SCORE: 92 / 100`, scores of 85+ are shaded green, and scores below your threshold are greyed.
- **Approve button.** **✔ Approve selected** (top right) approves the jobs selected on the Awaiting approval tab; there is also a **✔ Approve** button under that tab's job details. Select several rows with Ctrl/Shift-click to approve a batch. Approved jobs move to the Approved tab, ready for **Tailor with Claude (free)**.
- Jobs only reach Awaiting approval after they've been scored, so score the **To score** tab first.

## Filters: job type, remote, and city (v6, remote added in v7)
**Remote** is a checkbox on the filter row. It matches postings whose location or title says remote, or whose description clearly says it is a remote position (hybrid postings are excluded). It combines with the other filters: Remote + Contract shows remote contract roles. It is stored in a new **Remote** column, which you can edit in Calc (`Yes` or blank).

## Filters: job type and city (new in v6)
The toolbar has **Full time**, **Part time**, **Contract** checkboxes and a **Location** drop-down (one entry per city found in your postings, with counts; "Remote" is its own entry). They filter every tab at once, and tab titles show e.g. `To score (2 of 5)`. Check several types to see jobs matching any of them; leave all unchecked to see everything. **Clear filters** resets. **Score with Claude (free)** only scores postings that pass the current filters, so you can score just the contract roles, or just Dallas.
- The type comes from the job source when it provides one (Adzuna, USAJobs, Lever) and otherwise from explicit wording in the title or description ("Job Type: Contract", "6-month contract position"). It is stored in a new **Job Type** column. Postings that don't say are left blank and are **hidden while a type box is checked** (the status bar tells you how many). You can type `Full time`, `Part time`, or `Contract` into that column in Calc to fix any row; separate two with `/`.
- Postings staged by an earlier version have a blank Job Type; only new searches fill it in.

## Resumes: base vs. tailored (versioned in v5)
- Your base resume is never modified. Each tailoring run saves a new copy in `output/<Company>_<JobID>/`, plus a PDF and `Cover note.txt`.
- Names end in a version number for the same company and role:
  `Luis Zepeda - Resume - <Company> - <Role>_v1.docx`, then `_v2`, `_v3`, and so on. A second posting for the same company and role,
  or re-tailoring the same job, gets the next number. A different role or company starts again at `_v1`. Older versions are kept, never overwritten.
- If a version overflows 2 pages and the app retries a shorter one, the retry reuses the same number.
- The tracker records the exact file in **Resume Used** and **Resume Path**; they travel with the row to **Submitted**, so you can always see which version went out.
- The app compares a fingerprint of the base file before and after tailoring and stops if it ever changes.

## Browser helper (Greenhouse and Lever forms)
One-time: `pip install playwright` then `playwright install chromium` (or set `browser_channel = "chrome"` under `[apply]`).
Select a *Ready to submit* job and click **Auto-fill form in browser** (or `python Skynut_v13.py apply "<Key>"`). It fills name,
email, phone, LinkedIn, location (Lever), the cover note where the form has a box for it, and uploads the tailored resume. A yellow
note lists what it filled and what still needs you. It **never clicks Submit** and never answers work-authorization, demographic, or
consent questions. When the site shows its confirmation page, the job is logged as Submitted automatically. Contact details come from
`[profile]` in `config.toml`, or from your resume if blank. Output goes to `apply.log`.

## Free-tier notes
- A free claude.ai account has usage limits that vary with demand. If you hit one, wait for the reset and continue; nothing is lost.
  Lower `score_limit` if a chat rejects a long prompt.
- Claude sometimes adds commentary around its answer; the app ignores everything except the JSON. If it can't find JSON it says so,
  and you can ask Claude to "resend only the JSON".
- Use one chat per job for tailoring. The overflow retry works best in the same chat.
- Email approval links (`digest` command or the Approve links) still work, but tailoring always needs the window.

## Things to know
- **Close the .ods in Calc** before the app writes to it. If open, the app refuses to write and says so. Rewriting the .ods resets column widths.
- Email links point at `base_url` in `config.toml` (default `http://localhost:8765`). For your phone, use your computer's LAN IP or a
  Tailscale name. Never expose the port to the open internet.
- Claude edits only plain-formatted paragraphs (headline, summary, qualification cells, bullets, expertise line). The contact line,
  experience headers, dates, community entries, and credentials are locked. Edits are capped to the original length.
- Claude may use only your resume, the **Facts** tab, and your answers. Nothing invented.
- Submission stays yours to click: employers' application APIs aren't open to candidates, and form-driving bots break or violate site terms.

Previous program versions are in `previous/`.
