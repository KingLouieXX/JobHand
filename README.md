# Job Hunter (Python + LibreOffice Calc)

Runs on your computer. Tracker = `JobTracker.ods` (opens in LibreOffice Calc). Resume tailoring edits your
original `.docx` directly with python-docx, so fonts, spacing, margins and layout are untouched. Page count is
checked by rendering through LibreOffice.

## Install
1. Install Python 3.11+ and LibreOffice (`soffice` must be on PATH, or in its default install folder).
2. In this folder: `pip install -r requirements.txt`
3. Put your resume next to `jobhunter.py` as `Zepeda_Luis-Resume_5-8as.docx`.
4. `python jobhunter.py init` creates `config.toml`, `.env`, and `JobTracker.ods`.
5. Fill in `.env`:
   - `ANTHROPIC_API_KEY` (console.anthropic.com; billed separately from claude.ai)
   - Adzuna keys (developer.adzuna.com) and optionally USAJobs
   - Email: `SMTP_USER` / `SMTP_PASSWORD`. For Gmail, create an **app password** (Google Account > Security > 2-Step Verification > App passwords).
6. Edit `config.toml`: queries, location, `min_score`, and company boards (Greenhouse / Lever names).
7. `python jobhunter.py check-master` confirms the resume renders at 2 pages and shows how many paragraphs Claude may edit.

## Use
- `python jobhunter.py daemon` — leave it running. It serves the Approve / Skip / Submitted links, runs the search daily at 7am, and processes approvals every 5 minutes.
- Or one-shot with Task Scheduler / cron: `python jobhunter.py run` (e.g. every 15 minutes), and `python jobhunter.py daemon` is then only needed for the email links.
- Other commands: `search`, `process`, `check-master`.

## Desktop window and notifications
- `python jobhunter.py ui` opens a window with four tabs: **Awaiting approval**, **Approved**, **Submitted**, **Not a fit**. Pick a job to read the match rationale, gaps, and full description, then click **Approve & tailor resume** (multi-select works) or **Skip**.
- On the **Approved** tab: **Open apply page + resume folder** opens the posting in your browser and the folder holding that job's tailored resume; **Copy cover note**; **Answer questions** (if Claude needs input); **I submitted this** logs company, job ID, resume used, and date/time; **Not a fit**; **Retry**.
- `config.toml` > `[notify]` chooses how you are told about new matches each day: `email = true` sends the digest with Approve / Skip links, `popup = true` opens the window automatically (the daemon does this after the daily search). Use either or both.
- Approving from the window starts resume tailoring right away; the daemon and the window never tailor the same job twice. If a job is stuck on "Tailoring" (for example the app was closed mid-run), select it and click **Retry**.
- tkinter ships with Python on Windows and macOS. On Linux install it first (`sudo apt install python3-tk`).

## Browser helper (Greenhouse and Lever forms)
One-time install: `pip install playwright` then `playwright install chromium` (or set `browser_channel = "chrome"` under `[apply]` in `config.toml` to use your installed Chrome instead).

On the **Approved** tab, select a job whose status is *Ready to submit* and click **Auto-fill form in browser** (or run `python jobhunter.py apply "<Key>"`). A browser window opens on the apply page and:
- fills first/last or full name, email, phone, LinkedIn, current location (Lever), and the cover note where the form has a cover-letter or "additional information" box;
- uploads that job's tailored resume (the `.docx`, or PDF if `resume_format = "pdf"`);
- pops up a yellow note listing what it filled and what still needs you.

It **never clicks Submit** and never answers work-authorization, sponsorship, demographic, or consent questions. You review, finish those, and submit. When the site shows its confirmation page, the helper logs the job as Submitted with the date and time automatically (if the tracker is open in Calc it tells you to use **I submitted this** instead). Your contact details come from `[profile]` in `config.toml`, or from your resume if left blank. The browser keeps its own profile in `.browser_profile/`, so site logins and CAPTCHA trust persist between runs. Output goes to `apply.log`.

Works on Lever (`jobs.lever.co`), Greenhouse boards (`boards.greenhouse.io`, `job-boards.greenhouse.io`), and company career pages that embed a Greenhouse form. Other sites get a best-effort attempt on the common fields.

## Flow
1. **Search + score**: sources are deduped against all four tabs (source+company+job ID, URL, company+title+location). Scores >= `min_score` go to **Pending Approval**, the rest to **Not a Fit**.
2. **Digest email**: each match has score, rationale, gaps, and Approve / Skip / View buttons.
3. **Approve**: row moves to **Approved**. Claude tailors the resume (and may email you up to 3 questions first; answer on the form).
4. **Ready to submit email**: attached tailored .docx and PDF, cover note, apply link, and an "I submitted this" button. Files are also saved under `output/<Company>_<JobID>/`.
5. **I submitted this**: row moves to **Submitted** with Company, Job ID, and date/time (`Submitted At`).

### Deciding inside Calc instead of email
Type `approve` or `skip` in the **Status** cell of a Pending row, or `submitted` / `not a fit` on an Approved row, save and close the file, then run `python jobhunter.py run`.

## Resumes: base vs. tailored
- Your base resume (`Zepeda_Luis-Resume_5-8as.docx`) is never modified. Each approved job gets its own copy in `output/<Company>_<JobID>/` named `Luis Zepeda - Resume - <Company> - <JobID>.docx` (plus a PDF and `Cover note.txt`). The app checks the base file's hash before and after tailoring and stops if it ever changes.
- The tracker records the resume used for each application in the **Resume Used** (file name) and **Resume Path** (full path) columns. They travel with the row from Approved to Submitted, so the Submitted tab shows Company, Job ID, resume used, and date/time.
- If you hand-edit a tailored resume, save it under the same name and path so the tracker stays accurate.

## Things to know
- **Close the .ods in Calc** before the app writes to it. If it is open, the app refuses to write and tells you (so it never clobbers your edits). Email links will ask you to retry.
- Rewriting the .ods from Python keeps data but resets column widths and styling; resize once if you care.
- **Email links** point at `base_url` in `config.toml` (default `http://localhost:8765`), so they work on the computer running the daemon. To click them from your phone, set `base_url` to your computer's LAN IP (or a Tailscale name) and allow the port through your firewall. Never expose the port to the open internet.
- Claude edits only plain-formatted paragraphs (headline, summary, qualification cells, bullets, expertise line). The contact line, experience headers, dates, community entries, and credentials are locked. Every edit is capped to the original length; if a copy still runs past 2 pages after two automatic shortening retries, the email says so.
- Claude may use only your resume, the **Facts** tab, and your answers. Nothing invented.
- **Browser-helper limits:** form markup differs by company and changes over time, so some fields may not fill. The banner lists anything it missed. CAPTCHAs (common on Lever) are yours to solve.
- **Submission is assisted, not fully automatic.** Employers' application APIs (Greenhouse, Lever, Workday) are not open to candidates, so a bot would have to drive each site's form. That breaks often, hits CAPTCHAs and logins, and many sites prohibit it. The app does everything up to the click: approved job, tailored resume, cover note, apply page open, then you submit and log it.
