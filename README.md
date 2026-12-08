# Weekly SA lead refresh

Every Monday 06:00 SAST, GitHub Actions runs `weekly_leads.py`. It asks Claude (with web search) to refresh five lists,
compares them with last week's `data/leads.json`, builds `output/SA_Lead_Directory_<date>.xlsx` (with a "This Week" tab),
and emails it to you.

## Setup (about 15 minutes)
1. Create a **private** GitHub repository (the data holds lead details) and upload everything in this folder.
2. Create an API key at the Claude Console (platform.claude.com). API use is billed separately from your Claude chat plan.
3. In the repo: Settings > Secrets and variables > Actions > New repository secret. Add:
   - `ANTHROPIC_API_KEY`
   - `SMTP_HOST` (Gmail: smtp.gmail.com; Outlook/Microsoft 365: smtp.office365.com)
   - `SMTP_PORT` (587)
   - `SMTP_USER` (your email address)
   - `SMTP_PASS` (Gmail: a 16-character App Password, which needs 2-step verification on; Microsoft 365 may block SMTP basic auth, in which case use a transactional service such as SendGrid or Brevo and use its SMTP details)
   - `MAIL_FROM` (same as SMTP_USER)
   - `MAIL_TO` (where the report goes)
4. Actions tab > weekly-leads > Run workflow. Check the first email and the workbook.
5. After that it runs by itself. GitHub scheduled runs can start several minutes late, and GitHub pauses schedules on repos with no activity for 60 days (the weekly commit normally prevents this).

## Local test without spending anything
`pip install -r requirements.txt` then `python weekly_leads.py --dry-run` (no API calls, no email).

## Tuning
- `MODEL` environment variable overrides the model (default `claude-sonnet-5-5`). Confirm your chosen model supports web search.
- Each run makes five research calls (up to 12 searches each) plus one short summary call. Lower `max_uses` in `research()` to cut cost.
- Edit `BRIEF` and `TASKS` in `weekly_leads.py` to change services, regions or rules.
