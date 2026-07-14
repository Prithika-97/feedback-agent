# Feedback Reach-out Agent

Automates the weekly low-rating reach-out: ratings sheet → Metabase Q600 →
learners who rated ≤4 → Uplevel email unlock → one BCC email per class.

## Setup (once)
```bash
pip install playwright pandas openpyxl
python -m playwright install chromium
python feedback_reachout_agent.py --login   # log in to Metabase AND Uplevel, then press Enter
```
`--login` saves your session to `ik_session.json`; every later run reuses it.

## Fill in the 4 page-specific values (once)
The script can't see inside Metabase Q600 / Uplevel until you run it. Run:
```bash
python feedback_reachout_agent.py --map
```
It prints Q600's real parameter **slugs** and opens both pages. Copy into `CONFIG`
at the top of the script:

| CONFIG key | What to set it to |
|---|---|
| `mb_date_param` / `mb_instructor_param` | the `slug` values printed by `--map` |
| `col_rating` / `col_student_url` | the exact Q600 column header for per-student rating, and the column with the Uplevel link |
| `uplevel_unlock_text` | the exact text on the "unlock email" button/link |
| `sender_email` (+ `smtp_user`/`smtp_pass` only if sending) | your address; for Gmail use an **App Password**, not your login |

## Weekly run
```bash
python feedback_reachout_agent.py --list-tabs                 # see tab names
python feedback_reachout_agent.py --tab "June 28" --sunday 2026-06-28
```
This does a **dry run**: writes `reachout_out/reachout_<date>.csv` (learner, rating,
email, class) plus one `.eml` per class with learners in **BCC**. Review those, then:
```bash
python feedback_reachout_agent.py --tab "June 28" --sunday 2026-06-28 --send
```

## How it decides
- Targets = learners whose **individual** overall rating is ≤ 4 (set by `rating_threshold`).
- Instructor name is parsed from the class title (after "with"/"by") to feed Metabase's filter.
- If the Sunday date returns nothing, it automatically retries the **Saturday** date.
- Emails are grouped **per class**; each class gets one message, learners in BCC.

## Notes
- Keep `headless: False` at first so you can watch it and step in if a page differs.
- Bulk BCC from a personal Gmail can hit sending/spam limits — for large batches
  consider your workspace mail relay or sending in smaller class batches.
- The `.eml` files can be opened in your mail client and sent with one click if you
  prefer not to store SMTP credentials.
