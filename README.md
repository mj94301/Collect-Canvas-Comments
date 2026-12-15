# Collect Your Canvas Grading Comments

`collect_canvas_comments.py` exports the comments **you** wrote on student submissions in Canvas to a CSV file. You can use it to review your feedback across a course, build a reusable comment library, or keep a record of your grading feedback.

It uses only the Canvas API with your own access token and saves everything locally. Nothing is sent anywhere else.

## What you need

- **Python 3.8 or newer.** To check, open a terminal and run `python --version` (on a Mac, `python3 --version`). If you don't have it, get it from [python.org](https://www.python.org/downloads/). On Windows, tick "Add Python to PATH" during setup.
- **A Canvas access token.** No other installs are needed; the script uses only Python's standard library.

## Step 1: Get a Canvas access token

1. In Canvas, click **Account** (your profile picture) → **Settings**.
2. Scroll to **Approved Integrations** and click **+ New Access Token**.
3. Enter a purpose (e.g. "comment export") and click **Generate Token**.
4. Copy the token right away, because Canvas shows it only once.

Your school may limit how long tokens last (University of Oregon tokens expire after 90 days). If the script reports `401 Unauthorized`, generate a new one.

> **Treat the token like a password.** Anyone who has it can act as you in Canvas.

## Step 2: Give the script your token

Choose one of these:

- **Token file (easiest):** paste the token, alone, into a plain-text file named `canvas_token.txt` in the same folder as the script. In Notepad, check that it isn't saved as `canvas_token.txt.txt`.
- **Environment variable:** in PowerShell, `$env:CANVAS_TOKEN = "your-token"`; on Mac/Linux, `export CANVAS_TOKEN="your-token"`. This lasts until you close the window.
- **Paste it in the window** (Option A below), or, on the command line, do neither and the script asks for the token each time it runs. Pasting into that hidden command-line prompt often doesn't work on Windows, so use the token file instead.

## Step 3: Run it

### Option A: the window (easiest)

Double-click `collect_canvas_comments.py`, or open a terminal in its folder and run `python collect_canvas_comments.py` with nothing after it. A window opens:

1. **Connect.** The token fills in automatically from `canvas_token.txt`, or you can paste it into the box (Ctrl+V). People outside UO should change the Canvas URL to their school's. Click **Load my courses**.
2. **Tick courses.** Your courses are listed by term. Ticking one loads its assignments.
3. **Tick assignments.** Every assignment in a newly ticked course starts ticked. Untick the ones you don't want, or use **Select all** / **Select none**.
4. **Export.** Tick **Anonymize** to leave student names out, then click **Export comments to CSV**. Progress shows in the log at the bottom, and **Open folder** shows you the file.

On Windows, double-clicking also opens a black console window behind the app. To hide it, rename the file to `collect_canvas_comments.pyw`.

### Option B: the command line

Open a terminal **in the script's folder**. On Windows, open the folder in File Explorer, click the address bar, type `powershell` and press Enter. Then run:

```
python collect_canvas_comments.py --list-courses
```

This lists your courses and their IDs. Then collect comments for one or more courses:

```
python collect_canvas_comments.py --course 295225
python collect_canvas_comments.py --course 295225 277871
```

On a Mac, use `python3` instead of `python`.

### Command-line options

| Option | What it does |
|---|---|
| `--list-courses` | Shows your courses and their IDs |
| `--course ID [ID ...]` | Course(s) to collect comments from |
| `--assignment ID [ID ...]` | Only these assignments (the ID is the number in the assignment's URL) |
| `--anonymize` | Leaves student names and IDs out of the CSV |
| `--base-url URL` | Your school's Canvas address. The default is `https://canvas.uoregon.edu`; others should set their own, e.g. `--base-url https://canvas.yourschool.edu` |

## The output

The CSV is saved in the script's folder, named like `canvas_comments_295225_2026-12-14_2310.csv` (course IDs, date and time, plus `_anon` when anonymized). It opens directly in Excel.

Each row is one comment:

| Column | Meaning |
|---|---|
| course_id, course_name | The course |
| assignment_id, assignment_name | The assignment |
| student_name, student_id | The student (left out with `--anonymize`) |
| comment_type | `general` = SpeedGrader comment box; `rubric` = comment on a rubric criterion |
| rubric_criterion | The criterion, for rubric comments |
| comment | The comment text |
| score, points_possible | The student's score on the assignment |
| created_at | When the comment was posted (for rubric comments, when the submission was graded) |

**General comments** are filtered to ones you wrote, so student replies and other graders' comments are left out. **Rubric comments** don't record an author in Canvas. Every rubric comment is included, so in a course with several graders some of them may be another grader's.

### What isn't included

- **Inline annotations** drawn or typed on the document in SpeedGrader's DocViewer. Canvas doesn't make them available through its API.
- **Audio/video comments.** These appear as a `[media comment]` link instead of text.
- **Saved comments in SpeedGrader's Comment Library.** The script only collects comments actually posted on submissions.

## Student privacy

Unless you use `--anonymize`, the CSV contains student names alongside their feedback and scores, which is part of their education record (FERPA). Store it the way you would your gradebook, and use `--anonymize` before sharing it or uploading it to any other tool, including AI tools.

## Troubleshooting

| Message | Fix |
|---|---|
| `401 Unauthorized` | The token is wrong or expired. Generate a new one (Step 1). |
| `HTTP 403` / `HTTP 404` on a course | That course ID isn't one you teach, or the ID is wrong. Run `--list-courses`. |
| `rate-limited; waiting...` | Normal for large courses; the script waits and retries on its own. |
| `python` is not recognized | Python isn't installed or isn't on PATH. Reinstall with "Add Python to PATH" ticked, or try `py` instead of `python`. |
| `No module named 'tkinter'`, or the window doesn't open | Your Python lacks Tkinter, the standard window toolkit. Windows/Mac: rerun the python.org installer with "tcl/tk and IDLE" ticked. Mac with Homebrew: `brew install python-tk`. Linux: `sudo apt install python3-tk`. The command-line version (Option B) works without it. |
| Can't paste into the terminal | Use the `canvas_token.txt` file (Step 2). In the classic PowerShell window, right-click pastes. |

## Clean up

Delete `canvas_token.txt` when you're finished, and don't share the folder or email the script along with it. You can also revoke the token in Canvas → Account → Settings → Approved Integrations.
