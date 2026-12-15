"""
Collect the comments YOU wrote on student submissions in Canvas and save them to a CSV.

Uses only the Python standard library (no pip installs needed).

TWO WAYS TO RUN IT
  Window (GUI):   double-click this file, or run  python collect_canvas_comments.py
                  Load your courses, tick the courses and assignments you want, click Export.
  Command line:   python collect_canvas_comments.py --list-courses
                  python collect_canvas_comments.py --course 295225 [--assignment ID ...] [--anonymize]

TOKEN
  In Canvas: Account > Settings > "+ New Access Token". Then either:
    - save it alone in a text file named canvas_token.txt in this folder (easiest), or
    - set the CANVAS_TOKEN environment variable, or
    - paste it into the window (GUI) / the prompt (command line).
  UO tokens expire after 90 days. Treat the token like a password.

OUTPUT
  A CSV in this folder named canvas_comments_<courses>_<date>.csv (opens cleanly in Excel).
  One row per comment. comment_type is:
    general - a comment in the SpeedGrader comment box (filtered to ones you authored)
    rubric  - a comment typed on a rubric criterion (Canvas records no author for these)
  Not included: inline annotations drawn/typed on the document in DocViewer (Canvas's API
  doesn't expose them). Audio/video comments appear with their media link instead of text.
"""

import argparse
import csv
import datetime as dt
import getpass
import json
import os
import queue
import re
import subprocess
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

BASE_URL = "https://canvas.uoregon.edu"
SCRIPT_DIR = Path(__file__).resolve().parent
TOKEN_FILE = SCRIPT_DIR / "canvas_token.txt"


# ----------------------------------------------------------------------------- Canvas API

class CanvasAuthError(Exception):
    pass


class Canvas:
    def __init__(self, base_url, token):
        self.base = base_url.rstrip("/") + "/api/v1"
        self.token = token

    def _request(self, url, log=print):
        req = urllib.request.Request(url, headers={"Authorization": f"Bearer {self.token}"})
        for attempt in range(5):
            try:
                with urllib.request.urlopen(req, timeout=60) as resp:
                    body = json.loads(resp.read().decode("utf-8"))
                    return body, resp.headers.get("Link", "")
            except urllib.error.HTTPError as e:
                msg = e.read().decode("utf-8", errors="replace")
                if e.code == 401:
                    raise CanvasAuthError("401 Unauthorized: the Canvas token is invalid or expired. "
                                          "Generate a new one in Canvas > Account > Settings.") from None
                # Canvas signals throttling with 403 "Rate Limit Exceeded" (sometimes 429)
                if e.code == 429 or (e.code == 403 and "Rate Limit" in msg):
                    wait = 2 ** attempt
                    log(f"  rate-limited; waiting {wait}s...")
                    time.sleep(wait)
                    continue
                raise RuntimeError(f"HTTP {e.code} for {url}\n{msg[:500]}") from None
            except urllib.error.URLError as e:
                raise RuntimeError(f"Couldn't reach Canvas at {self.base} ({e.reason}). "
                                   "Check the Canvas URL and your internet connection.") from None
        raise RuntimeError(f"Gave up after repeated rate limiting: {url}")

    def get(self, path, params=None):
        url = f"{self.base}{path}"
        if params:
            url += "?" + urllib.parse.urlencode(params, doseq=True)
        body, _ = self._request(url)
        return body

    def get_all(self, path, params=None, log=print):
        """Follow Canvas's Link-header pagination and return every item."""
        params = dict(params or {})
        params.setdefault("per_page", 100)
        url = f"{self.base}{path}?" + urllib.parse.urlencode(params, doseq=True)
        items = []
        while url:
            body, link = self._request(url, log)
            items.extend(body if isinstance(body, list) else [body])
            url = None
            for part in link.split(","):
                m = re.search(r'<([^>]+)>;\s*rel="next"', part)
                if m:
                    url = m.group(1)
                    break
        return items


def load_token():
    token = os.environ.get("CANVAS_TOKEN", "").strip()
    if not token and TOKEN_FILE.exists():
        token = TOKEN_FILE.read_text(encoding="utf-8-sig").strip()
    return token


def get_courses(api):
    courses = api.get_all("/courses", {"enrollment_type": "teacher", "include[]": ["term"],
                                       "state[]": ["available", "completed", "unpublished"]})
    courses = [c for c in courses if "name" in c]
    return sorted(courses, key=lambda c: c.get("id", 0), reverse=True)


def get_assignments(api, course_id):
    return api.get_all(f"/courses/{course_id}/assignments", {"order_by": "position"})


def clean(text):
    return (text or "").replace("\r\n", "\n").strip()


def collect_assignment(api, my_id, course_id, course_name, a, anonymize, log=print):
    """Return comment rows for one assignment."""
    criteria = {c["id"]: c.get("description", "") for c in (a.get("rubric") or [])}
    include = ["submission_comments", "rubric_assessment"]
    if not anonymize:
        include.append("user")
    subs = api.get_all(f"/courses/{course_id}/assignments/{a['id']}/submissions",
                       {"include[]": include}, log)

    rows = []
    for s in subs:
        student = {} if anonymize else {
            "student_name": (s.get("user") or {}).get("sortable_name", ""),
            "student_id": s.get("user_id", ""),
        }
        base = {
            "course_id": course_id,
            "course_name": course_name,
            "assignment_id": a["id"],
            "assignment_name": a.get("name", ""),
            "points_possible": a.get("points_possible", ""),
            "score": s.get("score", ""),
            **student,
        }

        for c in s.get("submission_comments") or []:
            if c.get("author_id") != my_id:
                continue  # skip student replies and other graders
            text = clean(c.get("comment"))
            media = (c.get("media_comment") or {}).get("url", "")
            if not text and not media:
                continue
            rows.append({**base, "comment_type": "general", "rubric_criterion": "",
                         "comment": text or f"[media comment] {media}",
                         "created_at": c.get("created_at", "")})

        # Rubric comments carry no author field; they belong to whoever assessed the rubric.
        for crit_id, r in (s.get("rubric_assessment") or {}).items():
            text = clean((r or {}).get("comments"))
            if text:
                rows.append({**base, "comment_type": "rubric",
                             "rubric_criterion": criteria.get(crit_id, crit_id),
                             "comment": text, "created_at": s.get("graded_at", "")})
    return rows


def collect(api, selections, anonymize, log=print):
    """selections: list of (course_id, course_name, [assignment dicts])."""
    me = api.get("/users/self")
    my_id = me["id"]
    log(f"Signed in as {me.get('name')} (user id {my_id})")
    rows = []
    for course_id, course_name, assignments in selections:
        log(f"\nCourse {course_id}: {course_name}")
        for a in assignments:
            new = collect_assignment(api, my_id, course_id, course_name, a, anonymize, log)
            rows.extend(new)
            log(f"  {a.get('name', '')[:60]:<60} {len(new):>4} comments")
    return rows


def write_csv(rows, course_ids, anonymize):
    fields = ["course_id", "course_name", "assignment_id", "assignment_name"]
    if not anonymize:
        fields += ["student_name", "student_id"]
    fields += ["comment_type", "rubric_criterion", "comment", "score", "points_possible", "created_at"]

    ids = [str(c) for c in course_ids]
    label = "-".join(ids) if len(ids) <= 3 else f"{len(ids)}courses"
    stamp = dt.datetime.now().strftime("%Y-%m-%d_%H%M")
    suffix = "_anon" if anonymize else ""
    out = SCRIPT_DIR / f"canvas_comments_{label}_{stamp}{suffix}.csv"
    with open(out, "w", newline="", encoding="utf-8-sig") as f:  # utf-8-sig so Excel shows accents/quotes correctly
        w = csv.DictWriter(f, fieldnames=fields, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)
    return out


# ----------------------------------------------------------------------------- GUI

def run_gui():
    import tkinter as tk
    from tkinter import ttk, messagebox
    from tkinter.scrolledtext import ScrolledText

    class CheckList(ttk.Frame):
        """A scrollable list of checkboxes, with optional bold header rows."""

        def __init__(self, master, on_toggle=None):
            super().__init__(master)
            self.on_toggle = on_toggle
            self.canvas = tk.Canvas(self, highlightthickness=0, background="white")
            self.scroll = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
            self.inner = tk.Frame(self.canvas, background="white")
            self.inner.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
            self._win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
            self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(self._win, width=e.width))
            self.canvas.configure(yscrollcommand=self.scroll.set)
            self.canvas.pack(side="left", fill="both", expand=True)
            self.scroll.pack(side="right", fill="y")
            self.canvas.bind("<Enter>", lambda e: self.canvas.bind_all("<MouseWheel>", self._wheel))
            self.canvas.bind("<Leave>", lambda e: self.canvas.unbind_all("<MouseWheel>"))
            self.vars = {}  # key -> BooleanVar

        def _wheel(self, event):
            self.canvas.yview_scroll(int(-event.delta / 120) or (-1 if event.delta > 0 else 1), "units")

        def clear(self):
            for w in self.inner.winfo_children():
                w.destroy()
            self.vars = {}

        def add_header(self, text):
            tk.Label(self.inner, text=text, font=("Segoe UI", 9, "bold"), background="white",
                     anchor="w").pack(fill="x", padx=4, pady=(8, 0))

        def add_item(self, key, text, checked=False):
            var = tk.BooleanVar(value=checked)
            self.vars[key] = var
            tk.Checkbutton(self.inner, text=text, variable=var, anchor="w", background="white",
                           activebackground="white", highlightthickness=0, bd=0, command=lambda k=key: self.on_toggle and self.on_toggle(k)
                           ).pack(fill="x", padx=12)

        def checked(self):
            return [k for k, v in self.vars.items() if v.get()]

        def set_all(self, value):
            for v in self.vars.values():
                v.set(value)

        def set_message(self, text):
            self.clear()
            tk.Label(self.inner, text=text, foreground="gray", background="white",
                     anchor="w", justify="left").pack(fill="x", padx=6, pady=6)

    class App(tk.Tk):
        def __init__(self):
            super().__init__()
            self.title("Collect Canvas Grading Comments")
            self.geometry("1000x700")
            self.minsize(760, 520)
            self.q = queue.Queue()
            self.api = None
            self.courses = {}       # course_id -> course dict
            self.assignments = {}   # course_id -> list of assignment dicts (cache)
            self.busy = False
            self.last_output = None
            self.seen = set()       # assignment keys already shown, so ticks survive list rebuilds
            self._build()
            self.after(100, self._poll)

        # ---- layout
        def _build(self):
            pad = {"padx": 8, "pady": 4}
            top = ttk.LabelFrame(self, text="1. Connect to Canvas")
            top.pack(fill="x", **pad)
            ttk.Label(top, text="Canvas URL").grid(row=0, column=0, sticky="w", **pad)
            self.url_var = tk.StringVar(value=BASE_URL)
            ttk.Entry(top, textvariable=self.url_var, width=40).grid(row=0, column=1, sticky="w", **pad)
            ttk.Label(top, text="Access token").grid(row=1, column=0, sticky="w", **pad)
            self.token_var = tk.StringVar(value=load_token())
            token_entry = ttk.Entry(top, textvariable=self.token_var, width=40, show="•")
            token_entry.grid(row=1, column=1, sticky="w", **pad)
            hint = ("loaded from canvas_token.txt / CANVAS_TOKEN" if self.token_var.get()
                    else "paste here (Ctrl+V), or put it in canvas_token.txt next to this script")
            ttk.Label(top, text=hint, foreground="gray").grid(row=1, column=2, sticky="w", **pad)
            self.load_btn = ttk.Button(top, text="Load my courses", command=self.load_courses)
            self.load_btn.grid(row=0, column=2, sticky="w", **pad)

            mid = ttk.PanedWindow(self, orient="horizontal")
            mid.pack(fill="both", expand=True, **pad)

            left = ttk.LabelFrame(mid, text="2. Tick courses")
            self.course_list = CheckList(left, on_toggle=self.course_toggled)
            self.course_list.pack(fill="both", expand=True, padx=4, pady=4)
            self.course_list.set_message("Click “Load my courses”.")
            mid.add(left, weight=2)

            right = ttk.LabelFrame(mid, text="3. Tick assignments")
            btns = ttk.Frame(right)
            btns.pack(fill="x", padx=4, pady=(4, 0))
            ttk.Button(btns, text="Select all", command=lambda: self.assign_list.set_all(True)).pack(side="left")
            ttk.Button(btns, text="Select none", command=lambda: self.assign_list.set_all(False)).pack(side="left", padx=4)
            self.assign_list = CheckList(right)
            self.assign_list.pack(fill="both", expand=True, padx=4, pady=4)
            self.assign_list.set_message("Tick a course to see its assignments.")
            mid.add(right, weight=3)

            bottom = ttk.LabelFrame(self, text="4. Export")
            bottom.pack(fill="x", **pad)
            self.anon_var = tk.BooleanVar(value=False)
            ttk.Checkbutton(bottom, text="Anonymize (leave student names and IDs out of the CSV)",
                            variable=self.anon_var).pack(side="left", **pad)
            self.open_btn = ttk.Button(bottom, text="Open folder", command=self.open_folder)
            self.open_btn.pack(side="right", **pad)
            self.export_btn = ttk.Button(bottom, text="Export comments to CSV", command=self.export)
            self.export_btn.pack(side="right", **pad)

            self.log_box = ScrolledText(self, height=9, state="disabled", font=("Consolas", 9))
            self.log_box.pack(fill="both", padx=8, pady=(0, 8))

        # ---- background work (tkinter must only be touched from the main thread)
        def run_bg(self, work, done=None):
            def target():
                try:
                    result = work()
                    self.q.put(("done", done, result))
                except Exception as e:
                    self.q.put(("error", None, e))
            threading.Thread(target=target, daemon=True).start()

        def _poll(self):
            try:
                while True:
                    kind, fn, payload = self.q.get_nowait()
                    if kind == "log":
                        self._append_log(payload)
                    elif kind == "done":
                        self.set_busy(False)
                        if fn:
                            fn(payload)
                    elif kind == "error":
                        self.set_busy(False)
                        self._append_log(f"ERROR: {payload}")
                        messagebox.showerror("Error", str(payload))
            except queue.Empty:
                pass
            self.after(100, self._poll)

        def log(self, msg):  # safe to call from any thread
            self.q.put(("log", None, msg))

        def _append_log(self, msg):
            self.log_box.configure(state="normal")
            self.log_box.insert("end", msg + "\n")
            self.log_box.see("end")
            self.log_box.configure(state="disabled")

        def set_busy(self, busy):
            self.busy = busy
            state = "disabled" if busy else "normal"
            for b in (self.load_btn, self.export_btn):
                b.configure(state=state)
            self.configure(cursor="watch" if busy else "")

        # ---- actions
        def load_courses(self):
            token = self.token_var.get().strip()
            if not token:
                messagebox.showwarning("Token needed", "Paste your Canvas access token first.")
                return
            self.api = Canvas(self.url_var.get().strip(), token)
            self.assignments = {}
            self.seen = set()
            self.set_busy(True)
            self.course_list.set_message("Loading courses…")
            self.assign_list.set_message("Tick a course to see its assignments.")
            self.log("Loading your courses…")
            self.run_bg(lambda: get_courses(self.api), self.show_courses)

        def show_courses(self, courses):
            self.courses = {c["id"]: c for c in courses}
            self.course_list.clear()
            if not courses:
                self.course_list.set_message("No courses found where you are a teacher.")
                return
            by_term = {}
            for c in courses:
                by_term.setdefault((c.get("term") or {}).get("name") or "No term", []).append(c)
            for term, cs in by_term.items():
                self.course_list.add_header(term)
                for c in cs:
                    self.course_list.add_item(c["id"], f"{c['name']}  ({c['id']})")
            self.log(f"Found {len(courses)} courses.")

        def course_toggled(self, course_id):
            missing = [cid for cid in self.course_list.checked() if cid not in self.assignments]
            if not missing:
                self.show_assignments()
                return
            self.set_busy(True)
            self.log("Loading assignments…")

            def work():
                return {cid: get_assignments(self.api, cid) for cid in missing}

            def done(result):
                self.assignments.update(result)
                self.show_assignments()
            self.run_bg(work, done)

        def show_assignments(self):
            previously = set(self.assign_list.checked())
            self.assign_list.clear()
            courses = [cid for cid in self.course_list.checked() if cid in self.assignments]
            if not courses:
                self.assign_list.set_message("Tick a course to see its assignments.")
                return
            for cid in courses:
                self.assign_list.add_header(self.courses[cid]["name"])
                items = self.assignments[cid]
                if not items:
                    self.assign_list.add_header("   (no assignments)")
                for a in items:
                    key = (cid, a["id"])
                    # keep earlier ticks; a newly added course starts fully ticked
                    checked = key in previously if key in self.seen else True
                    self.seen.add(key)
                    self.assign_list.add_item(key, a.get("name", ""), checked=checked)

        def export(self):
            keys = self.assign_list.checked()
            if not keys:
                messagebox.showwarning("Nothing selected", "Tick at least one assignment.")
                return
            selections = []
            for cid in self.course_list.checked():
                chosen = {aid for c, aid in keys if c == cid}
                assignments = [a for a in self.assignments.get(cid, []) if a["id"] in chosen]
                if assignments:
                    selections.append((cid, self.courses[cid]["name"], assignments))
            anonymize = self.anon_var.get()
            self.set_busy(True)
            self.log(f"\nExporting {len(keys)} assignment(s)…")

            def work():
                rows = collect(self.api, selections, anonymize, self.log)
                return write_csv(rows, [s[0] for s in selections], anonymize), len(rows)

            def done(result):
                out, n = result
                self.last_output = out
                self.log(f"\nSaved {n} comments to:\n  {out}")
                messagebox.showinfo("Done", f"Saved {n} comments to:\n{out.name}")
            self.run_bg(work, done)

        def open_folder(self):
            target = str(SCRIPT_DIR)
            if sys.platform.startswith("win"):
                if self.last_output:
                    subprocess.Popen(["explorer", "/select,", str(self.last_output)])
                else:
                    os.startfile(target)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", target])
            else:
                subprocess.Popen(["xdg-open", target])

    App().mainloop()


# ----------------------------------------------------------------------------- command line

def main():
    if len(sys.argv) == 1:
        run_gui()
        return

    p = argparse.ArgumentParser(description="Export the comments you wrote on Canvas submissions to CSV. "
                                            "Run with no arguments to open the window.")
    p.add_argument("--course", nargs="+", help="Canvas course ID(s)")
    p.add_argument("--assignment", nargs="+", help="Only these assignment ID(s)")
    p.add_argument("--anonymize", action="store_true", help="Leave student names/IDs out of the CSV")
    p.add_argument("--list-courses", action="store_true", help="Show your courses and their IDs")
    p.add_argument("--base-url", default=BASE_URL)
    args = p.parse_args()

    if not args.list_courses and not args.course:
        p.error("give --course <id> (or use --list-courses to find IDs), or run with no arguments for the window")

    token = load_token() or getpass.getpass("Canvas access token (input hidden): ").strip()
    api = Canvas(args.base_url, token)

    try:
        if args.list_courses:
            print(f"{'ID':>8}  {'Term':<24}  Name")
            for c in get_courses(api):
                print(f"{c['id']:>8}  {(c.get('term') or {}).get('name', ''):<24}  {c['name']}")
            return

        wanted = set(args.assignment or [])
        selections = []
        for cid in args.course:
            course = api.get(f"/courses/{cid}")
            assignments = get_assignments(api, cid)
            if wanted:
                assignments = [a for a in assignments if str(a["id"]) in wanted]
            selections.append((cid, course.get("name", ""), assignments))
        rows = collect(api, selections, args.anonymize)
        out = write_csv(rows, args.course, args.anonymize)
        print(f"\nSaved {len(rows)} comments to:\n  {out}")
    except CanvasAuthError as e:
        sys.exit(str(e))


if __name__ == "__main__":
    main()
