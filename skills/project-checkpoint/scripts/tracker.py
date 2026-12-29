#!/usr/bin/env python3
"""Local project tracker (.xlsx) for the project-checkpoint skill.

No account and no network, except `setup`, which downloads openpyxl from PyPI.
Commands print JSON. Commands that write read their input as JSON on stdin.
"""
import argparse
import datetime as dt
import hashlib
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
from contextlib import contextmanager
from pathlib import Path

HOME = Path(os.environ.get("PROJECT_CHECKPOINT_HOME", Path.home() / ".project-checkpoint"))
VENV = HOME / "venv"
VENV_PY = VENV / ("Scripts/python.exe" if os.name == "nt" else "bin/python")

try:
    import openpyxl
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
except ImportError:
    openpyxl = None

DEFAULT_FILE = "project-tracker.xlsx"
STATUSES = ["Todo", "Doing", "Blocked", "Done", "Dropped"]
CLOSED = {"Done", "Dropped"}
ACTIONS = {"ID": 7, "Action": 44, "Done when": 40, "Status": 11, "Due": 13,
           "Minutes": 10, "Owner": 14, "Notes": 50, "Added": 13, "Added by": 16, "Closed": 13}
CHECKPOINTS = {"Date": 18, "Checkpoint": 32, "Done": 50, "In progress": 40,
               "Waiting or blocked": 40, "What worked": 36, "What slowed us": 36,
               "Change next": 36, "Start here": 44, "Logged by": 16}
SETTINGS = {"Setting": 24, "Value": 70}
DEFAULT_LANGUAGE = "English"
KEEP_BACKUPS = 20


class TrackerError(Exception):
    pass


def out(data):
    def plain(v):
        if isinstance(v, dt.datetime) and v.time() == dt.time():
            v = v.date()  # Excel stores a plain date as midnight
        return str(v)
    print(json.dumps(data, ensure_ascii=False, indent=2, default=plain))


def today():
    return dt.date.today()


def as_date(value, field="date"):
    """Accept what Excel stores (datetime) and what people type (YYYY-MM-DD)."""
    if value in (None, ""):
        return None
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    try:
        return dt.date.fromisoformat(str(value).strip())
    except ValueError:
        raise TrackerError(f"{field} must be YYYY-MM-DD, got {value!r}")


def headers(ws):
    """Column positions by header text, so people can reorder or add columns."""
    return {str(c.value).strip(): c.column for c in ws[1] if c.value not in (None, "")}


def sheet(wb, name, required):
    if name not in wb.sheetnames:
        raise TrackerError(f'The "{name}" tab is missing. Restore it or use another file.')
    ws = wb[name]
    cols = headers(ws)
    missing = [h for h in required if h not in cols]
    if missing:
        raise TrackerError(f'The "{name}" tab is missing columns: {", ".join(missing)}')
    return ws, cols


def rows(ws, cols):
    for r in range(2, ws.max_row + 1):
        row = {h: ws.cell(r, c).value for h, c in cols.items()}
        if any(v not in (None, "") for v in row.values()):
            yield r, row


def put(ws, r, c, value):
    cell = ws.cell(r, c)
    cell.value = value
    if isinstance(value, str):
        cell.data_type = "s"  # text starting with "=" must stay text, never a formula
    if isinstance(value, dt.date):
        cell.number_format = "yyyy-mm-dd hh:mm" if isinstance(value, dt.datetime) else "yyyy-mm-dd"
    cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")


def append(ws, cols, record):
    r = max([n for n, _ in rows(ws, cols)], default=1) + 1
    for h, v in record.items():
        put(ws, r, cols[h], v)
    return r


def style(ws, spec):
    for i, (h, width) in enumerate(spec.items(), 1):
        c = ws.cell(1, i, h)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F2937")
        c.alignment = Alignment(vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "A2"


def new_workbook(project, goal, limit, language):
    wb = openpyxl.Workbook()
    wb.active.title = "Overview"
    a = wb.create_sheet("Actions")
    style(a, ACTIONS)
    col = get_column_letter(list(ACTIONS).index("Status") + 1)
    dv = DataValidation(type="list", formula1='"' + ",".join(STATUSES) + '"', allow_blank=True)
    a.add_data_validation(dv)
    dv.add(f"{col}2:{col}1000")
    area = f"A2:{get_column_letter(len(ACTIONS))}1000"
    for status, colour in (("Done", "E5E7EB"), ("Dropped", "E5E7EB"),
                           ("Blocked", "FEE2E2"), ("Doing", "DBEAFE")):
        a.conditional_formatting.add(area, FormulaRule(
            formula=[f'${col}2="{status}"'], fill=PatternFill("solid", bgColor=colour)))
    style(wb.create_sheet("Checkpoints"), CHECKPOINTS)
    s = wb.create_sheet("Settings")
    style(s, SETTINGS)
    for r, (k, v) in enumerate((("Project", project), ("Goal", goal),
                                ("Daily limit (minutes)", limit),
                                ("Language", language)), 2):
        put(s, r, 1, k)
        put(s, r, 2, v)
    return wb


def load(path):
    if not path.exists():
        raise TrackerError(f"No tracker at {path}. Run init first.")
    try:
        return openpyxl.load_workbook(path)
    except Exception as e:
        raise TrackerError(f"Could not open {path}: {e}")


def read(wb):
    ws, cols = sheet(wb, "Settings", SETTINGS)
    settings = {r["Setting"]: r["Value"] for _, r in rows(ws, cols)}
    settings["Language"] = settings.get("Language") or DEFAULT_LANGUAGE
    ws, cols = sheet(wb, "Actions", ACTIONS)
    actions, problems = [], []
    for n, row in rows(ws, cols):
        try:
            row["Due"] = as_date(row["Due"], "Due")
        except TrackerError as e:
            problems.append(f"Actions row {n}: {e}")
            row["Due"] = None
        if row["Status"] not in STATUSES:
            problems.append(f"Actions row {n}: unknown status {row['Status']!r}")
        if row["ID"] in (None, ""):
            problems.append(f"Actions row {n}: no ID, so it cannot be updated from here")
        actions.append(row)
    ws, cols = sheet(wb, "Checkpoints", CHECKPOINTS)
    return settings, actions, [r for _, r in rows(ws, cols)], problems


def is_open(a):
    return a["Status"] not in CLOSED


def due_order(a):
    return (a["Due"] or dt.date.max, str(a["ID"]))


def minutes_by_day(actions):
    totals = {}
    for a in actions:
        if is_open(a) and a["Due"] and isinstance(a["Minutes"], (int, float)):
            totals[a["Due"].isoformat()] = totals.get(a["Due"].isoformat(), 0) + a["Minutes"]
    return dict(sorted(totals.items()))


def overview(wb):
    """Rebuild the Overview tab with plain values, so file previews show it too."""
    settings, actions, checks, _ = read(wb)
    if "Overview" in wb.sheetnames:
        i = wb.sheetnames.index("Overview")
        wb.remove(wb["Overview"])
    else:
        i = 0
    ws = wb.create_sheet("Overview", i)
    wb.active = i
    for other in wb.worksheets:
        other.sheet_view.tabSelected = other is ws
    ws.sheet_view.showGridLines = False
    for letter, w in zip("ABCD", (24, 60, 14, 14)):
        ws.column_dimensions[letter].width = w
    opened = sorted((a for a in actions if is_open(a)), key=due_order)
    done = sum(a["Status"] == "Done" for a in actions)
    late = sum(bool(a["Due"] and a["Due"] < today()) for a in opened)
    last = checks[-1] if checks else None
    lines = [
        ("Project", settings.get("Project")), ("Goal", settings.get("Goal")),
        ("Updated", today()),
        ("Actions", f"{done} done, {len(opened)} open, {late} overdue"),
        ("Last checkpoint", f"{as_date(last['Date'])}: {last['Checkpoint']}" if last else "None yet"),
        ("Start here", last["Start here"] if last else None),
        ("Change next", last["Change next"] if last else None),
    ]
    for r, (k, v) in enumerate(lines, 1):
        put(ws, r, 1, k)
        put(ws, r, 2, v)
        ws.cell(r, 1).font = Font(name="Calibri", bold=True)
        ws.cell(r, 2).alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
    r = len(lines) + 2
    for c, h in enumerate(("ID", "Next actions", "Due", "Status"), 1):
        put(ws, r, c, h)
        ws.cell(r, c).font = Font(name="Calibri", bold=True, color="FFFFFF")
        ws.cell(r, c).fill = PatternFill("solid", fgColor="1F2937")
    for a in opened[:10]:
        r += 1
        for c, h in enumerate(("ID", "Action", "Due", "Status"), 1):
            put(ws, r, c, a[h])
        if a["Due"] and a["Due"] < today():
            ws.cell(r, 3).font = Font(name="Calibri", bold=True, color="B91C1C")
    put(ws, r + 2, 1, "This tab is rebuilt at every checkpoint. Edit the other tabs instead.")
    ws.cell(r + 2, 1).font = Font(name="Calibri", italic=True, color="6B7280")
    ws.cell(r + 2, 1).alignment = Alignment(wrap_text=False)


@contextmanager
def one_writer(path):
    """Several agents may share one tracker, so only one command may change it at a time."""
    folder = HOME / "locks"
    folder.mkdir(parents=True, exist_ok=True)
    lock = folder / hashlib.sha256(str(path).encode()).hexdigest()[:12]
    deadline = time.monotonic() + 30
    while True:
        try:
            os.close(os.open(lock, os.O_CREAT | os.O_EXCL))
            break
        except (FileExistsError, PermissionError):  # Windows reports a busy file as the latter
            if time.monotonic() > deadline:
                raise TrackerError(f"Another agent is still writing. If none is running, delete {lock}")
            time.sleep(0.1)
    try:
        yield
    finally:
        lock.unlink(missing_ok=True)


def check_not_open(path):
    for lock in (path.with_name("~$" + path.name), path.with_name(f".~lock.{path.name}#")):
        if lock.exists():
            raise TrackerError(f"{path.name} is open in a spreadsheet app. Save and close it, then "
                               f"try again. If it is not open, delete the leftover file {lock.name}.")


def save(wb, path):
    """Back up, write to a temp file, then swap, so a crash never leaves half a file."""
    check_not_open(path)
    backup = None
    if path.exists():
        folder = HOME / "backups" / hashlib.sha256(str(path).encode()).hexdigest()[:12]
        folder.mkdir(parents=True, exist_ok=True)
        backup = folder / f"{path.stem}-{dt.datetime.now():%Y%m%d-%H%M%S-%f}.xlsx"
        shutil.copy2(path, backup)
        for old in sorted(folder.glob("*.xlsx"))[:-KEEP_BACKUPS]:
            old.unlink()
    overview(wb)
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=path.parent)
    os.close(fd)
    try:
        wb.save(tmp)
        if path.exists():
            shutil.copymode(path, tmp)
        else:
            os.chmod(tmp, 0o644)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)
    return backup


def git_state(path):
    """Would git pick this file up? Trackers often hold private notes."""
    def git(*args):
        return subprocess.run(["git", "-C", str(path.parent), *args],
                              capture_output=True, text=True).returncode
    try:
        if git("rev-parse", "--is-inside-work-tree") != 0:
            return "not in a git repo"
        if git("ls-files", "--error-unmatch", path.name) == 0:
            return "tracked"
        return "ignored" if git("check-ignore", "-q", path.name) == 0 else "not ignored"
    except OSError:
        return "unknown (git not found)"


def stdin_json():
    try:
        data = json.load(sys.stdin)
    except json.JSONDecodeError as e:
        raise TrackerError(f"Input is not valid JSON: {e}")
    if not isinstance(data, dict):
        raise TrackerError("Input must be a JSON object")
    return data


def as_minutes(value):
    if value is not None and (isinstance(value, bool) or not isinstance(value, (int, float))
                              or value <= 0):
        raise TrackerError(f"minutes must be a positive number, got {value!r}")
    return value


def only_keys(data, allowed, where):
    unknown = sorted(set(data) - set(allowed))
    if unknown:
        raise TrackerError(f"Unknown fields in {where}: {', '.join(unknown)}. "
                           f"Allowed: {', '.join(allowed)}")


def cmd_init(args, path):
    if path.exists():
        raise TrackerError(f"{path} already exists. Nothing was changed.")
    save(new_workbook(args.project, args.goal, args.daily_limit, args.language), path)
    out({"created": path, "git": git_state(path)})


def cmd_show(args, path):
    if not path.exists():
        out({"exists": False, "file": path})
        return
    settings, actions, checks, problems = read(load(path))
    out({"exists": True, "file": path, "today": today(), "git": git_state(path),
         "settings": settings,
         "open_actions": sorted((a for a in actions if is_open(a)), key=due_order),
         "overdue": [a["ID"] for a in actions if is_open(a) and a["Due"] and a["Due"] < today()],
         "planned_minutes_by_day": minutes_by_day(actions),
         "counts": {s: sum(a["Status"] == s for a in actions) for s in STATUSES},
         "recent_checkpoints": checks[-3:], "problems": problems})


def apply_updates(wb, updates):
    ws, cols = sheet(wb, "Actions", ACTIONS)
    index = {str(r["ID"]): (n, r) for n, r in rows(ws, cols) if r["ID"] not in (None, "")}
    for u in updates:
        only_keys(u, ["id", "status", "note", "due", "minutes"], "updates")
        key = str(u.get("id"))
        if key not in index:
            raise TrackerError(f"No action with ID {key}")
        n, row = index[key]
        status = u.get("status")
        if row["Status"] in CLOSED:
            raise TrackerError(f"{key} is already {row['Status']}. Closed actions are not changed.")
        if status and status not in STATUSES:
            raise TrackerError(f"Status must be one of: {', '.join(STATUSES)}")
        if status == "Done" and not u.get("note"):
            raise TrackerError(f"{key}: marking Done needs a note that names the evidence")
        if status:
            put(ws, n, cols["Status"], status)
            if status in CLOSED:
                put(ws, n, cols["Closed"], today())
        if u.get("due"):
            put(ws, n, cols["Due"], as_date(u["due"], "due"))
        if u.get("minutes") is not None:
            put(ws, n, cols["Minutes"], as_minutes(u["minutes"]))
        if u.get("note"):
            old = ws.cell(n, cols["Notes"]).value
            line = f"{today()}: {u['note']}"
            put(ws, n, cols["Notes"], f"{old}\n{line}" if old else line)


def updated(path, updates):
    ids = {str(u["id"]) for u in updates}
    return [a for a in read(load(path))[1] if str(a["ID"]) in ids]


def cmd_update(args, path):
    data = stdin_json()
    only_keys(data, ["updates"], "input")
    if not data.get("updates"):
        raise TrackerError("No updates given")
    wb = load(path)
    apply_updates(wb, data["updates"])
    backup = save(wb, path)
    out({"file": path, "backup": backup, "updated_actions": updated(path, data["updates"])})


def cmd_checkpoint(args, path):
    data = stdin_json()
    fields = {"name": "Checkpoint", "done": "Done", "in_progress": "In progress",
              "waiting": "Waiting or blocked", "worked": "What worked",
              "slowed": "What slowed us", "change_next": "Change next",
              "start_here": "Start here", "agent": "Logged by"}
    only_keys(data, [*fields, "updates"], "checkpoint")
    if not data.get("name"):
        raise TrackerError("A checkpoint needs a name")
    if not data.get("start_here"):
        raise TrackerError("A checkpoint needs start_here, so the next session knows where to begin")
    if not data.get("agent"):
        raise TrackerError("A checkpoint needs agent: the app you run in, such as Codex")
    wb = load(path)
    apply_updates(wb, data.get("updates", []))
    record = {"Date": dt.datetime.now().replace(second=0, microsecond=0)}
    for key, header in fields.items():
        value = data.get(key)
        record[header] = "\n".join(map(str, value)) if isinstance(value, list) else value
    ws, cols = sheet(wb, "Checkpoints", CHECKPOINTS)
    append(ws, cols, record)
    backup = save(wb, path)
    out({"file": path, "backup": backup, "saved_checkpoint": read(load(path))[2][-1],
         "updated_actions": updated(path, data.get("updates", []))})


def cmd_add(args, path):
    data = stdin_json()
    only_keys(data, ["actions", "agent"], "input")
    if not data.get("agent"):
        raise TrackerError("Adding actions needs agent: the app you run in, such as Codex")
    wb = load(path)
    ws, cols = sheet(wb, "Actions", ACTIONS)
    existing = [r for _, r in rows(ws, cols)]
    titles = {str(r["Action"]).strip().lower() for r in existing if is_open(r)}
    number = max([int(str(r["ID"])[1:]) for r in existing
                  if str(r["ID"])[:1] == "A" and str(r["ID"])[1:].isdigit()], default=0)
    added = []
    for item in data.get("actions") or []:
        only_keys(item, ["action", "done_when", "due", "minutes", "owner", "notes"], "actions")
        if not item.get("action") or not item.get("done_when"):
            raise TrackerError("Every action needs an action and a done_when")
        if item["action"].strip().lower() in titles:
            raise TrackerError(f"Already on the open list: {item['action']}")
        titles.add(item["action"].strip().lower())
        number += 1
        added.append(f"A{number}")
        append(ws, cols, {
            "ID": added[-1], "Action": item["action"], "Done when": item["done_when"],
            "Status": "Todo", "Due": as_date(item.get("due"), "due"), "Minutes": as_minutes(item.get("minutes")),
            "Owner": item.get("owner"), "Notes": item.get("notes"), "Added": today(), "Added by": data["agent"]})
    if not added:
        raise TrackerError("No actions given")
    backup = save(wb, path)
    settings, actions, _, _ = read(load(path))
    limit = settings.get("Daily limit (minutes)")
    over = {d: m for d, m in minutes_by_day(actions).items()
            if isinstance(limit, (int, float)) and m > limit}
    out({"file": path, "backup": backup, "added": [a for a in actions if a["ID"] in added],
         "days_over_limit": over})


def cmd_language(args, path):
    name = args.name.strip()
    if not name:
        raise TrackerError("Give a language name, such as English or Spanish")
    wb = load(path)
    ws, cols = sheet(wb, "Settings", SETTINGS)
    row = next((n for n, r in rows(ws, cols) if r["Setting"] == "Language"), None)
    if row:
        put(ws, row, cols["Value"], name)
    else:  # trackers made before this setting existed
        append(ws, cols, {"Setting": "Language", "Value": name})
    backup = save(wb, path)
    out({"file": path, "backup": backup, "language": read(load(path))[0]["Language"]})


def cmd_setup(args, path):
    if openpyxl:
        out({"ready": True, "python": sys.executable})
        return
    import venv
    venv.create(VENV, with_pip=True)
    subprocess.run([str(VENV_PY), "-m", "pip", "install", "--quiet", "openpyxl>=3.1,<4"],
                   check=True)
    out({"ready": True, "python": VENV_PY})


def main():
    for stream in (sys.stdin, sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8")  # Windows consoles default to a legacy code page
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--file", default=os.environ.get("PROJECT_TRACKER", DEFAULT_FILE),
                   help="tracker path (default: $PROJECT_TRACKER or ./project-tracker.xlsx)")
    sub = p.add_subparsers(dest="cmd", required=True)
    sub.add_parser("setup", help="install openpyxl in a private environment")
    i = sub.add_parser("init", help="create the tracker")
    i.add_argument("--project", required=True)
    i.add_argument("--goal", default="")
    i.add_argument("--daily-limit", type=int, default=120)
    i.add_argument("--language", default=DEFAULT_LANGUAGE)
    lang = sub.add_parser("language", help="set the language for reports and new tracker text")
    lang.add_argument("name")
    sub.add_parser("show", help="print open actions and recent checkpoints")
    sub.add_parser("checkpoint", help="save a checkpoint (JSON on stdin)")
    sub.add_parser("update", help="change existing actions (JSON on stdin)")
    sub.add_parser("add", help="add approved actions (JSON on stdin)")
    args = p.parse_args()
    path = Path(args.file).expanduser().resolve()
    if not openpyxl and args.cmd != "setup":
        if VENV_PY.exists() and Path(sys.prefix) != VENV:
            sys.exit(subprocess.run([str(VENV_PY), os.path.abspath(__file__), *sys.argv[1:]]).returncode)
        sys.exit("Error: openpyxl is not installed. Run the setup command once.")
    try:
        if args.cmd in ("setup", "show"):
            {"setup": cmd_setup, "show": cmd_show}[args.cmd](args, path)
        else:
            with one_writer(path):
                {"init": cmd_init, "language": cmd_language, "checkpoint": cmd_checkpoint,
                 "update": cmd_update, "add": cmd_add}[args.cmd](args, path)
    except (TrackerError, OSError, subprocess.CalledProcessError) as e:
        sys.exit(f"Error: {e}")


if __name__ == "__main__":
    main()
