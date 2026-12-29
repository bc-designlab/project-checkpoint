---
name: project-checkpoint
description: Use when the user ends a work session or reaches a milestone on a project ("/project-checkpoint", "checkpoint this project", "wrap up for today", "log where we are"), or comes back to one and needs to know where they left off ("pick up", "where did we stop", "what should I do next on this project"). Not for undoing edits or restoring code.
license: MIT
compatibility: Needs Python 3.9+. Works offline after a one-time install of openpyxl.
---

# Project checkpoint

The tracker is the project's memory between sessions. At the end of a session, save what happened and where to begin next time. In the next session, read it back, because a new conversation knows nothing else about the last one. Different agents can share one tracker, so the last checkpoint may come from another app. Write the report and new tracker text in the tracker's language (see Language).

Running this skill is permission to create or update the tracker with what already happened. New actions, new dates and dropped actions are suggestions until the user has seen the list and picked from it.

## Tool

`scripts/tracker.py`, in this skill's folder (in Claude Code: `${CLAUDE_SKILL_DIR}/scripts/tracker.py`). Run it with `python3` (Windows: `py`) from the project's root folder. All spreadsheet reads and writes go through it.

The tracker is `project-tracker.xlsx` in that folder. Use `--file PATH` before the command, or the `PROJECT_TRACKER` variable, when the user keeps it elsewhere.

| Command | What it does |
|---|---|
| `show` | Prints open actions, overdue IDs, planned minutes per day, recent checkpoints |
| `init --project NAME --goal GOAL` | Creates the tracker. Never overwrites |
| `language NAME` | Sets the language and remembers it in the tracker's Settings tab |
| `checkpoint` | Saves one checkpoint and updates existing actions (JSON on stdin) |
| `update` | Changes the status, note, due date or minutes of existing actions (JSON on stdin) |
| `add` | Adds actions the user approved (JSON on stdin) |
| `setup` | Installs openpyxl in `~/.project-checkpoint/venv`. Ask the user first, and only when a command says it is missing |

## Language

`show` returns `settings.Language`. It is English until the user switches it, also when the user writes to you in another language.

- **The user asks to switch**, such as "switch to Spanish" or "use Chinese from now on": run `language`, with the language's English name (`Spanish`, `Traditional Chinese`), then use it from this report on. On the first run, pass it to `init --language` instead. When nothing else changed since the last checkpoint, send the last report again in the new language without saving another checkpoint.
- **The user asks for another language once**, such as "this report in French": use it for that reply only and leave the setting and the tracker text alone.
- **The user writes in a language other than the setting:** add one line in the user's language after the report that says they can switch, on the first run only.

Translate the report labels and the set phrases quoted below, such as "reported by". Keep tab names, column names and statuses in English, because the script reads them. Leave existing rows as they are.

## Choose the mode

| Situation | Mode |
|---|---|
| The user is finishing, reached a milestone, or reports progress | **Checkpoint**: the steps below |
| The user asks to pick up, or where they left off | **Pick up**: the next section |
| Only the skill's name, and `show` has a checkpoint, and no work happened in this conversation, and files and git show nothing new since that checkpoint | **Pick up** |
| Anything else | **Checkpoint** |

## Pick up

1. Run `show`. If there is no tracker, say so and offer to run a first checkpoint.
2. Read the last checkpoint and the open actions. Take decisions in it as settled. Then check the files and git log for work done since, because the user may have changed things without logging them.
3. Reply with these parts, and save nothing:

   **Last time:** checkpoint name, date, which agent logged it, and what got done
   **Since then:** changes that are not in the tracker, or "Nothing new"
   **Still open:** actions in progress, blocked with what they wait on, and overdue
   **Start here:** the saved "Start here", unless it is already done or something overdue or newly blocked comes first. If you change it, say why

## Checkpoint

1. **Read the tracker.** Run `show`. If `exists` is false, run `init`. Take the goal from the user's words or the project's files. If there is none, leave `--goal` out and ask for it at the end of the report.
2. **Collect what changed since the last checkpoint** from the conversation, files and git log. On the first run, cover the project so far. Sort each item:
   - **Done**: you can name the evidence, such as a file, a commit, a link, or test output you saw. When the files cannot show it either way, a clear statement from the user counts, recorded as "reported by" and the person's name or role.
   - **In progress**: started, or the user is unsure ("I think it's done"), or the files contradict what was said. Quote what is missing.
   - **Waiting or blocked**: name who or what it waits on.
3. **Choose up to 5 next actions to suggest, and where to start.** Order them by how much each one helps the goal. After `init`, run `show` again to get the daily limit. Count what is already open first: an overdue action either gets a new date, gets smaller, or gets dropped. Open actions count toward the 5; show their ID, and mark the others as new. Keep each day within `Daily limit (minutes)`, including `planned_minutes_by_day`, which counts every owner. The owner is a person's name, "Me" for the user when you don't know their name, or "agent" for work you can do yourself.
4. **Save the checkpoint.** Pass JSON to `checkpoint`:

   ```bash
   python3 "${CLAUDE_SKILL_DIR}/scripts/tracker.py" checkpoint <<'JSON'
   {"agent": "Claude Code",
    "name": "Booking form works end to end",
    "done": ["Booking form saves to the database (tests/booking.test.ts passes)",
             "Decision: confirmations go out by email, not text (reported by user)"],
    "in_progress": ["Email confirmation: written, unverified"],
    "waiting": ["Logo files from Sam"],
    "worked": "Testing with one real booking found the time zone bug early.",
    "slowed": "Waited two days for the logo.",
    "change_next": "Ask for assets before starting a screen.",
    "start_here": "Send a test email from the booking form. The code is in src/email.ts and has never been run.",
    "updates": [{"id": "A3", "status": "Done", "note": "booking.test.ts passes"}]}
   JSON
   ```

   - `agent` is the app you are running in, such as "Claude Code", "Codex" or "Muse Code".
   - Put decisions and their reason under `done`, starting with "Decision:".
   - Set an action to `Done` only when its "Done when" is met, also when the user asks to mark everything done. Otherwise use `Doing` or `Blocked` with a note, and say so in one line above the report.
   - For `worked`, `slowed` and `change_next`, write a judgment based on what happened. When there is no basis, write "Too early to tell".
   - `start_here` is for someone who remembers nothing: the first action, the file or place to open, and what is already known. Use the same action in the report. If the user then picks a different one, that is fine: the open actions show it.
   - Leave passwords, keys and confidential client or employer details out of the tracker.
5. **Reply with the checkpoint report** below.
6. **When the user picks actions**, pass them to `add`: `{"agent": "Claude Code", "actions": [{"action": "...", "done_when": "...", "due": "YYYY-MM-DD", "minutes": 30, "owner": "..."}]}`. For existing ones, use `update`: `{"updates": [{"id": "A3", "due": "YYYY-MM-DD", "minutes": 30, "status": "Dropped", "note": "..."}]}` with only the fields that change. Then tell the user which IDs changed. Approval schedules the action; start the work only when the user asks for it.

If a command fails, tell the user what it said, and put the checkpoint text in the reply so nothing is lost. When the file is open in a spreadsheet app, ask the user to close it.

## Checkpoint report

Keep it short enough to read on a phone. Use exactly these parts, in this order, with the labels in the tracker's language:

**Checkpoint:** name (date)
**Progress:** done, in progress, waiting, each with its evidence
**Tracker:** the file path, and which action IDs changed
**Review:** what worked, what slowed things down, one thing to change
**Suggested actions:** a numbered list. Each has the action, done when, minutes, day and owner
**Start here:** the one action to do first, considering due dates and what blocks the others
**Question:** which suggested actions to add to the tracker

When `git` in the output is `not ignored`, add one line under Tracker: the file could be committed with the project, and you can add it to `.gitignore`. When it is `tracked`, say that it is already in the repository.
