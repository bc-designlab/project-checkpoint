# project-checkpoint

A local project memory for AI coding agents. Checkpoint your work, then pick up where you left off.

![The tracker's Overview and Actions tabs, using a fictional seed library project](examples/tracker.png)

AI agents forget yesterday's conversation, and they can't see what you did in another agent. This skill gives your project one shared memory: an Excel file in the project folder.

- **When you stop for the day,** run it. The agent recaps what got done, updates the file and suggests what to do next.
- **When you come back,** say "pick up" in a new chat. The agent reads the file and tells you where you stopped and what to start with.
- **When you switch agents,** open the same folder. They are meant to share the same file, and each entry shows which agent wrote it. A handover between two different agents on a real project is not tested yet.

You don't need an account. The tracker is a normal `.xlsx` file on your computer that you can open and edit in Excel, Numbers or LibreOffice. Google Sheets opens an uploaded copy, so changes you make there don't reach the file your agent reads.

## Quick start

You need Python 3.9 or later and Node.js. No Node.js, or another agent? See [Install](#install).

**1. Install it** for Claude Code and Codex:

```bash
npx skills add bc-designlab/project-checkpoint -g -a claude-code -a codex
```

**2. When you stop for the day,** open your project folder in your agent and run:

In Codex:

```text
$project-checkpoint I'm done for today
```

In Claude Code:

```text
/project-checkpoint I'm done for today
```

The first run asks to install one Python package, `openpyxl`.

**3. The next day,** open a new chat in the same folder and run:

In Codex:

```text
$project-checkpoint pick up
```

In Claude Code:

```text
/project-checkpoint pick up
```

## Which agents it works with

**Tested**

| Agent | How to run it | What was tested |
|---|---|---|
| Codex | `$project-checkpoint`, or pick it from `/skills` | On macOS: install, saving a checkpoint, and picking up in a new chat |
| Claude Code | `/project-checkpoint` | On Linux: install, and the command shows up in Claude Code 2.1. Claude agents followed the skill's instructions for saving and picking up, but a full run from the command itself is not tested yet |

**Not tested, based only on each product's docs**

| Agent | How to run it | Docs |
|---|---|---|
| Muse Code | `/project-checkpoint` | [Meta](https://dev.meta.ai/docs/muse-code/extending) |
| GitHub Copilot in VS Code and Copilot CLI | `/project-checkpoint` | [VS Code](https://code.visualstudio.com/docs/agent-customization/agent-skills), [Copilot CLI](https://docs.github.com/en/copilot/how-tos/copilot-cli/customize-copilot/add-skills) |
| Google Antigravity | `/project-checkpoint` | [Google](https://antigravity.google/docs/skills) |
| Gemini CLI | Ask: "Use the project-checkpoint skill" | [Gemini CLI](https://geminicli.com/docs/cli/using-agent-skills/) |

Windows is not tested either.

**Apps that can't install it**

In the Muse app, and in chat apps on the web or phone, use [read-only-prompt.md](read-only-prompt.md). The app can then read your tracker and write a summary for another agent to save. Not tested in those apps yet.

It is not called `/checkpoint` because Claude Code already uses that name for its built-in `/rewind` command.

## Install

For Claude Code and Codex, the command in [Quick start](#quick-start) is enough. For other agents, or without Node.js, download the files first:

```bash
git clone https://github.com/bc-designlab/project-checkpoint.git
cd project-checkpoint
```

Then copy the skill to where your agent looks for it. If you use several agents, run each line that applies.

```bash
# Claude Code
mkdir -p ~/.claude/skills && cp -R skills/project-checkpoint ~/.claude/skills/

# Codex, Muse Code, Antigravity CLI and Gemini CLI
mkdir -p ~/.agents/skills && cp -R skills/project-checkpoint ~/.agents/skills/

# GitHub Copilot in VS Code and Copilot CLI
mkdir -p ~/.copilot/skills && cp -R skills/project-checkpoint ~/.copilot/skills/

# Antigravity app and IDE
mkdir -p ~/.gemini/config/skills && cp -R skills/project-checkpoint ~/.gemini/config/skills/
```

Some agents have their own install command:

```bash
muse skills install ./skills/project-checkpoint --scope user
gemini skills install https://github.com/bc-designlab/project-checkpoint --path skills/project-checkpoint
```

Open a new chat in your project folder and run the skill. The first run asks to install one Python package, `openpyxl`, in `~/.project-checkpoint`. After that the script works offline.

## At the end of the day

Run `/project-checkpoint` (in Codex, `$project-checkpoint`).

1. The agent reads the tracker, or creates one the first time.
2. It compares what you said with your files and git history. If you say the form is finished but the code still has a TODO, it logs the form as in progress and tells you why.
3. It saves what is done, in progress and blocked, what you decided, and where to start next time.
4. It gives you a short report with up to 5 suggested actions.
5. It adds only the actions you pick.

> **Checkpoint:** Borrow form layout is ready (Dec 29, 2026)<br>
> **Progress:** Done: form layout (`borrow.html`), first 3 varieties (`seeds.csv`). In progress: saving requests, `borrow.html` still has a TODO for the submit handler. Waiting: label paper size from Kim.<br>
> **Tracker:** `project-tracker.xlsx`. A1 is Done, A2 is Doing, A4 is Blocked.<br>
> **Review:** Starting with 3 varieties showed what the form needs. Next time, send one test request before calling the form done.<br>
> **Suggested actions:**
> 1. A2: Make the form save requests. Done when a test request appears in `requests.csv`. 60 min, Dec 30, agent.
> 2. New: Ask one neighbour to borrow a seed. Done when their request is saved without help. 20 min, Dec 31, Ana.
>
> **Start here:** A2.<br>
> **Question:** Should I add number 2 to the tracker?

## The next day, or in another agent

Open a new chat in the same folder and run `/project-checkpoint pick up`. The agent reads the last checkpoint and looks for changes since. It saves nothing.

> **Last time:** Borrow form layout is ready (Dec 29, 2026, logged by Claude Code). Form layout and first 3 varieties done.<br>
> **Since then:** Nothing new.<br>
> **Still open:** A2 is in progress. A4 waits for the label paper size from Kim.<br>
> **Start here:** A2. Add the submit handler in `borrow.html`, then send one test request.

An agent reads the tracker only when you run the skill. To have it read at the start of every session, add this line to your project's `CLAUDE.md` or `AGENTS.md`:

```text
At the start of a session, use the project-checkpoint skill to pick up.
```

## Change the language

Reports and tracker text are in English by default, even if you write to the agent in another language. To switch, run `/project-checkpoint switch to Spanish`. The choice is saved in that tracker, so every agent that uses it follows. Say "switch to English" to go back. For a single report, say "this report in Spanish".

Tab names, column names and statuses stay in English, and existing rows are not translated.

## The tracker

| Tab | What it holds |
|---|---|
| Overview | Goal, counts, where to start and next actions. Rebuilt every time, so don't edit it |
| Actions | Each action with "Done when", status, due date, minutes, owner, notes and the agent that added it |
| Checkpoints | One row per checkpoint, with where to start next time and the agent that logged it |
| Settings | Project name, goal, daily limit in minutes (120 by default) and language |

You can edit rows, reorder columns, and add your own columns and tabs. Keep the original column names.

Each project folder gets its own tracker. To use one tracker from any folder, set `PROJECT_TRACKER` to its path.

## Privacy and safety

- The script sends nothing over the network, except when it installs `openpyxl`. Your agent still sends what it reads to its AI provider, as it does with any file.
- If your project is in git, the skill warns you when the tracker could be committed.
- Before each change it saves a copy in `~/.project-checkpoint/backups` and keeps the last 20.
- It will not write while Excel or LibreOffice has the file open. It cannot detect Numbers, so close the file there first.
- Charts and images you add to the workbook may be lost when the skill saves, because `openpyxl` does not keep all of them.

## Tests

```bash
pip install openpyxl
python3 -m unittest discover tests
```

## License

MIT

---

Made by [Bin Chen](https://bchen.design/)
