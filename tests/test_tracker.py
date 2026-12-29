import datetime as dt
import json
import os
import subprocess
import sys
import tempfile
import unittest
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import openpyxl

SCRIPT = Path(__file__).parents[1] / "skills/project-checkpoint/scripts/tracker.py"
TODAY = dt.date.today()


class TrackerTest(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name).resolve() / "my project"
        self.dir.mkdir()
        self.file = self.dir / "project-tracker.xlsx"
        self.env = {**os.environ, "PROJECT_CHECKPOINT_HOME": str(self.dir.parent / "home")}
        self.env.pop("PROJECT_TRACKER", None)

    def run_cmd(self, *args, data=None, ok=True):
        if args[0] in ("add", "checkpoint") and data is not None:
            data = {"agent": "Codex", **data}
        p = subprocess.run([sys.executable, str(SCRIPT), *args], cwd=self.dir, env=self.env,
                           input=json.dumps(data) if data is not None else "",
                           capture_output=True, text=True, encoding="utf-8")
        if ok:
            self.assertEqual(p.returncode, 0, p.stderr)
            return json.loads(p.stdout)
        self.assertNotEqual(p.returncode, 0, p.stdout)
        self.assertNotIn("Traceback", p.stderr)
        return p.stderr

    def init(self):
        return self.run_cmd("init", "--project", "Seed library", "--goal", "Open in March")

    def add(self, *titles, **extra):
        return self.run_cmd("add", data={"actions": [
            {"action": t, "done_when": "It works", **extra} for t in titles]})

    def test_first_run_then_never_overwrites(self):
        self.assertFalse(self.run_cmd("show")["exists"])
        self.init()
        before = self.file.read_bytes()
        self.assertIn("already exists", self.run_cmd(
            "init", "--project", "Other", ok=False))
        self.assertEqual(before, self.file.read_bytes())

    def test_checkpoint_round_trip(self):
        self.init()
        self.add("Print labels")
        r = self.run_cmd("checkpoint", data={
            "name": "Café labels ✓", "done": ["one", "two"], "change_next": "Ask earlier", "start_here": "Test the form",
            "updates": [{"id": "A1", "status": "Done", "note": "labels.pdf"}]})
        self.assertEqual(r["saved_checkpoint"]["Done"], "one\ntwo")
        self.assertEqual(r["updated_actions"][0]["Status"], "Done")
        self.assertIn("labels.pdf", r["updated_actions"][0]["Notes"])
        shown = self.run_cmd("show")
        self.assertEqual(shown["open_actions"], [])
        self.assertEqual(shown["recent_checkpoints"][0]["Checkpoint"], "Café labels ✓")
        self.assertEqual(shown["recent_checkpoints"][0]["Start here"], "Test the form")
        self.assertEqual(shown["recent_checkpoints"][0]["Logged by"], "Codex")

    def test_done_needs_evidence_and_closed_stays_closed(self):
        self.init()
        self.add("Print labels")
        before = self.file.read_bytes()
        self.run_cmd("checkpoint", data={"name": "x", "start_here": "s", "updates": [{"id": "A1", "status": "Done"}]}, ok=False)
        self.assertEqual(before, self.file.read_bytes())
        self.run_cmd("checkpoint", data={"name": "x", "start_here": "s", "updates": [{"id": "A1", "status": "Done", "note": "pdf"}]})
        self.run_cmd("checkpoint", data={"name": "y", "start_here": "s", "updates": [{"id": "A1", "status": "Todo"}]}, ok=False)

    def test_bad_input_changes_nothing(self):
        self.init()
        before = self.file.read_bytes()
        for cmd, data in (("add", {"actions": [{"action": "a", "done_when": "b", "due": "Friday"}]}),
                          ("add", {"actions": [{"action": "a"}]}),
                          ("add", {"actions": [{"action": "a", "done_when": "b", "minutes": "30"}]}),
                          ("add", {"actions": [{"action": "a", "done_when": "b", "when": "x"}]}),
                          ("checkpoint", {"done": "no name"}),
                          ("checkpoint", {"name": "nowhere to start"}),
                          ("checkpoint", {"name": "x", "start_here": "s", "updates": [{"id": "A9"}]})):
            self.run_cmd(cmd, data=data, ok=False)
        self.assertEqual(before, self.file.read_bytes())

    def test_language_defaults_to_english_and_is_remembered(self):
        self.init()
        self.assertEqual(self.run_cmd("show")["settings"]["Language"], "English")
        self.run_cmd("language", "Traditional Chinese")
        self.add("Print labels")
        self.assertEqual(self.run_cmd("show")["settings"]["Language"], "Traditional Chinese")
        self.run_cmd("language", " ", ok=False)

    def test_language_on_a_tracker_without_the_setting(self):
        self.init()
        wb = openpyxl.load_workbook(self.file)
        ws = wb["Settings"]
        ws.delete_rows(next(c.row for c in ws["A"] if c.value == "Language"))
        wb.save(self.file)
        self.assertEqual(self.run_cmd("show")["settings"]["Language"], "English")
        self.run_cmd("language", "Spanish")
        settings = self.run_cmd("show")["settings"]
        self.assertEqual((settings["Language"], settings["Goal"]), ("Spanish", "Open in March"))

    def test_agents_writing_at_once_lose_nothing(self):
        self.init()
        with ThreadPoolExecutor(8) as pool:
            list(pool.map(lambda n: self.run_cmd("add", data={"agent": f"Agent {n}", "actions": [
                {"action": f"Task {n}", "done_when": "x"}]}), range(8)))
        actions = self.run_cmd("show")["open_actions"]
        self.assertEqual({a["ID"] for a in actions}, {f"A{n}" for n in range(1, 9)})
        self.assertEqual({a["Added by"] for a in actions}, {f"Agent {n}" for n in range(8)})

    def test_reschedule(self):
        self.init()
        self.add("Print labels", due="2020-01-01")
        self.run_cmd("update", data={"updates": [{"id": "A1", "due": "soon"}]}, ok=False)
        r = self.run_cmd("update", data={"updates": [
            {"id": "A1", "due": TODAY.isoformat(), "minutes": 20}]})
        self.assertEqual(r["updated_actions"][0]["Due"], TODAY.isoformat())
        shown = self.run_cmd("show")
        self.assertEqual((shown["overdue"], shown["recent_checkpoints"]), ([], []))

    def test_duplicate_open_action_refused(self):
        self.init()
        self.add("Print labels")
        self.assertIn("Already", self.run_cmd("add", data={"actions": [
            {"action": "print LABELS", "done_when": "x"}]}, ok=False))

    def test_user_edits_survive(self):
        """Reordered columns, an extra column, an extra tab, typed dates and a formula."""
        self.init()
        self.add("Print labels")
        wb = openpyxl.load_workbook(self.file)
        ws = wb["Actions"]
        ws.insert_cols(1)
        ws["A1"], ws["A2"] = "My column", "mine"
        ws.cell(3, 1).value = "=1+1"
        ws.cell(3, 2).value = "A2"
        ws.cell(3, 3).value = "Typed by hand"
        ws.cell(3, 5).value = "Todo"
        ws.cell(3, 6).value = dt.datetime(2020, 1, 2)
        wb.create_sheet("Notes")["A1"] = "keep me"
        wb.save(self.file)
        self.assertEqual(self.run_cmd("show")["overdue"], ["A2"])
        self.assertEqual(self.add("Next")["added"][0]["ID"], "A3")
        wb = openpyxl.load_workbook(self.file)
        self.assertEqual(wb["Notes"]["A1"].value, "keep me")
        self.assertEqual(wb["Actions"]["A2"].value, "mine")
        self.assertEqual(wb["Actions"]["A3"].value, "=1+1")

    def test_text_starting_with_equals_is_not_a_formula(self):
        self.init()
        self.add('=HYPERLINK("http://example.com")')
        cell = openpyxl.load_workbook(self.file)["Actions"]["B2"]
        self.assertEqual(cell.data_type, "s")
        # Still text after a second save, in both tabs.
        self.add("Second")
        wb = openpyxl.load_workbook(self.file)
        self.assertEqual(wb["Actions"]["B2"].data_type, "s")
        self.assertTrue(all(c.data_type != "f" for row in wb["Overview"] for c in row))

    def test_open_file_is_refused(self):
        self.init()
        (self.dir / "~$project-tracker.xlsx").touch()
        self.assertIn("open in a spreadsheet app", self.run_cmd("checkpoint", data={"name": "x", "start_here": "s"}, ok=False))

    def test_backup_and_daily_limit(self):
        self.init()
        r = self.add("One", "Two", minutes=90, due=TODAY.isoformat())
        self.assertTrue(Path(r["backup"]).exists())
        self.assertEqual(r["days_over_limit"], {TODAY.isoformat(): 180})

    def test_bad_cells_are_reported_not_fatal(self):
        self.init()
        self.add("Print labels")
        wb = openpyxl.load_workbook(self.file)
        wb["Actions"]["E2"] = "next Friday"
        wb.save(self.file)
        self.assertIn("next Friday", self.run_cmd("show")["problems"][0])

    def test_git_state(self):
        self.assertEqual(self.init()["git"], "not in a git repo")
        subprocess.run(["git", "init", "-q"], cwd=self.dir, check=True)
        self.assertEqual(self.run_cmd("show")["git"], "not ignored")
        (self.dir / ".gitignore").write_text("project-tracker.xlsx\n")
        self.assertEqual(self.run_cmd("show")["git"], "ignored")


if __name__ == "__main__":
    unittest.main()
