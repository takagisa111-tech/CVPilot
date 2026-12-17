"""GUI smoke test: builds every page, runs the whole workflow, checks the outputs exist.

Opens a window for a few seconds, so it only runs when asked:
    CVPILOT_GUI_TEST=1 python -m pytest tests/test_gui_smoke.py
"""

import os
import sys
import tempfile
import time
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))


@unittest.skipUnless(os.environ.get("CVPILOT_GUI_TEST"), "set CVPILOT_GUI_TEST=1 to run the GUI smoke test")
class GuiSmokeTest(unittest.TestCase):
    def test_full_workflow(self):
        from tkinter import filedialog, messagebox

        home = tempfile.mkdtemp()
        os.environ["HOME"] = home  # fresh settings
        errors = []
        messagebox.showerror = lambda *a, **k: errors.append(a)
        messagebox.showwarning = lambda *a, **k: errors.append(a)
        messagebox.askyesno = lambda *a, **k: True

        import app as appmod
        from gui.base import App

        a = App(appmod.PANELS)
        a.report_callback_exception = lambda *exc: errors.append(exc)

        def drain(timeout=120):
            end = time.time() + timeout
            while time.time() < end:
                a.update()
                while not a._queue.empty():
                    a._queue.get_nowait()()
                if not a.busy and a._queue.empty():
                    return
                time.sleep(0.05)

        try:
            out = Path(home) / "out"
            out.mkdir()
            a.data.settings["output_dir"] = str(out)
            from core.data_gen import generate_test_data

            info = generate_test_data(Path(home) / "data", 20)
            job = a.panels["job"]
            job.cfg_var.set(info["config"])
            job.load_config()
            self.assertIsNotNone(a.data.job_config)
            a.data.resume_dir = info["resume_dir"]
            a.panels["screen"].dir_var.set(info["resume_dir"])
            a.panels["screen"]._dir_changed(info["resume_dir"])

            a.show("screen")
            a.panels["screen"].run()
            drain()
            self.assertTrue(a.data.has_results)
            self.assertTrue(Path(a.data.excel_path).exists())

            res = a.panels["results"]
            a.show("results")
            for key in ["#0"] + list(res.tree["columns"]):
                res._sort_by(key)
            for label in res.sort_box["values"]:
                res.sort_var.set(label)
                res._sort_choice()
            res.tree.selection_set(res.tree.get_children()[0])
            res._show_detail()
            res.blind_var.set(True)
            res._blind_changed()
            res.blind_var.set(False)
            res._blind_changed()
            filedialog.asksaveasfilename = lambda **k: str(out / "export.xlsx")
            res.export()
            self.assertTrue((out / "export.xlsx").exists())

            o = a.panels["output"]
            a.show("output")
            o.letters()
            drain()
            o.report()
            drain()
            self.assertTrue(any(p.name.startswith("letters_") for p in out.iterdir()))
            self.assertTrue(any(p.suffix == ".pptx" for p in out.iterdir()))
            a.show("settings")
            a.update()
        finally:
            a.destroy()
        self.assertEqual(errors, [])


if __name__ == "__main__":
    unittest.main()
