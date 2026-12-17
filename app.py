"""CVPilot - automated CV screening for HR.

Run:  python app.py
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from gui.base import App  # noqa: E402
from gui.panel_job import JobPanel  # noqa: E402
from gui.panel_output import OutputPanel  # noqa: E402
from gui.panel_results import ResultsPanel  # noqa: E402
from gui.panel_screen import ScreenPanel  # noqa: E402
from gui.panel_settings import SettingsPanel  # noqa: E402

# Page order in the sidebar. To add a page, write gui/panel_xxx.py and add it here.
PANELS = [JobPanel, ScreenPanel, ResultsPanel, OutputPanel, SettingsPanel]


def main():
    app = App(PANELS)
    app.mainloop()


if __name__ == "__main__":
    main()
