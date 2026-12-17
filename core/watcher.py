"""Folder watcher: screen new CVs automatically when they are dropped in.

Owner: E.
    w = FolderWatcher(folder, on_new_files, debounce=3.0); w.start(); ... w.stop()

on_new_files(list_of_paths) is called from a background thread after files stop
arriving for `debounce` seconds (so a batch copy triggers one run, not fifty).
"""

import threading
from pathlib import Path

from .schema import SUPPORTED_EXTENSIONS

try:
    from watchdog.events import FileSystemEventHandler
    from watchdog.observers import Observer
    WATCHDOG_AVAILABLE = True
except ImportError:  # watcher is optional; the app still runs
    WATCHDOG_AVAILABLE = False
    FileSystemEventHandler = object


class _Handler(FileSystemEventHandler):
    def __init__(self, watcher):
        self.watcher = watcher

    def on_created(self, event):
        if not event.is_directory:
            self.watcher._add(event.src_path)

    def on_moved(self, event):
        if not event.is_directory:
            self.watcher._add(event.dest_path)


class FolderWatcher:
    def __init__(self, folder, on_new_files, debounce=3.0):
        if not WATCHDOG_AVAILABLE:
            raise RuntimeError("Install 'watchdog' to use folder watching (pip install watchdog).")
        self.folder = str(folder)
        self.on_new_files = on_new_files
        self.debounce = debounce
        self._pending = set()
        self._lock = threading.Lock()
        self._timer = None
        self._observer = None

    def _add(self, path):
        p = Path(path)
        if p.suffix.lower() not in SUPPORTED_EXTENSIONS or p.name.startswith(("~$", ".")):
            return
        with self._lock:
            self._pending.add(str(p))
            if self._timer:
                self._timer.cancel()
            self._timer = threading.Timer(self.debounce, self._flush)
            self._timer.daemon = True
            self._timer.start()

    def _flush(self):
        with self._lock:
            files, self._pending = sorted(self._pending), set()
        files = [f for f in files if Path(f).exists()]
        if files:
            self.on_new_files(files)

    def start(self):
        self._observer = Observer()
        self._observer.schedule(_Handler(self), self.folder, recursive=False)
        self._observer.daemon = True
        self._observer.start()

    def stop(self):
        if self._timer:
            self._timer.cancel()
        if self._observer:
            self._observer.stop()
            self._observer.join(timeout=2)
            self._observer = None

    @property
    def running(self):
        return self._observer is not None
