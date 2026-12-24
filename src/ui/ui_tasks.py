"""Qt dispatch. Use QThread.finished only after run() has actually returned."""

import time
from PyQt5.QtCore import QThread, pyqtSignal
from src.core.code_processor import DEFAULT_SKIP_DIRS, DEFAULT_SKIP_FILES
from src.core.code_scanner import collect_all_file_extensions
from src.services.tasks import execute
from src.utils.logger import get_logger


class GenerateWorker(QThread):
    progress = pyqtSignal(int, str)

    def __init__(self, config, mode, store=None, extra=None):
        super().__init__()
        self.config, self.mode = config, mode
        self.store, self.extra = store, extra
        self.value = self.error = None
        self.last = 0

    def update(self, pct, text):
        if self.isInterruptionRequested():
            raise InterruptedError("任务已取消")
        now = time.monotonic()
        if now - self.last > 0.06 or pct >= 90 or pct == 0:
            self.progress.emit(pct, text)
            self.last = now

    def run(self):
        try:
            self.value = execute(
                self.mode, self.config, self.update, self.isInterruptionRequested, self.store, self.extra
            )
        except InterruptedError:
            self.error = "任务已取消"
        except Exception as exc:
            get_logger("Worker").exception("任务未完成 %s", self.mode)
            self.error = str(exc) or type(exc).__name__


class ExtensionScanWorker(QThread):
    def __init__(self, indirs, excludes, gitignore=False):
        super().__init__()
        self.indirs, self.excludes = indirs, list(excludes)
        self.gitignore = gitignore
        self.error = None
        self.value = []

    def run(self):
        try:
            if self.gitignore:
                from src.core.code_processor import read_gitignore_excludes

                self.excludes.extend(read_gitignore_excludes(self.indirs, self.isInterruptionRequested))
            self.value = collect_all_file_extensions(
                self.indirs,
                self.excludes,
                DEFAULT_SKIP_DIRS,
                DEFAULT_SKIP_FILES,
                self.isInterruptionRequested,
            )
        except InterruptedError:
            pass
        except Exception as exc:
            self.error = str(exc)
