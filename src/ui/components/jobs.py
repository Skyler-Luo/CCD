"""Background tasks with queued delivery and widget lifetimes owned by the GUI thread."""

import threading
from PyQt5.QtCore import QObject, QRunnable, QThreadPool, pyqtSignal, pyqtSlot, Qt
from PyQt5 import sip
from src.utils.logger import get_logger


class Request:
    def __init__(self, owner, key, work, success, error):
        self.owner = owner
        self.key = key
        self.work = work
        self.success = success
        self.error = error
        self.stop = threading.Event()


class Dispatcher(QObject):
    completed = pyqtSignal(object, object, object)

    def __init__(self):
        super().__init__()
        self.pending = set()
        self.completed.connect(self.deliver, Qt.QueuedConnection)

    @pyqtSlot(object, object, object)
    def deliver(self, request, result, problem):
        from src.ui.prompts import Messages

        self.pending.discard(request)
        owner, key = request.owner, request.key
        if sip.isdeleted(owner) or owner.jobs.get(key) is not request:
            return
        del owner.jobs[key]
        if request.stop.is_set():
            return
        try:
            if problem is None:
                request.success(result)
            elif request.error:
                request.error(problem)
            else:
                Messages.warning(owner, "操作未完成", problem)
        except Exception as exc:
            get_logger("Task").exception("无法显示任务结果")
            Messages.warning(owner, "操作未完成", str(exc))


class Job(QRunnable):
    def __init__(self, request, dispatcher):
        super().__init__()
        self.request = request
        self.dispatcher = dispatcher

    def run(self):
        request, self.request = self.request, None
        result = problem = None
        try:
            if not request.stop.is_set():
                result = request.work(request.stop.is_set)
        except InterruptedError:
            request.stop.set()
        except Exception as exc:
            get_logger("Task").exception("操作失败")
            problem = str(exc) or type(exc).__name__
        finally:
            # A cancelled request must also be released by the GUI thread.
            self.dispatcher.completed.emit(request, result, problem)


_dispatcher = None


def submit(owner, key, work, success, error=None):
    global _dispatcher
    if _dispatcher is None:
        _dispatcher = Dispatcher()
    if not hasattr(owner, "jobs"):
        owner.jobs = {}
        if hasattr(owner, "finished"):
            owner.finished.connect(lambda *_: cancel_jobs(owner))
    if key in owner.jobs:
        owner.jobs[key].stop.set()
    request = Request(owner, key, work, success, error)
    owner.jobs[key] = request
    _dispatcher.pending.add(request)
    QThreadPool.globalInstance().start(Job(request, _dispatcher))
    return request


def cancel_jobs(owner):
    for job in getattr(owner, "jobs", {}).values():
        job.stop.set()
    if hasattr(owner, "jobs"):
        owner.jobs.clear()
