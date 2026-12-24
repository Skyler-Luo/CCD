"""Bounded Word automation. Each job owns its own COM process."""

import multiprocessing
import time


_stop = None


def checkpoint():
    if _stop is not None and _stop.is_set():
        raise InterruptedError("任务已取消")


def _entry(conn, job, args, stop):
    global _stop
    _stop = stop
    try:
        from . import word_com_helper as word
        from src.services.layout import fit_document

        functions = dict(
            fit=fit_document,
            pdf=word.convert_docx_to_pdf,
            crop=word.extract_60_pages,
            inspect=word.diagnose_document_pages,
            probe=word.test_word_com,
        )
        checkpoint()
        conn.send((True, functions[job](*args)))
    except Exception as exc:
        conn.send((False, str(exc)))
    finally:
        conn.close()


def run(job, *args, timeout=180, cancelled=None):
    if cancelled and cancelled():
        raise InterruptedError("任务已取消")
    ctx = multiprocessing.get_context("spawn")
    stop = ctx.Event()
    parent, child = ctx.Pipe(False)
    proc = ctx.Process(target=_entry, args=(child, job, args, stop))
    proc.start()
    child.close()
    deadline = time.monotonic() + max(10, min(int(timeout), 1800))
    received = False
    try:
        while not parent.poll(0.2):
            if cancelled and cancelled():
                raise InterruptedError("任务已取消")
            if time.monotonic() > deadline:
                raise TimeoutError("Word 操作超时，请检查 Word 是否正在等待确认")
        try:
            ok, payload = parent.recv()
            received = True
        except (EOFError, OSError):
            raise RuntimeError("Word 工作进程提前退出")
        if not ok:
            raise RuntimeError(payload)
        return payload
    finally:
        # Allow Word to close the private document and Quit at the next safe point.
        # A blocked COM call still has a hard timeout. Never terminate a user's Word process.
        stop.set()
        if not received:
            try:
                if parent.poll(0.15):
                    parent.recv()
            except (OSError, EOFError):
                pass
        proc.join(4)
        parent.close()
        if proc.is_alive():
            proc.terminate()
            proc.join()
        proc.close()
