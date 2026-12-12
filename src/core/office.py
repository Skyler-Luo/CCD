"""Bounded Word automation. Each job owns its own COM process."""
import multiprocessing
import time


def _entry(conn, job, args):
    try:
        from . import word_com_helper as word
        functions = dict(pdf=word.convert_docx_to_pdf, crop=word.extract_60_pages,
                         inspect=word.diagnose_document_pages, probe=word.test_word_com)
        conn.send((True,functions[job](*args)))
    except Exception as exc:
        conn.send((False,str(exc)))
    finally:
        conn.close()


def run(job,*args,timeout=180,cancelled=None):
    ctx = multiprocessing.get_context('spawn')
    parent,child = ctx.Pipe(False)
    proc = ctx.Process(target=_entry,args=(child,job,args))
    proc.start()
    child.close()
    deadline = time.monotonic()+max(10,min(int(timeout),1800))
    try:
        while not parent.poll(.2):
            if cancelled and cancelled():
                raise InterruptedError('任务已取消')
            if time.monotonic()>deadline:
                raise TimeoutError('Word 操作超时，请检查 Word 是否正在等待确认')
        try:
            ok,payload = parent.recv()
        except EOFError:
            raise RuntimeError('Word 工作进程提前退出')
        if not ok:
            raise RuntimeError(payload)
        return payload
    finally:
        parent.close()
        proc.join(1)
        if proc.is_alive():
            proc.terminate()
            proc.join()
        proc.close()
