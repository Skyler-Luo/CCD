"""One cached preview per window with lifetime tied to actual use."""

from pathlib import Path
import json
import hashlib
import tempfile
from src.services.cache import read_source
from src.services.sources import collect
from src.core.doc_generator import generate_code_doc


def preview_key(c, cancelled, progress):
    digests = {}
    files = collect(c, cancelled)
    for n, path in enumerate(files):
        if cancelled and cancelled():
            raise InterruptedError("任务已取消")
        progress(6 * n // len(files), "核对预览 · " + Path(path).name)
        digests[path] = read_source(path, c, verify=True).digest
    config = {k: v for k, v in c.items() if k not in ("export_pdf", "outfile")}
    template = c.get("template_path")
    if template:
        config["template_digest"] = hashlib.sha256(Path(template).read_bytes()).hexdigest()
    key = hashlib.sha256(json.dumps([config, list(digests.items())], sort_keys=True).encode()).hexdigest()
    return key, digests


class PreviewStore:
    def __init__(self):
        self.folder = None
        self.key = None
        self.result = None
        self.external = []
        self.snapshot = {}
        self.retired = []

    def _drop_folder(self):
        if self.folder:
            self.retired.append(self.folder)
            self.folder = None
        self.sweep()

    def sweep(self):
        # A cancelled renderer can still have a large PDF open on Windows.
        for item in self.retired.copy():
            item.cleanup()
            if not Path(item.name).is_dir():
                self.retired.remove(item)

    def release(self, path):
        if not self.result or path != self.result.get("pdf_path"):
            return
        if self.snapshot:
            self._drop_folder()
        else:
            self.clear()

    def pdf_source(self, path):
        if self.result and path == self.result.get("pdf_path"):
            return self.snapshot.get("pdf_path", path)
        return path

    def _remember(self, result):
        pdf_path = result.get("pdf_path")
        if not pdf_path:
            return
        files = {k: Path(result[k]) for k in ("outfile", "pdf_path") if result.get(k)}
        try:
            if sum(f.stat().st_size for f in files.values()) <= 12 * 1024**2:
                self.snapshot = {key: filename.read_bytes() for key, filename in files.items()}
        except OSError:
            self.snapshot = {}

    def _restore(self):
        if self.folder and all(Path(self.result[k]).is_file() for k in self.snapshot or ("pdf_path",)):
            return True
        if not self.snapshot:
            return False
        self._drop_folder()
        self.folder = tempfile.TemporaryDirectory(prefix="ccd-preview-", ignore_cleanup_errors=True)
        try:
            restored = {}
            for key, data in self.snapshot.items():
                target = Path(self.folder.name) / Path(self.result[key]).name
                target.write_bytes(data)
                restored[key] = str(target)
            self.result = dict(self.result, **restored)
            return True
        except OSError:
            self.clear()
            return False

    def clear(self):
        self.key = self.result = None
        self.snapshot = {}
        self._drop_folder()

    def close(self):
        self.clear()
        for folder in self.external:
            folder.cleanup()
        self.external.clear()

    def detach(self):
        if self.folder:
            self.external.append(self.folder)
        self.folder = self.key = self.result = None
        self.snapshot = {}

    def get(self, c, cancelled, progress):
        key, digests = preview_key(c, cancelled, progress)
        if key == self.key and self.result and self.result.get("pdf_path") and self._restore():
            return dict(self.result, cached=True)
        self.clear()
        self.folder = tempfile.TemporaryDirectory(prefix="ccd-preview-", ignore_cleanup_errors=True)
        try:
            config = dict(
                c,
                outfile=str(Path(self.folder.name) / "preview.docx"),
                export_pdf=True,
                selected_files=list(digests),
            )
            result = generate_code_doc(
                **config,
                preview=True,
                expected_sources=digests,
                cancelled=cancelled,
                progress=lambda p, msg: progress(6 + int(p * 0.94), msg),
            )
            result.update(mode="preview", digests=digests, cached=False)
            self._remember(result)
            self.key, self.result = key, result
            return result
        except BaseException:
            self.clear()
            raise
