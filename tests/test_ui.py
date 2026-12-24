"""Opt-in Qt smoke and regression tests. All projects and settings are temporary."""

import json
import os
from pathlib import Path
import sys
import tempfile
import time
import traceback
import unittest
from unittest.mock import patch


@unittest.skipUnless(os.environ.get("CCD_TEST_GUI") == "1", "set CCD_TEST_GUI=1 to run Qt")
class DesktopTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        from PyQt5.QtWidgets import QApplication
        from src.ui.ui_main import GeneratorWindow
        from PyQt5.QtCore import QTimer

        cls.app = QApplication.instance() or QApplication([])
        cls.app.setQuitOnLastWindowClosed(False)
        cls.errors = []
        cls.addClassCleanup(setattr, sys, "excepthook", sys.excepthook)

        def on_error(*args):
            cls.errors.append("".join(traceback.format_exception(*args)))

        sys.excepthook = on_error

        class Window(GeneratorWindow):
            def restore_session(self):
                pass

        cls.Window = Window
        cls.seen = []
        cls.modal = QTimer()

        def close_if_visible():
            dialog = cls.app.activeModalWidget()
            if dialog and dialog.isVisible():
                cls.seen.append(dialog.windowTitle())
                dialog.reject()

        cls.modal.timeout.connect(close_if_visible)
        cls.modal.start(130)
        cls.addClassCleanup(cls.modal.stop)

    def setUp(self):
        from PyQt5.QtCore import QSettings

        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.src = self.root / "src"
        self.src.mkdir()
        for name in ("main", "demo", "test_one", "tools"):
            (self.src / (name + ".py")).write_text(
                '# 注释\n\ndef example():\n    """说明"""\n    return "' + name + '"\n', encoding="utf8"
            )
        patcher = patch(
            "src.ui.workspace.QSettings",
            return_value=QSettings(str(self.root / "settings.ini"), QSettings.IniFormat),
        )
        patcher.start()
        self.addCleanup(patcher.stop)
        self.w = self.Window()
        self.w.autosave.stop()
        self.w.draft = self.root / "draft.ccd.json"
        self.w.show()
        self.addCleanup(self.close_window)
        self.w.open_config("new")
        self.w.import_paths([str(self.src)])
        self.w.exts_edit.setText("py")
        self.w.outfile_edit.setText(str(self.root / "sample.docx"))
        self.w.pages_60_check.setChecked(False)
        self.w.export_pdf_check.setChecked(False)
        self.seen.clear()

    def wait(self, predicate, timeout=9):
        from PyQt5.QtTest import QTest

        end = time.monotonic() + timeout
        while not predicate() and time.monotonic() < end:
            QTest.qWait(25)
        self.assertTrue(predicate(), "timed out, dialogs " + str(self.seen))
        self.assertFalse(self.errors, self.errors)

    def close_window(self):
        from PyQt5 import sip
        from PyQt5.QtTest import QTest
        from PyQt5.QtCore import QThreadPool

        w = self.w
        self.wait(lambda: not w.busy() and not w.ext_worker)
        w.saved_config = w.build_config()
        w.close()
        QThreadPool.globalInstance().waitForDone(4000)
        QTest.qWait(100)
        sip.delete(w)
        self.assertFalse(self.errors, self.errors)

    def action(self, mode):
        w = self.w
        w.start_worker(mode)
        self.wait(lambda: not w.busy())
        self.assertIsNone(w.worker.error)
        self.assertEqual(w.worker.value["mode"], mode)
        self.assertTrue(w.inspector.isEnabled())
        return w.worker.value

    def test_modal_commands_and_jobs(self):
        w = self.w
        self.assertEqual(self.action("scan")["file_count"], 4)
        self.assertEqual(self.action("count")["stats"]["total_lines"], 8)
        self.assertEqual(len(self.action("tree")["entries"]), 4)
        self.assertEqual(self.action("generate")["file_count"], 4)
        self.assertTrue((self.root / "sample.docx").is_file())
        w.check_dialog()
        self.wait(lambda: not w.busy())
        self.assertTrue(w.worker.value["rows"])
        self.assertIn("8 行", self.action("materials")["report"])
        w.command_palette()
        w.preferences()
        w.options_dialog(0)
        w.fit_dialog()
        w.about()
        w.open_extension_dialog()
        w.open_comment_prefix_dialog()
        w.view_logs()
        for name in [
            "源码检查",
            "源码管理",
            "材料中心",
            "命令面板",
            "关于 CCD",
            "智能排版",
            "生成前检查",
            "设置中心",
            "项目与排版",
            "查看日志",
        ]:
            self.assertTrue(any(name in title for title in self.seen), self.seen)
        self.assertFalse(any("未完成" in title for title in self.seen), self.seen)

    def test_home_history_and_undo(self):
        w = self.w
        w.exts_edit.setText("py, javascript, typescript, cpp, tsx, qml")
        w.options.gitignore = True
        w._update_summary()
        for width, height in ((820, 466), (820, 600), (920, 650), (1400, 900)):
            w.resize(width, height)
            self.check_page_layout(w)
            self.assertLessEqual(w.minimumSizeHint().height(), height)
        self.assertEqual(w.titleBar.width(), w.width())
        w.exts_edit.setText("py")
        self.check_history(w)

    def check_page_layout(self, w):
        from PyQt5.QtTest import QTest

        for i in range(3):
            w.tab_switch(i)
            QTest.qWait(120)
            self.assertEqual(
                w.pages.widget(i).horizontalScrollBar().maximum(),
                0,
                (
                    i,
                    w.size(),
                    w.pages.width(),
                    w.inspector.width(),
                    w.pages.widget(i).widget().minimumSizeHint(),
                ),
            )

    def check_history(self, w):
        w.project_path = str(self.root / "初始.ccd")
        self.assertTrue(w.save_config())
        w.reset_history()
        w.setFocus()
        size = w.font_size_spin.value()
        w.font_size_spin.setValue(size + 1)
        w.record()
        w.move_history(False)
        self.assertEqual(w.font_size_spin.value(), size)
        w.move_history(True)
        self.assertEqual(w.font_size_spin.value(), size + 1)
        w.save_draft()
        self.assertTrue(w.draft.is_file())
        with patch("src.services.projects.data_root", return_value=self.root / "history"):
            self.assertTrue(w.save_config())
            w.project_versions()
            self.assertIn("历史配置", self.seen)
        w.show_home()
        self.wait(lambda: "上次打开" in w.welcome.view.item(0).text())
        w.welcome.pin()
        self.assertEqual(w.welcome.pinned, [w.project_path])
        w.welcome.query.setText("unmatched")
        self.assertEqual(w.welcome.view.count(), 0)
        w.welcome.query.clear()
        w.welcome.open()
        self.assertEqual(w.font_size_spin.value(), size + 1)
        self.assertTrue(w.splitter.isVisible())
        w.settings.setValue("accent", "#d5ffef")
        w.toggle_appearance()
        w.toggle_appearance()
        w.save_draft()
        self.assertFalse(w.draft.exists())

    def test_replaced_requests_do_not_touch_hidden_controls(self):
        from src.ui.components import jobs
        from PyQt5.QtCore import QThread, QThreadPool

        called = []
        w = self.w

        def receive(n):
            self.assertIs(QThread.currentThread(), self.app.thread())
            called.append(n)

        for i in range(30):
            jobs.submit(w, "stress", lambda stop, n=i: n, receive)
        self.wait(lambda: called == [29])
        for _ in range(25):
            jobs.submit(w, "cancel", lambda stop: 1, receive)
        jobs.cancel_jobs(w)
        QThreadPool.globalInstance().waitForDone(3000)
        self.wait(lambda: not jobs._dispatcher.pending)
        self.assertEqual(called, [29])

    def test_explorer_search_restore_and_lock(self):
        from src.ui.explorer import Explorer
        from src.services.tasks import scan
        from PyQt5.QtTest import QTest

        w = self.w
        data = scan(w.build_config(), "tree", lambda *_: None, lambda: False)
        manager = Explorer(w, data["entries"])
        manager.show()
        manager.resize(820, 580)
        self.wait(lambda: manager.record is not None)
        self.assertLessEqual(manager.width(), 820)
        self.assertGreater(manager.tree.columnWidth(0), 120)
        QTest.qWait(200)
        self.assertGreater(manager.tree.visualItemRect(manager.items[manager.path]).height(), 0)
        manager.resize(1360, 800)
        self.wait(lambda: not manager.tree.isColumnHidden(1))
        self.assertEqual(len(manager.record.lines), 2)
        manager.diff.selectRow(0)
        manager.restore_lines()
        self.wait(lambda: manager.record is not None)
        self.assertEqual(len(manager.record.lines), 3)
        manager.lock.setChecked(True)
        manager.toggle(0)
        self.assertEqual(len(manager.snapshot()), 1)
        manager.content.setChecked(True)
        manager.query.setText("return")
        manager.search()
        self.wait(lambda: len(getattr(manager, "matches", [])) == 4)
        self.assertEqual([n for _, n in manager.matches], [5] * 4)
        manager.recommend()
        self.assertIn(manager.path, manager.snapshot())
        manager.toggle(1)
        manager.move_item(2)
        last = manager.path
        manager.ignore.setChecked(False)
        manager.recommend()
        self.assertEqual(manager.snapshot()[-1], last)
        self.assertIn("约 ", manager.info.text())
        manager.accept()

    def test_material_center(self):
        from src.ui.pages.materials import MaterialCenter

        w = self.w
        self.action("generate")
        panel = MaterialCenter(w, "示例 V1")
        panel.show()
        report = self.root / "report.csv"
        with patch("src.ui.pages.materials.QFileDialog.getSaveFileName", return_value=(str(report), "CSV")):
            panel.review()
            self.wait(lambda: not panel.jobs)
        self.assertNotIn(str(self.root), report.read_text(encoding="utf-8-sig"))
        self.assertIn("main.py", report.read_text(encoding="utf-8-sig"))
        panel.check()
        self.wait(lambda: not panel.jobs)
        self.assertIn("可读取", panel.text.toPlainText())
        dest = self.root / "材料.zip"
        with patch("src.ui.pages.materials.QFileDialog.getSaveFileName", return_value=(str(dest), "ZIP")):
            panel.pack()
            self.wait(lambda: not panel.jobs)
        self.assertTrue(dest.is_file(), panel.text.toPlainText())
        panel.accept()
        self.assertIn("检查报告", json.loads(w.settings.value(panel.key))["items"][-1][0])

    def test_manual_selection_rename_and_new_project(self):
        w = self.w
        self.action("scan")
        w.selected_files = w.available_files[:2]
        w.file_selection_explicit = True
        selected = w.selected_files[:]
        w.options.locked = [selected[0]]
        Path(selected[0]).rename(self.src / "renamed.py")
        self.action("scan")
        self.assertEqual(w.selected_files, selected)
        w.project_path = str(self.root / "chosen.ccd.json")
        self.assertTrue(w.save_config())
        w.show_home()
        self.wait(lambda: "上次打开" in w.welcome.view.item(0).text())
        w.welcome.pin()
        with patch("src.ui.shell.QInputDialog.getText", return_value=("重命名", True)):
            w.project_label.click()
        self.assertEqual(Path(w.project_path).name, "重命名.ccd.json")
        self.assertEqual(w.welcome.pinned, [w.project_path])
        self.assertTrue(w.open_config("new"))
        self.assertFalse(w.selected_files)
        self.assertFalse(w.options.locked)
        self.assertIsNone(w.previous_preview)

    def test_cancellation_and_stale_file(self):
        w = self.w
        self.action("scan")
        self.wait(lambda: bool(w.watcher.files()))
        (self.src / "main.py").write_text('print("changed")')
        self.wait(lambda: "变化" in w.preview_state.text())

        def ongoing(mode, c, progress, cancelled, *_):
            while not cancelled():
                progress(25, "进行中")
                time.sleep(0.02)
            raise InterruptedError()

        with patch("src.ui.ui_tasks.execute", side_effect=ongoing):
            w.start_worker("generate")
            self.wait(lambda: w.busy())
            w.cancel()
            self.wait(lambda: not w.busy())
        self.assertIn("取消", w.status_label.text())
        self.assertTrue(w.inspector.isEnabled())
        self.assertFalse((self.root / "sample.docx").exists())

    @unittest.skipUnless(os.environ.get("CCD_TEST_WORD") == "1", "requires desktop Word")
    def test_live_preview_search_navigation_cache_and_export(self):
        from contextlib import closing
        from PyQt5.QtTest import QTest
        from src.services.pdfview import guard, pdf, locate

        w = self.w
        project = self.root / "项目"
        project.mkdir()
        for i in range(6):
            (project / f"example_{i}.py").write_text(
                '"""docstring"""\n' + "".join(f"v{i}_{j:03} = {j}\n" for j in range(70)), encoding="utf8"
            )
        w.indirs_edit.setPlainText(str(project))
        w.title_edit.setText("自动化工作台 V2.1")
        w.export_pdf_check.setChecked(True)
        w.start_worker("preview")
        self.wait(lambda: not w.busy(), 90)
        self.assertIsNone(w.worker.error)
        v = w.active_viewer
        self.assertTrue(v and v.isVisible() and w.isEnabled() and not v.isModal())
        path = Path(v.path)
        self.wait(lambda: bool(v.cache))
        v.goto(3)
        v.zoom.setValue(120)
        v.layout_mode.setCurrentIndex(1)
        v.fit.setCurrentIndex(1)
        v.tabs.setCurrentIndex(1)
        self.assertEqual(v.page.value(), 3)
        v.query.setText("v5_069")
        v.search()
        self.wait(lambda: v.results.count() == 1 and v.page.value() == v.pages)
        v.tabs.setCurrentIndex(0)
        v.layout_mode.setCurrentIndex(2)
        v.goto(1)
        v.toggle_screen()
        QTest.qWait(250)
        v.toggle_screen()
        self.assertFalse(v.isFullScreen())
        with (
            guard,
            pdf.PdfDocument(v.path) as doc,
            closing(doc[0]) as page,
            closing(page.get_textpage()) as tp,
        ):
            index = tp.get_text_range().index("v0_017")
            _, y0, _, y1 = tp.get_charbox(index)
            ratio = 1 - (y0 + y1) / 2 / page.get_height()
        self.assertEqual(locate(v.path, 0, ratio, [(0, 19, "v0_017 = 17")]), (0, 19))
        v.locate(1, ratio)
        self.wait(lambda: "源码定位" in self.seen)
        v.goto(3)
        v.refresh_document()
        self.wait(lambda: not w.busy())
        self.assertTrue(w.worker.value["cached"])
        self.assertIsNot(w.active_viewer, v)
        self.assertEqual(w.active_viewer.page.value(), 3)
        w.font_size_spin.setValue(11)
        self.wait(lambda: "待刷新" in w.active_viewer.windowTitle())
        w.font_size_spin.setValue(10.5)
        self.wait(lambda: "待刷新" not in w.active_viewer.windowTitle())
        w.font_size_spin.setValue(11)
        w.active_viewer.refresh_document()
        self.wait(lambda: not w.busy(), 90)
        self.assertIsNone(w.worker.error)
        self.assertFalse(w.worker.value["cached"])
        self.wait(lambda: not path.exists())
        refreshed = Path(w.active_viewer.path)
        w.start_worker("generate")
        self.wait(lambda: not w.busy(), 90)
        self.assertIsNone(w.worker.error)
        self.assertTrue((self.root / "sample.docx").exists())
        self.assertTrue((self.root / "sample.pdf").exists())
        w.active_viewer.close()
        self.wait(lambda: not refreshed.exists() and w.active_viewer is None)
