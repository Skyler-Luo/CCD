"""Exercise project file association and removal without touching the desktop."""

import ctypes
import sys
import unittest
from contextlib import nullcontext
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

from src.utils.paths import register_project


class ProjectAssociation(unittest.TestCase):
    def setUp(self):
        self.registry = {}

        def lookup(root, name, *args, create=False):
            if create:
                self.registry.setdefault((root, name), {})
            if (root, name) not in self.registry:
                raise FileNotFoundError(name)
            return nullcontext(self.registry[root, name])

        def get_value(key, name):
            if name not in key:
                raise FileNotFoundError(name)
            return key[name], 1

        def delete(root, name):
            if not self.registry.pop((root, name), None):
                raise FileNotFoundError(name)

        mock = SimpleNamespace(
            HKEY_CURRENT_USER="user",
            HKEY_CLASSES_ROOT="merged",
            REG_SZ=1,
            KEY_SET_VALUE=2,
            OpenKey=lookup,
            CreateKey=lambda r, n: lookup(r, n, create=True),
            QueryValueEx=get_value,
            SetValueEx=lambda key, name, _, kind, val: key.update({name: val}),
            DeleteKey=delete,
            DeleteValue=lambda key, name: key.pop(name),
        )
        self.shell = MagicMock()
        for patcher in (
            patch.dict(sys.modules, winreg=mock),
            patch.object(sys, "frozen", True, create=True),
            patch.object(sys, "executable", r"C:\CCD Test\CCD.exe"),
            patch.object(ctypes, "windll", self.shell, create=True),
        ):
            patcher.start()
            self.addCleanup(patcher.stop)

    def test_register_and_remove(self):
        base = "Software\\Classes\\"
        verb = base + r"SystemFileAssociations\.json\shell\SkylerLuo.CCD"
        self.registry["user", base + ".json"] = {"": "Unrelated.Editor"}
        register_project()
        self.assertEqual(self.registry["user", base + ".json"][""], "Unrelated.Editor")
        self.assertEqual(self.registry["user", base + ".ccd"][""], "SkylerLuo.CCD.Project")
        self.assertIn(".ccd.json", self.registry["user", verb]["AppliesTo"])
        self.assertEqual(self.registry["user", verb + r"\command"][""], r'"C:\CCD Test\CCD.exe" "%1"')
        with patch.object(sys, "executable", r"D:\Other\CCD.exe"), self.assertRaises(ValueError):
            register_project(remove=True)
        self.registry["user", base + ".ccd"][""] = "Another.App"
        register_project(remove=True)
        self.assertEqual(
            self.registry,
            {
                ("user", base + ".ccd"): {"": "Another.App"},
                ("user", base + ".json"): {"": "Unrelated.Editor"},
            },
        )
        self.assertEqual(self.shell.shell32.SHChangeNotify.call_count, 2)

    def test_existing_owner_is_retained(self):
        for key in [("user", r"Software\Classes\.ccd"), ("merged", ".ccd")]:
            self.registry.clear()
            self.registry[key] = {"": "Other.App"}
            with self.assertRaises(ValueError):
                register_project()
            self.assertEqual(self.registry, {key: {"": "Other.App"}})
        self.shell.shell32.SHChangeNotify.assert_not_called()

    def test_unregistered_source_install(self):
        with patch.object(sys, "frozen", False), self.assertRaises(ValueError):
            register_project()
        self.assertFalse(self.registry)
