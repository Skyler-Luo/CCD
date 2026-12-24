# -*- mode: python ; coding: utf-8 -*-
import sys
sys.path.insert(0, SPECPATH)
from scripts.windows_build import options, resources

gui = Analysis(["main.py"], **resources())
exe = EXE(PYZ(gui.pure), gui.scripts, gui.binaries, gui.datas, [], **options("CCD"))
