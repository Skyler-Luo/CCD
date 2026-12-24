# -*- mode: python ; coding: utf-8 -*-
import sys
sys.path.insert(0, SPECPATH)
from scripts.windows_build import options, resources

gui = Analysis(["main.py"], **resources())
cli = Analysis(["cli.py"], **resources())
app = EXE(PYZ(gui.pure), gui.scripts, [], exclude_binaries=True, **options("CCD"))
console = EXE(PYZ(cli.pure), cli.scripts, [], exclude_binaries=True, **options("ccd-cli"))
bundle = COLLECT(app, console, gui.binaries, gui.datas, cli.binaries, cli.datas,
                 strip=False, upx=False, name="CCD")
