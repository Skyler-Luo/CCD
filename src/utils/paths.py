"""Portable installations keep CCD preferences and logs beside the executable."""

import os
import sys
from pathlib import Path


def portable():
    return bool(getattr(sys, "frozen", False) and (Path(sys.executable).parent / "portable.flag").is_file())


def data_root():
    if portable():
        return Path(sys.executable).parent / "Data"
    return Path(os.getenv("LOCALAPPDATA", Path.home())) / "CCD"


def register_project(remove=False):
    """Use an optional per-user verb for .ccd.json, never claim the JSON default."""
    import winreg

    if not getattr(sys, "frozen", False):
        raise ValueError("请在编译后的 CCD 中设置关联")
    executable = (
        Path(sys.executable).with_name("CCD.exe")
        if Path(sys.executable).stem.lower() == "ccd-cli"
        else Path(sys.executable)
    )
    scheme = "SkylerLuo.CCD.Project"
    verb = r"SystemFileAssociations\.json\shell\SkylerLuo.CCD"
    base = r"Software\Classes" + "\\"
    command = f'"{executable}" "%1"'

    def current(name):
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, base + name) as key:
                return winreg.QueryValueEx(key, "")[0]
        except FileNotFoundError:
            return None

    owner = current(".ccd")
    if remove:
        if current(scheme + r"\shell\open\command") != command:
            raise ValueError("当前安装没有注册项目关联")
        if owner == scheme:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, base + ".ccd", 0, winreg.KEY_SET_VALUE) as key:
                winreg.DeleteValue(key, "")
        if current(verb + r"\command") == command:
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER, base + verb + r"\command")
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER, base + verb)
        for suffix in (r"\shell\open\command", r"\shell\open", r"\shell", r"\DefaultIcon", ""):
            try:
                winreg.DeleteKey(winreg.HKEY_CURRENT_USER, base + scheme + suffix)
            except (FileNotFoundError, PermissionError):
                pass
    else:
        if not owner:
            try:
                with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, ".ccd") as key:
                    owner = winreg.QueryValueEx(key, "")[0]
            except FileNotFoundError:
                pass
        if owner and owner != scheme:
            raise ValueError("已有其他应用注册了 .ccd，请先在系统设置中调整")
        for name, value in [
            (scheme, "CCD Project"),
            (scheme + r"\DefaultIcon", f'"{executable}",0'),
            (scheme + r"\shell\open\command", command),
            (".ccd", scheme),
            (verb, "用 CCD 打开项目"),
            (verb + r"\command", command),
        ]:
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, base + name) as key:
                winreg.SetValueEx(key, "", 0, winreg.REG_SZ, value)
                if name == verb:
                    winreg.SetValueEx(key, "AppliesTo", 0, winreg.REG_SZ, 'System.FileName:~>".ccd.json"')
                    winreg.SetValueEx(key, "Icon", 0, winreg.REG_SZ, f'"{executable}",0')
    import ctypes

    ctypes.windll.shell32.SHChangeNotify(0x08000000, 0, None, None)
