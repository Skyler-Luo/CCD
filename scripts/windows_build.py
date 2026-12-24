"""Windows resources shared by all PyInstaller entry points."""

from pathlib import Path
import sys
import ast

ROOT = Path(__file__).resolve().parents[1]


def app_version():
    module = ast.parse((ROOT / "src/core/studio.py").read_text(encoding="utf-8"))
    return next(
        ast.literal_eval(n.value)
        for n in module.body
        if isinstance(n, ast.Assign) and getattr(n.targets[0], "id", "") == "VERSION"
    )


def version_info(name):
    from PyInstaller.utils.win32.versioninfo import (
        FixedFileInfo,
        StringFileInfo,
        StringStruct,
        StringTable,
        VarFileInfo,
        VarStruct,
        VSVersionInfo,
    )

    version = app_version()
    parts = tuple(map(int, version.split("."))) + (0,)
    fields = {
        "CompanyName": "Skyler Luo",
        "FileDescription": "CCD 源码文档生成器" if name == "CCD" else "CCD 命令行",
        "FileVersion": version,
        "InternalName": name,
        "OriginalFilename": name + ".exe",
        "ProductName": "CCD",
        "ProductVersion": version,
    }
    return VSVersionInfo(
        ffi=FixedFileInfo(
            filevers=parts, prodvers=parts, mask=0x3F, flags=0, OS=0x40004, fileType=1, subtype=0, date=(0, 0)
        ),
        kids=[
            StringFileInfo([StringTable("080404B0", [StringStruct(k, v) for k, v in fields.items()])]),
            VarFileInfo([VarStruct("Translation", [2052, 1200])]),
        ],
    )


def resources():
    from PyInstaller.utils.hooks import collect_all, collect_data_files

    data, bins, imports = collect_all("pypdfium2_raw")
    data.extend(collect_data_files("pypdfium2"))
    expat = Path(sys.prefix) / "Library/bin/libexpat.dll"
    if expat.is_file():
        bins.append((str(expat), "."))
    for f in ["logo.png", "logo.ico", "ccd.svg", "up.svg", "down.svg", "check.svg", "partial.svg"]:
        data.append((str(ROOT / "assets" / f), "assets"))
    imports += ["win32com.client", "pythoncom", "pywintypes"]
    return dict(binaries=bins, datas=data, hiddenimports=imports)


def options(name):
    return dict(
        name=name,
        console=name != "CCD",
        upx=False,
        strip=False,
        version=version_info(name),
        icon=str(ROOT / "assets/logo.ico"),
        manifest=str(ROOT / "scripts/windows-dpi.xml"),
    )
