"""Build isolated GUI/CLI, portable and installer editions for Windows x64."""

import argparse
import hashlib
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import zipfile

from windows_build import ROOT, app_version


def digest(path):
    sha = hashlib.sha256()
    with path.open("rb") as f:
        for block in iter(lambda: f.read(1024 * 1024), b""):
            sha.update(block)
    return sha.hexdigest()


def documentation(app):
    for name in ["LICENSE", "README.md", "THIRD-PARTY.txt"]:
        shutil.copy2(ROOT / name, app)
    (app / "assets").mkdir(exist_ok=True)
    shutil.copy2(ROOT / "assets/logo.png", app / "assets")
    shutil.copytree(ROOT / "assets/screenshots", app / "assets/screenshots", dirs_exist_ok=True)


def build(folder, version):
    from windows_installer import build_msi

    out = folder / "out"
    out.mkdir()
    prefix = "CCD-v" + version + "-"
    for kind, spec in [("standalone", "build_onefile.spec"), ("full", "build_exe.spec")]:
        dist = folder / kind
        subprocess.run(
            [
                sys.executable,
                "-m",
                "PyInstaller",
                "--distpath",
                str(dist),
                "--workpath",
                str(folder / "work" / kind),
                spec,
            ],
            cwd=ROOT,
            check=True,
        )
        app = dist if kind == "standalone" else dist / "CCD"
        documentation(app)
        if kind == "standalone":
            shutil.copy2(app / "CCD.exe", out / (prefix + "standalone.exe"))
        else:
            subprocess.run([str(app / "ccd-cli.exe"), "--version"], cwd=app, check=True)
            build_msi(app, out / (prefix + "setup-x64.msi"), version)
        shutil.make_archive(str(out / (prefix + kind)), "zip", dist)
        if kind == "full":
            (app / "portable.flag").write_text(
                "CCD stores user preferences, logs and drafts in Data.\n", encoding="ascii"
            )
            shutil.make_archive(str(out / (prefix + "portable")), "zip", dist)
    for path in out.glob("*.zip"):
        with zipfile.ZipFile(path) as archive:
            bad = archive.testzip()
            if bad:
                raise RuntimeError("ZIP 校验失败，文件 " + bad)
    sums = [digest(p) + "  " + p.name for p in sorted(out.iterdir())]
    (out / (prefix + "SHA256.txt")).write_text("\n".join(sums) + "\n", encoding="ascii")
    return out


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("tag", help="vX.Y.Z (matches src/core/studio.py)")
    parser.add_argument("destination", type=Path, nargs="?")
    args = parser.parse_args()
    version = app_version()
    if args.tag != "v" + version:
        parser.error("版本号应与程序一致，当前为 v" + version)
    if sys.platform != "win32" or sys.version_info[:2] != (3, 10) or sys.maxsize < 2**32:
        parser.error("请用 Windows x64 版 Python 3.10 运行")
    dest = (args.destination or ROOT / "release" / args.tag).resolve()
    dest.mkdir(parents=True, exist_ok=True)
    if any(dest.glob("CCD-" + args.tag + "-*")):
        parser.error("目标目录存在同版本文件，请选用新目录")
    with tempfile.TemporaryDirectory(prefix="ccd-build-") as temp:
        files = build(Path(temp), version)
        for src in sorted(files.iterdir()):
            with src.open("rb") as f, (dest / src.name).open("xb") as g:
                shutil.copyfileobj(f, g)
            if digest(src) != digest(dest / src.name):
                raise IOError("文件复制后校验未通过 " + src.name)
            print(src.name, src.stat().st_size)


if __name__ == "__main__":
    main()
