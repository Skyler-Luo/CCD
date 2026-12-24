"""Verify CCD distribution artifacts and run local, offline tests of the packaged CLI."""

import argparse
import os
from pathlib import Path
import subprocess
import tempfile
import zipfile

import pefile
from docx import Document
from package_release import digest
from windows_build import app_version, ROOT


def require(condition, reason):
    if not condition:
        raise RuntimeError(reason)


def verify_pe(path, version):
    with pefile.PE(str(path)) as exe:
        fixed = exe.VS_FIXEDFILEINFO[0]
        actual = (fixed.ProductVersionMS >> 16, fixed.ProductVersionMS & 0xFFFF, fixed.ProductVersionLS >> 16)
        require(actual == tuple(map(int, version.split("."))), "Incorrect executable version")
        require(exe.FILE_HEADER.Machine == 0x8664, "Expected an x64 executable")
        resources = exe.DIRECTORY_ENTRY_RESOURCE.entries
        manifest = next(node for node in resources if node.id == 24)
        item = manifest.directory.entries[0].directory.entries[0].data.struct
        data = exe.get_data(item.OffsetToData, item.Size)
        require(b"PerMonitorV2" in data and b"longPathAware" in data, "DPI manifest is missing")


def verify_cli(app, folder, manifest, version):
    cli = app / "ccd-cli.exe"
    verify_pe(cli, version)
    env = dict(os.environ, LOCALAPPDATA=str(folder / "local"), PYTHONUTF8="1")
    for key in ("PYTHONPATH", "PYTHONHOME", "QT_QPA_PLATFORM", "CONDA_PREFIX"):
        env.pop(key, None)
    env["PATH"] = os.environ["SystemRoot"] + "\\System32;" + os.environ["SystemRoot"]

    def run(*args):
        r = subprocess.run([str(cli), *map(str, args)], cwd=folder, env=env, capture_output=True, timeout=90)
        require(not r.returncode, repr((args, r.stdout[-800:], r.stderr[-800:])))
        return r.stdout

    require(version.encode() in run("--version"), "Wrong packaged CLI version")
    run("--help")
    run("--verify", manifest)
    src = folder / "中文源代码"
    src.mkdir()
    samples = {
        "py": '"""remove me"""\nx = "keep me"\npassword="hidden-sample"\n',
        "sh": 'echo "keep me $' + '{a#x}" # remove me',
        "rs": 'fn main(){ /* remove /* me */ end */println!("keep me"); }',
        "cpp": 'auto s="keep me"; // remove me',
        "java": 'class A { String s="keep me"; } // remove me',
        "c": 'char *s="keep me"; /* remove me */',
        "ts": 'const n:string = "keep me"; // remove me',
        "js": 'let n="keep me"; // remove me',
        "go": 'var n = "keep me" // remove me',
        "yaml": 'value: "keep me" # remove me',
    }
    for ext, content in samples.items():
        (src / ("main." + ext)).write_text(content, encoding="utf8")
    (src / ".gitignore").write_text("excluded.py\n", encoding="utf8")
    (src / "excluded.py").write_text('print("remove me")', encoding="utf8")
    doc = folder / "样例.docx"
    args = ["-i", src, "-o", doc, "--gitignore", "--redact"]
    for ext in samples:
        args.extend(["-e", ext])
    run(*args, "--check")
    require(not doc.exists(), "Preflight should not generate a file")
    output = run(*args).decode("utf-8")
    require(str(doc) in output and "10 个文件" in output, "CLI output or file count differs")
    text = "\n".join(p.text for p in Document(doc).paragraphs)
    require(text.count("keep me") == len(samples), text)
    require("remove" not in text and "hidden-sample" not in text and "******" in text, text)
    require("hidden-sample" in (src / "main.py").read_text(encoding="utf8"), "Source file was modified")
    print("CLI version, manifest, preflight, 10 languages, ignore rules and redaction OK")


def verify_msi(path, folder, app):
    # Administrative extraction uses a separate folder. No product is installed.
    dest = folder / "admin"
    log = folder / "admin.log"
    ret = subprocess.run(
        ["msiexec.exe", "/a", str(path), "/qn", "TARGETDIR=" + str(dest), "/L*v", str(log)], timeout=180
    )
    if ret.returncode:
        raise RuntimeError(
            "MSI extraction failed " + str(ret.returncode) + " " + log.read_text(errors="ignore")[-1000:]
        )
    extracted = dest / "Programs/CCD"
    files = {p.relative_to(app) for p in app.rglob("*") if p.is_file()}
    require(
        files == {p.relative_to(extracted) for p in extracted.rglob("*") if p.is_file()},
        "MSI inventory differs",
    )
    for rel in files:
        require(digest(extracted / rel) == digest(app / rel), "MSI content mismatch " + str(rel))
    print(f"MSI administrative extraction matched all {len(files)} full-package files")


def verify(dest):
    version = app_version()
    prefix = "CCD-v" + version + "-"
    names = {
        prefix + suffix
        for suffix in ["full.zip", "standalone.zip", "standalone.exe", "portable.zip", "setup-x64.msi"]
    }
    manifest = dest / (prefix + "SHA256.txt")
    pairs = [line.split("  ", 1) for line in manifest.read_text(encoding="ascii").splitlines()]
    require(len(pairs) == 5 and {p[1] for p in pairs} == names, "Release inventory is incorrect")
    for expected, name in pairs:
        require(digest(dest / name) == expected, "Hash mismatch " + name)
    exe = dest / (prefix + "standalone.exe")
    verify_pe(exe, version)
    with tempfile.TemporaryDirectory(prefix="ccd-smoke-") as temp:
        temp = Path(temp)
        for kind in ["standalone", "full", "portable"]:
            folder = temp / kind
            with zipfile.ZipFile(dest / (prefix + kind + ".zip")) as z:
                z.extractall(folder)
            app = folder if kind == "standalone" else folder / "CCD"
            for name in (
                "CCD.exe",
                "LICENSE",
                "README.md",
                "THIRD-PARTY.txt",
                "assets/logo.png",
                "assets/screenshots/source.png",
                "assets/screenshots/workspace.png",
                "assets/screenshots/preview.png",
                "assets/screenshots/layout.png",
            ):
                require((app / name).is_file(), "Missing " + name)
                if name != "CCD.exe":
                    require(digest(app / name) == digest(ROOT / name), "Stale documentation or asset " + name)
            require(not (app / "CHANGELOG.md").exists(), "Unexpected changelog")
            require((app / "portable.flag").is_file() == (kind == "portable"), "Wrong portable state")
            verify_pe(app / "CCD.exe", version)
            if kind == "standalone":
                require(digest(app / "CCD.exe") == digest(exe), "Standalone ZIP differs")
            else:
                verify_cli(app, folder, manifest, version)
            if kind == "full":
                verify_msi(dest / (prefix + "setup-x64.msi"), folder, app)
            if kind == "portable":
                require((app / "Data/logs/ccd.log").is_file(), "Portable data path is incorrect")
    print("Verified all five v" + version + " artifacts")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path)
    verify(parser.parse_args().directory.resolve())
