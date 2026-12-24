"""Build a per-user Windows Installer package without custom executable actions."""

import ctypes
from ctypes import wintypes
import msilib as m
from msilib import schema, sequence
from pathlib import Path
import tempfile
import uuid

UPGRADE = uuid.UUID("c665e671-05ae-48ad-925e-2699e6801a2f")


def guid(key):
    return "{" + str(uuid.uuid5(UPGRADE, key.casefold())).upper() + "}"


def set_codepage(path):
    # msilib only exposes SQL views. Native import sets a database codepage.
    api = ctypes.WinDLL("msi")
    handle = wintypes.UINT()
    with tempfile.TemporaryDirectory() as folder:
        (Path(folder) / "code.idt").write_bytes(b"\r\n\r\n936\t_ForceCodepage\r\n")
        rc = api.MsiOpenDatabaseW(str(path), ctypes.c_void_p(1), ctypes.byref(handle))
        if rc:
            raise OSError(rc, "打开安装数据库失败")
        try:
            rc = api.MsiDatabaseImportW(handle, folder, "code.idt") or api.MsiDatabaseCommit(handle)
            if rc:
                raise OSError(rc, "安装程序中文编码设置失败")
        finally:
            api.MsiCloseHandle(handle)


def dialogs(db):
    m.add_data(
        db,
        "TextStyle",
        [("Body", "Microsoft YaHei UI", 9, 0, None), ("Heading", "Microsoft YaHei UI", 13, 0xC45721, 1)],
    )
    for name, heading, body, button in (
        (
            "Welcome",
            "安装 CCD [ProductVersion]",
            "将为当前用户安装图形界面和命令行工具，并在开始菜单创建快捷方式。",
            "安装",
        ),
        (
            "Maintenance",
            "维护 CCD [ProductVersion]",
            "可修复此安装，或从本机卸载 CCD。个人项目和生成的文档将保留。",
            "修复",
        ),
        (
            "ExitDialog",
            "操作已完成",
            "安装后可从开始菜单打开 CCD。使用实际分页和 PDF 功能需要桌面版 Microsoft Word。",
            "完成",
        ),
        ("FatalError", "操作未完成", "请关闭运行中的 CCD，并检查安装目录的写入权限和可用磁盘空间。", "关闭"),
        ("UserExit", "操作已取消", "可以再次运行此安装包。", "关闭"),
    ):
        initial = name in ("Welcome", "Maintenance")
        d = m.Dialog(db, name, 50, 50, 354, 168, 3, "CCD", "Next", "Next", "Cancel" if initial else "Next")
        d.text("Title", 18, 16, 320, 28, 3, "{\\Heading}" + heading)
        d.text("Description", 18, 53, 317, 34, 3, body)
        if initial:
            d.text("Destination", 18, 88, 317, 28, 3, "[INSTALLDIR]")
        d.line("Separator", 0, 122, 354, 1)
        nxt = d.pushbutton(
            "Next", 182 if initial else 264, 133, 72, 22, 3, button, "Cancel" if initial else "Next"
        )
        if name == "Maintenance":
            nxt.event("[REINSTALL]", "ALL", "1", 1)
            nxt.event("[REINSTALLMODE]", "vomus", "1", 2)
            remove = d.pushbutton("Remove", 18, 133, 72, 22, 3, "卸载", "Next")
            remove.event("[REMOVE]", "ALL", "1", 1)
            remove.event("EndDialog", "Return", "1", 2)
        nxt.event("EndDialog", "Return", "1", 3)
        if initial:
            d.pushbutton(
                "Cancel", 264, 133, 72, 22, 3, "取消", "Remove" if name == "Maintenance" else "Next"
            ).event("EndDialog", "Exit")
    d = m.Dialog(db, "Progress", 50, 50, 354, 120, 1, "CCD", "Description", None, None)
    d.text("Title", 18, 16, 320, 28, 3, "{\\Heading}CCD [ProductVersion]")
    d.text("Description", 18, 52, 317, 18, 3, "正在应用更改，请稍候…")
    d.control("ProgressBar", "ProgressBar", 18, 79, 317, 11, 3, None, "0", None, None).mapping(
        "SetProgress", "Progress"
    )
    m.add_data(
        db,
        "InstallUISequence",
        [
            ("Welcome", "NOT Installed AND NOT RESUME", 1210),
            (
                "Maintenance",
                "Installed AND NOT REMOVE AND NOT REINSTALL AND NOT RESUME AND NOT UPGRADINGPRODUCTCODE",
                1220,
            ),
            ("Progress", None, 1230),
        ],
    )


def build_msi(folder, output, version):
    if not m.AMD64:
        raise RuntimeError("使用 64 位 Python 3.10 构建安装包")
    folder, output = Path(folder).resolve(), Path(output).resolve()
    if output.exists():
        raise FileExistsError(output)
    db = m.init_database(str(output), schema, "CCD", guid("product-" + version), version, "Skyler Luo")
    db.Close()
    set_codepage(output)
    db = m.OpenDatabase(str(output), m.MSIDBOPEN_TRANSACT)
    try:
        si = db.GetSummaryInformation(4)
        si.SetProperty(m.PID_TEMPLATE, "x64;2052")
        si.SetProperty(m.PID_WORDCOUNT, 10)
        si.SetProperty(m.PID_PAGECOUNT, 500)
        si.Persist()
        del si
        view = db.OpenView("UPDATE `Property` SET `Value` = '2052' WHERE `Property` = 'ProductLanguage'")
        view.Execute(None)
        view.Close()
        for table in sequence.tables:
            rows = [
                (a, c, 250 if a == "LaunchConditions" else 1501 if a == "RemoveExistingProducts" else n)
                for a, c, n in getattr(sequence, table)
            ]
            m.add_data(db, table, rows)
        code = "{" + str(UPGRADE).upper() + "}"
        m.add_data(
            db,
            "Property",
            [
                ("UpgradeCode", code),
                ("DefaultUIFont", "Body"),
                ("ARPPRODUCTICON", "CCD.ico"),
                ("ARPHELPLINK", "https://github.com/Skyler-Luo/CCD"),
                ("SecureCustomProperties", "OLDPRODUCTS;NEWERPRODUCTS"),
            ],
        )
        m.add_data(
            db,
            "Upgrade",
            [
                (code, None, version, None, 1, None, "OLDPRODUCTS"),
                (code, version, None, None, 2, None, "NEWERPRODUCTS"),
            ],
        )
        m.add_data(db, "LaunchCondition", [("Installed OR NOT NEWERPRODUCTS", "已经安装较新版本的 CCD。")])
        m.add_data(
            db, "Icon", [("CCD.ico", m.Binary(str(Path(__file__).resolve().parents[1] / "assets/logo.ico")))]
        )
        dialogs(db)
        cab = m.CAB("ccd.cab")
        root = m.Directory(db, cab, None, str(folder), "TARGETDIR", "SourceDir")
        data = m.Directory(db, cab, root, "", "LocalAppDataFolder", ".")
        programs = m.Directory(db, cab, data, "", "LocalPrograms", "Programs")
        app = m.Directory(db, cab, programs, "", "INSTALLDIR", "CCD")
        m.Directory(db, cab, root, "", "ProgramMenuFolder", ".")
        feature = m.Feature(db, "Main", "CCD", "CCD", 1, attributes=8)
        dirs = {folder: app}
        for i, path in enumerate(sorted(folder.rglob("*"))):
            parent = dirs[path.parent]
            rel = path.relative_to(folder).as_posix()
            if path.is_dir():
                dirs[path] = m.Directory(
                    db, cab, parent, path.name, "Dir" + str(i), parent.make_short(path.name) + "|" + path.name
                )
                continue
            component = "File" + str(i)
            parent.start_component(component, feature, 0, keyfile=path.name, uuid=guid("files/" + rel))
            key = parent.add_file(
                path.name, version=version + ".0" if rel in ("CCD.exe", "ccd-cli.exe") else None
            )
            if rel == "CCD.exe":
                m.add_data(
                    db,
                    "Shortcut",
                    [
                        (
                            "CCDStart",
                            "ProgramMenuFolder",
                            "CCD",
                            component,
                            "[#" + key + "]",
                            None,
                            "CCD 源码文档生成器",
                            None,
                            "CCD.ico",
                            0,
                            1,
                            "INSTALLDIR",
                        )
                    ],
                )
        cab.commit(db)
    finally:
        db.Close()
