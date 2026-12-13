"""Build a per-user x64 MSI with the Windows Installer API and the system cabinet tool."""
import argparse
import hashlib
import ctypes as ct
from ctypes import wintypes as wt
import os
from pathlib import Path
import re
import subprocess
import tempfile
import uuid

msi = ct.WinDLL("msi")
UINT, HANDLE, STR = wt.UINT, wt.UINT, wt.LPCWSTR
PTR = ct.POINTER(HANDLE)
NAMESPACE = uuid.UUID("6f08d8e4-cd48-48a0-b4b1-d00e77d83c63")


def api(name, types, result=UINT):
    fn = getattr(msi, name)
    fn.argtypes, fn.restype = types, result
    return fn


open_db = api("MsiOpenDatabaseW", [STR, ct.c_void_p, PTR])
import_table = api("MsiDatabaseImportW", [HANDLE, STR, STR])
open_view = api("MsiDatabaseOpenViewW", [HANDLE, STR, PTR])
record = api("MsiCreateRecord", [UINT], HANDLE)
set_str = api("MsiRecordSetStringW", [HANDLE, UINT, STR])
set_stream = api("MsiRecordSetStreamW", [HANDLE, UINT, STR])
execute = api("MsiViewExecute", [HANDLE, HANDLE])
summary = api("MsiGetSummaryInformationW", [HANDLE, STR, UINT, PTR])
set_prop = api("MsiSummaryInfoSetPropertyW", [HANDLE, UINT, UINT, ct.c_int, ct.c_void_p, STR])
persist = api("MsiSummaryInfoPersist", [HANDLE])
commit = api("MsiDatabaseCommit", [HANDLE])
close = api("MsiCloseHandle", [HANDLE])


def check(code, operation):
    if code:
        raise OSError(code, operation, ct.FormatError(code))


def guid(name):
    return "{" + str(uuid.uuid5(NAMESPACE, name)).upper() + "}"


def table(db, work, name, schema, keys, rows):
    cols, types = zip(*(s.split(":") for s in schema.split()))
    data = [cols, types, [name, *keys.split()], *rows]
    path = work / (name + ".idt")
    path.write_bytes(("\r\n".join("\t".join(str(v) for v in row) for row in data) + "\r\n").encode("ascii"))
    check(import_table(db, str(work), path.name), "Import " + name)


def stream(db, target, name, path):
    column = "Data"
    view = HANDLE()
    check(open_view(db, f"INSERT INTO \x60{target}\x60 (\x60Name\x60,\x60{column}\x60) VALUES (?, ?)", ct.byref(view)), target)
    rec = record(2)
    try:
        check(set_str(rec, 1, name), name)
        check(set_stream(rec, 2, str(path)), str(path))
        check(execute(view, rec), "Insert " + name)
    finally:
        close(rec)
        close(view)


def make(args, work):
    name, version = args.module, args.version
    if not re.fullmatch(r"(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)", version):
        raise ValueError("Use a three-part Windows Installer version")
    if any(int(n) > limit for n, limit in zip(version.split("."), (255, 255, 65535))):
        raise ValueError("MSI version out of range")
    tabs = name == "MoreTabs"
    exe = "MoreTabs.exe" if tabs else "MoreNotes.Tray.exe"
    files = [("ProgramFile", args.source / exe), ("LicenseFile", args.source / "LICENSE.txt")]
    if tabs:
        dll, = args.source.glob("MoreTabs.PageMenu.*.dll")
        menu_hash = hashlib.sha256(dll.read_bytes()).hexdigest()
        files.append(("PageMenuFile", dll))
        files.extend((key, args.source / filename) for key, filename in [
            ("WebViewCore", "Microsoft.Web.WebView2.Core.dll"), ("WebViewWpf", "Microsoft.Web.WebView2.Wpf.dll"),
            ("WebViewLoader", "WebView2Loader.dll"), ("WebViewLicense", "WebView2-LICENSE.txt")])
    if args.private_beta_1:
        files.append(("BetaUninstaller", args.source / "Uninstall MoreTabs Beta.exe"))
    cab = work / "payload.cab"
    # Cabinet member names must exactly match primary keys in the MSI File table.
    ddf = [".OPTION EXPLICIT", ".Set Cabinet=ON", ".Set Compress=ON", ".Set CompressionType=MSZIP",
           ".Set MaxDiskSize=0", ".Set CabinetNameTemplate=payload.cab", '.Set DiskDirectoryTemplate=.',
           *[f'"{path}" {key}' for key, path in files]]
    (work / "cab.ddf").write_text("\n".join(ddf), encoding="mbcs")
    subprocess.run(["makecab.exe", "/F", "cab.ddf"], cwd=work, check=True, stdout=subprocess.DEVNULL)
    out = work / (name + ".msi")
    db = HANDLE()
    check(open_db(str(out), 3, ct.byref(db)), "Create MSI")

    def add(n, schema, keys, rows):
        table(db, work, n, schema, keys, rows)

    upgrade = guid(name + "/upgrade")
    product = guid(name + "/" + version)
    component = "ModuleFiles"
    brand = "MoreTabs" if tabs else "MoreNotes Tray"
    if args.private_beta_1:
        if not tabs:
            raise ValueError("Private Beta 1 must use the MoreTabs upgrade family")
        brand = "MoreTabs - Private Beta 1"
    regkey = "Software\\MoreNotes\\Modules\\" + name
    try:
        add("Property", "Property:s72 Value:l0", "Property", [
            ("ProductName", brand), ("Manufacturer", "MoreNotes"), ("ProductLanguage", "1033"),
            ("ProductVersion", version), ("ProductCode", product), ("UpgradeCode", upgrade),
            ("ARPNOMODIFY", "1"), ("ARPPRODUCTICON", "MoreNotes.ico"),
            ("MSIRESTARTMANAGERCONTROL", "Disable"), ("REBOOT", "ReallySuppress"),
            ("SecureCustomProperties", "OLDER;NEWER;MORENOTES_ALLOW_DOWNGRADE;MORENOTES_NOSTART")] +
            ([("MsiLogging", "voicewarmup")] if args.private_beta_1 else []))
        add("Directory", "Directory:s72 Directory_Parent:S72 DefaultDir:l255", "Directory", [
            ("TARGETDIR", "", "SourceDir"), ("LocalAppDataFolder", "TARGETDIR", "."),
            ("Programs", "LocalAppDataFolder", "Programs"), ("Suite", "Programs", "MoreNotes"),
            ("INSTALLDIR", "Suite", "MoreTabs" if tabs else "Tray"),
            ("ProgramMenuFolder", "TARGETDIR", "."), ("MenuFolder", "ProgramMenuFolder", "MoreNotes")] +
            ([("PageMenuRoot", "Suite", "PageMenu"), ("PageMenuCache", "PageMenuRoot", "MENUHASH|" + menu_hash)] if tabs else []))
        add("Component", "Component:s72 ComponentId:S38 Directory_:s72 Attributes:i2 Condition:S255 KeyPath:S72", "Component",
            [(component, guid(name + "/files"), "INSTALLDIR", 260, "", "VersionKey")])
        add("Feature", "Feature:s38 Feature_Parent:S38 Title:L64 Description:L255 Display:I2 Level:i2 Directory_:S72 Attributes:i2",
            "Feature", [("Application", "", brand, "", 1, 1, "INSTALLDIR", 0)])
        add("FeatureComponents", "Feature_:s38 Component_:s72", "Feature_ Component_", [("Application", component)])
        add("Shortcut", "Shortcut:s72 Directory_:s72 Name:l128 Component_:s72 Target:s72 Arguments:S255 "
            "Description:L255 Hotkey:I2 Icon_:S72 IconIndex:I2 ShowCmd:I2 WkDir:S72", "Shortcut",
            [("Launcher", "MenuFolder", "MoreTabs" if tabs else "MNOTRAY|MoreNotes Tray", component, "[#ProgramFile]",
              "--installed" if tabs else "", brand, "", "MoreNotes.ico", 0, 1, "INSTALLDIR")] +
            ([("UninstallBeta", "MenuFolder", "UNINBETA|Uninstall MoreTabs Beta", component, "[#BetaUninstaller]",
               "", "Remove MoreTabs Private Beta from this account", "", "MoreNotes.ico", 0, 1, "INSTALLDIR")]
             if args.private_beta_1 else []))
        add("RemoveFile", "FileKey:s72 Component_:s72 FileName:L255 DirProperty:s72 InstallMode:i2", "FileKey",
            [("CleanMenu", component, "", "MenuFolder", 2)])
        add("File", "File:s72 Component_:s72 FileName:l255 FileSize:i4 Version:S72 Language:S20 Attributes:I2 Sequence:i4",
            "File", [(key, component, f"FILE{i:03}.BIN|{p.name}", p.stat().st_size, "", "", 512, i)
                     for i, (key, p) in enumerate(files, 1)])
        add("Media", "DiskId:i2 LastSequence:i4 DiskPrompt:L64 Cabinet:S255 VolumeLabel:S32 Source:S72", "DiskId",
            [(1, len(files), "", "#payload.cab", "", "")])
        run_key = r"Software\Microsoft\Windows\CurrentVersion\Run"
        rows = [("VersionKey", regkey, "Version", version), ("PathKey", regkey, "Executable", "[#ProgramFile]"),
                ("ProductKey", regkey, "ProductCode", product),
                ("Startup", run_key, name, '"[#ProgramFile]"' + (" --installed" if tabs else ""))]
        if tabs:
            identity = dll.stem.split(".")[-1]
            clsid = "{" + str(uuid.UUID(identity)) + "}"
            prog = "MoreNotes.MoreTabs.PageMenu"
            cls = "Software\\Classes\\CLSID\\" + clsid
            office = "Software\\Microsoft\\Office\\OneNote\\AddIns\\" + prog
            server = cls + "\\InprocServer32"
            assembly = dll.stem + ", Version=0.0.0.0, Culture=neutral, PublicKeyToken=null"
            menu_copy = "[PageMenuCache]" + dll.name
            # Office can keep an identical build mapped across upgrades. Leave it in
            # place and let the native copy action stage missing and changed builds.
            add("Signature", "Signature:s72 FileName:s255 MinVersion:S20 MaxVersion:S20 MinSize:I4 MaxSize:I4 "
                "MinDate:I4 MaxDate:I4 Languages:S255", "Signature",
                [("CachedMenuFile", dll.name, "", "", dll.stat().st_size, dll.stat().st_size, "", "", "")])
            add("DrLocator", "Signature_:s72 Parent:S72 Path:S255 Depth:I2", "Signature_ Parent Path",
                [("CachedMenuFile", "", "[PageMenuCache]", 0)])
            add("AppSearch", "Property:s72 Signature_:s72", "Property Signature_", [("CACHEDMENU", "CachedMenuFile")])
            add("DuplicateFile", "FileKey:s72 Component_:s72 File_:s72 DestName:L255 DestFolder:S72", "FileKey",
                [("CacheMenu", component, "PageMenuFile", "", "PageMenuCache")])
            rows += [("Surrogate", "Software\\Classes\\AppID\\" + clsid, "DllSurrogate", ""),
                     ("MenuClass", cls, "", "NativePageMenu"), ("AppID", cls, "AppID", clsid),
                     ("ProgID", cls + "\\ProgID", "", prog), ("Server", server, "", "mscoree.dll"),
                     ("Threading", server, "ThreadingModel", "Both"), ("ClassName", server, "Class", "NativePageMenu"),
                     ("Assembly", server, "Assembly", assembly), ("Runtime", server, "RuntimeVersion", "v4.0.30319"),
                     ("CodeBase", server, "CodeBase", "file:///" + menu_copy),
                     ("ProgLink", "Software\\Classes\\" + prog + "\\CLSID", "", clsid),
                     ("Friendly", office, "FriendlyName", "MoreTabs page menu"),
                     ("Description", office, "Description", "Open or pin a OneNote page in MoreTabs."),
                     ("Safe", office, "CommandLineSafe", "#0"), ("Load", office, "LoadBehavior", "#3"),
                     ("Signal", office, "MoreTabsRibbonSignal", "Local\\MoreTabs.Ribbon." + clsid[1:-1])]
        add("Registry", "Registry:s72 Root:i2 Key:l255 Name:L255 Value:L0 Component_:s72", "Registry",
            [(key, 1, path, value_name, value, component) for key, path, value_name, value in rows])
        add("Upgrade", "UpgradeCode:s38 VersionMin:S20 VersionMax:S20 Language:S255 Attributes:i4 Remove:S255 ActionProperty:s72",
            "UpgradeCode VersionMin VersionMax Language Attributes", [
                (upgrade, "", version, "", 0, "", "OLDER"), (upgrade, version, "", "", 0, "", "NEWER")])
        add("LaunchCondition", "Condition:s255 Description:l255", "Condition", [
            ("Installed OR NOT NEWER OR MORENOTES_ALLOW_DOWNGRADE = \"1\"", "A newer version is installed. Use the tray to approve a channel downgrade."),
            ("NOT ALLUSERS", "Install MoreNotes for the current Windows user.")])
        actions = [("StopModule", 2, "Lifecycle", name),
                   ("StartModule", 210, "ProgramFile", "--installed" if tabs else "")]
        if tabs:
            actions += [("PruneMenus", 66, "Lifecycle", f'prune-menus "{menu_copy}"'),
                        ("RemoveMenus", 66, "Lifecycle", f'remove-menus "{menu_copy}"')]
        add("CustomAction", "Action:s72 Type:i2 Source:S72 Target:S255", "Action", actions)
        steps = [(n, "", i) for i, n in [
            (25, "FindRelatedProducts"), (100, "LaunchConditions"), (800, "CostInitialize"),
            (900, "FileCost"), (1000, "CostFinalize"), (1400, "InstallValidate"),
            (1500, "InstallInitialize"), (1520, "RemoveExistingProducts"), (1600, "ProcessComponents"),
            (1800, "UnpublishFeatures"), (2600, "RemoveRegistryValues"), (3200, "RemoveShortcuts"), (3500, "RemoveFiles"),
            (4000, "InstallFiles"), (4500, "CreateShortcuts"), (5000, "WriteRegistryValues"), (6000, "RegisterUser"),
            (6100, "RegisterProduct"), (6200, "PublishFeatures"), (6300, "PublishProduct"), (6600, "InstallFinalize")]]
        steps += [("StopModule", "(Installed OR OLDER OR NEWER) AND NOT UPGRADINGPRODUCTCODE", 1350),
                  ("StartModule", 'NOT (REMOVE ~= "ALL") AND NOT MORENOTES_NOSTART', 6700)]
        if tabs:
            # Search after costing so PageMenuCache resolves to this user's install path.
            # Retire unlocked copies via RemoveMenus; RemoveDuplicateFiles could target a loaded DLL.
            steps += [("AppSearch", 'NOT (REMOVE ~= "ALL")', 1050),
                      ("DuplicateFiles", 'NOT (REMOVE ~= "ALL") AND NOT CACHEDMENU', 4400),
                      ("PruneMenus", '(Installed OR OLDER OR NEWER) AND NOT (REMOVE ~= "ALL")', 6650),
                      ("RemoveMenus", 'REMOVE ~= "ALL" AND NOT UPGRADINGPRODUCTCODE', 6651)]
        add("InstallExecuteSequence", "Action:s72 Condition:S255 Sequence:I2", "Action", steps)
        sequence_schema = "Action:s72 Condition:S255 Sequence:I2"
        costs = [("CostInitialize", "", 800), ("FileCost", "", 900), ("CostFinalize", "", 1000)]
        add("InstallUISequence", sequence_schema, "Action", [
            ("FindRelatedProducts", "", 25), ("LaunchConditions", "", 100), *costs, ("ExecuteAction", "", 1300)])
        add("AdminUISequence", sequence_schema, "Action", [*costs, ("ExecuteAction", "", 1300)])
        add("AdminExecuteSequence", sequence_schema, "Action", [
            *costs, ("InstallValidate", "", 1400), ("InstallInitialize", "", 1500),
            ("InstallAdminPackage", "", 3900), ("InstallFiles", "", 4000), ("InstallFinalize", "", 6600)])
        for n, key_type in [("Binary", "s72"), ("Icon", "s72")]:
            add(n, f"Name:{key_type} Data:v0", "Name", [])
        stream(db, "_Streams", "payload.cab", cab)
        stream(db, "Binary", "Lifecycle", args.lifecycle)
        stream(db, "Icon", "MoreNotes.ico", args.icon)
        info = HANDLE()
        check(summary(db, None, 12, ct.byref(info)), "Summary information")
        try:
            for idx, val in [(2, "Installation Database"), (3, brand), (4, "MoreNotes"), (7, "x64;1033"),
                             (9, "{" + str(uuid.uuid4()).upper() + "}"), (14, 500), (15, 10)]:
                numeric = isinstance(val, int)
                check(set_prop(info, idx, 3 if numeric else 30, val if numeric else 0, None, None if numeric else val), str(idx))
            check(persist(info), "Summary commit")
        finally:
            close(info)
        check(commit(db), "Database commit")
    finally:
        close(db)
    os.replace(out, args.output)


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("module", choices=["MoreTabs", "MoreNotes.Tray"])
    p.add_argument("version")
    p.add_argument("--private-beta-1", action="store_true", help="label the standalone MoreTabs private beta installer")
    for field in ["source", "output", "lifecycle", "icon"]:
        p.add_argument(field, type=Path)
    a = p.parse_args()
    with tempfile.TemporaryDirectory(dir=a.output.parent) as tmp:
        make(a, Path(tmp))

