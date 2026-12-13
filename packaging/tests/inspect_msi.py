"""Read the actual embedded MSI databases and cabinets using the Windows Installer API."""
import ctypes as ct
import hashlib
from pathlib import Path
import subprocess
import sys

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from msi import HANDLE, STR, UINT, api, check, close, execute, open_db, open_view

fetch = api("MsiViewFetch", [HANDLE, ct.POINTER(HANDLE)])
get_text = api("MsiRecordGetStringW", [HANDLE, UINT, ct.c_wchar_p, ct.POINTER(UINT)])
read_stream = api("MsiRecordReadStream", [HANDLE, UINT, ct.c_void_p, ct.POINTER(UINT)])
verify_package = api("MsiVerifyPackageW", [STR])


def query(db, sql, cols, output=None):
    rows = []
    stmt = HANDLE()
    check(open_view(db, sql, ct.byref(stmt)), sql)
    try:
        check(execute(stmt, 0), sql)
        while True:
            rec = HANDLE()
            code = fetch(stmt, ct.byref(rec))
            if code == 259:
                break
            check(code, sql)
            try:
                if output:
                    with output.open("wb") as stream:
                        buf = ct.create_string_buffer(65536)
                        while True:
                            size = UINT(len(buf))
                            check(read_stream(rec, 1, buf, ct.byref(size)), "MSI binary stream")
                            if not size.value:
                                break
                            stream.write(buf.raw[:size.value])
                    continue
                row = []
                for index in range(1, cols + 1):
                    buf = ct.create_unicode_buffer(2048)
                    size = UINT(len(buf))
                    check(get_text(rec, index, buf, ct.byref(size)), sql)
                    row.append(buf.value)
                rows.append(row)
            finally:
                close(rec)
    finally:
        close(stmt)
    return rows


def inspect(msi_path, module):
    check(verify_package(str(msi_path)), "Windows Installer package verification")
    db = HANDLE()
    check(open_db(str(msi_path), None, ct.byref(db)), msi_path.name)
    work = msi_path.parent / module
    work.mkdir()
    try:
        props = dict(query(db, "SELECT Property, Value FROM Property", 2))
        assert props.get("ALLUSERS") is None
        isolated_menu = module == "MoreTabs" and tuple(map(int, props["ProductVersion"].split("."))) >= (0, 2, 12)
        version = tuple(map(int, props["ProductVersion"].split(".")))
        assert props["MSIRESTARTMANAGERCONTROL"] == ("DisableShutdown" if isolated_menu and version < (0, 2, 14) else "Disable")
        paths = query(db, "SELECT `Root`, `Key`, `Name`, `Value` FROM `Registry`", 4)
        assert all(root == "1" for root, key, name, val in paths)
        assert any(name == module and (module != "MoreTabs" or "--installed" in val) for _, _, name, val in paths)
        assert any(name == "Version" and val == props["ProductVersion"] for _, _, name, val in paths)
        assert len(query(db, "SELECT UpgradeCode FROM Upgrade", 1)) == 2
        actions = dict(query(db, "SELECT Action, Sequence FROM InstallExecuteSequence", 2))
        assert int(actions["InstallInitialize"]) < int(actions["RemoveExistingProducts"]) < int(actions["InstallFiles"])
        assert int(actions["CreateShortcuts"]) < int(actions["InstallFinalize"]) < int(actions["StartModule"])
        beta_uninstaller = props["ProductName"] == "MoreTabs - Private Beta 1" and version >= (0, 2, 49)
        shortcuts = dict(query(db, "SELECT Shortcut, Target FROM Shortcut", 2))
        expected_shortcuts = {"Launcher": "[#ProgramFile]"}
        if beta_uninstaller:
            expected_shortcuts["UninstallBeta"] = "[#BetaUninstaller]"
            assert query(db, "SELECT Directory_, Name FROM Shortcut WHERE Shortcut='UninstallBeta'", 2) == [
                ["MenuFolder", "UNINBETA|Uninstall MoreTabs Beta"]]
        assert shortcuts == expected_shortcuts
        assert all(folder == "MenuFolder" for folder, in query(db, "SELECT DirProperty FROM RemoveFile", 1))
        files = query(db, "SELECT File, FileName, FileSize FROM File", 3)
        cab = work / "payload.cab"
        query(db, "SELECT Data FROM _Streams WHERE Name='payload.cab'", 1, cab)
        subprocess.run(["expand.exe", str(cab), "-F:*", str(work)], stdout=subprocess.DEVNULL, check=True)
        for ident, name, size in files:
            p = work / ident
            assert p.stat().st_size == int(size)
            p.rename(work / name.split("|")[-1])
        assert (work / "LICENSE.txt").exists()
        assert (work / "Uninstall MoreTabs Beta.exe").exists() == beta_uninstaller
        if module == "MoreTabs":
            assert (work / "MoreTabs.exe").exists() and len(list(work.glob("MoreTabs.PageMenu.*.dll"))) == 1
        if isolated_menu:
            dll, = work.glob("MoreTabs.PageMenu.*.dll")
            digest = hashlib.sha256(dll.read_bytes()).hexdigest()
            registered = next(val for _, _, name, val in paths if name == "CodeBase")
            native_copy = "DuplicateFiles" in actions
            if native_copy:
                assert registered == "file:///[PageMenuCache]" + dll.name
                folders = {name: (parent, path.split("|")[-1])
                           for name, parent, path in query(db, "SELECT Directory, Directory_Parent, DefaultDir FROM Directory", 3)}
                assert folders["PageMenuCache"] == ("PageMenuRoot", digest) and folders["PageMenuRoot"] == ("Suite", "PageMenu")
                assert query(db, "SELECT Component_, File_, DestFolder FROM DuplicateFile", 3) == [
                    ["ModuleFiles", "PageMenuFile", "PageMenuCache"]]
                assert int(actions["CostFinalize"]) < int(actions["AppSearch"]) < int(actions["DuplicateFiles"])
                assert "PrepareMenu" not in actions and "RemoveDuplicateFiles" not in actions
            else:
                assert registered == f"file:///[Suite]PageMenu\\{digest}\\{dll.name}"
            copy_action = "DuplicateFiles" if native_copy else "PrepareMenu"
            assert int(actions["InstallFiles"]) < int(actions[copy_action]) < int(actions["WriteRegistryValues"])
            assert int(actions["InstallFinalize"]) < int(actions["PruneMenus"]) < int(actions["StartModule"])
            conditions = dict(query(db, "SELECT Action, Condition FROM InstallExecuteSequence", 2))
            assert "NOT UPGRADINGPRODUCTCODE" in conditions["RemoveMenus"]
            helper = work / "Lifecycle.exe"
            query(db, "SELECT Data FROM Binary WHERE Name='Lifecycle'", 1, helper)
            cache = work / "PageMenu"
            cached = cache / digest / dll.name
            if native_copy:
                # Native placement is exercised by the live installer test. Seed a cached
                # pair here to exercise the packaged helper's retirement behavior.
                cached.parent.mkdir(parents=True)
                cached.write_bytes(dll.read_bytes())
            else:
                subprocess.run([helper, "prepare-menu", dll, cached], check=True)
            with cached.open("rb") as loaded:
                if not native_copy:
                    modified = cached.stat().st_mtime_ns
                    subprocess.run([helper, "prepare-menu", dll, cached], check=True)
                    assert cached.stat().st_mtime_ns == modified
                assert loaded.read() == dll.read_bytes()
                replacement = work / "updated" / dll.name
                replacement.parent.mkdir()
                replacement.write_bytes(dll.read_bytes() + b"fixture")
                next_copy = cache / hashlib.sha256(replacement.read_bytes()).hexdigest() / dll.name
                if native_copy:
                    next_copy.parent.mkdir()
                    next_copy.write_bytes(replacement.read_bytes())
                else:
                    subprocess.run([helper, "prepare-menu", replacement, next_copy], check=True)
                subprocess.run([helper, "prune-menus", next_copy], check=True)
                assert cached.exists() and next_copy.read_bytes() == replacement.read_bytes()
            subprocess.run([helper, "prune-menus", next_copy], check=True)
            assert not cached.exists() and next_copy.exists()
            subprocess.run([helper, "remove-menus", next_copy], check=True)
            assert not cache.exists()
            print("PASS the registered page-menu path matches the payload and locked copies survive cleanup")
        return props["ProductCode"], props["UpgradeCode"], props["ProductVersion"]
    finally:
        close(db)


root = Path(sys.argv[1])
families = set()
for mod in ("MoreTabs", "MoreNotes.Tray"):
    old, new = (inspect(root / c / (mod + ".msi"), mod) for c in ("Stable", "Dev"))
    assert (old[0] == new[0]) == (old[2] == new[2])
    assert old[1] == new[1] and old[1] not in families
    families.add(old[1])
    print(f"PASS {mod} cabinet, per-user registration, Start menu shortcut and MSI upgrade family ({old[2]} to {new[2]})")

