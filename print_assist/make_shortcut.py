"""Puts a Print Assist shortcut on the desktop. Run by "Create Print Assist Shortcut.bat".

The shortcut starts main.py in this folder with the Python this runs on, so Print Assist is always as new as the folder
is. It carries the window's taskbar ID: without that, Windows would give the window a taskbar button of its own, apart
from the shortcut's once it is pinned.
"""
from __future__ import annotations

import os
import sys
from pathlib import Path

import pythoncom
from win32com.propsys import propsys, pscon
from win32com.shell import shell, shellcon

from print_assist.app_icon import TASKBAR_ID, icon_asset_path

ROOT = Path(__file__).resolve().parents[1]
SHORTCUT_NAME = "Print Assist.lnk"


def write_shortcut(path: Path) -> None:
    """Create the shortcut, or replace the one already there."""
    link = pythoncom.CoCreateInstance(shell.CLSID_ShellLink, None, pythoncom.CLSCTX_INPROC_SERVER, shell.IID_IShellLink)
    link.SetPath(str(Path(sys.executable).with_name("pythonw.exe")))  # pythonw: no black console window
    link.SetArguments(f'"{ROOT / "main.py"}"')
    link.SetWorkingDirectory(str(ROOT))
    link.SetDescription("Open Print Assist")
    link.SetIconLocation(str(icon_asset_path("print-assist.ico")), 0)
    properties = link.QueryInterface(propsys.IID_IPropertyStore)
    properties.SetValue(pscon.PKEY_AppUserModel_ID, propsys.PROPVARIANTType(TASKBAR_ID, pythoncom.VT_LPWSTR))
    properties.Commit()
    link.QueryInterface(pythoncom.IID_IPersistFile).Save(str(path), True)


def make_shortcuts(desktop: Path, taskbar: Path) -> list[Path]:
    """Put the shortcut on the desktop, and update the one pinned to the taskbar if there is one."""
    paths = [desktop / SHORTCUT_NAME]
    pinned = taskbar / SHORTCUT_NAME
    if pinned.is_file():  # an earlier version pinned a built PrintAssist.exe, which no longer gets updates
        paths.append(pinned)
    for path in paths:
        write_shortcut(path)
    return paths


def main() -> None:
    chosen = os.environ.get("PRINT_ASSIST_SHORTCUT_DIR")  # for the tests
    if chosen:
        desktop = taskbar = Path(chosen)
    else:
        desktop = Path(shell.SHGetFolderPath(0, shellcon.CSIDL_DESKTOPDIRECTORY, None, 0))
        roaming = Path(shell.SHGetFolderPath(0, shellcon.CSIDL_APPDATA, None, 0))
        taskbar = roaming / "Microsoft" / "Internet Explorer" / "Quick Launch" / "User Pinned" / "TaskBar"
    for path in dict.fromkeys(make_shortcuts(desktop, taskbar)):
        print("Created shortcut:", path)
    print("Opens:", ROOT / "main.py")


if __name__ == "__main__":
    main()
