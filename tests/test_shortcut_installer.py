from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from print_assist import app_icon


PROJECT_ROOT = Path(__file__).resolve().parents[1]
INSTALLER = "Create Print Assist Shortcut.bat"


@unittest.skipUnless(sys.platform == "win32", "Windows shortcut integration")
class ShortcutInstallerTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.desktop = Path(self.temporary.name) / "Desktop"
        self.taskbar = Path(self.temporary.name) / "TaskBar"
        self.desktop.mkdir()
        self.taskbar.mkdir()

    def _read(self, path: Path) -> dict[str, str]:
        import pythoncom
        from win32com.propsys import propsys, pscon
        from win32com.shell import shell

        link = pythoncom.CoCreateInstance(shell.CLSID_ShellLink, None, pythoncom.CLSCTX_INPROC_SERVER, shell.IID_IShellLink)
        link.QueryInterface(pythoncom.IID_IPersistFile).Load(str(path))
        return {
            "target": link.GetPath(0)[0],
            "arguments": link.GetArguments(),
            "folder": link.GetWorkingDirectory(),
            "icon": link.GetIconLocation()[0],
            "taskbar_id": link.QueryInterface(propsys.IID_IPropertyStore).GetValue(pscon.PKEY_AppUserModel_ID).GetValue(),
        }

    def _check(self, shortcut: dict[str, str], root: Path) -> None:
        self.assertEqual(Path(shortcut["target"]).name.lower(), "pythonw.exe")
        self.assertTrue(Path(shortcut["target"]).is_file())
        self.assertTrue(os.path.samefile(shortcut["arguments"].strip('"'), root / "main.py"))
        self.assertTrue(shortcut["arguments"].startswith('"') and shortcut["arguments"].endswith('"'))
        self.assertTrue(os.path.samefile(shortcut["folder"], root))
        self.assertTrue(os.path.samefile(shortcut["icon"], root / "print_assist" / "assets" / "print-assist.ico"))
        self.assertEqual(shortcut["taskbar_id"], app_icon.TASKBAR_ID)

    def test_desktop_shortcut_opens_the_program_in_this_folder(self) -> None:
        from print_assist import make_shortcut

        self.assertEqual(make_shortcut.make_shortcuts(self.desktop, self.taskbar), [self.desktop / "Print Assist.lnk"])
        self._check(self._read(self.desktop / "Print Assist.lnk"), PROJECT_ROOT)
        self.assertEqual(list(self.taskbar.iterdir()), [])  # nothing is pinned that wasn't already

    def test_shortcuts_to_a_built_exe_are_replaced(self) -> None:
        import pythoncom
        from win32com.shell import shell

        from print_assist import make_shortcut

        for folder in (self.desktop, self.taskbar):
            old = pythoncom.CoCreateInstance(shell.CLSID_ShellLink, None, pythoncom.CLSCTX_INPROC_SERVER, shell.IID_IShellLink)
            old.SetPath(r"C:\Windows\notepad.exe")
            old.SetArguments("old")
            old.QueryInterface(pythoncom.IID_IPersistFile).Save(str(folder / "Print Assist.lnk"), True)
        make_shortcut.make_shortcuts(self.desktop, self.taskbar)
        for folder in (self.desktop, self.taskbar):
            self._check(self._read(folder / "Print Assist.lnk"), PROJECT_ROOT)

    def test_batch_file_works_from_a_folder_with_an_awkward_name(self) -> None:
        root = Path(self.temporary.name) / "App & client's files (1)"
        root.mkdir()
        for name in (INSTALLER, "main.py"):
            shutil.copy2(PROJECT_ROOT / name, root / name)
        shutil.copytree(PROJECT_ROOT / "print_assist", root / "print_assist", ignore=shutil.ignore_patterns("__pycache__"))
        env = dict(os.environ, PRINT_ASSIST_NO_PAUSE="1", PRINT_ASSIST_SHORTCUT_DIR=str(self.desktop))
        # cmd /c needs its outer quotes when a batch filename contains spaces.
        command = f'cmd.exe /d /s /c ""{root / INSTALLER}""'
        result = subprocess.run(command, env=env, capture_output=True, text=True, timeout=60)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self._check(self._read(self.desktop / "Print Assist.lnk"), root)


class TaskbarIdTests(unittest.TestCase):
    def test_does_nothing_away_from_windows(self) -> None:
        with patch.object(app_icon.sys, "platform", "linux"):
            app_icon.use_taskbar_id()

    @unittest.skipUnless(sys.platform == "win32", "Windows taskbar")
    def test_window_uses_the_shortcuts_id(self) -> None:
        # In a process of its own, because the ID stays set for as long as the process runs.
        code = (
            "import ctypes; from print_assist.app_icon import use_taskbar_id; use_taskbar_id(); found = ctypes.c_wchar_p(); "
            "ctypes.windll.shell32.GetCurrentProcessExplicitAppUserModelID(ctypes.byref(found)); print(found.value)"
        )
        result = subprocess.run([sys.executable, "-c", code], cwd=PROJECT_ROOT, capture_output=True, text=True, timeout=30)
        self.assertEqual(result.stdout.strip(), app_icon.TASKBAR_ID, result.stderr)


if __name__ == "__main__":
    unittest.main()
