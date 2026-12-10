"""Windows helper: create the Desktop shortcut and launch MailVault cleanly."""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path


def main() -> None:
    root = Path(__file__).resolve().parent.parent
    pythonw = root / ".venv" / "Scripts" / "pythonw.exe"
    icon_path = root / "packaging" / "icons" / "mailvault.ico"

    ps_script = (
        "$ws = New-Object -ComObject WScript.Shell; "
        "$desk = [Environment]::GetFolderPath('Desktop'); "
        "$s = $ws.CreateShortcut((Join-Path $desk 'MailVault 敦陽科技.lnk')); "
        f"$s.TargetPath = '{pythonw}'; "
        "$s.Arguments = '-m mailvault.launcher'; "
        f"$s.WorkingDirectory = '{root}'; "
        f"$s.IconLocation = '{icon_path}'; "
        "$s.Description = 'MailVault 敦陽科技 個人郵件保險庫'; "
        "$s.Save()"
    )
    subprocess.run(["powershell", "-NoProfile", "-Command", ps_script], check=True)
    print("OK: Desktop shortcut created (MailVault 敦陽科技).")

    # Launch MailVault in background via pythonw (no console window)
    creationflags = getattr(subprocess, "DETACHED_PROCESS", 0) | getattr(
        subprocess, "CREATE_NEW_PROCESS_GROUP", 0
    )
    subprocess.Popen(
        [str(pythonw), "-m", "mailvault.launcher"],
        cwd=str(root),
        creationflags=creationflags,
    )


if __name__ == "__main__":
    main()
