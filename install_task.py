#!/usr/bin/env python3
"""
install_task.py - register / remove the Windows scheduled task that runs
daily_push.py in the background every day.

    python install_task.py            # create (or update) the daily task
    python install_task.py --remove   # delete it
    python install_task.py --run-now  # start it right away, once

The task runs with pythonw.exe (no console window), once a day, and also a couple of
minutes after you log in so a day the PC was off gets caught up.
"""

from __future__ import annotations

import argparse
import getpass
import os
import subprocess
import sys
import tempfile
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parent
SCRIPT = ROOT / "daily_push.py"
TASK_NAME = "ExcelDailyGitHubPush"
RUN_AT = "20:00"


def pythonw() -> Path:
    exe = Path(sys.executable)
    candidate = exe.with_name("pythonw.exe")
    return candidate if candidate.exists() else exe


def build_xml() -> str:
    start = "2026-11-27T20:00:00"
    user = f"{os.environ.get('USERDOMAIN', '')}\\{getpass.getuser()}" if os.environ.get("USERDOMAIN") else getpass.getuser()
    return f"""<?xml version="1.0" encoding="UTF-16"?>
<Task version="1.2" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task">
  <RegistrationInfo>
    <Description>Commits and pushes the Excel file to GitHub once a day.</Description>
    <URI>\\{escape(TASK_NAME)}</URI>
  </RegistrationInfo>
  <Triggers>
    <CalendarTrigger>
      <StartBoundary>{start}</StartBoundary>
      <Enabled>true</Enabled>
      <ScheduleByDay>
        <DaysInterval>1</DaysInterval>
      </ScheduleByDay>
    </CalendarTrigger>
    <LogonTrigger>
      <Enabled>true</Enabled>
      <Delay>PT2M</Delay>
    </LogonTrigger>
  </Triggers>
  <Principals>
    <Principal id="Author">
      <UserId>{escape(user)}</UserId>
      <LogonType>InteractiveToken</LogonType>
      <RunLevel>LeastPrivilege</RunLevel>
    </Principal>
  </Principals>
  <Settings>
    <MultipleInstancesPolicy>IgnoreNew</MultipleInstancesPolicy>
    <DisallowStartIfOnBatteries>false</DisallowStartIfOnBatteries>
    <StopIfGoingOnBatteries>false</StopIfGoingOnBatteries>
    <AllowHardTerminate>true</AllowHardTerminate>
    <StartWhenAvailable>true</StartWhenAvailable>
    <RunOnlyIfNetworkAvailable>false</RunOnlyIfNetworkAvailable>
    <IdleSettings>
      <StopOnIdleEnd>false</StopOnIdleEnd>
      <RestartOnIdle>false</RestartOnIdle>
    </IdleSettings>
    <AllowStartOnDemand>true</AllowStartOnDemand>
    <Enabled>true</Enabled>
    <Hidden>false</Hidden>
    <RunOnlyIfIdle>false</RunOnlyIfIdle>
    <WakeToRun>false</WakeToRun>
    <ExecutionTimeLimit>PT30M</ExecutionTimeLimit>
    <Priority>7</Priority>
    <RestartOnFailure>
      <Interval>PT15M</Interval>
      <Count>3</Count>
    </RestartOnFailure>
  </Settings>
  <Actions Context="Author">
    <Exec>
      <Command>"{escape(str(pythonw()))}"</Command>
      <Arguments>"{escape(str(SCRIPT))}"</Arguments>
      <WorkingDirectory>{escape(str(ROOT))}</WorkingDirectory>
    </Exec>
  </Actions>
</Task>
"""


def schtasks(*args: str) -> subprocess.CompletedProcess:
    return subprocess.run(["schtasks", *args], capture_output=True, text=True)


def install() -> int:
    if not SCRIPT.exists():
        print(f"daily_push.py not found next to this script ({SCRIPT})")
        return 1
    xml = build_xml()
    with tempfile.NamedTemporaryFile("w", suffix=".xml", delete=False, encoding="utf-16-le") as fh:
        fh.write("\ufeff" + xml)
        path = Path(fh.name)
    try:
        result = schtasks("/Create", "/TN", TASK_NAME, "/XML", str(path), "/F")
    finally:
        path.unlink(missing_ok=True)
    print(result.stdout.strip() or result.stderr.strip())
    if result.returncode != 0:
        return result.returncode
    print(f"scheduled task '{TASK_NAME}' created: daily at {RUN_AT}, plus a catch-up run after logon")
    return 0


def remove() -> int:
    result = schtasks("/Delete", "/TN", TASK_NAME, "/F")
    print(result.stdout.strip() or result.stderr.strip())
    return 0 if result.returncode == 0 else result.returncode


def run_now() -> int:
    result = schtasks("/Run", "/TN", TASK_NAME)
    print(result.stdout.strip() or result.stderr.strip())
    return result.returncode


def main() -> int:
    parser = argparse.ArgumentParser(description="Install the daily background task")
    parser.add_argument("--remove", action="store_true", help="delete the scheduled task")
    parser.add_argument("--run-now", action="store_true", help="run the task once now")
    args = parser.parse_args()
    if args.remove:
        return remove()
    if args.run_now:
        return run_now()
    return install()


if __name__ == "__main__":
    sys.exit(main())
