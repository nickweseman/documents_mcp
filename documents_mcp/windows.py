"""Windows Credential Manager, and replacing an earlier copy of the server."""

from __future__ import annotations

import os
from pathlib import Path

import pywintypes
import win32api
import win32con
import win32cred
import win32event
import win32process

TOKEN = "documents-mcp:token-hash"
OAUTH_CLIENT = "documents-mcp:oauth-client"


def read_credential(target: str) -> tuple[str, str] | None:
    """(user name, secret), or None if there is no such credential."""
    try:
        cred = win32cred.CredRead(target, win32cred.CRED_TYPE_GENERIC)
    except pywintypes.error as exc:
        if exc.winerror == 1168:  # not found
            return None
        raise
    return cred["UserName"] or "", cred["CredentialBlob"].decode("utf-16-le")


def write_credential(target: str, user: str, secret: str) -> None:
    win32cred.CredWrite({"Type": win32cred.CRED_TYPE_GENERIC, "TargetName": target, "UserName": user,
                         "CredentialBlob": secret, "Persist": win32cred.CRED_PERSIST_LOCAL_MACHINE})


def _started(handle) -> str:
    return win32process.GetProcessTimes(handle)["CreationTime"].isoformat()


def stop_previous(pid_file: Path) -> None:
    """Stop the server that wrote pid_file. Task Scheduler only stops the venv's launcher, not its child.

    The start time must match too, so a reused process number never stops some other program."""
    try:
        pid, started = pid_file.read_text(encoding="utf-8").split()
        handle = win32api.OpenProcess(win32con.PROCESS_QUERY_LIMITED_INFORMATION | win32con.PROCESS_TERMINATE
                                      | win32con.SYNCHRONIZE, False, int(pid))
    except (OSError, ValueError, pywintypes.error):
        return
    try:
        if int(pid) != os.getpid() and _started(handle) == started:
            win32api.TerminateProcess(handle, 0)
            win32event.WaitForSingleObject(handle, 5000)
    finally:
        handle.Close()


def write_pid(pid_file: Path) -> None:
    pid_file.parent.mkdir(parents=True, exist_ok=True)
    pid_file.write_text(f"{os.getpid()} {_started(win32api.GetCurrentProcess())}", encoding="utf-8")
