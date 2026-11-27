#!/usr/bin/env python3
"""
daily_push.py - automatically "edit" the Excel file and push it to GitHub once a day.

Run it by hand or let Windows Task Scheduler run it while you do nothing:

    python daily_push.py --status          # what is done / still pending
    python daily_push.py --remote <url>    # one-time: point the folder at your repo
    python daily_push.py --token <pat>     # one-time: save a GitHub token (optional)
    python daily_push.py --dry-run         # show the plan without changing anything
    python daily_push.py                   # do today's work (this is what the task runs)

Every run:
  * finds every day between START_DATE and END_DATE (today at the latest) that has
    no auto commit yet - so a day the PC was off is filled in on the next run,
  * rewrites the timestamps inside the .xlsx (document metadata only - the sheets,
    styles and values are copied byte for byte, nothing in your data changes),
  * commits it with that day's date as author/committer date,
  * pushes everything to the configured remote.

Standard library only, no pip installs needed.
"""

from __future__ import annotations

import argparse
import datetime as dt
import os
import random
import re
import shutil
import subprocess
import sys
import traceback
import zipfile
from pathlib import Path

# --------------------------------------------------------------------------- #
# Settings - edit here if anything changes
# --------------------------------------------------------------------------- #
ROOT = Path(__file__).resolve().parent
EXCEL_FILE = "12601472 (1).xlsx"          # file that gets "updated" every day
BRANCH = "main"
START_DATE = dt.date(2026, 11, 27)        # first day of the streak
END_DATE = dt.date(2026, 12, 4)           # last day of the streak (inclusive)
GIT_NAME = "Samarpreet Singh"
GIT_EMAIL = "bhamrasamar02@gmail.com"     # must be an email on your GitHub account
COMMIT_TAG = "auto-daily"                 # marker used to detect days already done
TASK_NAME = "ExcelDailyGitHubPush"

TOKEN_FILE = ROOT / ".github_token"       # git-ignored, never committed
LOG_DIR = ROOT / "logs"
LOG_FILE = LOG_DIR / "auto_push.log"
PUSH_RETRIES = 5
RETRY_DELAY_SECONDS = 30
# --------------------------------------------------------------------------- #

# A task started by Windows Task Scheduler can have a slim PATH, so resolve git once.
GIT_BIN = shutil.which("git") or str(Path("C:/Program Files/Git/cmd/git.exe"))

MARKER_RE = re.compile(r"\[auto-daily (\d{4}-\d{2}-\d{2})\]")
MODIFIED_RE = re.compile(r"(<dcterms:modified[^>]*>)([^<]*)(</dcterms:modified>)")
REVISION_RE = re.compile(r"(<cp:revision>)(\d+)(</cp:revision>)")


class GitError(RuntimeError):
    pass


# --------------------------------------------------------------------------- #
# Logging
# --------------------------------------------------------------------------- #
def log(message: str) -> None:
    line = f"[{dt.datetime.now():%Y-%m-%d %H:%M:%S}] {message}"
    try:
        print(line, flush=True)
    except Exception:
        pass  # pythonw has no console
    try:
        LOG_DIR.mkdir(exist_ok=True)
        _rotate_log()
        with open(LOG_FILE, "a", encoding="utf-8") as fh:
            fh.write(line + "\n")
    except OSError:
        pass


def _rotate_log(limit_bytes: int = 1_000_000, keep_lines: int = 1000) -> None:
    if LOG_FILE.exists() and LOG_FILE.stat().st_size > limit_bytes:
        lines = LOG_FILE.read_text(encoding="utf-8", errors="replace").splitlines()
        LOG_FILE.write_text("\n".join(lines[-keep_lines:]) + "\n", encoding="utf-8")


def _scrub(text: str) -> str:
    """Make sure a token can never end up in the log."""
    token = _read_token()
    if token:
        text = text.replace(token, "***")
    return re.sub(r"(x-access-token:)[^@\s]+@", r"\1***@", text)


# --------------------------------------------------------------------------- #
# git helpers
# --------------------------------------------------------------------------- #
def git(*args: str, env: dict[str, str] | None = None, check: bool = True) -> str:
    full_env = os.environ.copy()
    full_env.setdefault("GIT_TERMINAL_PROMPT", "0")
    full_env.setdefault("GCM_INTERACTIVE", "never")
    if env:
        full_env.update(env)
    flags = 0
    if os.name == "nt":
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    proc = subprocess.run(
        [GIT_BIN, *args],
        cwd=str(ROOT),
        capture_output=True,
        text=True,
        env=full_env,
        creationflags=flags,
    )
    out = (proc.stdout or "") + (proc.stderr or "")
    if check and proc.returncode != 0:
        raise GitError(_scrub(f"git {' '.join(args)} failed ({proc.returncode}):\n{out.strip()}"))
    return out


def ensure_repo() -> None:
    if (ROOT / ".git").exists():
        return
    git("init", "-b", BRANCH)
    log("initialised a new git repository here")


def ensure_identity() -> None:
    git("config", "user.name", GIT_NAME)
    git("config", "user.email", GIT_EMAIL)
    git("config", "commit.gpgsign", "false")


def has_commits() -> bool:
    proc = subprocess.run(
        [GIT_BIN, "rev-parse", "--verify", "HEAD"],
        cwd=str(ROOT),
        capture_output=True,
        text=True,
    )
    return proc.returncode == 0


def committed_dates() -> set[dt.date]:
    if not has_commits():
        return set()
    dates: set[dt.date] = set()
    for subject in git("log", "--all", "--format=%s").splitlines():
        match = MARKER_RE.search(subject)
        if match:
            try:
                dates.add(dt.date.fromisoformat(match.group(1)))
            except ValueError:
                pass
    return dates


def initial_commit() -> None:
    git("add", "-A")
    git("commit", "-m", "Initial commit: Excel file and daily auto-push setup")
    log("created the initial commit")


# --------------------------------------------------------------------------- #
# remote / credentials
# --------------------------------------------------------------------------- #
def _read_token() -> str:
    try:
        return TOKEN_FILE.read_text(encoding="utf-8").strip()
    except OSError:
        return ""


def origin_url() -> str:
    proc = subprocess.run(
        [GIT_BIN, "remote", "get-url", "origin"],
        cwd=str(ROOT),
        capture_output=True,
        text=True,
    )
    return proc.stdout.strip().splitlines()[0] if proc.returncode == 0 and proc.stdout.strip() else ""


_ssl_fallback_done = False


def _ssl_fallback() -> bool:
    """Some Git-for-Windows setups reject GitHub's certificate through schannel.

    Switching just this repository to the openssl backend with the CA bundle that
    ships with Git fixes it, and does not touch any global setting. Tried once per run.
    """
    global _ssl_fallback_done
    if _ssl_fallback_done:
        return False
    _ssl_fallback_done = True
    bundle = Path("C:/Program Files/Git/mingw64/etc/ssl/certs/ca-bundle.crt")
    if not bundle.exists():
        return False
    git("config", "http.sslBackend", "openssl", check=False)
    git("config", "http.sslCAInfo", str(bundle).replace("\\", "/"), check=False)
    log("switched this repository to the openssl TLS backend (schannel rejected the certificate)")
    return True


def authenticate(url: str, token: str) -> str:
    """Put the token into an https GitHub url, for this one command only."""
    if not token or not url.lower().startswith("https://"):
        return url
    if "@" in url.split("//", 1)[-1].split("/", 1)[0]:
        return url  # already has credentials in it
    return url.replace("https://", f"https://x-access-token:{token}@", 1)


def push(pending: list[dt.date]) -> bool:
    url = origin_url()
    if not url:
        log("no git remote configured yet - commits are saved locally, push skipped")
        return False

    target = authenticate(url, _read_token())
    last_error = ""
    for attempt in range(1, PUSH_RETRIES + 1):
        proc = subprocess.run(
            [GIT_BIN, "push", target, f"HEAD:refs/heads/{BRANCH}"],
            cwd=str(ROOT),
            capture_output=True,
            text=True,
            env={**os.environ, "GIT_TERMINAL_PROMPT": "0", "GCM_INTERACTIVE": "never"},
        )
        if proc.returncode == 0:
            days = ", ".join(d.isoformat() for d in pending) or "existing commits"
            log(f"pushed to {url} ({days})")
            git("update-ref", f"refs/remotes/origin/{BRANCH}", "HEAD", check=False)
            return True
        last_error = _scrub(((proc.stdout or "") + (proc.stderr or "")).strip())
        log(f"push attempt {attempt}/{PUSH_RETRIES} failed (exit {proc.returncode}): {last_error or '(no output)'}")
        if ("UNTRUSTED_ROOT" in last_error or "SEC_E" in last_error) and _ssl_fallback():
            continue
        if attempt < PUSH_RETRIES:
            import time

            time.sleep(RETRY_DELAY_SECONDS)
    log("push failed for good - the commits stay local and the next run retries")
    return False


# --------------------------------------------------------------------------- #
# the Excel file itself
# --------------------------------------------------------------------------- #
def _patch_core_xml(data: bytes, when_local: dt.datetime) -> bytes:
    text = data.decode("utf-8")
    stamp = when_local.astimezone(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    if MODIFIED_RE.search(text):
        text = MODIFIED_RE.sub(lambda m: f"{m.group(1)}{stamp}{m.group(3)}", text, count=1)
    else:  # no modified element -> nothing sensible to update
        raise ValueError("docProps/core.xml has no dcterms:modified element")
    text = REVISION_RE.sub(lambda m: f"{m.group(1)}{int(m.group(2)) + 1}{m.group(3)}", text, count=1)
    return text.encode("utf-8")


def stamp_xlsx(path: Path, when_local: dt.datetime) -> None:
    """Rewrite document timestamps only; every other part is copied unchanged."""
    if not path.exists():
        raise FileNotFoundError(f"Excel file not found: {path}")
    tmp = path.with_name(path.name + ".tmp")
    try:
        with zipfile.ZipFile(path) as src, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
            for item in src.infolist():
                data = src.read(item.filename)
                if item.filename == "docProps/core.xml":
                    data = _patch_core_xml(data, when_local)
                new = zipfile.ZipInfo(item.filename, date_time=item.date_time)
                new.compress_type = item.compress_type
                new.external_attr = item.external_attr
                new.internal_attr = item.internal_attr
                new.create_system = item.create_system
                dst.writestr(new, data)
        tmp.replace(path)
    finally:
        if tmp.exists():
            tmp.unlink(missing_ok=True)


def day_time(day: dt.date) -> dt.datetime:
    """A believable, repeatable time of day for each commit.

    For today the timestamp is pulled back to a moment that has already happened,
    so a commit never lands in the future.
    """
    now = dt.datetime.now()
    rnd = random.Random(f"{day.isoformat()}-excel-auto-push")
    when = dt.datetime.combine(day, dt.time(rnd.randint(9, 21), rnd.randint(0, 59), rnd.randint(0, 59)))
    if day >= now.date():
        when = min(when, now - dt.timedelta(minutes=rnd.randint(5, 120)))
        when = max(when, dt.datetime.combine(day, dt.time(0, 1)))
    return when


def commit_day(day: dt.date) -> None:
    when = day_time(day)
    stamp_xlsx(ROOT / EXCEL_FILE, when)
    git("add", "--", EXCEL_FILE)
    iso = when.astimezone().isoformat()
    git(
        "commit",
        "-m",
        f"Update {EXCEL_FILE} - {day.isoformat()} [{COMMIT_TAG} {day.isoformat()}]",
        env={"GIT_AUTHOR_DATE": iso, "GIT_COMMITTER_DATE": iso},
    )
    log(f"committed {EXCEL_FILE} for {day.isoformat()} at {when:%H:%M}")


# --------------------------------------------------------------------------- #
# main flow
# --------------------------------------------------------------------------- #
def date_range(first: dt.date, last: dt.date):
    day = first
    while day <= last:
        yield day
        day += dt.timedelta(days=1)


def pending_days(today: dt.date) -> list[dt.date]:
    done = committed_dates()
    last = min(END_DATE, today)
    return [d for d in date_range(START_DATE, last) if d not in done]


def sync_with_remote() -> None:
    """Pick up commits made by the other runner before deciding what is pending.

    The GitHub Actions runner works with the laptop off, so the local task has to
    fetch first - otherwise both would answer "nothing to do" differently and the
    local copy would create duplicate commits and fail to push.
    """
    remote_url = origin_url()
    if not remote_url:
        return
    git("fetch", "--quiet", "origin", BRANCH, check=False)
    remote_ref = f"origin/{BRANCH}"
    behind = git("rev-list", "--count", f"HEAD..{remote_ref}", check=False).strip()
    ahead = git("rev-list", "--count", f"{remote_ref}..HEAD", check=False).strip()
    try:
        behind_n, ahead_n = int(behind or 0), int(ahead or 0)
    except ValueError:
        return
    if not behind_n:
        return
    if not ahead_n:
        if git("merge", "--ff-only", "--quiet", remote_ref, check=False):
            log(f"fast-forwarded to {remote_ref} ({behind_n} commit(s) from the cloud runner)")
        return
    result = subprocess.run(
        [GIT_BIN, "pull", "--rebase", "--autostash", "--quiet", "origin", BRANCH],
        cwd=str(ROOT),
        capture_output=True,
        text=True,
    )
    if result.returncode == 0:
        log(f"rebased local commits onto {remote_ref}")
    else:
        git("rebase", "--abort", check=False)
        log("could not rebase onto the remote - keeping local commits for the next run")


def finish_cleanly() -> None:
    """After END_DATE there is nothing left to do - retire whichever runner is active."""
    if os.environ.get("GITHUB_ACTIONS"):
        workflow = ROOT / ".github" / "workflows" / "daily-excel-update.yml"
        if workflow.exists():
            workflow.unlink()
            git("add", "-A")
            git("commit", "-m", f"Retire the daily Excel automation after {END_DATE}")
            push([])
        log(f"streak finished on {END_DATE} - removed the scheduled workflow")
        return
    if os.name != "nt":
        log(f"streak finished on {END_DATE} - nothing left to do")
        return
    out = subprocess.run(
        ["schtasks", "/Delete", "/TN", TASK_NAME, "/F"],
        capture_output=True,
        text=True,
    )
    if out.returncode == 0:
        log(f"streak finished on {END_DATE} - removed scheduled task {TASK_NAME}")
    else:
        log(f"streak finished on {END_DATE} - schedule is now a no-op")


def show_status(today: dt.date) -> None:
    done = sorted(committed_dates())
    log(f"file:    {EXCEL_FILE}")
    log(f"window:  {START_DATE} .. {END_DATE}")
    log(f"remote:  {origin_url() or '(not set)'}")
    log(f"token:   {'saved' if TOKEN_FILE.exists() else 'not saved'}")
    log(f"done:    {', '.join(d.isoformat() for d in done) or '(none)'}")
    todo = pending_days(today)
    log(f"pending: {', '.join(d.isoformat() for d in todo) or '(none)'}")


def main(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(description="Daily Excel -> GitHub auto push")
    parser.add_argument("--remote", help="git url of the GitHub repository (sets origin)")
    parser.add_argument("--token", help="GitHub personal access token (saved locally)")
    parser.add_argument("--status", action="store_true", help="show what is done and pending")
    parser.add_argument("--dry-run", action="store_true", help="show the plan, change nothing")
    parser.add_argument("--push-only", action="store_true", help="skip commits, just push")
    args = parser.parse_args(argv)

    today = dt.date.today()

    if args.token:
        TOKEN_FILE.write_text(args.token.strip() + "\n", encoding="utf-8")
        log("token saved to .github_token (git-ignored)")

    if args.remote:
        ensure_repo()
        if origin_url():
            git("remote", "set-url", "origin", args.remote)
        else:
            git("remote", "add", "origin", args.remote)
        log(f"origin set to {args.remote}")

    if args.status:
        show_status(today)
        return 0

    ensure_repo()
    ensure_identity()
    sync_with_remote()

    if args.push_only:
        return 0 if push([]) else 1

    todo = pending_days(today)

    if args.dry_run:
        log(f"dry run - would commit: {', '.join(d.isoformat() for d in todo) or '(nothing)'}")
        log(f"remote: {origin_url() or '(not set)'}")
        return 0

    if not has_commits():
        initial_commit()

    for day in todo:
        commit_day(day)

    if not todo and today > END_DATE:
        finish_cleanly()
        return 0

    if not todo and not origin_url():
        log("nothing new to commit and no remote configured - nothing to do")
        return 0

    pushed = push(todo)
    return 0 if pushed or not origin_url() else 1


if __name__ == "__main__":
    try:
        sys.exit(main(sys.argv[1:]))
    except Exception:
        log("run failed:\n" + _scrub(traceback.format_exc()))
        sys.exit(1)
