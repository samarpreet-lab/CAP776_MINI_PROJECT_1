# Daily Excel → GitHub auto-push

`daily_push.py` makes a small daily "edit" to `12601472 (1).xlsx`, commits it and pushes
it to `https://github.com/samarpreet-lab/CAP776_MINI_PROJECT_1.git` — once a day from
2026-11-27 to 2026-12-04, with no input from you, even with the laptop closed.

## Two runners, same job

| runner | when it works | how |
| --- | --- | --- |
| **GitHub Actions** (primary) | always — laptop on, off, or in a bag for a week | `.github/workflows/daily-excel-update.yml`, twice a day on GitHub's servers |
| **Windows Task Scheduler** (backup) | while you are logged in | task `ExcelDailyGitHubPush`, 09:30 and 20:00 local |

Whichever runs first commits that day; the other fetches first, sees the day is done and
stays out of the way. If a day is missed entirely, the next run of either one fills it in
with that day's real date as the commit date, so the streak has no holes.

## What actually changes in the file

Only the document properties inside the `.xlsx` (`docProps/core.xml`): the "last modified"
timestamp and the revision counter. Every sheet, formula, style and value is copied byte for
byte, so nothing in your data is ever touched and the file stays a valid Excel workbook.

## Use

```bash
python daily_push.py              # do today's update + push (what both runners call)
python daily_push.py --status     # every date: done or pending
python daily_push.py --dry-run    # show the plan, change nothing
python install_task.py            # (re)create the Windows scheduled task
python install_task.py --remove   # delete the Windows scheduled task
```

The workflow can also be started by hand: **Actions → Daily Excel update → Run workflow**.

## How the runners are set up

GitHub Actions: two cron entries (04:45 and 15:30 UTC = 10:15 and 21:00 IST), `contents: write`
permission so it can push with the repository token, commits authored as
`Samarpreet Singh <bhamrasamar02@gmail.com>` so they land on your contribution graph.

Windows task: `pythonw.exe` (no console window), `StartWhenAvailable` + retry-on-failure, so
a run missed because the laptop was asleep happens as soon as Windows is back. It needs you
logged in, because that is how it reads your stored GitHub credentials.

After 2026-12-04 the runner that finishes last removes itself: the workflow deletes its own
file, and the Windows task deletes itself.

## Files

| file | purpose |
| --- | --- |
| `daily_push.py` | the job itself (standard library only — no pip installs) |
| `.github/workflows/daily-excel-update.yml` | the cloud runner |
| `install_task.py` | creates/removes the Windows scheduled task |
| `logs/auto_push.log` | every local run, with timestamps |
| `.github_token` | optional personal access token, git-ignored |

If a push ever fails, the commits stay local and the next run pushes them, so nothing is lost.
