# Daily Excel → GitHub auto-push

`daily_push.py` makes a small daily "edit" to `12601472 (1).xlsx`, commits it and pushes
it to `https://github.com/samarpreet-lab/CAP776_MINI_PROJECT_1.git` — once a day, from
2026-11-27 until 2026-12-04, with no input from you.

## What actually changes in the file

Only the document properties inside the `.xlsx` (`docProps/core.xml`): the "last modified"
timestamp and the revision counter. Every sheet, formula, style and value is copied byte for
byte, so nothing in your data is ever touched and the file stays a valid Excel workbook.

## Use

```bash
python daily_push.py              # do today's update + push (what the task runs)
python daily_push.py --status     # every date: done or pending
python daily_push.py --dry-run    # show the plan, change nothing
python install_task.py            # (re)create the Windows scheduled task
python install_task.py --remove   # delete the scheduled task
```

## How the schedule works

`install_task.py` registers the Windows Task Scheduler job **ExcelDailyGitHubPush**:

* runs every day at 09:30 and again at 20:00 with `pythonw.exe`, so no console window ever appears,
* `StartWhenAvailable` + retry-on-failure, so a run missed because the laptop was off happens
  as soon as Windows is back,
* if a day was skipped, the next run fills in that date's commit using the real date as
  author/committer date, so the streak has no holes.

It needs you to be logged in, because that is how it can read your stored GitHub credentials.
When 2026-12-04 is done the script removes the task by itself.

## Files

| file | purpose |
| --- | --- |
| `daily_push.py` | the job itself (standard library only — no pip installs) |
| `install_task.py` | creates/removes the scheduled task |
| `logs/auto_push.log` | every run, with timestamps — check here if a day looks missing |
| `.github_token` | optional personal access token, git-ignored |

If a push ever fails, the commits stay local and the next run pushes them, so nothing is lost.
