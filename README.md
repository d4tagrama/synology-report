# nas-report

Generate a monthly per-user disk-usage Excel report for a Synology NAS.

It SSHes into the NAS, runs `du` on each user's home folder under
`/volume1/homes`, stores a monthly snapshot in SQLite, and produces an
`.xlsx` with one row per user, one column per month (GB), plus totals.

## Setup

```bash
uv sync
cp config.example.toml config.toml
# edit config.toml with your NAS host, user, and SSH key
```

The NAS user must be able to SSH in and read `/volume1/homes` (admin group).
Enable **Control Panel → Terminal & SNMP → Enable SSH service** on the NAS.

Supply the password via env var instead of the file if you prefer:

```bash
export NAS_SSH_PASSWORD='...'
```

## Usage

Take a snapshot for the current month, then build the report:

```bash
uv run nas-report snapshot
uv run nas-report report
```

Backfill or override a specific month:

```bash
uv run nas-report snapshot --period 2026-06
```

## Example report output

The generated workbook has a single sheet titled **`Usage (GB)`**. Each row is
a user, each month column holds that user's home-folder size in GB, the `Total`
column sums a user across all months, and the final `Total` row sums each month
(plus a grand total in the bottom-right). Missing user/month cells show `0`.

After three monthly snapshots, `nas_usage_report.xlsx` looks like this:

| User  | 2026-04 | 2026-05 | 2026-06 |  Total |
|-------|--------:|--------:|--------:|-------:|
| alice |   12.34 |   13.10 |   14.02 |  39.46 |
| bob   |    5.20 |    5.25 |    0.00 |  10.45 |
| carol |   88.10 |   90.55 |   95.00 | 273.65 |
| Total |  105.64 |  108.90 |  109.02 | 323.56 |

(`bob` shows `0.00` for 2026-06 because no snapshot recorded that user that
month — e.g. the account was removed or empty.)

## Building the monthly history

The NAS only reports *current* usage, so run `snapshot` once a month to
accumulate history. Schedule it with **Synology Task Scheduler** (on the NAS)
or cron (on the machine running this tool), e.g. on the 1st of each month:

```
0 3 1 * * cd /path/to/report-sinology && uv run nas-report snapshot
```

Then run `uv run nas-report report` whenever you need the spreadsheet.

## Tests

```bash
uv run pytest
```

## Note: refactoring to use the Synology DSM Web API

This tool currently collects usage over **SSH** by running `du` on
`/volume1/homes`. That works everywhere SSH is enabled, but it is slower on
large volumes and requires shell access to the NAS.

The collection step is deliberately isolated behind a single function —
`nas_report.ssh_collector.collect_usage(config) -> dict[str, int]` (username →
bytes). The rest of the pipeline (SQLite storage, the Excel report, the CLI)
depends only on that return shape, not on *how* the numbers are obtained.

So this can be refactored to use the **DSM Web API** instead of SSH without
touching storage, reporting, or the CLI:

1. Authenticate to `SYNO.API.Auth` over HTTPS to obtain a session ID.
2. Query per-user home usage via `SYNO.Core.Quota` (or `SYNO.Core.User` /
   `SYNO.FileStation` for home-folder sizes), returning bytes per user.
3. Provide a drop-in `collect_usage(config)` that returns the same
   `dict[str, int]` and delete the SSH/`du` code path.

Because `collect_usage` is the only seam, the swap is a single-module change —
add the API base URL and credentials to `config.toml`, and everything
downstream keeps working unchanged.
