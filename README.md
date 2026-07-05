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
