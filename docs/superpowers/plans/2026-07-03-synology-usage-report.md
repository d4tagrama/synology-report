# Synology Per-User Monthly Usage Report — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a Python (UV-managed) tool that SSHes into a Synology NAS, measures each user's home-folder size, accumulates monthly snapshots in SQLite, and generates an Excel report with a users × months grid of GB consumed.

**Architecture:** A `snapshot` command connects over SSH (paramiko), runs `du -sk` on `/volume1/homes/*/`, parses the output into `{user: bytes}`, and upserts one row per user per month into a local SQLite database. A `report` command reads the accumulated history and writes an `.xlsx` (openpyxl) with one row per user, one column per month (values in GB), plus a Total column and Total row. Because a NAS only exposes *current* usage, the monthly history is built by scheduling `snapshot` to run once a month (Synology Task Scheduler or cron).

**Tech Stack:** Python ≥3.11, UV (project + runner), paramiko (SSH), openpyxl (Excel), sqlite3 + tomllib (stdlib), pytest (tests).

## Global Constraints

- Python version floor: `requires-python = ">=3.11"` (uses stdlib `tomllib`).
- Dependency runtime: `paramiko>=3.4`, `openpyxl>=3.1`. Dev: `pytest>=8`.
- Package layout: src-layout, import root `nas_report`, package dir `src/nas_report`.
- Build backend: `hatchling`.
- Console script name: `nas-report` → `nas_report.cli:main`.
- All sizes stored in the DB in **bytes** (integers); convert to GB only at report time (1 GB = 1024³ bytes, rounded to 2 decimals).
- Month period format is the string `"YYYY-MM"` everywhere.
- Never store the SSH password in the report or logs; the password may be supplied via the `NAS_SSH_PASSWORD` env var, which overrides the config file.
- Run everything through UV: `uv run pytest`, `uv run nas-report ...`.

---

### Task 1: Project scaffold + config loader

**Files:**
- Create: `pyproject.toml`
- Create: `src/nas_report/__init__.py`
- Create: `src/nas_report/config.py`
- Create: `config.example.toml`
- Create: `tests/__init__.py`
- Test: `tests/test_config.py`

**Interfaces:**
- Consumes: nothing (first task).
- Produces:
  - `nas_report.config.Config` — frozen dataclass with fields: `host: str`, `port: int`, `username: str`, `key_path: str | None`, `password: str | None`, `homes_path: str`, `db_path: str`, `report_path: str`.
  - `nas_report.config.load_config(path: str = "config.toml") -> Config`.

- [ ] **Step 1: Create the UV project file**

Create `pyproject.toml`:

```toml
[project]
name = "nas-report"
version = "0.1.0"
description = "Generate a monthly per-user disk-usage Excel report for a Synology NAS."
requires-python = ">=3.11"
dependencies = [
    "paramiko>=3.4",
    "openpyxl>=3.1",
]

[project.scripts]
nas-report = "nas_report.cli:main"

[build-system]
requires = ["hatchling"]
build-backend = "hatchling.build"

[tool.hatch.build.targets.wheel]
packages = ["src/nas_report"]

[dependency-groups]
dev = ["pytest>=8"]
```

- [ ] **Step 2: Create the package and test package markers**

Create `src/nas_report/__init__.py`:

```python
"""Synology per-user monthly usage report."""

__version__ = "0.1.0"
```

Create `tests/__init__.py` (empty file):

```python
```

- [ ] **Step 3: Create the example config**

Create `config.example.toml`:

```toml
[ssh]
host = "192.168.1.10"
port = 22
username = "admin"
# Use either an SSH key or a password. Password may instead be supplied via
# the NAS_SSH_PASSWORD environment variable (which overrides this file).
key_path = "~/.ssh/id_rsa"
# password = "changeme"

[paths]
homes = "/volume1/homes"

[output]
db = "usage.db"
report = "nas_usage_report.xlsx"
```

- [ ] **Step 4: Write the failing test**

Create `tests/test_config.py`:

```python
from nas_report.config import load_config


def test_load_config_reads_fields(tmp_path):
    cfg_file = tmp_path / "config.toml"
    cfg_file.write_text(
        '[ssh]\n'
        'host = "10.0.0.5"\n'
        'port = 2222\n'
        'username = "admin"\n'
        'key_path = "~/.ssh/id_rsa"\n'
        '[paths]\n'
        'homes = "/volume1/homes"\n'
        '[output]\n'
        'db = "usage.db"\n'
        'report = "out.xlsx"\n'
    )
    cfg = load_config(str(cfg_file))
    assert cfg.host == "10.0.0.5"
    assert cfg.port == 2222
    assert cfg.username == "admin"
    assert cfg.key_path == "~/.ssh/id_rsa"
    assert cfg.password is None
    assert cfg.homes_path == "/volume1/homes"
    assert cfg.db_path == "usage.db"
    assert cfg.report_path == "out.xlsx"


def test_defaults_applied_when_optional_sections_missing(tmp_path):
    cfg_file = tmp_path / "config.toml"
    cfg_file.write_text('[ssh]\nhost = "h"\nusername = "u"\n')
    cfg = load_config(str(cfg_file))
    assert cfg.port == 22
    assert cfg.key_path is None
    assert cfg.homes_path == "/volume1/homes"
    assert cfg.db_path == "usage.db"
    assert cfg.report_path == "nas_usage_report.xlsx"


def test_password_env_overrides_file(tmp_path, monkeypatch):
    cfg_file = tmp_path / "config.toml"
    cfg_file.write_text('[ssh]\nhost = "h"\nusername = "u"\npassword = "fromfile"\n')
    monkeypatch.setenv("NAS_SSH_PASSWORD", "fromenv")
    cfg = load_config(str(cfg_file))
    assert cfg.password == "fromenv"
```

- [ ] **Step 5: Run the test to verify it fails**

Run: `uv run pytest tests/test_config.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'nas_report.config'`

- [ ] **Step 6: Write the config module**

Create `src/nas_report/config.py`:

```python
import os
import tomllib
from dataclasses import dataclass


@dataclass(frozen=True)
class Config:
    host: str
    port: int
    username: str
    key_path: str | None
    password: str | None
    homes_path: str
    db_path: str
    report_path: str


def load_config(path: str = "config.toml") -> Config:
    with open(path, "rb") as handle:
        raw = tomllib.load(handle)
    ssh = raw.get("ssh", {})
    paths = raw.get("paths", {})
    output = raw.get("output", {})
    password = os.environ.get("NAS_SSH_PASSWORD") or ssh.get("password") or None
    return Config(
        host=ssh["host"],
        port=int(ssh.get("port", 22)),
        username=ssh["username"],
        key_path=ssh.get("key_path") or None,
        password=password,
        homes_path=paths.get("homes", "/volume1/homes"),
        db_path=output.get("db", "usage.db"),
        report_path=output.get("report", "nas_usage_report.xlsx"),
    )
```

- [ ] **Step 7: Run the test to verify it passes**

Run: `uv run pytest tests/test_config.py -v`
Expected: PASS (3 passed)

- [ ] **Step 8: Commit**

```bash
git add pyproject.toml config.example.toml src/nas_report/__init__.py tests/__init__.py src/nas_report/config.py tests/test_config.py
git commit -m "feat: scaffold UV project and config loader"
```

---

### Task 2: SSH collector (du → per-user bytes)

**Files:**
- Create: `src/nas_report/ssh_collector.py`
- Test: `tests/test_ssh_collector.py`

**Interfaces:**
- Consumes: `nas_report.config.Config` (from Task 1).
- Produces:
  - `build_du_command(homes_path: str) -> str`.
  - `parse_du_output(output: str) -> dict[str, int]` — maps username → bytes.
  - `run_remote_command(config: Config, command: str) -> str` — SSH exec, returns stdout text.
  - `collect_usage(config: Config) -> dict[str, int]` — orchestrates the above; later tasks call this.

- [ ] **Step 1: Write the failing test**

Create `tests/test_ssh_collector.py`:

```python
from nas_report import ssh_collector
from nas_report.config import Config
from nas_report.ssh_collector import build_du_command, collect_usage, parse_du_output


def make_config():
    return Config(
        host="h",
        port=22,
        username="u",
        key_path=None,
        password=None,
        homes_path="/volume1/homes",
        db_path=":memory:",
        report_path="r.xlsx",
    )


def test_build_du_command():
    assert build_du_command("/volume1/homes") == "du -sk /volume1/homes/*/ 2>/dev/null"


def test_parse_du_output_converts_kb_to_bytes():
    output = "1024\t/volume1/homes/alice/\n2048\t/volume1/homes/bob/\n"
    assert parse_du_output(output) == {"alice": 1024 * 1024, "bob": 2048 * 1024}


def test_parse_du_output_skips_system_dirs_and_blanks():
    output = (
        "1024\t/volume1/homes/@eaDir/\n"
        "50\t/volume1/homes/#recycle/\n"
        "\n"
        "10\t/volume1/homes/carol\n"
    )
    assert parse_du_output(output) == {"carol": 10 * 1024}


def test_collect_usage_uses_run_remote_command(monkeypatch):
    cfg = make_config()
    monkeypatch.setattr(
        ssh_collector,
        "run_remote_command",
        lambda config, command: "5\t/volume1/homes/dave/\n",
    )
    assert collect_usage(cfg) == {"dave": 5 * 1024}
```

- [ ] **Step 2: Run the test to verify it fails**

Run: `uv run pytest tests/test_ssh_collector.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'nas_report.ssh_collector'`

- [ ] **Step 3: Write the collector module**

Create `src/nas_report/ssh_collector.py`:

```python
import os

import paramiko

from nas_report.config import Config


def build_du_command(homes_path: str) -> str:
    return f"du -sk {homes_path}/*/ 2>/dev/null"


def parse_du_output(output: str) -> dict[str, int]:
    usage: dict[str, int] = {}
    for line in output.splitlines():
        line = line.strip()
        if not line:
            continue
        parts = line.split("\t") if "\t" in line else line.split(None, 1)
        if len(parts) != 2:
            continue
        size_kb, path = parts
        if not size_kb.isdigit():
            continue
        name = path.rstrip("/").rsplit("/", 1)[-1]
        if name.startswith("@") or name == "#recycle":
            continue
        usage[name] = int(size_kb) * 1024
    return usage


def run_remote_command(config: Config, command: str) -> str:
    client = paramiko.SSHClient()
    client.set_missing_host_key_policy(paramiko.AutoAddPolicy())
    connect_kwargs = {
        "hostname": config.host,
        "port": config.port,
        "username": config.username,
    }
    if config.key_path:
        connect_kwargs["key_filename"] = os.path.expanduser(config.key_path)
    if config.password:
        connect_kwargs["password"] = config.password
    client.connect(**connect_kwargs)
    try:
        _stdin, stdout, _stderr = client.exec_command(command)
        return stdout.read().decode("utf-8", errors="replace")
    finally:
        client.close()


def collect_usage(config: Config) -> dict[str, int]:
    command = build_du_command(config.homes_path)
    output = run_remote_command(config, command)
    return parse_du_output(output)
```

- [ ] **Step 4: Run the test to verify it passes**

Run: `uv run pytest tests/test_ssh_collector.py -v`
Expected: PASS (4 passed)

- [ ] **Step 5: Commit**

```bash
git add src/nas_report/ssh_collector.py tests/test_ssh_collector.py
git commit -m "feat: SSH collector runs du and parses per-user bytes"
```

---

### Task 3: SQLite storage (snapshot upsert + history fetch)

**Files:**
- Create: `src/nas_report/storage.py`
- Test: `tests/test_storage.py`

**Interfaces:**
- Consumes: nothing from other tasks (plain dict in, tuple out).
- Produces:
  - `connect(db_path: str) -> sqlite3.Connection` — opens DB and ensures schema.
  - `record_snapshot(conn: sqlite3.Connection, usage: dict[str, int], period: str, collected_at: str) -> None` — upsert one row per user for the period.
  - `fetch_history(conn: sqlite3.Connection) -> tuple[list[str], dict[str, dict[str, int]]]` — returns `(sorted_periods, {user: {period: bytes}})`.

- [ ] **Step 1: Write the failing test**

Create `tests/test_storage.py`:

```python
from nas_report.storage import connect, fetch_history, record_snapshot


def test_record_and_fetch_history():
    conn = connect(":memory:")
    record_snapshot(conn, {"alice": 1000, "bob": 2000}, "2026-01", "2026-01-31T00:00:00")
    record_snapshot(conn, {"alice": 1500}, "2026-02", "2026-02-28T00:00:00")
    periods, data = fetch_history(conn)
    assert periods == ["2026-01", "2026-02"]
    assert data == {
        "alice": {"2026-01": 1000, "2026-02": 1500},
        "bob": {"2026-01": 2000},
    }


def test_record_snapshot_upserts_same_period():
    conn = connect(":memory:")
    record_snapshot(conn, {"alice": 1000}, "2026-01", "t1")
    record_snapshot(conn, {"alice": 3000}, "2026-01", "t2")
    _periods, data = fetch_history(conn)
    assert data == {"alice": {"2026-01": 3000}}


def test_fetch_history_empty_db():
    conn = connect(":memory:")
    assert fetch_history(conn) == ([], {})
```

- [ ] **Step 2: Run the test to verify it fails**

Run: `uv run pytest tests/test_storage.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'nas_report.storage'`

- [ ] **Step 3: Write the storage module**

Create `src/nas_report/storage.py`:

```python
import sqlite3

SCHEMA = """
CREATE TABLE IF NOT EXISTS usage (
    user TEXT NOT NULL,
    period TEXT NOT NULL,
    bytes INTEGER NOT NULL,
    collected_at TEXT NOT NULL,
    PRIMARY KEY (user, period)
)
"""


def connect(db_path: str) -> sqlite3.Connection:
    conn = sqlite3.connect(db_path)
    conn.execute(SCHEMA)
    conn.commit()
    return conn


def record_snapshot(
    conn: sqlite3.Connection,
    usage: dict[str, int],
    period: str,
    collected_at: str,
) -> None:
    for user, num_bytes in usage.items():
        conn.execute(
            "INSERT INTO usage (user, period, bytes, collected_at) "
            "VALUES (?, ?, ?, ?) "
            "ON CONFLICT(user, period) DO UPDATE SET "
            "bytes = excluded.bytes, collected_at = excluded.collected_at",
            (user, period, num_bytes, collected_at),
        )
    conn.commit()


def fetch_history(
    conn: sqlite3.Connection,
) -> tuple[list[str], dict[str, dict[str, int]]]:
    rows = conn.execute(
        "SELECT user, period, bytes FROM usage ORDER BY user, period"
    ).fetchall()
    periods = sorted({period for _user, period, _bytes in rows})
    data: dict[str, dict[str, int]] = {}
    for user, period, num_bytes in rows:
        data.setdefault(user, {})[period] = num_bytes
    return periods, data
```

- [ ] **Step 4: Run the test to verify it passes**

Run: `uv run pytest tests/test_storage.py -v`
Expected: PASS (3 passed)

- [ ] **Step 5: Commit**

```bash
git add src/nas_report/storage.py tests/test_storage.py
git commit -m "feat: SQLite storage with monthly snapshot upsert"
```

---

### Task 4: Excel report builder

**Files:**
- Create: `src/nas_report/report.py`
- Test: `tests/test_report.py`

**Interfaces:**
- Consumes: `nas_report.storage.connect` and `nas_report.storage.fetch_history` (from Task 3).
- Produces:
  - `bytes_to_gb(num_bytes: int) -> float` — bytes → GB rounded to 2 decimals.
  - `build_workbook(periods: list[str], data: dict[str, dict[str, int]]) -> openpyxl.Workbook`.
  - `write_report(db_path: str, report_path: str) -> None`.

- [ ] **Step 1: Write the failing test**

Create `tests/test_report.py`:

```python
from openpyxl import load_workbook

from nas_report.report import build_workbook, bytes_to_gb, write_report
from nas_report.storage import connect, record_snapshot

GB = 1024 ** 3


def test_bytes_to_gb():
    assert bytes_to_gb(GB) == 1.0
    assert bytes_to_gb(1536 * 1024 * 1024) == 1.5
    assert bytes_to_gb(0) == 0.0


def test_build_workbook_layout():
    periods = ["2026-01", "2026-02"]
    data = {
        "alice": {"2026-01": GB, "2026-02": 2 * GB},
        "bob": {"2026-01": GB},
    }
    wb = build_workbook(periods, data)
    ws = wb.active
    assert [c.value for c in ws[1]] == ["User", "2026-01", "2026-02", "Total"]
    assert [c.value for c in ws[2]] == ["alice", 1.0, 2.0, 3.0]
    assert [c.value for c in ws[3]] == ["bob", 1.0, 0.0, 1.0]
    assert [c.value for c in ws[4]] == ["Total", 2.0, 2.0, 4.0]


def test_write_report_creates_file(tmp_path):
    db = tmp_path / "u.db"
    conn = connect(str(db))
    record_snapshot(conn, {"alice": GB}, "2026-01", "t")
    conn.close()
    out = tmp_path / "r.xlsx"
    write_report(str(db), str(out))
    assert out.exists()
    wb = load_workbook(str(out))
    assert wb.active["A2"].value == "alice"
    assert wb.active["B2"].value == 1.0
```

- [ ] **Step 2: Run the test to verify it fails**

Run: `uv run pytest tests/test_report.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'nas_report.report'`

- [ ] **Step 3: Write the report module**

Create `src/nas_report/report.py`:

```python
from openpyxl import Workbook

from nas_report.storage import connect, fetch_history


def bytes_to_gb(num_bytes: int) -> float:
    return round(num_bytes / (1024 ** 3), 2)


def build_workbook(periods: list[str], data: dict[str, dict[str, int]]) -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "Usage (GB)"
    ws.append(["User", *periods, "Total"])
    for user in sorted(data):
        row = [user]
        user_total = 0
        for period in periods:
            num_bytes = data[user].get(period, 0)
            user_total += num_bytes
            row.append(bytes_to_gb(num_bytes))
        row.append(bytes_to_gb(user_total))
        ws.append(row)
    totals_row: list = ["Total"]
    for period in periods:
        column_total = sum(data[user].get(period, 0) for user in data)
        totals_row.append(bytes_to_gb(column_total))
    grand_total = sum(num for user in data for num in data[user].values())
    totals_row.append(bytes_to_gb(grand_total))
    ws.append(totals_row)
    return wb


def write_report(db_path: str, report_path: str) -> None:
    conn = connect(db_path)
    try:
        periods, data = fetch_history(conn)
    finally:
        conn.close()
    wb = build_workbook(periods, data)
    wb.save(report_path)
```

- [ ] **Step 4: Run the test to verify it passes**

Run: `uv run pytest tests/test_report.py -v`
Expected: PASS (3 passed)

- [ ] **Step 5: Commit**

```bash
git add src/nas_report/report.py tests/test_report.py
git commit -m "feat: Excel report builder with users x months grid"
```

---

### Task 5: CLI wiring + README

**Files:**
- Create: `src/nas_report/cli.py`
- Create: `README.md`
- Test: `tests/test_cli.py`

**Interfaces:**
- Consumes: `load_config` (Task 1), `collect_usage` (Task 2), `connect` + `record_snapshot` (Task 3), `write_report` (Task 4).
- Produces:
  - `current_period() -> str` — `"YYYY-MM"` for now.
  - `cmd_snapshot(config: Config, period: str) -> None`.
  - `cmd_report(config: Config) -> None`.
  - `main(argv: list[str] | None = None) -> int` — console-script entry point.

- [ ] **Step 1: Write the failing test**

Create `tests/test_cli.py`:

```python
from nas_report import cli
from nas_report.storage import connect, fetch_history

GB = 1024 ** 3


def write_config(tmp_path, db, report):
    cfg_file = tmp_path / "config.toml"
    cfg_file.write_text(
        '[ssh]\n'
        'host = "h"\n'
        'username = "u"\n'
        '[output]\n'
        f'db = "{db}"\n'
        f'report = "{report}"\n'
    )
    return cfg_file


def test_current_period_format():
    period = cli.current_period()
    assert len(period) == 7
    assert period[4] == "-"


def test_main_snapshot_stores_usage(monkeypatch, tmp_path):
    db = tmp_path / "u.db"
    cfg_file = write_config(tmp_path, db, tmp_path / "r.xlsx")
    monkeypatch.setattr(cli, "collect_usage", lambda config: {"alice": GB})
    rc = cli.main(["-c", str(cfg_file), "snapshot", "--period", "2026-01"])
    assert rc == 0
    conn = connect(str(db))
    _periods, data = fetch_history(conn)
    assert data == {"alice": {"2026-01": GB}}


def test_main_report_writes_file(tmp_path):
    db = tmp_path / "u.db"
    out = tmp_path / "r.xlsx"
    cfg_file = write_config(tmp_path, db, out)
    conn = connect(str(db))
    from nas_report.storage import record_snapshot

    record_snapshot(conn, {"alice": GB}, "2026-01", "t")
    conn.close()
    rc = cli.main(["-c", str(cfg_file), "report"])
    assert rc == 0
    assert out.exists()
```

- [ ] **Step 2: Run the test to verify it fails**

Run: `uv run pytest tests/test_cli.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'nas_report.cli'`

- [ ] **Step 3: Write the CLI module**

Create `src/nas_report/cli.py`:

```python
import argparse
from datetime import datetime, timezone

from nas_report.config import Config, load_config
from nas_report.report import write_report
from nas_report.ssh_collector import collect_usage
from nas_report.storage import connect, record_snapshot


def current_period() -> str:
    return datetime.now().strftime("%Y-%m")


def cmd_snapshot(config: Config, period: str) -> None:
    usage = collect_usage(config)
    conn = connect(config.db_path)
    try:
        record_snapshot(conn, usage, period, datetime.now(timezone.utc).isoformat())
    finally:
        conn.close()
    print(f"Recorded {len(usage)} users for {period}")


def cmd_report(config: Config) -> None:
    write_report(config.db_path, config.report_path)
    print(f"Report written to {config.report_path}")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="nas-report")
    parser.add_argument("-c", "--config", default="config.toml")
    sub = parser.add_subparsers(dest="command", required=True)
    snap = sub.add_parser("snapshot", help="Collect usage via SSH and store it")
    snap.add_argument(
        "--period", default=None, help="YYYY-MM period (default: current month)"
    )
    sub.add_parser("report", help="Generate the Excel report from stored history")
    args = parser.parse_args(argv)
    config = load_config(args.config)
    if args.command == "snapshot":
        cmd_snapshot(config, args.period or current_period())
    elif args.command == "report":
        cmd_report(config)
    return 0
```

- [ ] **Step 4: Run the test to verify it passes**

Run: `uv run pytest tests/test_cli.py -v`
Expected: PASS (3 passed)

- [ ] **Step 5: Write the README**

Create `README.md`:

````markdown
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
````

- [ ] **Step 6: Run the full test suite**

Run: `uv run pytest -v`
Expected: PASS (all tests across the 5 modules pass)

- [ ] **Step 7: Commit**

```bash
git add src/nas_report/cli.py tests/test_cli.py README.md
git commit -m "feat: CLI snapshot/report commands and README"
```

---

## Notes on the `du` command

- `du -sk` reports sizes in 1 KB blocks (busybox-compatible on DSM); the collector multiplies by 1024 to store bytes.
- The `/volume1/homes/*/` glob is expanded by the remote shell, so each user home becomes one line. System entries (`@eaDir`, `#recycle`) are filtered out in `parse_du_output`.
- If your homes share lives on a different volume, change `paths.homes` in `config.toml`.
