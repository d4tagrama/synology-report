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
