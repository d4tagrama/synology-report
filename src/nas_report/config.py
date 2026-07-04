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
