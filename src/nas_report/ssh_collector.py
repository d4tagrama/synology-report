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
