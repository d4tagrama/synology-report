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
