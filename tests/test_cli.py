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
