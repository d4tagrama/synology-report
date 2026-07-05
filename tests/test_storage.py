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
