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
