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
