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
