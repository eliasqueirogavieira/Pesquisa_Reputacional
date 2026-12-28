"""Testes da leitura das variáveis com e sem o prefixo de produção (VDP_)."""

import json
from pathlib import Path

import pytest

from pesquisa_reputacional.config import Config, ConfigError, load_config

NOTEBOOK = Path(__file__).resolve().parents[1] / "rotina-principal.ipynb"

VALUES = {
    "EMAIL_ENABLED": "true",
    "SMTP_HOST": "smtp.example.com",
    "SMTP_PORT": "2525",
    "EMAIL_SENDER": "sender@example.com",
    "EMAIL_CC": "a@example.com, b@example.com",
    "EMAIL_SIGNATURE": "Equipe",
    "NEWS_PROXY": "http://proxy.example.com:80",
}


@pytest.fixture(autouse=True)
def _clean_environment(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    for name in VALUES:
        monkeypatch.delenv(name, raising=False)
        monkeypatch.delenv(f"VDP_{name}", raising=False)
    # Impede que um config.env real do projeto interfira nos testes.
    monkeypatch.setattr("pesquisa_reputacional.config.PROJECT_ROOT", tmp_path / "projeto")
    monkeypatch.chdir(tmp_path)


def _write_env(path: Path, values: dict[str, str]) -> Path:
    path.write_text("".join(f"{k}={v}\n" for k, v in values.items()), encoding="utf-8")
    return path


def _assert_all_values(cfg: Config) -> None:
    assert cfg.email_enabled is True
    assert cfg.smtp_host == "smtp.example.com"
    assert cfg.smtp_port == 2525
    assert cfg.email_sender == "sender@example.com"
    assert cfg.email_cc == "a@example.com, b@example.com"
    assert cfg.email_signature == "Equipe"
    assert cfg.news_proxy == "http://proxy.example.com:80"


def test_reads_production_variables_from_the_environment_without_a_file(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    for name, value in VALUES.items():
        monkeypatch.setenv(f"VDP_{name}", value)

    _assert_all_values(load_config())


def test_reads_production_variables_from_the_file(tmp_path: Path) -> None:
    env_file = _write_env(
        tmp_path / "config.env", {f"VDP_{name}": value for name, value in VALUES.items()}
    )

    _assert_all_values(load_config(env_file=env_file))


def test_still_reads_variables_without_the_prefix(tmp_path: Path) -> None:
    _assert_all_values(load_config(env_file=_write_env(tmp_path / "config.env", VALUES)))


def test_production_environment_wins_over_unprefixed_file(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    env_file = _write_env(
        tmp_path / "config.env",
        {"EMAIL_ENABLED": "false", "EMAIL_SENDER": "teste@example.com", "SMTP_HOST": "teste"},
    )
    for name, value in VALUES.items():
        monkeypatch.setenv(f"VDP_{name}", value)

    _assert_all_values(load_config(env_file=env_file))


def test_production_name_wins_when_the_file_has_both(tmp_path: Path) -> None:
    env_file = _write_env(
        tmp_path / "config.env", {"VDP_EMAIL_ENABLED": "false", "EMAIL_ENABLED": "true"}
    )

    assert load_config(env_file=env_file).email_enabled is False


def test_sending_can_be_disabled_by_the_production_variable(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("VDP_EMAIL_ENABLED", "false")

    assert load_config().email_enabled is False


def test_explicit_argument_wins_over_the_production_variable(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    for name, value in VALUES.items():
        monkeypatch.setenv(f"VDP_{name}", value)

    assert Config(_env_file=None, email_enabled=False).email_enabled is False


def test_misspelled_production_variable_in_the_file_is_reported(tmp_path: Path) -> None:
    env_file = _write_env(
        tmp_path / "config.env", {"VDP_EMAIL_ENABLED": "false", "VDP_SMTP_HOTS": "x"}
    )

    with pytest.raises(ConfigError, match="(?i)não reconhecidas no arquivo: vdp_smtp_hots"):
        load_config(env_file=env_file)


def test_missing_configuration_message_mentions_the_production_prefix() -> None:
    with pytest.raises(ConfigError) as exc_info:
        load_config()

    assert "EMAIL_SENDER, SMTP_HOST, SMTP_PORT" in str(exc_info.value)
    assert "VDP_" in str(exc_info.value)


def test_notebook_does_not_require_the_configuration_file(tmp_path: Path) -> None:
    cells = json.loads(NOTEBOOK.read_text(encoding="utf-8"))["cells"]
    check = next(
        source
        for cell in cells
        if cell["cell_type"] == "code" and "necessarios" in (source := "".join(cell["source"]))
    )
    (tmp_path / "parceiros").mkdir()
    (tmp_path / "parceiros" / "marcas.xlsx").touch()

    with pytest.raises(FileNotFoundError) as exc_info:
        exec(check, {"RAIZ": tmp_path})

    assert "parceiros/responsaveis.xlsx" in str(exc_info.value)
    assert "config.env" not in str(exc_info.value)
