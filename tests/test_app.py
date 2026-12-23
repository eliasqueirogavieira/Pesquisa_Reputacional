"""Testes unitários do fluxo principal, configuração, relatórios e e-mail."""

import smtplib
from datetime import date
from pathlib import Path
from unittest.mock import patch

import pytest
from openpyxl import Workbook, load_workbook

from pesquisa_reputacional.app import (
    _merge_repeated_news,
    collect,
    main,
    make_queries,
    read_brand_products,
    read_responsibles,
)
from pesquisa_reputacional.config import Config, ConfigError, load_config
from pesquisa_reputacional.email import _reference_month, send_report
from pesquisa_reputacional.model import NewsRecord
from pesquisa_reputacional.reports import (
    NEWS_SHEET,
    REPORT_COLUMNS,
    REVIEW_SHEET,
    save_product_results,
)


class FakeBing:
    source_name = "bing"

    def __init__(self) -> None:
        self.calls: list[str] = []

    def search(self, query: str) -> list[NewsRecord]:
        self.calls.append(query)
        return [
            NewsRecord.model_validate({
                "title": query,
                "http_status": 200,
                "status": "success",
            })
        ]


def _write_xlsx(path: Path, headers: list[str], rows: list[list[object]]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.append(headers)
    for row in rows:
        ws.append(row)
    wb.save(path)


def _read_xlsx(path: Path) -> tuple[list[str], list[list[object]]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        headers = [str(col) for col in rows[0]]
        data = [list(r) for r in rows[1:]]
        return headers, data
    finally:
        wb.close()


def test_make_queries_uses_fixed_reputation_terms() -> None:
    queries = make_queries(["MARCA A"])

    assert len(queries) == 8
    assert queries[0] == ("MARCA A", "acusada", '"MARCA A" "acusada"')
    assert queries[-1] == (
        "MARCA A",
        "Recuperação Judicial",
        '"MARCA A" "Recuperação Judicial"',
    )


def test_make_queries_normalizes_brand_spaces_punctuation_and_quotes() -> None:
    assert make_queries(['  Marca,  "Exemplo"; S.A.  '])[0] == (
        '  Marca,  "Exemplo"; S.A.  ',
        "acusada",
        '"Marca Exemplo S.A." "acusada"',
    )


def test_read_brand_products_splits_and_normalizes_values(tmp_path: Path) -> None:
    input_path = tmp_path / "marcas.xlsx"
    _write_xlsx(
        input_path,
        ["MARCA", "PRODUTO"],
        [
            [" Casas Bahia ", "E2E, AFILIADOS"],
            ["Amazon.com.br", "afiliados"],
        ],
    )

    assert read_brand_products(input_path) == {
        "AMAZON.COM.BR": ["AFILIADOS"],
        "CASAS BAHIA": ["E2E", "AFILIADOS"],
    }


def test_read_responsibles_reads_product_mapping(tmp_path: Path) -> None:
    input_path = tmp_path / "responsaveis.xlsx"
    _write_xlsx(
        input_path,
        ["PRODUTO", "RESPONSAVEL", "EMAIL"],
        [[" afiliados ", "Ana Silva", "ana@example.com"]],
    )

    assert read_responsibles(input_path) == {
        "AFILIADOS": ("Ana Silva", "ana@example.com")
    }


def test_read_responsibles_skips_blank_cells(tmp_path: Path) -> None:
    input_path = tmp_path / "responsaveis.xlsx"
    _write_xlsx(
        input_path,
        ["PRODUTO", "RESPONSAVEL", "EMAIL"],
        [
            ["   ", "Ana", "ana@example.com"],
            ["E2E", "   ", "e2e@example.com"],
            ["AFILIADOS", "Bruno", "  "],
        ],
    )

    assert read_responsibles(input_path) == {}


def test_collect_runs_queries_sequentially_and_adds_metadata() -> None:
    queries = [("A", "fraude", '"A" "fraude"'), ("B", "fraude", '"B" "fraude"')]
    client = FakeBing()

    records = collect(queries, client)

    assert client.calls == ['"A" "fraude"', '"B" "fraude"']
    assert [(record.brand, record.source, record.suffix) for record in records] == [
        ("A", "bing", "fraude"),
        ("B", "bing", "fraude"),
    ]
    assert all(record.collected_at for record in records)
    assert all(record.collected_at.endswith("-03:00") for record in records if record.collected_at)


def test_collect_empty_queries_returns_empty_list() -> None:
    client = FakeBing()

    assert collect([], client) == []
    assert client.calls == []


def test_save_product_results_writes_expected_columns_and_avoids_overwrite(
    tmp_path: Path,
) -> None:
    record = NewsRecord.model_validate({
        "source": "bing",
        "brand": "MARCA A",
        "product": "AFILIADOS",
        "suffix": "fraude",
        "query": '"MARCA A" "fraude"',
        "title": "Notícia",
        "status": "success",
        "relevance": "alta",
        "review_note": "Marca mencionada no título ou resumo",
    })

    first = save_product_results([record], tmp_path, "AFILIADOS")
    second = save_product_results([record], tmp_path, "AFILIADOS")

    headers, rows = _read_xlsx(first)

    assert first != second
    assert first.exists() and second.exists()
    assert first.name.startswith("pesquisa_bing_AFILIADOS_")
    assert headers == list(REPORT_COLUMNS)
    assert len(headers) == 17
    assert len(rows) == 1
    assert rows[0][15] == "alta"


def _make_config(**overrides: object) -> Config:
    defaults: dict[str, object] = {
        "email_sender": "sender@example.com",
        "email_cc": "cc@example.com",
        "smtp_host": "smtp.example.com",
        "smtp_port": 2525,
    }
    defaults.update(overrides)
    return Config(_env_file=None, **defaults)


def test_send_report_uses_responsible_cc_and_signature(tmp_path: Path) -> None:
    report = tmp_path / "relatorio.xlsx"
    report.write_bytes(b"excel content")
    config = _make_config(email_signature="Equipe Reputacional")

    with patch("pesquisa_reputacional.email.smtplib.SMTP") as smtp_class:
        smtp_class.return_value.__enter__.return_value.send_message.return_value = {}
        send_report(report, "AFILIADOS", "Ana Silva", "ana@example.com", config)

    smtp = smtp_class.return_value.__enter__.return_value
    message = smtp.send_message.call_args.args[0]
    assert message["To"] == "ana@example.com"
    assert message["Cc"] == "cc@example.com"
    body = message.get_body(preferencelist=("plain",)).get_content()
    assert "Equipe Reputacional" in body
    assert "produto AFILIADOS" in body
    assert 'A aba "Notícias"' in body and 'A aba "Revisar"' in body
    assert smtp.send_message.call_args.kwargs["to_addrs"] == [
        "ana@example.com",
        "cc@example.com",
    ]
    assert [part.get_filename() for part in message.iter_attachments()] == ["relatorio.xlsx"]


def test_send_report_subject_has_reference_month() -> None:
    with (
        patch("pesquisa_reputacional.email.smtplib.SMTP") as smtp_class,
        patch("pesquisa_reputacional.email._reference_month", return_value="Março/2027"),
    ):
        smtp = smtp_class.return_value.__enter__.return_value
        smtp.send_message.return_value = {}
        send_report(None, "AFILIADOS", "Ana", "ana@example.com", _make_config())

    message = smtp.send_message.call_args.args[0]
    assert message["Subject"] == "Pesquisa Reputacional Marcas SBB | Março/2027"


@pytest.mark.parametrize(
    ("today", "expected"),
    [
        (date(2027, 1, 1), "Dezembro/2026"),
        (date(2027, 3, 1), "Fevereiro/2027"),
        (date(2027, 4, 1), "Março/2027"),
        # Reexecução alguns dias depois continua no mês pesquisado.
        (date(2027, 1, 5), "Dezembro/2026"),
        (date(2026, 12, 23), "Dezembro/2026"),
    ],
)
def test_reference_month_is_the_one_searched(today: date, expected: str) -> None:
    assert _reference_month(today, days=30) == expected


def test_send_report_omits_cc_and_signature_when_empty(tmp_path: Path) -> None:
    report = tmp_path / "relatorio.xlsx"
    report.write_bytes(b"excel content")
    config = _make_config(email_cc="", email_signature="")

    with patch("pesquisa_reputacional.email.smtplib.SMTP") as smtp_class:
        smtp_class.return_value.__enter__.return_value.send_message.return_value = {}
        send_report(report, "AFILIADOS", "Ana Silva", "ana@example.com", config)

    smtp = smtp_class.return_value.__enter__.return_value
    message = smtp.send_message.call_args.args[0]
    assert message["To"] == "ana@example.com"
    assert message["Cc"] is None
    body = message.get_body(preferencelist=("plain",)).get_content()
    assert body.rstrip().endswith("Atenciosamente,")
    assert smtp.send_message.call_args.kwargs["to_addrs"] == ["ana@example.com"]


def test_send_report_splits_multiple_recipients_and_deduplicates(tmp_path: Path) -> None:
    report = tmp_path / "relatorio.xlsx"
    report.write_bytes(b"excel content")
    config = _make_config(email_cc="cc1@example.com, ANA@example.com; cc2@example.com")

    with patch("pesquisa_reputacional.email.smtplib.SMTP") as smtp_class:
        smtp_class.return_value.__enter__.return_value.send_message.return_value = {}
        send_report(
            report,
            "AFILIADOS",
            "Ana Silva",
            "ana@example.com; bruno@example.com, ",
            config,
        )

    smtp = smtp_class.return_value.__enter__.return_value
    message = smtp.send_message.call_args.args[0]
    assert message["To"] == "ana@example.com, bruno@example.com"
    assert message["Cc"] == "cc1@example.com, ANA@example.com, cc2@example.com"
    assert smtp.send_message.call_args.kwargs["to_addrs"] == [
        "ana@example.com",
        "bruno@example.com",
        "cc1@example.com",
        "cc2@example.com",
    ]


def test_send_report_rejects_empty_recipient(tmp_path: Path) -> None:
    report = tmp_path / "relatorio.xlsx"
    report.write_bytes(b"excel content")
    config = _make_config()

    with pytest.raises(ValueError, match="No valid recipient email"):
        send_report(report, "AFILIADOS", "Ana Silva", " , ; ", config)


@pytest.mark.parametrize(
    "field,value",
    [
        ("result_limit", 0),
        ("days", 0),
        ("delay_seconds", -1),
        ("timeout_seconds", 0),
        ("retries", -1),
        ("smtp_port", 0),
    ],
)
def test_config_rejects_invalid_values(field: str, value: object) -> None:
    with pytest.raises(ValueError):
        _make_config(**{field: value})


def test_config_allows_zero_and_larger_delay_seconds() -> None:
    assert _make_config(delay_seconds=0).delay_seconds == 0
    assert _make_config(delay_seconds=3.0).delay_seconds == 3.0


def test_load_config_allows_missing_smtp_when_email_disabled(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    for var in (
        "EMAIL_SENDER",
        "EMAIL_CC",
        "EMAIL_SIGNATURE",
        "SMTP_HOST",
        "SMTP_PORT",
        "EMAIL_ENABLED",
    ):
        monkeypatch.delenv(var, raising=False)
    env_file = tmp_path / ".env"
    env_file.write_text("EMAIL_ENABLED=false\n", encoding="utf-8")

    cfg = load_config(env_file=env_file)

    assert cfg.email_enabled is False
    assert cfg.email_sender is None
    assert cfg.smtp_host is None
    assert cfg.smtp_port is None


def test_load_config_reports_missing_env_file_and_vars(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    for var in (
        "EMAIL_SENDER",
        "EMAIL_CC",
        "EMAIL_SIGNATURE",
        "SMTP_HOST",
        "SMTP_PORT",
        "EMAIL_ENABLED",
    ):
        monkeypatch.delenv(var, raising=False)
    missing_env = tmp_path / ".env"

    with pytest.raises(ConfigError) as exc_info:
        load_config(env_file=missing_env)

    message = str(exc_info.value)
    assert "Arquivo de configuração não encontrado" in message
    assert "EMAIL_SENDER" in message
    assert "SMTP_HOST" in message
    assert "env/config.env.example" in message


def test_load_config_reports_unknown_env_var(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    for var in (
        "EMAIL_SENDER",
        "EMAIL_CC",
        "EMAIL_SIGNATURE",
        "SMTP_HOST",
        "SMTP_PORT",
        "EMAIL_ENABLED",
    ):
        monkeypatch.delenv(var, raising=False)
    env_file = tmp_path / ".env"
    env_file.write_text(
        "EMAIL_SENDER=sender@example.com\n"
        "EMAIL_CC=cc@example.com\n"
        "SMTP_HOST=smtp.example.com\n"
        "SMTP_PORT=2525\n"
        "SMTP_HOTS=smtp.example.com\n",
        encoding="utf-8",
    )

    with pytest.raises(ConfigError) as exc_info:
        load_config(env_file=env_file)

    message = str(exc_info.value)
    assert "Variáveis não reconhecidas" in message
    assert "smtp_hots" in message.casefold()


def test_main_exits_with_friendly_message_when_config_fails(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.chdir(tmp_path)
    with patch(
        "pesquisa_reputacional.app.load_config",
        side_effect=ConfigError("Arquivo .env não encontrado."),
    ):
        with pytest.raises(SystemExit) as exc_info:
            main()

    assert "Erro de configuração:" in str(exc_info.value)
    assert "Arquivo .env não encontrado." in str(exc_info.value)
    log_file = next((tmp_path / "logs").glob("pesquisa_*.log"))
    assert "Erro de configuração:" in log_file.read_text(encoding="utf-8")


def test_readers_accept_headers_from_the_business_request(tmp_path: Path) -> None:
    marcas = tmp_path / "marcas.xlsx"
    responsaveis = tmp_path / "responsaveis.xlsx"
    _write_xlsx(marcas, ["Produto", "Marca/Loja"], [["Afiliados", "Loja X"]])
    _write_xlsx(
        responsaveis,
        ["Produto", "Nome do responsável", "E-mail"],
        [["Afiliados", "Ana", "ana@example.com"]],
    )

    assert read_brand_products(marcas) == {"LOJA X": ["AFILIADOS"]}
    assert read_responsibles(responsaveis) == {"AFILIADOS": ("Ana", "ana@example.com")}


def test_reader_reports_missing_columns(tmp_path: Path) -> None:
    marcas = tmp_path / "marcas.xlsx"
    _write_xlsx(marcas, ["Produto", "Outra"], [["Afiliados", "Loja X"]])

    with pytest.raises(ValueError, match="MARCA"):
        read_brand_products(marcas)


def test_read_responsibles_merges_contacts_of_the_same_product(tmp_path: Path) -> None:
    input_path = tmp_path / "responsaveis.xlsx"
    _write_xlsx(
        input_path,
        ["PRODUTO", "RESPONSAVEL", "EMAIL"],
        [
            ["E2E", "Ana", "ana@example.com"],
            ["e2e", "Bruno", "bruno@example.com; ANA@example.com"],
        ],
    )

    assert read_responsibles(input_path) == {
        "E2E": ("Ana, Bruno", "ana@example.com; bruno@example.com")
    }


def test_send_report_without_news_has_no_attachment_and_warns_partial_search() -> None:
    with patch("pesquisa_reputacional.email.smtplib.SMTP") as smtp_class:
        smtp = smtp_class.return_value.__enter__.return_value
        smtp.send_message.return_value = {}
        send_report(
            None,
            "AFILIADOS",
            "Ana",
            "ana@example.com",
            _make_config(),
            failed_queries=2,
            total_queries=8,
        )

    message = smtp.send_message.call_args.args[0]
    assert list(message.iter_attachments()) == []
    body = message.get_body(preferencelist=("plain",)).get_content()
    assert "não foram encontradas notícias" in body
    assert "2 de 8 consultas" in body


def test_send_report_fails_when_server_refuses_a_recipient() -> None:
    with patch("pesquisa_reputacional.email.smtplib.SMTP") as smtp_class:
        smtp = smtp_class.return_value.__enter__.return_value
        smtp.send_message.return_value = {"cc@example.com": (550, b"unknown")}
        with pytest.raises(smtplib.SMTPRecipientsRefused):
            send_report(None, "AFILIADOS", "Ana", "ana@example.com", _make_config())


def test_load_config_prefers_env_config_file(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    for var in ("SMTP_HOST", "SMTP_PORT", "EMAIL_ENABLED", "NEWS_PROXY"):
        monkeypatch.delenv(var, raising=False)
    monkeypatch.setattr("pesquisa_reputacional.config.PROJECT_ROOT", tmp_path)
    monkeypatch.chdir(tmp_path)
    (tmp_path / ".env").write_text("EMAIL_ENABLED=false\nSMTP_HOST=antigo\n", encoding="utf-8")
    (tmp_path / "env").mkdir()
    (tmp_path / "env" / "config.env").write_text(
        "EMAIL_ENABLED=false\nSMTP_HOST=smtp.bb.com.br\nSMTP_PORT=25\nNEWS_PROXY=\n",
        encoding="utf-8",
    )

    cfg = load_config()

    assert cfg.smtp_host == "smtp.bb.com.br"
    assert cfg.smtp_port == 25
    assert cfg.news_proxy is None


def test_save_product_results_separates_news_from_review(tmp_path: Path) -> None:
    records = [
        NewsRecord(title="Cita a marca", relevance="alta"),
        NewsRecord(title="Sem relação", relevance="revisar"),
        NewsRecord(title="Avaliador sem classificação"),
    ]

    workbook = load_workbook(save_product_results(records, tmp_path, "P1"))

    assert workbook.sheetnames == [NEWS_SHEET, REVIEW_SHEET]
    title = REPORT_COLUMNS.index("título")
    titles = {
        sheet.title: [row[title] for row in sheet.iter_rows(min_row=2, values_only=True)]
        for sheet in workbook
    }
    assert titles == {
        NEWS_SHEET: ["Cita a marca", "Avaliador sem classificação"],
        REVIEW_SHEET: ["Sem relação"],
    }


def test_merge_repeated_news_keeps_one_row_per_brand_and_link() -> None:
    def news(brand: str, term: str, link: str, relevance: str) -> NewsRecord:
        return NewsRecord(
            brand=brand, suffix=term, query=f"{brand} {term}", link=link, relevance=relevance
        )

    merged = _merge_repeated_news([
        news("A", "fraude", "https://e.com/1", "revisar"),
        news("A", "investigada", "https://e.com/1", "alta"),
        news("A", "fraude", "https://e.com/2", "revisar"),
        news("B", "fraude", "https://e.com/1", "alta"),
    ])

    assert [(r.brand, r.link, r.suffix, r.relevance) for r in merged] == [
        ("A", "https://e.com/1", "investigada, fraude", "alta"),
        ("B", "https://e.com/1", "fraude", "alta"),
        ("A", "https://e.com/2", "fraude", "revisar"),
    ]
    assert merged[0].query == "A investigada | A fraude"
