"""Testes integrados ponta a ponta do fluxo main() com planilhas e mocks."""

import smtplib
from datetime import datetime, timedelta, timezone
from email.utils import format_datetime
from pathlib import Path
from urllib.parse import parse_qs, urlparse
from unittest.mock import patch

import httpx2 as httpx
import pytest
from openpyxl import Workbook, load_workbook

from pesquisa_reputacional.app import main
from pesquisa_reputacional.config import Config
from pesquisa_reputacional.engines.bing import BingNewsClient


def _write_xlsx(path: Path, headers: list[str], rows: list[list[object]]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.append(headers)
    for row in rows:
        ws.append(row)
    wb.save(path)


def _sample_rss(title: str, link: str) -> str:
    # Data relativa: uma data fixa sairia da janela de 30 dias com o passar do tempo.
    published = format_datetime(datetime.now(timezone.utc) - timedelta(days=2))
    return (
        '<?xml version="1.0" encoding="utf-8"?>'
        '<rss version="2.0" xmlns:News="https://www.bing.com/news/search?q=teste">'
        "<channel>"
        "<item>"
        f"<title>{title}</title>"
        f"<link>{link}</link>"
        "<description>Resumo da matéria</description>"
        f"<pubDate>{published}</pubDate>"
        "<News:Source>Portal Teste</News:Source>"
        "</item>"
        "</channel>"
        "</rss>"
    )


def test_main_end_to_end_saves_evaluated_excel_without_sending_email(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    marcas = tmp_path / "marcas.xlsx"
    responsaveis = tmp_path / "responsaveis.xlsx"
    resultados = tmp_path / "Resultados"
    _write_xlsx(marcas, ["MARCA", "PRODUTO"], [["MARCA ALFA", "PRODUTO A"]])
    _write_xlsx(
        responsaveis,
        ["PRODUTO", "RESPONSAVEL", "EMAIL"],
        [["PRODUTO A", "Ana", "ana@example.com"]],
    )

    rss_xml = _sample_rss("MARCA ALFA aparece em investigação", "https://example.com/1")
    monkeypatch.setattr(
        BingNewsClient,
        "_request",
        lambda self, url: (httpx.Response(200, text=rss_xml), None),
    )

    cfg = Config(
        _env_file=None,
        input_path=marcas,
        responsible_path=responsaveis,
        output_dir=resultados,
        log_dir=tmp_path / "logs",
        delay_seconds=0,
        email_enabled=False,
    )

    main(config=cfg)

    files = list(resultados.glob("pesquisa_bing_PRODUTO_A_*.xlsx"))
    assert len(files) == 1

    wb = load_workbook(files[0], read_only=True, data_only=True)
    try:
        rows = list(wb.active.iter_rows(values_only=True))
    finally:
        wb.close()

    headers = list(rows[0])
    assert headers[-2:] == ["relevância", "observação"]
    # As 8 consultas acham a mesma notícia: cabeçalho e uma linha com todos os termos.
    assert len(rows) == 2
    assert len(rows[1][headers.index("sufixo")].split(", ")) == 8
    assert rows[1][headers.index("origem")] == "Portal Teste"
    assert rows[1][headers.index("relevância")] == "alta"


def test_main_saves_all_reports_before_partial_smtp_failure(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    marcas = tmp_path / "marcas.xlsx"
    responsaveis = tmp_path / "responsaveis.xlsx"
    resultados = tmp_path / "Resultados"
    _write_xlsx(marcas, ["MARCA", "PRODUTO"], [["MARCA ALFA", "PROD A, PROD B"]])
    _write_xlsx(
        responsaveis,
        ["PRODUTO", "RESPONSAVEL", "EMAIL"],
        [
            ["PROD A", "Ana", "ana@example.com"],
            ["PROD B", "Bruno", "bruno@example.com"],
        ],
    )

    rss_xml = _sample_rss("Notícia genérica", "https://example.com/2")
    monkeypatch.setattr(
        BingNewsClient,
        "_request",
        lambda self, url: (httpx.Response(200, text=rss_xml), None),
    )

    cfg = Config(
        _env_file=None,
        input_path=marcas,
        responsible_path=responsaveis,
        output_dir=resultados,
        log_dir=tmp_path / "logs",
        delay_seconds=0,
        email_enabled=True,
        email_sender="sender@example.com",
        smtp_host="smtp.example.com",
        smtp_port=2525,
    )

    sent_products: list[str] = []
    report_paths: list[Path] = []

    def fake_send_report(
        report_path: Path,
        product: str,
        responsible_name: str,
        responsible_email: str,
        config: Config,
        **_counts: int,
    ) -> None:
        # Todas as planilhas já existem quando o primeiro envio começa.
        assert len(list(report_path.parent.glob("*.xlsx"))) == 2
        report_paths.append(report_path)
        if product == "PROD A":
            raise smtplib.SMTPException("SMTP timeout")
        sent_products.append(product)

    with patch("pesquisa_reputacional.app.send_report", side_effect=fake_send_report):
        with pytest.raises(RuntimeError, match="PROD A: SMTP timeout"):
            main(config=cfg)

    assert sent_products == ["PROD B"]
    assert len(report_paths) == 2
    assert not any(path.parent.exists() for path in report_paths)
    assert not resultados.exists()


EMPTY_RSS = '<?xml version="1.0"?><rss version="2.0"><channel></channel></rss>'


def _fake_bing(behaviors: dict[str, str]):
    """Responde conforme a marca: `news`, `empty`, `error` ou `partial` (só um termo falha)."""

    def request(_self: BingNewsClient, url: str):
        query = parse_qs(urlparse(url).query)["q"][0]
        brand = query.split('"')[1]
        behavior = behaviors[brand]
        if behavior == "error" or (behavior == "partial" and "fraude" in query):
            return None, "conexão recusada"
        if behavior == "news":
            return httpx.Response(200, text=_sample_rss(f"{brand} citada", "https://e.com/1")), None
        return httpx.Response(200, text=EMPTY_RSS), None

    return request


def _run_main(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    brands: list[list[object]],
    responsibles: list[list[object]],
    behaviors: dict[str, str],
) -> tuple[dict[str, dict[str, object]], str, Exception | None]:
    """Executa main() com SMTP simulado e devolve os envios, o log e o erro final."""
    _write_xlsx(tmp_path / "marcas.xlsx", ["Marca/Loja", "Produto"], brands)
    _write_xlsx(
        tmp_path / "responsaveis.xlsx",
        ["Produto", "Nome do responsável", "E-mail"],
        responsibles,
    )
    monkeypatch.setattr(BingNewsClient, "_request", _fake_bing(behaviors))
    cfg = Config(
        _env_file=None,
        input_path=tmp_path / "marcas.xlsx",
        responsible_path=tmp_path / "responsaveis.xlsx",
        output_dir=tmp_path / "Resultados",
        log_dir=tmp_path / "logs",
        delay_seconds=0,
        email_enabled=True,
        email_sender="sender@example.com",
        smtp_host="smtp.example.com",
        smtp_port=25,
    )

    sent: dict[str, dict[str, object]] = {}

    def send_message(message, from_addr, to_addrs):
        attachments = list(message.iter_attachments())
        rows: list[tuple] = []
        if attachments:
            attached = tmp_path / "anexo.xlsx"
            attached.write_bytes(attachments[0].get_payload(decode=True))
            wb = load_workbook(attached, read_only=True)
            rows = list(wb.active.iter_rows(values_only=True))
            wb.close()
        sent[to_addrs[0]] = {
            "body": message.get_body(preferencelist=("plain",)).get_content(),
            "brands": {row[1] for row in rows[1:]},
            "statuses": {row[rows[0].index("status")] for row in rows[1:]},
        }
        return {}

    error: Exception | None = None
    with patch("pesquisa_reputacional.email.smtplib.SMTP") as smtp_class:
        smtp_class.return_value.__enter__.return_value.send_message.side_effect = send_message
        try:
            main(config=cfg)
        except RuntimeError as exc:
            error = exc
    log = next((tmp_path / "logs").glob("*.log")).read_text(encoding="utf-8")
    return sent, log, error


def test_each_responsible_gets_only_own_brands_with_news(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    sent, log, error = _run_main(
        tmp_path,
        monkeypatch,
        brands=[["ALFA", "P1"], ["BETA", "P1"], ["GAMA", "P2"], ["DELTA", "P3"]],
        responsibles=[["P1", "Ana", "ana@e.com"], ["P2", "Bia", "bia@e.com"], ["P3", "Caio", "caio@e.com"]],
        behaviors={"ALFA": "news", "BETA": "empty", "GAMA": "news", "DELTA": "empty"},
    )

    assert error is None
    assert sent["ana@e.com"]["brands"] == {"ALFA"}
    assert sent["ana@e.com"]["statuses"] == {"success"}
    assert sent["bia@e.com"]["brands"] == {"GAMA"}
    assert sent["caio@e.com"]["brands"] == set()
    assert "não foram encontradas notícias" in str(sent["caio@e.com"]["body"])
    assert "Início da execução" in log
    assert "0 notícia(s) em outros idiomas desconsiderada(s)" in log
    assert "Término da execução com sucesso" in log
    assert "E-mail do produto P1 enviado" in log
    assert "Arquivos temporários eliminados" in log


def test_product_problems_do_not_stop_the_others_but_fail_the_run(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    sent, log, error = _run_main(
        tmp_path,
        monkeypatch,
        brands=[["ALFA", "P1"], ["BETA", "ORFAO"], ["GAMA", "P2"], ["DELTA", "P3"]],
        responsibles=[["P1", "Ana", "ana@e.com"], ["P2", "Bia", "bia@e.com"], ["P3", "Caio", "caio@e.com"]],
        behaviors={"ALFA": "news", "GAMA": "error", "DELTA": "partial"},
    )

    assert sent.keys() == {"ana@e.com", "caio@e.com"}
    assert "1 de 8 consultas" in str(sent["caio@e.com"]["body"])
    assert "ORFAO: sem responsável cadastrado" in str(error)
    assert "P2: todas as consultas falharam" in str(error)
    assert "conexão recusada" in log
    assert "Término da execução com falha" in log
