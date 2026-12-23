"""Envio por e-mail dos relatórios de pesquisa por produto."""

from __future__ import annotations

import logging
import smtplib
from datetime import date, datetime, timedelta
from email.message import EmailMessage
from pathlib import Path

from .config import BRAZIL_TZ, Config
from .reports import NEWS_SHEET, REVIEW_SHEET

LOGGER = logging.getLogger(__name__)

SMTP_TIMEOUT_SECONDS = 60
MONTHS = (
    "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
    "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro",
)


def _parse_addresses(raw: str | None) -> list[str]:
    """Separa endereços por vírgula ou ponto e vírgula, removendo vazios e duplicatas."""
    if not raw:
        return []
    addresses: list[str] = []
    seen: set[str] = set()
    for part in raw.replace(";", ",").split(","):
        cleaned = part.strip()
        if not cleaned:
            continue
        key = cleaned.casefold()
        if key not in seen:
            seen.add(key)
            addresses.append(cleaned)
    return addresses


def _merge_recipients(*groups: list[str]) -> list[str]:
    """Combina listas de destinatários sem duplicatas (case-insensitive)."""
    recipients: list[str] = []
    seen: set[str] = set()
    for group in groups:
        for address in group:
            key = address.casefold()
            if key not in seen:
                seen.add(key)
                recipients.append(address)
    return recipients


def _reference_month(today: date, days: int) -> str:
    """Retorna o mês que concentra a janela pesquisada, no formato `Dezembro/2026`.

    A rotina roda no dia primeiro com notícias do mês anterior. Usar o meio da janela
    mantém o mês correto também se ela for reexecutada alguns dias depois.
    """
    middle = today - timedelta(days=days // 2)
    return f"{MONTHS[middle.month - 1]}/{middle.year}"


def _build_body(
    product: str,
    responsible_name: str,
    signature: str,
    *,
    has_report: bool,
    failed_queries: int,
    total_queries: int,
) -> str:
    """Monta o corpo do e-mail conforme haja ou não notícias e falhas de consulta."""
    cleaned_signature = signature.strip()
    closing = f"Atenciosamente,\n{cleaned_signature}\n" if cleaned_signature else "Atenciosamente,\n"
    if has_report:
        content = (
            f"Segue a apuração mensal de marcas do produto {product},\n"
            f"sob responsabilidade de {responsible_name}, referente ao período analisado.\n\n"
            f'A aba "{NEWS_SHEET}" traz os resultados que citam a marca no título ou no resumo.\n'
            f'A aba "{REVIEW_SHEET}" traz os demais, que podem não ter relação com a marca.\n\n'
            f"Solicitamos que avalie se alguma das notícias identificadas tem relevância para\n"
            f"seu negócio.\n\n"
        )
    else:
        content = (
            f"Na apuração mensal de marcas do produto {product},\n"
            f"sob responsabilidade de {responsible_name},\n"
            f"não foram encontradas notícias no período analisado. Por isso, esta mensagem\n"
            f"não tem planilha anexa.\n\n"
        )
    if failed_queries:
        content += (
            f"Atenção: a pesquisa foi parcial. {failed_queries} de {total_queries} consultas não\n"
            f"puderam ser concluídas, e pode haver notícias não listadas.\n\n"
        )
    return f"Prezados,\n\n{content}{closing}"


def send_report(
    report_path: Path | None,
    product: str,
    responsible_name: str,
    responsible_email: str,
    config: Config,
    *,
    failed_queries: int = 0,
    total_queries: int = 0,
) -> None:
    """Envia o relatório de um produto ao responsável, ou um aviso quando não há notícias."""
    if not config.email_sender or not config.smtp_host or config.smtp_port is None:
        raise ValueError(
            "Configuração SMTP incompleta para envio de e-mail "
            "(verifique EMAIL_SENDER, SMTP_HOST e SMTP_PORT)."
        )

    to_addresses = _parse_addresses(responsible_email)
    if not to_addresses:
        raise ValueError(f"No valid recipient email configured for product: {product}")
    cc_addresses = _parse_addresses(config.email_cc)

    message = EmailMessage()
    month = _reference_month(datetime.now(BRAZIL_TZ).date(), config.days)
    message["Subject"] = f"Pesquisa Reputacional Marcas SBB | {month}"
    message["From"] = config.email_sender
    message["To"] = ", ".join(to_addresses)
    if cc_addresses:
        message["Cc"] = ", ".join(cc_addresses)
    message.set_content(
        _build_body(
            product,
            responsible_name,
            config.email_signature,
            has_report=report_path is not None,
            failed_queries=failed_queries,
            total_queries=total_queries,
        )
    )
    if report_path is not None:
        message.add_attachment(
            report_path.read_bytes(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=report_path.name,
        )

    recipients = _merge_recipients(to_addresses, cc_addresses)
    try:
        with smtplib.SMTP(
            host=config.smtp_host, port=config.smtp_port, timeout=SMTP_TIMEOUT_SECONDS
        ) as smtp:
            refused = smtp.send_message(
                message, from_addr=config.email_sender, to_addrs=recipients
            )
        # O servidor pode aceitar só parte dos destinatários sem gerar exceção.
        if refused:
            raise smtplib.SMTPRecipientsRefused(refused)
    except (smtplib.SMTPException, OSError) as exc:
        LOGGER.error(
            "Falha ao enviar e-mail do produto %s via %s:%d: %s",
            product,
            config.smtp_host,
            config.smtp_port,
            exc,
        )
        raise

    LOGGER.info(
        "E-mail do produto %s enviado para %s (cópia: %s)",
        product,
        ", ".join(to_addresses),
        ", ".join(cc_addresses) if cc_addresses else "nenhuma",
    )
