"""Fluxo da aplicação para pesquisa reputacional no Bing News."""

from __future__ import annotations

import logging
import smtplib
import tempfile
import time
import unicodedata
from collections.abc import Iterator
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from tqdm.auto import tqdm

from .config import BRAZIL_TZ, Config, ConfigError, load_config
from .email import _merge_recipients, _parse_addresses, send_report
from .engines.bing import BingNewsClient
from .evaluator import BrandMentionEvaluator, RecordEvaluator
from .model import NewsRecord
from .reports import needs_review, save_product_results

LOGGER = logging.getLogger(__name__)

MARCA_COLUMN = "MARCA"
PRODUTO_COLUMN = "PRODUTO"
RESPONSIBLE_COLUMN = "RESPONSAVEL"
EMAIL_COLUMN = "EMAIL"
# Cabeçalhos aceitos para cada coluna, já no formato de `_normalize_header`.
COLUMN_ALIASES: dict[str, tuple[str, ...]] = {
    MARCA_COLUMN: ("MARCA", "MARCALOJA", "LOJA"),
    PRODUTO_COLUMN: ("PRODUTO",),
    RESPONSIBLE_COLUMN: ("RESPONSAVEL", "NOMEDORESPONSAVEL", "NOMERESPONSAVEL"),
    EMAIL_COLUMN: ("EMAIL", "EMAILDORESPONSAVEL", "EMAILRESPONSAVEL"),
}
FAILED_STATUSES = frozenset({"error", "blocked"})
REPUTATION_TERMS = (
    "acusada",
    "corrupção",
    "denuncia",
    "investigada",
    "condenada",
    "assédio",
    "fraude",
    "Recuperação Judicial",
)


def _normalize_brand(brand: str) -> str:
    """Normaliza o nome da marca removendo separadores, aspas e espaços extras."""
    cleaned = brand.replace(",", " ").replace(";", " ").replace('"', " ")
    return " ".join(cleaned.split())


def _normalize_header(value: object) -> str:
    """Reduz um cabeçalho a letras e números maiúsculos sem acento (`E-mail` -> `EMAIL`)."""
    decomposed = unicodedata.normalize("NFKD", "" if value is None else str(value))
    return "".join(char for char in decomposed if char.isalnum()).upper()


def _find_column(headers: list[str], column: str) -> int | None:
    """Localiza a posição de uma coluna por qualquer um dos seus nomes aceitos."""
    for alias in COLUMN_ALIASES[column]:
        if alias in headers:
            return headers.index(alias)
    return None


def _read_workbook_rows(
    path: Path, required_columns: tuple[str, ...], not_found_label: str, missing_msg: str
) -> list[dict[str, Any]]:
    """Lê as linhas de uma planilha Excel validando a presença das colunas obrigatórias."""
    if not path.is_file():
        raise FileNotFoundError(f"{not_found_label}: {path}")

    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        rows_iter = sheet.iter_rows(values_only=True)
        header_row = next(rows_iter, None)
        headers = [_normalize_header(col) for col in (header_row or ())]
        indices: dict[str, int] = {}
        missing: list[str] = []
        for column in required_columns:
            index = _find_column(headers, column)
            if index is None:
                missing.append(column)
            else:
                indices[column] = index
        if missing:
            raise ValueError(f"{missing_msg}: {', '.join(missing)}")

        records: list[dict[str, Any]] = []
        for row in rows_iter:
            records.append({
                column: row[idx] if idx < len(row) else None
                for column, idx in indices.items()
            })
        return records
    finally:
        workbook.close()


def read_brand_products(path: Path) -> dict[str, list[str]]:
    """Lê as marcas e seus produtos separados por vírgula na planilha de entrada."""
    rows = _read_workbook_rows(
        path,
        (MARCA_COLUMN, PRODUTO_COLUMN),
        "Input workbook not found",
        "The workbook must contain columns",
    )
    result: dict[str, list[str]] = {}
    for row in rows:
        brand_value = row[MARCA_COLUMN]
        products_value = row[PRODUTO_COLUMN]
        if brand_value is None or products_value is None:
            continue
        brand = " ".join(str(brand_value).split()).upper()
        products = [
            " ".join(product.split()).upper()
            for product in str(products_value).replace(";", ",").split(",")
            if product.strip()
        ]
        if not _normalize_brand(brand) or not products:
            continue
        result.setdefault(brand, [])
        result[brand].extend(product for product in products if product not in result[brand])
    return result


def read_responsibles(path: Path) -> dict[str, tuple[str, str]]:
    """Lê a planilha de responsáveis, reunindo todos os contatos de um mesmo produto."""
    rows = _read_workbook_rows(
        path,
        (PRODUTO_COLUMN, RESPONSIBLE_COLUMN, EMAIL_COLUMN),
        "Responsible workbook not found",
        "The responsible workbook must contain columns",
    )
    contacts: dict[str, tuple[list[str], list[str]]] = {}
    for row in rows:
        product = row[PRODUTO_COLUMN]
        name = row[RESPONSIBLE_COLUMN]
        email = row[EMAIL_COLUMN]
        if product is None or name is None or email is None:
            continue
        normalized_product = " ".join(str(product).split()).upper()
        normalized_name = " ".join(str(name).split())
        normalized_email = str(email).strip()
        if not normalized_product or not normalized_name or not normalized_email:
            continue
        names, emails = contacts.setdefault(normalized_product, ([], []))
        if normalized_name.casefold() not in {name.casefold() for name in names}:
            names.append(normalized_name)
        emails[:] = _merge_recipients(emails, _parse_addresses(normalized_email))
    return {
        product: (", ".join(names), "; ".join(emails))
        for product, (names, emails) in contacts.items()
        if emails
    }


def make_queries(brands: list[str]) -> list[tuple[str, str, str]]:
    """Cria uma consulta para cada marca e termo fixo de reputação."""
    return [
        (brand, term, f'"{_normalize_brand(brand)}" "{term}"')
        for brand in brands
        for term in REPUTATION_TERMS
    ]


def collect(
    queries: list[tuple[str, str, str]], client: BingNewsClient
) -> list[NewsRecord]:
    """Executa as consultas em sequência e adiciona os metadados da coleta."""
    records: list[NewsRecord] = []
    with tqdm(total=len(queries), desc="Consultas", unit="consulta") as progress:
        for brand, term, query in queries:
            collected_at = datetime.now(BRAZIL_TZ).isoformat()
            for article in client.search(query):
                if article.status in FAILED_STATUSES:
                    LOGGER.error(
                        "Falha na consulta %s (%s): %s", query, article.status, article.error
                    )
                records.append(
                    article.model_copy(update={
                        "source": client.source_name,
                        "brand": brand,
                        "suffix": term,
                        "query": query,
                        "collected_at": collected_at,
                    })
                )
            progress.update(1)
    return sorted(
        records,
        key=lambda row: (
            str(row.brand).casefold(),
            str(row.suffix).casefold(),
            str(row.title or ""),
        ),
    )


def _setup_logging(log_dir: Path) -> Path:
    """Registra os eventos na tela e em um arquivo próprio da execução."""
    log_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now(BRAZIL_TZ).strftime("%Y%m%d_%H%M%S")
    log_path = log_dir / f"pesquisa_{timestamp}.log"
    # force=True substitui os handlers que o Jupyter ou uma execução anterior no mesmo
    # kernel tenham deixado; sem isso, o arquivo de log não seria criado.
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        handlers=[
            logging.StreamHandler(),
            logging.FileHandler(log_path, encoding="utf-8"),
        ],
        force=True,
    )
    # Uma linha por requisição HTTP esconderia os eventos relevantes.
    logging.getLogger("httpx2").setLevel(logging.WARNING)
    return log_path


def _create_client(config: Config) -> BingNewsClient:
    """Cria o único cliente suportado para o Bing News."""
    return BingNewsClient(
        limit=config.result_limit,
        days=config.days,
        delay=config.delay_seconds,
        timeout=config.timeout_seconds,
        retries=config.retries,
        proxy=config.news_proxy,
    )


@contextmanager
def _report_dir(config: Config) -> Iterator[Path]:
    """Fornece a pasta das planilhas: temporária nos envios, permanente sem e-mail."""
    if not config.email_enabled:
        yield config.output_dir
        return
    try:
        with tempfile.TemporaryDirectory(prefix="pesquisa_reputacional_") as temp_dir:
            yield Path(temp_dir)
    finally:
        LOGGER.info("Arquivos temporários eliminados.")


def main(
    config: Config | None = None,
    evaluator: RecordEvaluator | None = None,
) -> None:
    """Executa o fluxo completo, registrando em log o início, o término e os erros."""
    if config is None:
        try:
            config = load_config()
        except ConfigError as exc:
            _setup_logging(Path("logs"))
            LOGGER.error("Erro de configuração:\n%s", exc)
            raise SystemExit(f"Erro de configuração:\n{exc}") from None

    log_path = _setup_logging(config.log_dir)
    LOGGER.info("Início da execução. Log: %s", log_path)
    started = time.monotonic()
    outcome = "com falha"
    try:
        _run(config, evaluator or BrandMentionEvaluator())
        outcome = "com sucesso"
    except Exception:
        LOGGER.exception("A execução foi encerrada por erro.")
        raise
    finally:
        LOGGER.info(
            "Término da execução %s em %.0f segundo(s).", outcome, time.monotonic() - started
        )


def _brands_by_product(brand_products: dict[str, list[str]]) -> dict[str, set[str]]:
    """Inverte o mapa de marcas para obter as marcas de cada produto."""
    result: dict[str, set[str]] = {}
    for brand, products in brand_products.items():
        for product in products:
            result.setdefault(product, set()).add(brand)
    return result


def _merge_repeated_news(records: list[NewsRecord]) -> list[NewsRecord]:
    """Mantém uma linha por marca e notícia, reunindo os termos e consultas que a acharam."""
    merged: dict[tuple[str | None, str | None], NewsRecord] = {}
    # O resumo varia entre consultas; prevalece a versão em que a marca foi citada.
    for record in sorted(records, key=needs_review):
        key = (record.brand, record.link)
        previous = merged.get(key)
        if previous is None:
            merged[key] = record
        else:
            merged[key] = previous.model_copy(update={
                "suffix": f"{previous.suffix}, {record.suffix}",
                "query": f"{previous.query} | {record.query}",
            })
    return list(merged.values())


def _run(config: Config, evaluator: RecordEvaluator) -> None:
    """Pesquisa as marcas, gera uma planilha por produto e envia aos responsáveis.

    Problemas restritos a um produto não impedem os demais: são acumulados e geram uma
    única exceção ao final, para que o job apareça como falho.
    """
    if not config.email_enabled:
        LOGGER.warning(
            "Envio de e-mail desativado (EMAIL_ENABLED=false). "
            "Os relatórios serão apenas salvos localmente."
        )
    product_brands = _brands_by_product(read_brand_products(config.input_path))
    if not product_brands:
        raise ValueError(f"Nenhuma marca válida encontrada em: {config.input_path}")
    responsibles = read_responsibles(config.responsible_path)

    problems: list[str] = []
    for product in sorted(product_brands.keys() - responsibles.keys()):
        LOGGER.error("Produto %s sem responsável cadastrado; não será processado.", product)
        problems.append(f"{product}: sem responsável cadastrado")
        del product_brands[product]

    queries = make_queries(sorted(set().union(*product_brands.values())))
    with _create_client(config) as client:
        records = evaluator.evaluate(collect(queries, client))
        LOGGER.info(
            "%d notícia(s) em outros idiomas desconsiderada(s).", len(client.foreign_links)
        )

    news_count = 0
    reports_saved = 0
    emails_sent = 0
    with _report_dir(config) as report_dir:
        # Todas as planilhas são geradas antes do primeiro envio.
        deliveries: list[tuple[str, Path | None, int, int]] = []
        for product, brands in sorted(product_brands.items()):
            total_queries = len(brands) * len(REPUTATION_TERMS)
            product_records = [record for record in records if record.brand in brands]
            failed_queries = sum(
                record.status in FAILED_STATUSES for record in product_records
            )
            if failed_queries == total_queries:
                LOGGER.error(
                    "Todas as %d consultas do produto %s falharam; nada será enviado.",
                    total_queries,
                    product,
                )
                problems.append(f"{product}: todas as consultas falharam")
                continue
            if failed_queries:
                LOGGER.warning(
                    "Pesquisa parcial do produto %s: %d de %d consultas falharam.",
                    product,
                    failed_queries,
                    total_queries,
                )

            news = _merge_repeated_news([
                record.model_copy(update={"product": product})
                for record in product_records
                if record.status == "success"
            ])
            report_path: Path | None = None
            if news:
                report_path = save_product_results(news, report_dir, product)
                news_count += len(news)
                reports_saved += 1
                LOGGER.info(
                    "Relatório do produto %s com %d notícia(s), sendo %d para revisar: %s",
                    product,
                    len(news),
                    sum(map(needs_review, news)),
                    report_path,
                )
            else:
                LOGGER.info("Nenhuma notícia encontrada para o produto %s.", product)
            deliveries.append((product, report_path, failed_queries, total_queries))

        for product, report_path, failed_queries, total_queries in deliveries:
            if not config.email_enabled:
                continue
            responsible_name, responsible_email = responsibles[product]
            try:
                send_report(
                    report_path,
                    product,
                    responsible_name,
                    responsible_email,
                    config,
                    failed_queries=failed_queries,
                    total_queries=total_queries,
                )
                emails_sent += 1
            except (smtplib.SMTPException, OSError, ValueError) as exc:
                problems.append(f"{product}: {exc}")
                LOGGER.error(
                    "Falha no envio do produto %s (%s); prosseguindo com os demais.",
                    product,
                    exc,
                )

    LOGGER.info(
        "Resumo: %d consulta(s), %d notícia(s), %d relatório(s) gerado(s), "
        "%d e-mail(s) enviado(s), %d problema(s).",
        len(queries),
        news_count,
        reports_saved,
        emails_sent,
        len(problems),
    )
    if problems:
        raise RuntimeError("Execução com falha em produto(s): " + "; ".join(problems))
