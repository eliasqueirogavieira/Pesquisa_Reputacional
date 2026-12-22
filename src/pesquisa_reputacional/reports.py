"""Geração de planilhas Excel para os relatórios por produto."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .config import BRAZIL_TZ
from .model import NewsRecord

REPORT_COLUMNS: tuple[str, ...] = tuple(
    field.alias or name for name, field in NewsRecord.model_fields.items()
)
NEWS_SHEET = "Notícias"
REVIEW_SHEET = "Revisar"


def needs_review(record: NewsRecord) -> bool:
    """Indica se a notícia vai para a aba de revisão, por não citar a marca."""
    return record.relevance == "revisar"


def _unique_destination(output_dir: Path, safe_product: str, timestamp: str) -> Path:
    """Gera um caminho único para evitar sobrescrever relatórios no mesmo segundo."""
    base_name = f"pesquisa_bing_{safe_product}_{timestamp}"
    candidate = output_dir / f"{base_name}.xlsx"
    counter = 1
    while candidate.exists():
        candidate = output_dir / f"{base_name}_{counter}.xlsx"
        counter += 1
    return candidate


def _autofit_columns(worksheet: Worksheet) -> None:
    """Ajusta a largura de cada coluna com base no conteúdo, respeitando limites legíveis."""
    for col_idx, column_cells in enumerate(worksheet.iter_cols(), start=1):
        max_len = 0
        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            max_len = max(max_len, len(value))
        width = min(max(max_len + 2, 10), 60)
        worksheet.column_dimensions[get_column_letter(col_idx)].width = width


def _fill_sheet(worksheet: Worksheet, records: list[NewsRecord]) -> None:
    """Escreve o cabeçalho e os registros em uma aba, com filtro e larguras ajustadas."""
    worksheet.append(list(REPORT_COLUMNS))
    header_font = Font(bold=True)
    for cell in worksheet[1]:
        cell.font = header_font

    for record in records:
        dumped = record.model_dump(by_alias=True)
        worksheet.append([dumped.get(column) for column in REPORT_COLUMNS])

    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    _autofit_columns(worksheet)


def save_product_results(
    records: list[NewsRecord], output_dir: Path, product: str
) -> Path:
    """Salva o relatório de um produto em Excel, separando o que cita a marca do restante."""
    output_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now(BRAZIL_TZ).strftime("%Y%m%d_%H%M%S")
    safe_product = "".join(
        character if character.isalnum() or character in "-_" else "_"
        for character in product
    ).strip("_") or "produto"
    destination = _unique_destination(output_dir, safe_product, timestamp)

    workbook = Workbook()
    news_sheet = workbook.active
    news_sheet.title = NEWS_SHEET
    _fill_sheet(news_sheet, [record for record in records if not needs_review(record)])
    _fill_sheet(
        workbook.create_sheet(REVIEW_SHEET),
        [record for record in records if needs_review(record)],
    )

    workbook.save(destination)
    return destination
