"""Testes unitários para a estratégia de avaliação modular de notícias."""

import pytest

from pesquisa_reputacional.evaluator import BrandMentionEvaluator
from pesquisa_reputacional.model import NewsRecord


def _record(
    *,
    brand: str = "CASAS BAHIA",
    suffix: str = "fraude",
    title: str | None = None,
    summary: str | None = None,
    status: str = "success",
) -> NewsRecord:
    return NewsRecord.model_validate({
        "brand": brand,
        "suffix": suffix,
        "title": title,
        "summary": summary,
        "status": status,
    })


def test_evaluator_marks_high_relevance_when_brand_in_title_or_summary() -> None:
    records = [
        _record(title="Notícia sobre Casas Bahia no varejo", summary="Texto"),
        _record(title="Varejo em foco", summary="Decisão judicial envolve a CASAS BAHIA."),
    ]

    evaluated = BrandMentionEvaluator().evaluate(records)

    assert [r.relevance for r in evaluated] == ["alta", "alta"]
    assert all(r.review_note == "Marca mencionada no título ou resumo" for r in evaluated)


def test_evaluator_handles_accents_and_case_insensitively() -> None:
    record = _record(brand="SAO PAULO", title="São Paulo recebe investigação", summary="")

    evaluated = BrandMentionEvaluator().evaluate([record])

    assert evaluated[0].relevance == "alta"


def test_evaluator_uses_word_boundaries_for_short_brands() -> None:
    record = _record(brand="OI", title="Hoje foi um bom dia", summary="Nenhuma menção")

    evaluated = BrandMentionEvaluator().evaluate([record])

    assert evaluated[0].relevance == "revisar"


def test_evaluator_marks_revisar_without_discarding_and_sorts_high_first() -> None:
    records = [
        _record(title=None, summary=None, status="no_results"),
        _record(title="Matéria sobre outra empresa", summary="Sem menção direta"),
        _record(title="Casas Bahia responde processo", summary="Detalhes"),
    ]

    evaluated = BrandMentionEvaluator().evaluate(records)

    assert [r.relevance for r in evaluated] == ["alta", "revisar", None]
    assert evaluated[1].review_note == "Marca não identificada no título nem no resumo"
    assert evaluated[2].status == "no_results"


@pytest.mark.parametrize(
    ("brand", "title", "expected"),
    [
        ("AMERICANAS", "Trump ameaça retirar tropas norte-americanas da Coreia", "revisar"),
        ("AMERICANAS", "Relatório sobre as eleições americanas", "revisar"),
        ("AMERICANAS", "Eleições americanas afetam ações da Americanas", "alta"),
        ("AMERICANAS", "Americanas (AMER3) renegocia dívida", "alta"),
        ("AMERICANAS", "AMERICANAS FECHA ACORDO", "alta"),
        ("IFOOD", "Entregadores processam o iFood", "alta"),
        ("99", "Motoristas da 99 protestam", "alta"),
        ("COCA-COLA", "Coca Cola é investigada", "alta"),
        ("CASAS BAHIA", "Casas à venda na Bahia", "revisar"),
    ],
)
def test_evaluator_requires_brand_as_proper_name(
    brand: str, title: str, expected: str
) -> None:
    evaluated = BrandMentionEvaluator().evaluate([_record(brand=brand, title=title)])

    assert evaluated[0].relevance == expected
