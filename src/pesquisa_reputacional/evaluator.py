"""Estratégias modulares de avaliação e triagem dos registros coletados."""

from __future__ import annotations

import re
import unicodedata
from typing import Protocol

from .model import NewsRecord

_NON_ALNUM_PATTERN = re.compile(r"[^\w\s]", re.UNICODE)


class RecordEvaluator(Protocol):
    """Contrato Strategy para avaliar e ordenar registros sem descartar auditoria."""

    def evaluate(self, records: list[NewsRecord]) -> list[NewsRecord]:
        """Avalia os registros coletados e retorna a lista classificada e ordenada."""


def _words(value: str) -> list[str]:
    """Separa o texto em palavras sem acentos nem pontuação, preservando a caixa."""
    decomposed = unicodedata.normalize("NFKD", value)
    without_accents = "".join(
        char for char in decomposed if not unicodedata.combining(char)
    )
    return _NON_ALNUM_PATTERN.sub(" ", without_accents).split()


def _mentions_brand(brand: str, text: str) -> bool:
    """Indica se o texto cita a marca como nome próprio.

    Trechos só em minúsculas não contam: distinguem a marca "Americanas" do adjetivo em
    "eleições americanas" ou "tropas norte-americanas".
    """
    brand_words = [word.casefold() for word in _words(brand)]
    if not brand_words:
        return False
    text_words = _words(text)
    size = len(brand_words)
    for start in range(len(text_words) - size + 1):
        candidate = text_words[start : start + size]
        if [word.casefold() for word in candidate] == brand_words and any(
            char.isupper() or char.isdigit() for char in "".join(candidate)
        ):
            return True
    return False


def _relevance_rank(record: NewsRecord) -> int:
    """Define a ordem de prioridade: alta primeiro, revisar depois e auditoria por último."""
    if record.relevance == "alta":
        return 0
    if record.relevance == "revisar":
        return 1
    return 2


class BrandMentionEvaluator:
    """Avaliador padrão que sinaliza se a marca aparece no título ou no resumo."""

    def evaluate(self, records: list[NewsRecord]) -> list[NewsRecord]:
        """Classifica registros bem-sucedidos sem descartar notícias ou falhas."""
        evaluated: list[NewsRecord] = []
        for record in records:
            if record.status != "success":
                evaluated.append(record)
                continue

            brand = record.brand or ""
            if _mentions_brand(brand, record.title or "") or _mentions_brand(
                brand, record.summary or ""
            ):
                evaluated.append(
                    record.model_copy(update={
                        "relevance": "alta",
                        "review_note": "Marca mencionada no título ou resumo",
                    })
                )
            else:
                evaluated.append(
                    record.model_copy(update={
                        "relevance": "revisar",
                        "review_note": "Marca não identificada no título nem no resumo",
                    })
                )

        return sorted(
            evaluated,
            key=lambda row: (
                _relevance_rank(row),
                (row.brand or "").casefold(),
                (row.suffix or "").casefold(),
                row.title or "",
            ),
        )
