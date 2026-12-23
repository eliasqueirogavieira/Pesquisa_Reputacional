"""Testes da identificação de notícias em outros idiomas."""

import pytest

from pesquisa_reputacional.language import is_foreign


@pytest.mark.parametrize(
    "text",
    [
        "El precio del cordero en los supermercados, de Mercadona a Carrefour",
        "Blizzard y su redención chapuza | Los cambios de la discordia",
        "Warner Bros pidió a la Corte Suprema rechazar demanda",
        "Asics élargit son ciblage publicitaire grâce à l’analyse des vidéos",
        "Due sentenze favorevoli, ma ancora nessuna carrozzina: si rivolge alla Asl",
        "The company was accused of fraud by the regulator",
    ],
)
def test_foreign_news_is_identified(text: str) -> None:
    assert is_foreign(text)


@pytest.mark.parametrize(
    "text",
    [
        "Cade abre investigação contra iFood por suspeita de venda casada",
        "CEO da Azul prevê passagens mais caras e descarta renegociar dívidas",
        # Nomes estrangeiros não tornam a notícia estrangeira.
        "Attack on Titan ganhará filme live-action com diretor de Jurassic World",
        "Rúben Boanova protagoniza momento de chorar a rir no Big Brother All Stars, "
        "enquanto canta música de natal",
        # Português de Portugal.
        "Onda de ciberataques na Bélgica chega a supermercado Carrefour e banco Argenta",
        # Sem palavras suficientes para decidir, a notícia é mantida.
        "Carrefour Argentina",
        "",
    ],
)
def test_portuguese_or_uncertain_news_is_kept(text: str) -> None:
    assert not is_foreign(text)
