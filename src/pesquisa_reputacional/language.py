"""Identificação de notícias em outros idiomas.

O Bing trata `setlang` e `cc` apenas como preferência e devolve notícias estrangeiras. A
identificação compara palavras muito frequentes em cada idioma e dispensa dependências.
"""

from __future__ import annotations

import re

_WORD_PATTERN = re.compile(r"[^\W\d_]+", re.UNICODE)

# Palavras comuns a mais de um idioma constam em todos eles, para não favorecer nenhum.
_PORTUGUESE = frozenset(
    "a o as os de um uma uns umas do da dos das no na nos nas ao aos à às pelo pela pelos pelas "
    "em com não é são foi foram ser será está estão tem têm seu sua seus suas ele ela eles elas "
    "você mais mas também até já ou e que se por para como quando após sobre entre sem diz veja "
    "isso isto esse essa este esta muito há enquanto".split()
)
_OTHERS = {
    "espanhol": frozenset(
        "a el la los las de un una unos unas del al en con y e o es son fue fueron ser será "
        "está están ha han su sus lo le les él ella ellos usted más pero también hasta ya que se por para "
        "como cuando tras sobre entre sin dice eso esto ese esa este esta muy hay no".split()
    ),
    "francês": frozenset(
        "le la les de un une des du au aux en dans avec et ou est sont été être a ont son sa ses "
        "leur leurs il elle ils elles vous nous plus mais aussi que qui se par pour comme après "
        "sur entre sans ce cette ces très pas ne l d".split()
    ),
    "italiano": frozenset(
        "a il lo la i gli le un uno una del della dei delle degli al alla nel nella dal dalla di da "
        "in con e è sono stato essere ha hanno suo sua che si per come dopo su tra senza non più "
        "ma anche questo questa molto l".split()
    ),
    "inglês": frozenset(
        "the a an of in on at to for with and or is are was were be been has have his her its "
        "their he she they you more but also that this from by as after about between without "
        "not how what who will".split()
    ),
}


def is_foreign(text: str) -> bool:
    """Indica se o texto está claramente em outro idioma.

    Na dúvida a notícia é mantida: perder uma notícia em português é pior do que deixar
    passar uma estrangeira.
    """
    words = [word.casefold() for word in _WORD_PATTERN.findall(text)]
    portuguese = sum(word in _PORTUGUESE for word in words)
    return any(
        sum(word in vocabulary for word in words) > portuguese
        for vocabulary in _OTHERS.values()
    )
