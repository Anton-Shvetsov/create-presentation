"""Language-dependent words of a deck: footer labels, the speech file, speaking rate.

Pick a language with ``Deck(lang="ru")``. Any label can be overridden per deck
(``Deck(labels={...})``) or per theme (``[labels]`` table). Unknown languages fall back
to English words with the given language tag on the text runs.
"""

LABELS = {
    "en": {
        "tag": "en-US",                    # language of the text runs (spell check, hyphenation)
        "source": "Source",
        "sources": "Sources",
        "references": "References",
        "notes_sources": "Sources",
        "script": "Speaker script",
        "estimate": "{words} words. Estimated spoken time: {minutes:.1f} minutes at {wpm} "
                    "words per minute, plus pauses.",
        "thanks": "Thank you!",
        "wpm": 115,
    },
    "ru": {
        "tag": "ru-RU",
        "source": "Источник",
        "sources": "Источники",
        "references": "Литература",
        "notes_sources": "Источники",
        "script": "Текст выступления",
        "estimate": "{words} слов. Примерное время: {minutes:.1f} мин при {wpm} словах "
                    "в минуту, плюс паузы.",
        "thanks": "Спасибо за внимание!",
        "wpm": 100,
    },
}


def labels(lang, *overrides):
    base = LABELS.get(lang.split("-")[0].lower())
    out = dict(base or LABELS["en"])
    if base is None:
        out["tag"] = lang
    for o in overrides:
        out.update(o or {})
    return out
