"""Language packs: the words the plugin uses to recognise order emails and quoted replies in each language.

Supported now: English (en) and Latvian (lv). Choose them with the "Email languages" setting, the
OUTLOOK_MCP_LANGUAGES environment variable ("en,lv") or "languages" in config.json. Claude itself talks to the user
in any language; this only affects which emails are found.

To add a language, add an entry below (keywords are matched case-insensitively as substrings, so a stem such as
"pasūt" also matches pasūtījums, pasūtījuma, pasūtīt) and a test in tests/test_languages.py.
"""

from __future__ import annotations

from dataclasses import dataclass, field


@dataclass(frozen=True)
class Language:
    name: str
    keywords: list[str]
    # "-----Original Message-----" style lines that start quoted history
    reply_markers: list[str] = field(default_factory=list)
    # Header labels of a quoted message: "From:" and the labels that follow it ("Sent:", "To:" ...)
    from_labels: list[str] = field(default_factory=list)
    header_labels: list[str] = field(default_factory=list)


LANGUAGES: dict[str, Language] = {
    "en": Language(
        name="English",
        keywords=["order", "purchase", "P.O.", "invoice", "quotation", "delivery", "shipment"],
        reply_markers=["Original Message", "Forwarded message"],
        from_labels=["From"],
        header_labels=["Sent", "Date", "To"],
    ),
    "lv": Language(
        name="Latviešu (Latvian)",
        keywords=["pasūt", "rēķin", "piegād", "piedāvāj"],  # order, invoice, delivery, offer / quotation
        reply_markers=["Sākotnējais ziņojums", "Pārsūtīts ziņojums"],
        from_labels=["No"],
        header_labels=["Nosūtīts", "Datums", "Kam"],
    ),
}

DEFAULT_LANGUAGES = ["en", "lv"]

# Quoted-reply headers of some other Outlook languages: only used to trim quoted history from bodies.
EXTRA_FROM_LABELS = ["Von", "De", "Od"]
EXTRA_HEADER_LABELS = ["Gesendet", "Envoyé", "Wysłane"]


def parse_languages(value) -> tuple[list[str], list[str]]:
    """'en, LV' or ['en','lv'] -> (known codes in order, unknown codes)."""
    items = value.split(",") if isinstance(value, str) else list(value or [])
    known, unknown = [], []
    for item in items:
        code = str(item).strip().lower()
        if not code:
            continue
        if code in LANGUAGES:
            if code not in known:
                known.append(code)
        else:
            unknown.append(code)
    return known, unknown


def keywords_for(codes: list[str]) -> list[str]:
    out: list[str] = []
    for c in codes:
        for k in LANGUAGES[c].keywords:
            if k not in out:
                out.append(k)
    return out


def supported() -> dict[str, str]:
    return {code: lang.name for code, lang in LANGUAGES.items()}
