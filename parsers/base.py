"""Common data structures and the parser registry.

A parser is a class with:
    name      short id, used in file names and chart keys  (e.g. "acerta")
    label     human readable name for the legend           (e.g. "Acerta")
    detect(text)  -> bool    True if this parser understands the PDF (text = page 1)
    parse(doc, path) -> Payslip

To support a new payroll provider: copy an existing parser, change detect()
and parse(), decorate the class with @register and import the module in
parsers/__init__.py. Nothing else has to change.
"""

import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Optional


@dataclass
class Item:
    code: str      # provider code, e.g. "1010" or "9000"
    label: str     # description printed on the payslip
    amount: float  # signed effect on the pay: earnings > 0, deductions < 0 (both providers)
    section: str = "gross"   # "gross" = before the gross total, "after" = below it, "post_net" = below the net


@dataclass
class Payslip:
    provider: str                       # parser.name
    period: date                        # first day of the work month
    kind: str = "regular"               # "regular" | "supplementary"
    issued: Optional[date] = None       # date the payslip was calculated
    employer: str = ""
    employment_start: Optional[date] = None   # only when printed on the payslip
    gross: Optional[float] = None
    taxable: Optional[float] = None
    net: Optional[float] = None
    items: list = field(default_factory=list)   # list[Item]
    source: Optional[Path] = None

    def fingerprint(self):
        """Same content = same payslip, whatever the file name or PDF bytes (re-downloads)."""
        return (self.provider, self.period, self.kind, self.issued, self.gross,
                self.taxable, self.net, tuple((i.code, i.label, i.amount) for i in self.items))


class UnknownFormat(Exception):
    """No registered parser recognises this PDF."""


PARSERS = []


def register(cls):
    PARSERS.append(cls())
    return cls


def norm(text):
    """Lower case, no accents: makes label matching robust ('Période' == 'periode')."""
    text = unicodedata.normalize("NFKD", text)
    return "".join(c for c in text if not unicodedata.combining(c)).lower()


def parse_date(text):
    d, m, y = text.split("/")
    return date(int(y), int(m), int(d))


def find_date(pattern, text):
    """First dd/mm/yyyy captured by regex `pattern` (searched in accent-free lower text)."""
    m = re.search(pattern, norm(text))
    return parse_date(m.group(1)) if m else None


def parse_pdf(path, doc=None):
    """Open a PDF, pick the parser that recognises it and return a Payslip."""
    import pymupdf

    own = doc is None
    doc = doc or pymupdf.open(path)
    try:
        text = doc[0].get_text()
        for parser in PARSERS:
            if parser.detect(text):
                payslip = parser.parse(doc, Path(path))
                payslip.source = Path(path)
                return payslip
        raise UnknownFormat(f"{Path(path).name}: no parser recognises this document")
    finally:
        if own:
            doc.close()


def provider_label(name):
    for p in PARSERS:
        if p.name == name:
            return p.label
    return name
