"""Payslip parsers. Importing a module registers its parser (see base.register).

To add a new provider: create parsers/<name>.py, then import it below.
"""

from .base import PARSERS, Item, Payslip, UnknownFormat, parse_pdf, provider_label  # noqa: F401
from . import sdworx, acerta  # noqa: F401  (registration happens on import)
