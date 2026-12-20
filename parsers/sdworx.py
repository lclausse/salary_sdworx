"""SD Worx payslips ("Décompte salarial", French version).

Page 1 lists  code | description | days | hours | amount  for each line,
followed by totals (montant brut / imposable / salaire net).
"""

import re

from .base import Item, Payslip, find_date, norm, parse_date, register


def _to_float(text):
    return float(text.replace(".", "").replace(",", "."))


@register
class SDWorx:
    name = "sdworx"
    label = "SD Worx"

    def detect(self, text):
        t = norm(text)
        return "sdworx" in t and "periode du" in t

    def parse(self, doc, path):
        page = doc[0]                       # page 2 only holds employer cost / day details

        # --- rebuild the lines of text (one list of spans per block) -------------
        lines = []
        for block in page.get_text("dict")["blocks"]:
            if block["type"] != 0:
                continue
            spans = []
            for line in block["lines"]:
                if line["dir"] == (1, 0):   # horizontal text only
                    spans.extend(span["text"] for span in line["spans"])
            lines.append(spans)

        text = page.get_text()
        m = re.search(r"P.riode du (\d\d/\d\d/\d{4})", text)
        period = parse_date(m.group(1)).replace(day=1)

        head = norm(text[:300])
        kind = "supplementary" if "complementaire" in head else "regular"
        employer = text.split("\n", 1)[0].strip()

        slip = Payslip(
            provider=self.name,
            period=period,
            kind=kind,
            issued=find_date(r"date de (?:calcul|valeur):\s*(\d\d/\d\d/\d{4})", text),
            employer=employer,
        )

        # --- keep the lines whose last span is an amount -------------------------
        section = "gross"
        for spans in lines:
            try:
                amount = _to_float(spans[-1])
            except (ValueError, IndexError):
                continue
            if "montant brut" in spans:
                slip.gross = amount
                section = "after"
            elif "imposable" in spans:
                slip.taxable = amount
            elif "salaire net" in spans:
                slip.net = amount
            elif len(spans[0]) == 4 and len(spans) >= 2:
                slip.items.append(Item(spans[0], spans[1], amount, section))
        return slip
