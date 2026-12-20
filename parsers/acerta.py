"""Acerta payslips ("Bon de paie", downloaded from Doccle).

The table "code | libellé | montant" has fixed columns, so the lines are rebuilt
from the position of each word. Deductions are printed with a separate "-" token
just left of the amount. The table can continue on a second page.
"""

import re

from .base import Item, Payslip, find_date, norm, register

NUMBER = re.compile(r"^-?\d+(?:\.\d{3})*,\d{2}$")   # exactly 2 decimals = an amount
ROW_TOLERANCE = 3                                    # points: words closer than this share a row
LABEL_MAX_X = 540                                    # right of this: watermark ("Loonbon"), not text


def _to_float(text):
    return float(text.replace(".", "").replace(",", "."))


def _rows(page):
    """Group the words of a page into rows [(x0, x1, text), ...] sorted top to bottom."""
    words = sorted(page.get_text("words"), key=lambda w: (w[1] + w[3]) / 2)
    rows, last_y = [], None
    for x0, y0, x1, y1, text, *_ in words:
        y = (y0 + y1) / 2
        if last_y is None or y - last_y > ROW_TOLERANCE:
            rows.append([])
        rows[-1].append((x0, x1, text))
        last_y = y
    return [sorted(r) for r in rows]


def _is_header(row):
    return {"montant", "code"} <= {norm(w[2]) for w in row}


@register
class Acerta:
    name = "acerta"
    label = "Acerta"

    def detect(self, text):
        return norm(text[:200]).startswith("bon de paie")

    def parse(self, doc, path):
        text = doc[0].get_text()
        t = norm(text)

        period = find_date(r"periode\s*:\s*(\d\d/\d\d/\d{4})", text).replace(day=1)

        # employer = line after the "0518692 0000316 001" style identifier
        employer = ""
        lines = [l.strip() for l in text.splitlines()]
        for i, l in enumerate(lines):
            if re.fullmatch(r"\d{7} \d{7} \d{3}", l) and i + 1 < len(lines):
                employer = lines[i + 1]
                break

        slip = Payslip(
            provider=self.name,
            period=period,
            kind="supplementary" if "supplementaire" in t[:80] else "regular",
            issued=find_date(r"etabli le\s*:\s*(\d\d/\d\d/\d{4})", text),
            employer=employer,
            employment_start=find_date(r"date d'entree\s*:\s*(\d\d/\d\d/\d{4})", text),
        )

        section = "gross"
        started = False
        for page in doc:
            for row in _rows(page):
                if _is_header(row):
                    if not started:               # first page: remember the column positions
                        amount_x1 = next(w[1] for w in row if norm(w[2]) == "montant")
                        code_x0, code_x1 = next((w[0], w[1]) for w in row if norm(w[2]) == "code")
                        started = True
                    continue
                if not started:
                    continue
                if norm(row[0][2]).startswith("paiement"):    # end of the table
                    return slip

                amounts = [w for w in row if NUMBER.match(w[2]) and abs(w[1] - amount_x1) < 6]
                if not amounts:
                    continue
                x0, _, raw = amounts[0]
                amount = _to_float(raw)
                if any(w[2] == "-" and w[1] < x0 and w[0] > amount_x1 - 80 for w in row):
                    amount = -abs(amount)

                code = next((w[2] for w in row
                             if code_x0 - 10 <= w[0] and w[1] <= code_x1 + 4
                             and re.fullmatch(r"\d{3,4}|\*{4}", w[2])), None)
                label = " ".join(w[2] for w in row
                                 if code_x1 + 3 < w[0] < LABEL_MAX_X and w[2] != "-")

                if code == "****":                    # total lines
                    key = norm(label)
                    if key == "total brut":
                        slip.gross = amount
                        section = "after"
                    elif key == "total imposable":
                        slip.taxable = amount
                    elif key == "total net":
                        slip.net = amount
                        section = "post_net"        # e.g. recovery of a negative net
                elif code is None:                     # e.g. "EN NATURE / ADAPTATION NET"
                    slip.items.append(Item("-", label, amount, section))
                else:
                    slip.items.append(Item(code, label, amount, section))
        if not started:
            raise ValueError("table header not found")
        return slip
