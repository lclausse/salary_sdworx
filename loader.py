"""Read every payslip PDF of a folder and build one table: rows = series, columns = months.

Series keys
    gross, taxable, net      totals with the same meaning for every provider
                             (net = net salary, without carry-over/recovery of an earlier negative net)
    cat:<category>           lines of all providers merged under one name (see categories.py)
    <provider>:<code>        a raw payslip line, e.g. "sdworx:2500" or "acerta:9000"
    perdiem, spent, net_mission, net_total   only with the optional perdiems.xlsx
"""

from collections import Counter
from dataclasses import dataclass
from pathlib import Path

import pandas as pd

from categories import CATEGORIES, categorize
from parsers import UnknownFormat, parse_pdf, provider_label

TOTALS = {
    "gross": "Gross total",
    "taxable": "Taxable total",
    "net": "Net salary",
}


def find_pdfs(folder):
    return sorted(p for p in Path(folder).rglob("*.pdf") if p.is_file())


def read_payslips(folder, verbose=True):
    """Parse all PDFs below `folder`. Unreadable files and identical payslips are skipped."""
    payslips, seen = [], {}
    for path in find_pdfs(folder):
        try:
            slip = parse_pdf(path)
        except UnknownFormat:
            if verbose:
                print(f"  unknown format -> skipped: {path.name}")
            continue
        except Exception as error:               # a broken PDF must not block the others
            if verbose:
                print(f"  error ({error}) -> skipped: {path.name}")
            continue
        key = slip.fingerprint()
        if key in seen:
            if verbose:
                print(f"  same payslip as {seen[key].name} -> skipped: {path.name}")
            continue
        seen[key] = path
        payslips.append(slip)
    return payslips


def net_salary(slip):
    """Printed net, minus carry-over/recovery lines that are inside it (they only move money
    between months: e.g. 'retenues diverses' re-claiming a net that was already paid)."""
    if slip.net is None:
        return None
    recovery = sum(i.amount for i in slip.items
                   if categorize(slip.provider, i) == "net_recovery" and i.section != "post_net")
    return slip.net - recovery


def build_table(payslips):
    """Return (table, labels). Payslips of the same month are summed, whatever the provider."""
    records, labels, names = [], {}, {}
    for p in payslips:
        month = pd.Timestamp(p.period)
        for key, value in (("gross", p.gross), ("taxable", p.taxable), ("net", net_salary(p))):
            if value is not None:
                records.append((key, month, value))
        for item in p.items:
            raw = f"{p.provider}:{item.code}"
            records.append((raw, month, item.amount))
            names.setdefault(raw, Counter())[item.label] += 1
            cat = categorize(p.provider, item)
            if cat:
                records.append((f"cat:{cat}", month, item.amount))

    for raw, counter in names.items():
        provider, code = raw.split(":", 1)
        labels[raw] = f"[{provider_label(provider)}] {code} {counter.most_common(1)[0][0]}"

    long = pd.DataFrame(records, columns=["key", "month", "amount"])
    table = long.pivot_table(index="key", columns="month", values="amount",
                             aggfunc="sum", fill_value=0.0).sort_index(axis=1)
    labels.update(TOTALS)
    labels.update({f"cat:{k}": v for k, v in CATEGORIES.items()})
    return table.round(2), labels


@dataclass
class Employer:
    name: str
    provider: str
    first: pd.Timestamp       # first / last work month with a payslip
    last: pd.Timestamp
    start: object = None      # exact entry date when printed on the payslip
    payslips: int = 0


def employers(payslips):
    """Employers in chronological order, from the name printed on the payslips."""
    found = {}
    for p in payslips:
        name = p.employer or provider_label(p.provider)
        month = pd.Timestamp(p.period)
        e = found.get(name)
        if e is None:
            found[name] = Employer(name, p.provider, month, month, p.employment_start, 1)
        else:
            e.first, e.last = min(e.first, month), max(e.last, month)
            e.start = e.start or p.employment_start
            e.payslips += 1
    return sorted(found.values(), key=lambda e: e.first)


def line_mapping(payslips):
    """Rows (category label, provider, code, description) to show how lines were merged."""
    seen = {}
    for p in payslips:
        for item in p.items:
            cat = categorize(p.provider, item)
            seen.setdefault((cat, p.provider, item.code), item.label)
    order = list(CATEGORIES)
    rows = [(CATEGORIES.get(c, "(information only, not counted)"), provider_label(prov), code, label)
            for (c, prov, code), label in seen.items()]
    rows.sort(key=lambda r: (order.index(next((k for k, v in CATEGORIES.items() if v == r[0]), "other"))
                             if r[0] in CATEGORIES.values() else 99, r[1], r[2]))
    return rows


def add_perdiems(table, labels, path):
    """Add the mission per diems / expenses of an optional Excel file (columns: Date, Perdiem total, Spent)."""
    path = Path(path)
    if not path.exists():
        print("  No perdiems.xlsx found -> payslips only.")
        return table, labels

    sheet = pd.read_excel(path, usecols=lambda c: c in ("Date", "Perdiem total", "Spent"))
    sheet["Date"] = pd.to_datetime(sheet["Date"], errors="coerce")
    sheet = sheet.dropna(subset=["Date"])
    sheet["month"] = sheet["Date"].dt.to_period("M").dt.to_timestamp()
    monthly = sheet.groupby("month")[["Perdiem total", "Spent"]].sum()

    extra = pd.DataFrame({"perdiem": monthly["Perdiem total"],
                          "spent": -monthly["Spent"]}).T
    table = pd.concat([table, extra]).fillna(0.0)
    table = table.reindex(sorted(table.columns), axis=1)

    net = table.loc["net"] if "net" in table.index else 0.0
    table.loc["net_mission"] = table.loc["perdiem"] + table.loc["spent"]
    table.loc["net_total"] = net + table.loc["net_mission"]

    labels.update({
        "perdiem": "Mission perdiem",
        "spent": "Mission spent",
        "net_mission": "Net mission",
        "net_total": "Net with mission",
    })
    return table, labels


def ordered_options(table, labels, mode="categories"):
    """(label, key) pairs for the dropdown. mode: 'categories' or 'raw' (payslip lines)."""
    totals = [k for k in ("net_total", "net", "gross", "taxable", "net_mission", "perdiem", "spent")
              if k in table.index]
    if mode == "totals":
        keys = totals
    elif mode == "categories":
        keys = [f"cat:{k}" for k in CATEGORIES if f"cat:{k}" in table.index]
    else:
        keys = sorted(k for k in table.index if ":" in k and not k.startswith("cat:"))
    return [(labels.get(k, k), k) for k in keys]
