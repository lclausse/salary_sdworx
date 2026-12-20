"""Common names for payslip lines of different providers.

SD Worx and Acerta use their own codes and wording for the same Belgian payroll
concepts ("2500 cotisation de sécurité sociale (onss)" = "9000 ONSS travailleur").
Every line is mapped to one category below. Amounts are signed the same way in both
formats (earnings > 0, deductions < 0), so the categories add up to the net salary.

Matching order: 1) exact (provider, code)   2) keywords in the label   3) "other".
To teach the tool a new code, add it to CODES; unknown codes of a new provider are
usually caught by KEYWORDS already.
"""

from parsers.base import norm

# key -> label shown in the chart, in display order
CATEGORIES = {
    "salary":              "Salary (base, leave, public holidays)",
    "overtime":            "Overtime",
    "on_call":             "On-call & standby",
    "bonus":               "Bonuses (year-end, sector)",
    "holiday_pay":         "Holiday pay (simple & double)",
    "benefits_in_kind":    "Benefits in kind (ATN)",
    "in_kind_adjustment":  "Benefits in kind, reversed on net",
    "onss":                "Social security (ONSS 13.07%)",
    "special_ss":          "Special social security contribution",
    "withholding_tax":     "Withholding tax (précompte professionnel)",
    "expenses":            "Allowances & expense reimbursements",
    "meal_vouchers":       "Meal vouchers (employee share)",
    "net_recovery":        "Net carried over / recovered (not in net salary)",
    "other":               "Other",
}

# Lines that repeat or explain an amount already counted elsewhere: not a category.
INFO = {
    ("acerta", "700"),    # salaire fixe             (monthly pay, repeated by 100)
    ("acerta", "780"),    # base à temps plein       (same amount again)
    ("acerta", "7138"),   # heures suppl. (summary of the 138 lines)
}

CODES = {
    # --- SD Worx ---------------------------------------------------------------
    "salary": [("sdworx", c) for c in
               ("1010", "1012", "1017", "1260", "1283", "1350", "1420")],
    "overtime": [("sdworx", c) for c in ("1470", "1471", "1560", "1561")],
    "on_call": [("sdworx", c) for c in ("1700", "1701", "1702")],
    "holiday_pay": [("sdworx", c) for c in
                    ("1730", "1910", "1920", "2020", "2021", "2022", "2023",
                     "2300", "2320", "2330", "2390")],
    "bonus": [("sdworx", c) for c in ("1980", "19A0")],
    "benefits_in_kind": [("sdworx", c) for c in
                         ("1600", "1621", "1622", "1629", "2648", "3090")],
    "onss": [("sdworx", c) for c in ("2500", "2540", "2580")],
    "special_ss": [("sdworx", "3650")],
    "withholding_tax": [("sdworx", c) for c in
                        ("3500", "3510", "3511", "3570", "3700", "3950")],
    "expenses": [("sdworx", c) for c in ("3020", "3070", "3101", "31D0")],
    "meal_vouchers": [("sdworx", "3970")],
    "net_recovery": [("sdworx", c) for c in ("3810", "3811")],
    "other": [("sdworx", c) for c in ("1955", "2403", "3908")],
}

# --- Acerta ------------------------------------------------------------------
# (100 = "prestations ordinaires": the monthly pay; 2388 = flat deduction for leave)
CODES["salary"] +=[("acerta", c) for c in ("100", "220", "230", "2203", "2388")]
CODES["overtime"] += [("acerta", "138")]
CODES["holiday_pay"] += [("acerta", c) for c in
                         ("238", "2386", "330", "334", "338", "3391", "3392", "3393")]
CODES["bonus"] += [("acerta", c) for c in ("290", "2167")]
CODES["benefits_in_kind"] += [("acerta", c) for c in ("2805", "2811", "2812", "2813")]
CODES["onss"] += [("acerta", c) for c in ("9000", "9040")]
CODES["special_ss"] += [("acerta", c) for c in ("9100", "9102")]
CODES["withholding_tax"] += [("acerta", c) for c in ("9200", "9210", "9380")]
CODES["expenses"] += [("acerta", c) for c in ("4492", "4807", "4841")]
CODES["meal_vouchers"] += [("acerta", "591")]
CODES["net_recovery"] += [("acerta", c) for c in ("549", "9950")]

_BY_CODE = {pair: cat for cat, pairs in CODES.items() for pair in pairs}

# Fallback for codes not listed above (a new provider, a new allowance...)
KEYWORDS = [
    ("net_recovery",     ("salaire net negatif", "retenues diverses")),
    ("meal_vouchers",    ("cheques-repas", "cheques repas")),
    ("special_ss",       ("cotis.spec", "cotisation speciale")),
    ("onss",             ("onss",)),
    ("withholding_tax",  ("precompte", " pp ", "pp sur")),
    ("holiday_pay",      ("pecule", "pec.", "p c.vac")),
    ("bonus",            ("prime", "gratification", "13eme")),
    ("overtime",         ("heures supp", "hs a", "hs 1", "surtravail")),
    ("on_call",          ("garde", "permanence", "astreinte")),
    ("benefits_in_kind", ("atn", "avantage")),
    ("expenses",         ("frais", "indemnite", "remb")),
    ("salary",           ("salaire", "prestation", "travaille", "ferie", "conge", "vacances")),
]


def categorize(provider, item):
    """Category key of an Item, or None for information-only lines."""
    if (provider, item.code) in INFO:
        return None

    label = norm(item.label)
    if label.startswith("en nature"):               # Acerta "EN NATURE / ADAPTATION NET"
        return "in_kind_adjustment"

    cat = _BY_CODE.get((provider, item.code))
    if cat is None:
        padded = f" {label} "
        cat = next((c for c, words in KEYWORDS if any(w in padded for w in words)), "other")

    # the same ATN code is printed twice: in the gross part, then reversed below the gross
    if cat == "benefits_in_kind" and item.section != "gross":
        return "in_kind_adjustment"
    return cat
