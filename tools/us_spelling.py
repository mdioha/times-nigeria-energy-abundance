"""American spelling for the text that the build scripts write into workbooks (labels, notes, descriptions).

Codes and formulas are left alone, and official names (such as the Nigerian Gas Flare Commercialisation Programme)
keep their published spelling.
"""
import re

WORDS = {
    "petrol": "gasoline", "fertiliser": "fertilizer", "fertilisers": "fertilizers", "tonne": "metric ton", "tonnes": "metric tons",
    "litre": "liter", "litres": "liters", "utilisation": "utilization", "programme": "program", "programmes": "programs",
    "centre": "center", "centres": "centers", "colour": "color", "colours": "colors", "levelised": "levelized",
    "modelled": "modeled", "modelling": "modeling", "metre": "meter", "metres": "meters", "analysed": "analyzed",
    "licence": "license", "commercialisation": "commercialization", "fuelled": "fueled", "labelled": "labeled",
    "organisation": "organization", "optimisation": "optimization", "optimised": "optimized", "harmonised": "harmonized",
    "behaviour": "behavior", "kilometre": "kilometer", "kilometres": "kilometers", "whilst": "while",
}
KEEP = ["Nigerian Gas Flare Commercialisation Programme", "Gas Flare Commercialisation Programme"]
RX = re.compile(r"\b(" + "|".join(sorted(WORDS, key=len, reverse=True)) + r")\b", re.I)


def us(text):
    """Return text in American spelling, official names in KEEP unchanged."""
    if not isinstance(text, str) or text.startswith("="):
        return text
    held = {}
    for i, k in enumerate(KEEP):
        if k in text:
            held[f"\x00{i}\x00"] = k
            text = text.replace(k, f"\x00{i}\x00")
    def sub(m):
        w = m.group(0); r = WORDS[w.lower()]
        if w.isupper() and len(w) > 1: return r.upper()
        return r[0].upper() + r[1:] if w[0].isupper() else r
    text = RX.sub(sub, text)
    for k, v in held.items():
        text = text.replace(k, v)
    return text


MONTHS = "January|February|March|April|May|June|July|August|September|October|November|December"
ABBR = "Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec"


def us_dates(text):
    """Day-month dates written month first: 13 December 2025 -> December 13, 2025; 1 to 19 June 2026 -> June 1 to 19, 2026."""
    text = re.sub(rf"\b(\d{{1,2}}) to (\d{{1,2}}) ({MONTHS}|{ABBR}) (\d{{4}})\b", r"\3 \1 to \2, \4", text)
    text = re.sub(rf"\b(\d{{1,2}}) and (\d{{1,2}}) ({MONTHS}|{ABBR}) (\d{{4}})\b", r"\3 \1 and \2, \4", text)
    text = re.sub(rf"\b(\d{{1,2}})-(\d{{1,2}}) ({MONTHS}|{ABBR}) (\d{{4}})\b", r"\3 \1-\2, \4", text)
    return re.sub(rf"\b(\d{{1,2}}) ({MONTHS}|{ABBR}) (\d{{4}})\b", r"\2 \1, \3", text)


def us_money(text):
    """Dollar amounts and units written with $ (display text only; the model's currency code MUSD24 lives in the model workbooks)."""
    text = re.sub(r"\bMUSD24\b", "$ million (2024)", text)
    text = re.sub(r"\bMUSD\b", "$ million", text)
    text = re.sub(r"\bUSD((?:19|20)\d\d)/", r"$ (\1)/", text)
    text = re.sub(r"\bUSD ((?:19|20)\d\d)(?=[:,;)]|$)", r"$ of \1", text)
    text = re.sub(r"\bUSD ((?:19|20)\d\d)(?= per\b)", r"$ (\1)", text)      # "USD 2024 per t-yr" -> "$ (2024) per t-yr", not "$2024"
    text = re.sub(r"\bUSD (?=\d)", "$", text)
    text = re.sub(r"\bUSD(?=/)", "$", text)
    text = re.sub(r"\bUSD\b", "$", text)
    return text


def normalize(wb, skip_sheets=(), money=False):
    """Apply us() and us_dates() (and us_money() if money) to every text cell of an openpyxl workbook."""
    for ws in wb.worksheets:
        if ws.title in skip_sheets:
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and not c.value.startswith("="):
                    v = us_dates(us(c.value))
                    if money:
                        v = us_money(v)
                    else:      # model workbooks: MUSD24 is the model's currency code and stays; a bare USD in a note becomes $
                        v = re.sub(r"\bUSD\b", "$", v)
                    if v != c.value:
                        c.value = v
