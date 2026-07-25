#!/usr/bin/env python3
"""
Porsche Sales Sanitizer
=======================
Reads a raw Porsche sales .xlsx and applies the rules from schema.md,
producing a new workbook with sanitized columns inserted immediately
after each source column.

Usage:
    python3 porsche_sanitizer.py <input.xlsx> [output.xlsx]

Default output: Porche_Database_Sanetizado.xlsx
"""

import re
import sys
import calendar
import datetime as dt
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

INVALID = "INVALID"

# --------------------------------------------------------------------------
# Column mapping: source column -> sanitized column name
# --------------------------------------------------------------------------
SANITIZED_MAP = {
    "sale_date":        "SaleDateSanitized",
    "porsche_model":    "PorscheModelSanitized",
    "model_year":       "ModelYearSanitized",
    "sale_price":       "SalesPriceSanitized",
    "vehicle_mileage":  "VehicleMileageSanitized",
    "payment_method":   "PayMethodSanitized",
    "city":             "CitySanitized",
    "state":            "StateSanitized",
    "delivery_status":  "DeliveryStatusSanitized",
}

# ==========================================================================
# Shared helpers
# ==========================================================================

def _s(v):
    """Coerce any cell value to a stripped string."""
    if v is None:
        return ""
    if isinstance(v, (dt.datetime, dt.date)):
        return v.isoformat()
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _title(text):
    """Title case that keeps punctuation intact (St. Louis, O'Brien, Fort-Worth)."""
    def fix(word):
        if not word:
            return word
        # capitalize first alpha char, lowercase the rest
        out, seen = [], False
        for ch in word:
            if ch.isalpha() and not seen:
                out.append(ch.upper())
                seen = True
            else:
                out.append(ch.lower())
        return "".join(out)

    parts = re.split(r"(\s+|-)", text.strip())
    return "".join(fix(p) if not re.fullmatch(r"\s+|-", p) else p for p in parts)


# ==========================================================================
# 1. Dates  ->  YYYY-MM-DD | INVALID
# ==========================================================================

MONTHS = {m.lower(): i for i, m in enumerate(calendar.month_name) if m}
MONTHS.update({m.lower(): i for i, m in enumerate(calendar.month_abbr) if m})
MONTHS["sept"] = 9


def _mk_date(y, m, d):
    """Build ISO date, or INVALID if the calendar date does not exist."""
    try:
        return dt.date(int(y), int(m), int(d)).isoformat()
    except (ValueError, TypeError):
        return INVALID


def _expand_yy(yy):
    """2-digit year -> 4-digit. 00-69 => 2000s, 70-99 => 1900s."""
    yy = int(yy)
    return 2000 + yy if yy <= 69 else 1900 + yy


def sanitize_date(value):
    if isinstance(value, (dt.datetime, dt.date)):
        return value.strftime("%Y-%m-%d")

    raw = _s(value)
    if not raw:
        return INVALID

    txt = re.sub(r"\s+", " ", raw).strip().strip(",.")

    # -- YYYY-MM-DD / YYYY/MM/DD / YYYY.MM.DD -----------------------------
    m = re.fullmatch(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", txt)
    if m:
        return _mk_date(m.group(1), m.group(2), m.group(3))

    # -- MM/DD/YYYY | MM-DD-YYYY ------------------------------------------
    m = re.fullmatch(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})", txt)
    if m:
        return _mk_date(m.group(3), m.group(1), m.group(2))

    # -- MM/DD/YY | MM-DD-YY ----------------------------------------------
    m = re.fullmatch(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{2})", txt)
    if m:
        return _mk_date(_expand_yy(m.group(3)), m.group(1), m.group(2))

    # -- Month DDth, YYYY | Mon DDth YYYY ----------------------------------
    m = re.fullmatch(
        r"([A-Za-z]+)\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})", txt, re.I
    )
    if m:
        mon = MONTHS.get(m.group(1).lower())
        if mon:
            return _mk_date(m.group(3), mon, m.group(2))

    # -- DD Month YYYY -----------------------------------------------------
    m = re.fullmatch(
        r"(\d{1,2})(?:st|nd|rd|th)?\s+([A-Za-z]+)\.?,?\s+(\d{4})", txt, re.I
    )
    if m:
        mon = MONTHS.get(m.group(2).lower())
        if mon:
            return _mk_date(m.group(3), mon, m.group(1))

    return INVALID


# ==========================================================================
# 2. Porsche model  ->  canonical label
# ==========================================================================

CANONICAL_MODELS = [
    "911 Carrera", "911 Carrera S", "911 Carrera GTS", "911 Turbo", "911 Turbo S",
    "911 GT3", "911 GT3 RS", "911 Dakar", "911 Targa 4", "911 Targa 4S",
    "718 Cayman", "718 Cayman S", "718 Cayman GT4 RS",
    "718 Boxster", "718 Boxster GTS", "718 Spyder RS",
    "Cayenne", "Cayenne S", "Cayenne Coupe", "Cayenne E-Hybrid",
    "Cayenne Turbo", "Cayenne Turbo GT",
    "Macan", "Macan S", "Macan T", "Macan GTS", "Macan Electric",
    "Panamera", "Panamera 4", "Panamera 4S", "Panamera Turbo",
    "Panamera Turbo S", "Panamera 4 E-Hybrid",
    "Taycan", "Taycan 4S", "Taycan GTS", "Taycan Turbo", "Taycan Turbo S",
    "Taycan Cross Turismo",
]

# lookup key = lowercase, alphanumerics only
_MODEL_LOOKUP = {re.sub(r"[^a-z0-9]", "", m.lower()): m for m in CANONICAL_MODELS}

# tokens that must keep a fixed casing when a model is unknown
_MODEL_TOKENS = {
    "gt": "GT", "gts": "GTS", "rs": "RS", "gt3": "GT3", "gt4": "GT4",
    "s": "S", "t": "T", "4": "4", "4s": "4S",
    "e-hybrid": "E-Hybrid", "ehybrid": "E-Hybrid",
    "911": "911", "718": "718",
}


def sanitize_model(value):
    raw = _s(value)
    if not raw:
        return INVALID

    key = re.sub(r"[^a-z0-9]", "", raw.lower())
    if key in _MODEL_LOOKUP:
        return _MODEL_LOOKUP[key]

    # unknown model -> title case, preserving known trim tokens
    words = re.split(r"\s+", re.sub(r"[_\-]+(?![Hh]ybrid)", " ", raw).strip())
    out = []
    for w in words:
        out.append(_MODEL_TOKENS.get(w.lower(), _title(w)))
    return " ".join(out)


# ==========================================================================
# 3. Model year  ->  YYYY | INVALID
# ==========================================================================

_ONES = {
    "zero": 0, "one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6,
    "seven": 7, "eight": 8, "nine": 9, "ten": 10, "eleven": 11, "twelve": 12,
    "thirteen": 13, "fourteen": 14, "fifteen": 15, "sixteen": 16,
    "seventeen": 17, "eighteen": 18, "nineteen": 19,
}
_TENS = {
    "twenty": 20, "thirty": 30, "forty": 40, "fifty": 50,
    "sixty": 60, "seventy": 70, "eighty": 80, "ninety": 90,
}

YEAR_MIN, YEAR_MAX = 1990, 2035


def _words_to_year(txt):
    """'twenty twenty four' -> 2024 ; 'two thousand twenty one' -> 2021"""
    words = [w for w in re.split(r"[\s-]+", txt.lower()) if w and w != "and"]

    # form: two thousand [twenty] [one]
    if len(words) >= 2 and words[0] in _ONES and words[1] == "thousand":
        total = _ONES[words[0]] * 1000
        rest = words[2:]
        total += _chunk(rest)
        return total

    # form: <tens> <tens> <ones>  e.g. twenty twenty four
    if words and words[0] in _TENS:
        century = _TENS[words[0]]
        # optional "hundred"
        rest = words[1:]
        if rest and rest[0] == "hundred":
            rest = rest[1:]
        return century * 100 + _chunk(rest)

    return None


def _chunk(words):
    """Sum a small word group like ['twenty','four'] -> 24"""
    total = 0
    for w in words:
        if w in _TENS:
            total += _TENS[w]
        elif w in _ONES:
            total += _ONES[w]
        elif w.isdigit():
            total += int(w)
    return total


def sanitize_year(value):
    raw = _s(value)
    if not raw:
        return INVALID

    year = None

    # plain 4-digit
    m = re.fullmatch(r"(\d{4})(?:\.0)?", raw)
    if m:
        year = int(m.group(1))

    # split forms: 20-24 / 20 24 / 20.24 / 20/24
    if year is None:
        m = re.fullmatch(r"(\d{2})\s*[-/. ]\s*(\d{2})", raw)
        if m:
            year = int(m.group(1) + m.group(2))

    # written out
    if year is None and re.search(r"[A-Za-z]", raw):
        year = _words_to_year(raw)

    # last resort: strip everything non-digit, keep if 4 digits
    if year is None:
        digits = re.sub(r"\D", "", raw)
        if len(digits) == 4:
            year = int(digits)

    if year is None or not (YEAR_MIN <= year <= YEAR_MAX):
        return INVALID
    return str(year)


# ==========================================================================
# 4. Sale price  ->  decimal string with 2 decimals
# ==========================================================================

_SCALES = {"thousand": 1_000, "million": 1_000_000, "hundred": 100}


def _words_to_number(txt):
    """'eighty two thousand' -> 82000 ; 'two hundred thousand' -> 200000"""
    words = [w for w in re.split(r"[\s-]+", txt.lower()) if w and w != "and"]
    total, current = 0, 0
    hit = False
    for w in words:
        if w in _ONES:
            current += _ONES[w]; hit = True
        elif w in _TENS:
            current += _TENS[w]; hit = True
        elif w == "hundred":
            current = (current or 1) * 100; hit = True
        elif w in ("thousand", "million"):
            current = (current or 1) * _SCALES[w]
            total += current
            current = 0
            hit = True
    return (total + current) if hit else None


def _parse_grouped_number(txt):
    """
    Resolve mixed US / European separators.

      '103.750,00' -> 103750.00   (both present, comma last => comma is decimal)
      '153,200.50' -> 153200.50   (both present, dot last   => dot is decimal)
      '119.900'    -> 119900.0    (dot only, 3 digits after => thousands sep)
      '9.5'        -> 9.5         (dot only, !=3 digits     => decimal)
      '127,800'    -> 127800.0    (comma only, 3 digits     => thousands sep)
    """
    txt = txt.strip()
    if not re.fullmatch(r"[\d.,]+", txt):
        return None

    has_dot, has_comma = "." in txt, "," in txt

    if has_dot and has_comma:
        dec = "," if txt.rfind(",") > txt.rfind(".") else "."
        thou = "." if dec == "," else ","
        txt = txt.replace(thou, "").replace(dec, ".")
    elif has_dot or has_comma:
        sep = "." if has_dot else ","
        parts = txt.split(sep)
        tail = parts[-1]
        # repeated separator, or exactly 3 trailing digits => thousands grouping
        if len(parts) > 2 or (len(tail) == 3 and tail.isdigit()):
            txt = txt.replace(sep, "")
        else:
            txt = txt.replace(sep, ".")

    try:
        return float(txt)
    except ValueError:
        return None


def sanitize_price(value):
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f"{float(value):.2f}"

    raw = _s(value)
    if not raw:
        return INVALID

    txt = raw.replace("$", " ")
    txt = re.sub(r"\b(usd|dollars?|us\s*dollars?)\b", " ", txt, flags=re.I)
    txt = re.sub(r"\s+", " ", txt).strip()

    # k / m suffix  ($645k, 188k, 1.2m)
    m = re.fullmatch(r"([\d.,]+)\s*([km])\b", txt, re.I)
    if m:
        base = _parse_grouped_number(m.group(1))
        if base is not None:
            mult = 1_000 if m.group(2).lower() == "k" else 1_000_000
            return f"{base * mult:.2f}"

    # pure numeric with separators
    num = _parse_grouped_number(txt)
    if num is not None:
        return f"{num:.2f}"

    # written out in words
    if re.search(r"[A-Za-z]", txt):
        num = _words_to_number(txt)
        if num:
            return f"{float(num):.2f}"

    # fallback: first number-looking token in the string
    m = re.search(r"[\d.,]+", txt)
    if m:
        num = _parse_grouped_number(m.group(0))
        if num is not None:
            return f"{num:.2f}"

    return INVALID


# ==========================================================================
# 5. Vehicle mileage  ->  integer miles
# ==========================================================================

KM_TO_MILES = 0.621371
_ZERO_WORDS = {"new", "new car", "brand new", "zero", "zero miles", "0", "none"}


def sanitize_mileage(value):
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return str(int(round(float(value))))

    raw = _s(value)
    if not raw:
        return INVALID

    txt = re.sub(r"\s+", " ", raw.strip().lower()).strip(" .:")

    if txt in _ZERO_WORDS:
        return "0"

    # is this explicitly kilometers?
    is_km = bool(re.search(r"\b(km|kms|kilometers?|kilometres?)\b", txt))

    # strip unit / label noise
    cleaned = re.sub(
        r"\b(km|kms|kilometers?|kilometres?|miles?|mi|mileage|odometer)\b\.?",
        " ", txt,
    )
    cleaned = cleaned.replace(":", " ").strip()

    num = _parse_grouped_number(cleaned) if cleaned else None

    # fall back to a bare digit run glued to a unit (e.g. '41,000mi')
    if num is None:
        m = re.search(r"[\d.,]+", cleaned or txt)
        if m:
            num = _parse_grouped_number(m.group(0))

    # written out in words ('twelve thousand miles')
    if num is None and re.search(r"[a-z]", cleaned):
        w = _words_to_number(cleaned)
        if w is not None:
            num = float(w)

    if num is None:
        return INVALID

    if is_km:
        num = num * KM_TO_MILES

    return str(int(round(num)))


# ==========================================================================
# 6. Payment method  ->  controlled label
# ==========================================================================

PAYMENT_LABELS = [
    "Credit Card", "Debit Card", "Bank Transfer", "Wire Transfer",
    "Financing", "Lease", "Cash", "ACH Payment", "Crypto Payment",
]

# ordered: first matching rule wins
_PAYMENT_RULES = [
    (r"\bach\b",                                   "ACH Payment"),
    (r"crypto|bitcoin|btc|eth\b",                  "Crypto Payment"),
    (r"credit",                                    "Credit Card"),
    (r"debit",                                     "Debit Card"),
    (r"wire",                                      "Wire Transfer"),   # incl. 'bank wire'
    (r"bank\s*transfer|banktransfer",              "Bank Transfer"),
    (r"financ|loan",                               "Financing"),
    (r"leas",                                      "Lease"),
    (r"cash",                                      "Cash"),
]


def sanitize_payment(value):
    raw = _s(value)
    if not raw:
        return INVALID

    # normalise separators: CreditCard -> Credit Card, bank_transfer -> bank transfer
    txt = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", raw)
    txt = re.sub(r"[_\-]+", " ", txt)
    txt = re.sub(r"\s+", " ", txt).strip().lower()

    for pattern, label in _PAYMENT_RULES:
        if re.search(pattern, txt):
            return label

    return _title(txt)  # unknown -> title case


# ==========================================================================
# 7. City  ->  title case
# ==========================================================================

_CITY_SMALL = {"of", "de", "la", "las", "los", "el", "des", "du", "upon", "on"}


def sanitize_city(value):
    raw = _s(value)
    if not raw:
        return INVALID

    txt = re.sub(r"\s+", " ", raw.strip())
    parts = re.split(r"(\s+|-)", txt)

    out = []
    for i, p in enumerate(parts):
        if re.fullmatch(r"\s+|-", p):
            out.append(p)
            continue
        low = p.lower().strip(".")
        # keep small connector words lowercase unless first token
        if i > 0 and low in _CITY_SMALL:
            out.append(p.lower())
        else:
            out.append(_title(p))
    return "".join(out)


# ==========================================================================
# 8. State  ->  USPS 2-letter code | INVALID
# ==========================================================================

STATES = {
    "alabama": "AL", "alaska": "AK", "arizona": "AZ", "arkansas": "AR",
    "california": "CA", "colorado": "CO", "connecticut": "CT", "delaware": "DE",
    "florida": "FL", "georgia": "GA", "hawaii": "HI", "idaho": "ID",
    "illinois": "IL", "indiana": "IN", "iowa": "IA", "kansas": "KS",
    "kentucky": "KY", "louisiana": "LA", "maine": "ME", "maryland": "MD",
    "massachusetts": "MA", "michigan": "MI", "minnesota": "MN",
    "mississippi": "MS", "missouri": "MO", "montana": "MT", "nebraska": "NE",
    "nevada": "NV", "new hampshire": "NH", "new jersey": "NJ",
    "new mexico": "NM", "new york": "NY", "north carolina": "NC",
    "north dakota": "ND", "ohio": "OH", "oklahoma": "OK", "oregon": "OR",
    "pennsylvania": "PA", "rhode island": "RI", "south carolina": "SC",
    "south dakota": "SD", "tennessee": "TN", "texas": "TX", "utah": "UT",
    "vermont": "VT", "virginia": "VA", "washington": "WA",
    "west virginia": "WV", "wisconsin": "WI", "wyoming": "WY",
    "district of columbia": "DC", "washington dc": "DC", "washington d.c.": "DC",
    "puerto rico": "PR",
}
_VALID_CODES = set(STATES.values())


def sanitize_state(value):
    raw = _s(value)
    if not raw:
        return INVALID

    txt = re.sub(r"[^a-z\s.]", " ", raw.lower())
    txt = txt.replace(".", " ")
    txt = re.sub(r"\s+", " ", txt).strip()

    if txt in STATES:
        return STATES[txt]

    code = txt.replace(" ", "").upper()
    if len(code) == 2 and code in _VALID_CODES:
        return code

    return INVALID


# ==========================================================================
# 9. Delivery status  ->  controlled label
# ==========================================================================

DELIVERY_LABELS = [
    "Delivered", "Pending", "In Transit", "Cancelled", "Awaiting Delivery",
    "Awaiting Pickup", "Pending Approval", "Pending Review", "Shipped",
    "Awaiting Review",
]

# ordered: more specific multi-word labels first
_DELIVERY_RULES = [
    (r"awaiting\s*delivery",                        "Awaiting Delivery"),
    (r"awaiting\s*pick\s*up|awaiting\s*pickup",     "Awaiting Pickup"),
    (r"awaiting\s*review",                          "Awaiting Review"),
    (r"pending\s*approval",                         "Pending Approval"),
    (r"pending\s*review",                           "Pending Review"),
    (r"in\s*transit|intransit",                     "In Transit"),
    (r"deliverd|delivered|deliverred|delivred",     "Delivered"),
    (r"cancell?ed|canceled|cancelled",              "Cancelled"),
    (r"shipp?ed",                                   "Shipped"),
    (r"pending",                                    "Pending"),
]


def sanitize_delivery(value):
    raw = _s(value)
    if not raw:
        return INVALID

    txt = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", raw)
    txt = re.sub(r"[_\-]+", " ", txt)
    txt = re.sub(r"[^A-Za-z\s]", " ", txt)      # drop !!! . etc.
    txt = re.sub(r"\s+", " ", txt).strip().lower()

    for pattern, label in _DELIVERY_RULES:
        if re.search(pattern, txt):
            return label

    return _title(txt) if txt else INVALID


# ==========================================================================
# Dispatch table
# ==========================================================================

SANITIZERS = {
    "sale_date":       sanitize_date,
    "porsche_model":   sanitize_model,
    "model_year":      sanitize_year,
    "sale_price":      sanitize_price,
    "vehicle_mileage": sanitize_mileage,
    "payment_method":  sanitize_payment,
    "city":            sanitize_city,
    "state":           sanitize_state,
    "delivery_status": sanitize_delivery,
}


# ==========================================================================
# Workbook processing
# ==========================================================================

def process(in_path, out_path):
    wb_in = openpyxl.load_workbook(in_path, data_only=True)
    ws_in = wb_in.active

    rows = list(ws_in.iter_rows(values_only=True))
    if not rows:
        raise SystemExit("Empty worksheet.")

    header = [_s(h) for h in rows[0]]
    data = rows[1:]

    # ---- build the output header: each source col followed by its sanitized col
    out_header, plan = [], []
    for idx, col in enumerate(header):
        out_header.append(col)
        plan.append(("orig", idx))
        if col in SANITIZED_MAP:
            out_header.append(SANITIZED_MAP[col])
            plan.append(("san", idx, col))

    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = "Sanitized"
    ws_out.append(out_header)

    invalid_counts = {v: 0 for v in SANITIZED_MAP.values()}

    for row in data:
        if all(c is None or _s(c) == "" for c in row):
            continue
        out_row = []
        for item in plan:
            if item[0] == "orig":
                v = row[item[1]]
                out_row.append(v.strftime("%Y-%m-%d")
                               if isinstance(v, (dt.datetime, dt.date)) else v)
            else:
                _, idx, col = item
                val = SANITIZERS[col](row[idx])
                if val == INVALID:
                    invalid_counts[SANITIZED_MAP[col]] += 1
                out_row.append(val)
        ws_out.append(out_row)

    # ---- formatting -----------------------------------------------------
    hdr_font = Font(bold=True, color="FFFFFF")
    fill_orig = PatternFill("solid", fgColor="404040")
    fill_san = PatternFill("solid", fgColor="1F6F3D")
    fill_invalid = PatternFill("solid", fgColor="FFC7CE")
    font_invalid = Font(color="9C0006")

    san_cols = set()
    for c, name in enumerate(out_header, start=1):
        cell = ws_out.cell(row=1, column=c)
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        if name in invalid_counts:
            cell.fill = fill_san
            san_cols.add(c)
        else:
            cell.fill = fill_orig
        ws_out.column_dimensions[get_column_letter(c)].width = max(14, len(name) + 3)

    for r in range(2, ws_out.max_row + 1):
        for c in san_cols:
            cell = ws_out.cell(row=r, column=c)
            if cell.value == INVALID:
                cell.fill = fill_invalid
                cell.font = font_invalid

    ws_out.freeze_panes = "A2"
    ws_out.auto_filter.ref = ws_out.dimensions

    wb_out.save(out_path)
    return ws_out.max_row - 1, out_header, invalid_counts


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        raise SystemExit(1)

    in_path = Path(sys.argv[1])
    out_path = Path(sys.argv[2]) if len(sys.argv) > 2 else \
        in_path.parent / "Porche_Database_Sanetizado.xlsx"

    n, header, invalid = process(in_path, out_path)

    print(f"OK  {n} rows -> {out_path}")
    print(f"    {len(header)} columns")
    bad = {k: v for k, v in invalid.items() if v}
    if bad:
        print("    INVALID counts:")
        for k, v in bad.items():
            print(f"      {k}: {v}")
    else:
        print("    No INVALID values.")


if __name__ == "__main__":
    main()
