"""Hand-written rules that take precedence over ``validators_generated.py``.

The generated file is a port of the original VBA macro. Corrections live here so
that regenerating the port does not silently undo them. A rule receives the
normalized input and returns ``None`` (valid) or an error key from ``ERRORS``.

What is checked follows the sources of the project:

* EU countries: the structure in the European Commission's TIN subject sheets
  (February 2021) and country sheets, whichever is newer, plus the check digit
  algorithms published with them. The sheets mostly cover natural persons; entity formats come from the OECD country documents.
* Other countries: the format in the OECD country documents, or another public
  source where the OECD has none. Check digits are not verified, except where the
  OECD document itself describes them (Switzerland).
* AE, BH and MC: the OECD sheets say these issue no TIN. Numbers are accepted on
  purpose, because the national identity number can be used like a TIN there.
"""

from __future__ import annotations

import re
from datetime import date
from typing import Callable, Optional

from pure_python.validators_generated import validate_entry

ERRORS = {
    "format": (
        "Girilen değer bu ülkenin TIN biçimine uymuyor. Beklenen: {format}",
        "The value does not match this country's TIN format. Expected: {format}",
    ),
    "checksum": (
        "Kontrol basamağı uyuşmuyor. Numarada yazım hatası olabilir; kaynağından tekrar kontrol edin.",
        "The check digit does not match. The number may contain a typo; compare it with the source.",
    ),
    "notIssued": (
        "OECD belgelerine göre bu ülke TIN vermiyor; doğrulanacak bir numara yok.",
        "According to the OECD documents this jurisdiction does not issue TINs, so there is no number to validate.",
    ),
    "date": (
        "Numaranın içindeki tarih bölümü geçerli bir tarih değil.",
        "The date part of the number is not a valid date.",
    ),
}

Rule = Callable[[str], Optional[str]]


def _clean(value: str, separators: str = " -.") -> str:
    return "".join(ch for ch in value if ch not in separators).upper()


def _is(pattern: str, value: str) -> bool:
    return re.fullmatch(pattern, value, re.ASCII) is not None


def _dot(number: str, weights) -> int:
    return sum(int(digit) * weight for digit, weight in zip(number, weights))


def _check(ok: bool) -> str | None:
    return None if ok else "checksum"


def _luhn(number: str) -> bool:
    total = 0
    for index, ch in enumerate(reversed(number)):
        digit = int(ch) * (2 if index % 2 else 1)
        total += digit - 9 if digit > 9 else digit
    return total % 10 == 0


def _valid_date(year: int, month: int, day: int) -> bool:
    try:
        date(year, month, day)
    except ValueError:
        return False
    return True


def _ported(country: str, value: str) -> str | None:
    """Run the ported VBA rule and reduce its result to an error key."""
    result = validate_entry(country, value)
    if result["isValid"]:
        return None
    message = result["errorMsg"].lower()
    return "checksum" if "uyuşmuyor" in message or "hesaplanan" in message else "format"


def _al(value: str) -> str | None:
    return None if _is(r"[A-Z0-9]{10}", _clean(value, " ")) else "format"


def _at(value: str) -> str | None:
    number = _clean(value, " -/")
    # 999/9999 is the number without the two-digit tax office code.
    return None if _is(r"\d{7}", number) else _ported("AT", number)


def _be(value: str) -> str | None:
    number = _clean(value, " -./")
    return None if _is(r"[01]\d{9}", number) else _ported("BE", number)


def _bg(value: str) -> str | None:
    # 9 digits: entities. 10 digits: citizens, or foreigners whose numbers "cannot
    # be validated" (EU sheet), so a wrong check digit does not prove anything.
    return None if _is(r"\d{9,10}", _clean(value, " -")) else "format"


def _cy(value: str) -> str | None:
    number = _clean(value, " ")
    if not _is(r"\d{8}[A-Z]", number):
        return "format"
    # Numbers issued since 27 March 2023 start from 60000000. The algorithm of
    # their check letter is not in the EU or OECD documents.
    if number[0] == "6":
        return None
    odd = (1, 0, 5, 7, 9, 13, 15, 17, 19, 21)
    total = sum(int(ch) if index % 2 else odd[int(ch)] for index, ch in enumerate(number[:8]))
    return _check(chr(65 + total % 26) == number[8])


def _cz(value: str) -> str | None:
    number = _clean(value, " /").removeprefix("CZ")
    return None if _is(r"\d{8,10}", number) else "format"


def _ee(value: str) -> str | None:
    number = _clean(value)
    if _is(r"\d{8}", number):
        return None
    return _ported("EE", number) if _is(r"\d+", number) else "format"


def _ge(value: str) -> str | None:
    return None if _is(r"\d{9}|\d{11}", _clean(value, " ")) else "format"


def _hu(value: str) -> str | None:
    number = _clean(value, " -")
    return None if _is(r"\d{11}", number) else _ported("HU", number)


def _ie(value: str) -> str | None:
    number = _clean(value, " ")
    if _is(r"CHY\d{1,5}", number):  # charities
        return None
    if not _is(r"\d{7}[A-W][A-IW]?", number):
        return "format"
    extra = "WABCDEFGHI".index(number[8]) if len(number) == 9 else 0
    total = _dot(number, range(8, 1, -1)) + 9 * extra
    return _check("WABCDEFGHIJKLMNOPQRSTUV"[total % 23] == number[7])


def _is_iceland(value: str) -> str | None:
    number = _clean(value, " -")
    if _is(r"[4-7]\d{9}", number):  # entities: 4 is added to the first digit
        number = str(int(number[0]) - 4) + number[1:]
    return _ported("IS", number)


def _lt(value: str) -> str | None:
    number = _clean(value, " ")
    if not _is(r"\d{9}", number):
        return _ported("LT", number)
    check = _dot(number, range(1, 9)) % 11
    if check == 10:
        check = _dot(number, (3, 4, 5, 6, 7, 8, 9, 1)) % 11 % 10
    return _check(check == int(number[-1]))


_VERHOEFF_D = (
    "0123456789", "1234067895", "2340178956", "3401289567", "4012395678",
    "5987604321", "6598710432", "7659821043", "8765932104", "9876543210",
)
_VERHOEFF_P = (
    "0123456789", "1576283094", "5803796142", "8916043527",
    "9453126870", "4286573901", "2793806415", "7046913258",
)


def _lu(value: str) -> str | None:
    number = _clean(value, " ")
    if _is(r"\d{11}", number):  # entities
        return None
    if not _is(r"\d{13}", number):
        return "format"
    if not _valid_date(int(number[:4]), int(number[4:6]), int(number[6:8])):
        return "date"
    check = 0  # digit 12 is a Luhn digit, digit 13 a Verhoeff digit over digits 1-11
    for index, ch in enumerate(reversed(number[:11] + number[12])):
        check = int(_VERHOEFF_D[check][int(_VERHOEFF_P[index % 8][int(ch)])])
    return _check(_luhn(number[:12]) and check == 0)


def _mt(value: str) -> str | None:
    number = _clean(value, " ")
    if _is(r"\d{3,7}[MGAPLHBZ]", number):  # leading zeros may be omitted
        return None
    return _ported("MT", number) if _is(r"\d{9}", number) else "format"


_RO_COUNTIES = {*range(1, 48), 51, 52, 70, *range(80, 84)}


def _ro(value: str) -> str | None:
    number = _clean(value, " ")
    if _is(r"(RO)?\d{2,10}", number):  # CUI: entities
        digits = number.removeprefix("RO").zfill(10)
        return _check(_dot(digits, (7, 5, 3, 2, 1, 7, 5, 3, 2)) * 10 % 11 % 10 == int(digits[-1]))
    if _is(r"9\d{12}", number):  # NIF: non-resident individuals
        return None
    if not _is(r"[1-8]\d{12}", number):
        return "format"
    # CNP: the first digit gives the century, except for foreign residents (7, 8).
    centuries = {"1": (1900,), "2": (1900,), "3": (1800,), "4": (1800,), "5": (2000,), "6": (2000,)}
    year, month, day = int(number[1:3]), int(number[3:5]), int(number[5:7])
    if not any(_valid_date(century + year, month, day) for century in centuries.get(number[0], (1900, 2000))):
        return "date"
    return None if int(number[7:9]) in _RO_COUNTIES else "format"


def _se(value: str) -> str | None:
    number = _clean(value, " -+")  # the hyphen becomes a plus at the age of 100
    # In organisation numbers the third digit is at least 2, which no month has.
    return None if _is(r"\d{2}[2-9]\d{7}", number) else _ported("SE", number)


def _br(value: str) -> str | None:
    # CPF, or CNPJ whose first 12 characters may be letters since July 2026.
    return None if _is(r"\d{11}|[A-Z0-9]{12}\d{2}", _clean(value, " -./")) else "format"


def _ch(value: str) -> str | None:
    number = _clean(value)
    if _is(r"756\d{10}", number):  # AHV number, EAN-13 check digit
        return _check(_dot(number, (1, 3) * 6 + (1,)) % 10 == 0)
    if _is(r"CHE\d{9}", number):  # UID
        return _check((11 - _dot(number[3:11], (5, 4, 3, 2, 7, 6, 5, 4)) % 11) % 11 == int(number[-1]))
    return "format"


def _de(value: str) -> str | None:
    number = _clean(value, " ")
    if not _is(r"[1-9]\d{10}", number):
        return "format"
    product = 10
    for ch in number[:10]:
        product = ((int(ch) + product) % 10 or 10) * 2 % 11
    return _check((11 - product) % 10 == int(number[-1]))


def _dk(value: str) -> str | None:
    number = _clean(value, " -")
    if _is(r"\d{8}", number):  # CVR/SE
        return None
    if not _is(r"\d{10}", number):
        return "format"
    # CPR numbers issued after 1 October 2007 may fail the old modulus 11 check,
    # so the EU sheet says they cannot be verified. Only the date is certain.
    day, month, year = int(number[:2]), int(number[2:4]), int(number[4:6])
    return None if any(_valid_date(century + year, month, day) for century in (1900, 2000)) else "date"


def _es(value: str) -> str | None:
    number = _clean(value)
    if _is(r"\d{1,8}[A-Z]|[KLMXYZ]\d{7}[A-Z]", number):  # DNI, NIE
        error = _ported("ES", number)
        # Sources disagree on the control letter for K, L and M: both are accepted.
        if error is None or number[0] not in "KLM":
            return error
    if not _is(r"[ABCDEFGHJKLMNPQRSUVW]\d{7}[0-9A-Z]", number):
        return "format"
    # Legal entities (CIF): Luhn digit, written as a digit or as a letter.
    digit = next(d for d in range(10) if _luhn(number[1:8] + str(d)))
    # Sources disagree on which entity types use which form, so both are accepted.
    return _check(number[-1] in (str(digit), "JABCDEFGHI"[digit]))


def _fi(value: str) -> str | None:
    number = _clean(value, " ")
    if _is(r"\d{7}-?\d", number):  # business ID
        return None
    if len(number) == 11:  # century signs added in 2023
        sign = "-" if number[6] in "YXWVU" else "A" if number[6] in "BCDEF" else number[6]
        number = number[:6] + sign + number[7:]
    return _ported("FI", number)


def _fr(value: str) -> str | None:
    number = _clean(value, " ")
    if _is(r"\d{9}", number):  # SIREN
        return None
    if _is(r"[0-3]\d{12}", number):  # SPI
        return _check(int(number[:10]) % 511 == int(number[10:]))
    return "format"


def _im(value: str) -> str | None:
    number = _clean(value, " -")
    return None if _is(r"[HCX]\d{6}(\d{2})?|[A-Z]{2}\d{6}[ABCD]", number) else "format"


_CF_ODD = dict(zip(
    "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ",
    (1, 0, 5, 7, 9, 13, 15, 17, 19, 21, 1, 0, 5, 7, 9, 13, 15, 17, 19, 21,
     2, 4, 18, 20, 11, 3, 6, 8, 12, 14, 16, 10, 22, 25, 24, 23),
))


def _it(value: str) -> str | None:
    number = _clean(value, " ")
    if _is(r"\d{11}", number):  # Partita IVA
        return None
    # Digits are replaced by the letters LMNPQRSTUV when two people share a code.
    digit = "[0-9LMNPQRSTUV]"
    if _is(f"[A-Z]{{6}}{digit}{{2}}[ABCDEHLMPRST]{digit}{{2}}[A-Z]{digit}{{3}}[A-Z]", number):
        total = sum(
            _CF_ODD[ch] if index % 2 == 0 else (int(ch) if ch.isdigit() else ord(ch) - 65)
            for index, ch in enumerate(number[:15])
        )
        return _check(chr(65 + total % 26) == number[-1])
    return "format"


def _digits_only(country: str) -> Rule:
    """The port dropped every non-digit, so 'abc1' was accepted as '1'."""
    def rule(value: str) -> str | None:
        number = _clean(value)
        return _ported(country, number) if _is(r"\d+", number) else "format"
    return rule


def _kw(value: str) -> str | None:
    number = _clean(value)
    if _is(r"\d{6}", number):
        return None
    if not _is(r"[23]\d{11}", number):
        return "format"
    year = (1900 if number[0] == "2" else 2000) + int(number[1:3])
    return None if _valid_date(year, int(number[3:5]), int(number[5:7])) else "date"


def _mx(value: str) -> str | None:
    # RFC names may contain Ñ and &.
    number = _clean(value, " -")
    return _ported("MX", re.sub(r"[Ñ&]", "A", number[:-9]) + number[-9:])


def _pl(value: str) -> str | None:
    number = _clean(value, " -")
    if _is(r"\d{10}", number):  # NIP
        return _check(_dot(number, (6, 5, 7, 2, 3, 4, 5, 6, 7)) % 11 == int(number[-1]))
    if _is(r"\d{11}", number):  # PESEL: the century is encoded in the month
        month = int(number[2:4])
        century = {0: 1900, 1: 2000, 2: 2100, 3: 2200, 4: 1800}[month // 20]
        if not _valid_date(century + int(number[:2]), month % 20, int(number[4:6])):
            return "date"
        return _check(_dot(number, (1, 3, 7, 9, 1, 3, 7, 9, 1, 3, 1)) % 10 == 0)
    return "format"


def _sg(value: str) -> str | None:
    return None if _is(r"[A-Z0-9]{9,10}", _clean(value, " -")) else "format"


def _sk(value: str) -> str | None:
    number = _clean(value, " /")
    if _is(r"\d{10}", number):  # DIC and birth numbers are both divisible by 11
        legacy = int(number[:9]) % 11 == 10 and number[-1] == "0"
        return _check(int(number) % 11 == 0 or legacy)
    return _ported("SK", number)


def _tw(value: str) -> str | None:
    number = _clean(value, " ")
    if _is(r"\d{8}[A-Z]{2}", number):  # birth date + first two letters of the name
        return None if _valid_date(int(number[:4]), int(number[4:6]), int(number[6:8])) else "date"
    if _is(r"\d{6}[A-Z]{2}.*", number):
        return "format"
    return _ported("TW", number)


def _strip(country: str, separators: str) -> Rule:
    return lambda value: _ported(country, _clean(value, separators))


def _free_text(country: str) -> Rule:
    def rule(value: str) -> str | None:
        return _ported(country, value) if any(ch.isalnum() for ch in value) else "format"
    return rule


# Formats below follow the jurisdictions' own TIN sheets on the OECD AEOI portal.
def _also(country: str, *patterns: str, separators: str = " -") -> Rule:
    """The ported rule, plus formats of the OECD sheet that it does not know."""
    def rule(value: str) -> str | None:
        number = _clean(value, separators)
        if any(_is(pattern, number) for pattern in patterns):
            return None
        return _ported(country, value)
    return rule


def _only(pattern: str, separators: str = " -") -> Rule:
    return lambda value: None if _is(pattern, _clean(value, separators)) else "format"


def _gb(value: str) -> str | None:
    # The suffix letter of a National Insurance number is A, B, C or D.
    if _is(r"[A-Z]{2}\d{6}[E-Z]", _clean(value)):
        return "format"
    return _ported("GB", value)


_PANAMA = r"(\d{1,10}|\d{1,2}-NT|\d{0,2}(PE|E|N|AV|PI))-\d{1,4}-\d{1,6}(DV:?\d{2})?"


RULES: dict[str, Rule] = {
    # EU
    "AT": _at, "BE": _be, "BG": _bg, "CY": _cy, "CZ": _cz, "DE": _de, "DK": _dk, "EE": _ee, "ES": _es,
    "FI": _fi, "FR": _fr, "HU": _hu, "IE": _ie, "IT": _it, "LT": _lt, "LU": _lu,
    "LV": _strip("LV", " -"), "MT": _mt, "PL": _pl, "RO": _ro, "SE": _se, "SK": _sk,
    # Others
    "AL": _al, "BR": _br, "CH": _ch, "GE": _ge, "IM": _im, "IS": _is_iceland, "KW": _kw,
    "MX": _mx, "SG": _sg, "TW": _tw,
    "AG": _only(r"\d{6,16}"),
    "GG": _only(r"GY\d{6}|\d{1,6}|\d[A-Z]{1,2}\d{6}[A-Z]?|(CH|NP)\d{1,3}|[A-Z]{2}\d{6}[A-D]|JY\d{6}[A-Z]", " -/"),
    "KN": _only(r"\d{1,16}"),
    "NU": _only(r"(?=.*[A-Z0-9])[A-Z0-9 ./-]{1,16}", ""),  # no published format found
    "PA": _only(_PANAMA, " "),
    "TN": _only(r"\d{7}[A-HJ-NP-TV-Z]([A-Z]{2}\d{3})?", " -/."),
    "VC": _only(r"\d{1,16}"), "WS": _only(r"\d{5,16}"),
    # The OECD sheet of the Bahamas gives no TIN; this is the domestic tax office number.
    "BS": _only(r"\d{9}"),
    # The OECD sheets state that these issue no TIN.
    **{code: lambda value: "notIssued" for code in ("BM", "KY", "MS", "TC", "VG")},
    "AZ": _only(r"\d{9}[12]|[A-Z0-9]{7}"), "BN": _also("BN", r"\d{8}"), "BZ": _only(r"\d{6,7}"),
    "FO": _also("FO", r"V?\d{6}"), "GB": _gb, "GH": _also("GH", r"[A-Z]{3}\d{8,9}[A-Z0-9]"),
    "JE": _also("JE", r"[A-Z]{2}\d{1,5}", r"[A-Z]{2}\d{6}[A-Z]"),
    "LB": _only(r"\d{1,16}"), "LC": _only(r"\d{1,6}"),
    "MY": _also("MY", r"IG\d{9,11}", r"CS\d+0"), "NR": _only(r"\d{9}"),
    "OM": _also("OM", r"(?=\d*[A-Z])(?=[A-Z]*\d)[A-Z0-9]{12}"), "PK": _only(r"\d{7}|\d{13}"),
    "QA": _only(r"5\d{9}|T\d{5}"), "UA": _also("UA", r"(77|88)\d{7}"),
    **{code: _digits_only(code) for code in ("JP", "LI")},
    **{code: _free_text(code) for code in ("LS", "LY", "MG", "SY", "TM", "YE")},
}
