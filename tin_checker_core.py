from __future__ import annotations

import json
import logging
import re
import sys
from pathlib import Path
from typing import Iterable

from pure_python.formats import FORMAT_EN, FORMAT_TR
from pure_python.rules import ERRORS, RULES
from pure_python.validators_generated import validate_entry


logger = logging.getLogger(__name__)

# No supported TIN is anywhere near this long.
MAX_TIN_LENGTH = 64

MESSAGES = {
    "noCountry": ("Ülke kodu zorunludur.", "Country code is required."),
    "noTin": ("TIN zorunludur.", "TIN is required."),
    "unsupported": ("Bu ülke kodu desteklenmiyor: {code}", "This country code is not supported: {code}"),
    "tooLong": (
        f"Değer çok uzun (en fazla {MAX_TIN_LENGTH} karakter). Her satıra tek TIN yazın.",
        f"The value is too long (at most {MAX_TIN_LENGTH} characters). Enter one TIN per line.",
    ),
    "ruleCrashed": (
        "Bu numara kontrol edilemedi: ülke kuralı hata verdi. Sonucu geçersiz saymayın, numarayı elle kontrol edin.",
        "This number could not be checked: the country rule failed. Do not treat it as invalid; check it manually.",
    ),
}

TR_COUNTRY_LABEL_OVERRIDES = {
    "AE": "Birleşik Arap Emirlikleri",
    "CW": "Curaçao",
    "CZ": "Çekya",
    "GB": "Birleşik Krallık",
    "KR": "Güney Kore",
}


def _base_dir() -> Path:
    return Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))


def _resource_path(relative_path: str) -> Path:
    return _base_dir() / relative_path


def _repair_mojibake(value: str) -> str:
    if not isinstance(value, str):
        return value
    if any(marker in value for marker in ("Ã", "Ä", "Å")):
        try:
            return value.encode("latin1").decode("utf-8")
        except UnicodeError:
            return value
    return value


def normalize_tin(value: object) -> str:
    """Clean up what copy-paste from Excel, PDF or web pages adds to a number."""
    text = "" if value is None else str(value)
    text = re.sub("[\u200b-\u200f\u2060\ufeff\u00ad]", "", text)
    text = re.sub("[\u2010-\u2015\u2212]", "-", text)
    return re.sub(r"\s+", " ", text).strip()


def load_countries(lang: str = "en") -> list[dict[str, str]]:
    path = _resource_path("pure_python/countries_by_lang.json")
    data = json.loads(path.read_text(encoding="utf-8"))
    countries = data.get(lang) or data.get("en") or []
    return [
        {
            "code": country["code"],
            "label": TR_COUNTRY_LABEL_OVERRIDES.get(country["code"], _repair_mojibake(country.get("label", country["code"])))
            if lang == "tr"
            else _repair_mojibake(country.get("label", country["code"])),
        }
        for country in countries
    ]


def country_choices(lang: str = "en") -> list[str]:
    return [f"{country['code']} - {country['label']}" for country in load_countries(lang)]


def extract_country_code(choice: str) -> str:
    return (choice or "").split(" - ", 1)[0].strip().upper()


def validate_tin(country_code: str, tin: str, lang: str = "en") -> dict:
    lang_index = 0 if lang == "tr" else 1
    country_code = str(country_code or "").strip().upper()
    tin = normalize_tin(tin)
    format_info = ""

    def answer(is_valid: bool, message: str = "") -> dict:
        return {
            "countryCode": country_code,
            "vkn": tin,
            "isValid": is_valid,
            "formatInfo": format_info,
            "errorMsg": message,
        }

    def failure(key: str) -> dict:
        return answer(False, MESSAGES[key][lang_index].format(code=country_code))

    if not country_code:
        return failure("noCountry")
    if not tin:
        return failure("noTin")
    if len(tin) > MAX_TIN_LENGTH:
        tin = tin[:MAX_TIN_LENGTH] + "…"
        return failure("tooLong")
    if country_code not in FORMAT_EN:
        return failure("unsupported")

    try:
        rule = RULES.get(country_code)
        if rule:
            format_info = (FORMAT_TR, FORMAT_EN)[lang_index][country_code]
            error = rule(tin)
            message = ERRORS[error][lang_index].format(format=format_info) if error else ""
            return answer(error is None, message)
        ported = validate_entry(country_code, tin)
        format_info = FORMAT_EN[country_code] if lang_index else FORMAT_TR.get(country_code, ported["formatInfo"])
        if ported["isValid"]:
            return answer(True)
        message = _repair_mojibake(ported["errorMsg"])
        if lang_index == 0 and " must " not in message:  # a few ported messages are English
            return answer(False, message)
        error = "checksum" if "uyuşmuyor" in message.lower() else "format"
        return answer(False, ERRORS[error][lang_index].format(format=format_info))
    except Exception:
        logger.exception("Rule for %s failed", country_code)
        return failure("ruleCrashed")


def validate_many(country_code: str, tin_values: Iterable[str], lang: str = "en") -> dict:
    results = []
    for tin in tin_values:
        clean_tin = normalize_tin(tin)
        if clean_tin:
            results.append(validate_tin(country_code, clean_tin, lang))

    valid_count = sum(1 for item in results if item.get("isValid"))
    return {
        "summary": {
            "total": len(results),
            "valid": valid_count,
            "invalid": len(results) - valid_count,
        },
        "results": results,
    }


def validate_bulk_entries(entries: Iterable[dict], lang: str = "en") -> dict:
    groups = []
    total = 0
    valid = 0

    for entry in entries:
        country_code = str(entry.get("countryCode") or "").strip().upper()
        values = entry.get("values") or []
        payload = validate_many(country_code, values, lang)
        if payload["summary"]["total"] == 0 and not country_code:
            continue
        groups.append({"countryCode": country_code, "results": payload["results"]})
        total += payload["summary"]["total"]
        valid += payload["summary"]["valid"]

    return {
        "summary": {"total": total, "valid": valid, "invalid": total - valid},
        "groups": groups,
    }
