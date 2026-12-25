"""Regression tests for country rules.

``vectors.json`` holds numbers whose validity was decided by two independent
libraries, python-stdnum and loophp/tin (which implements the European
Commission's TIN algorithms), not by this project's own code. ``formatOnly``
numbers have a wrong check digit but the right format; they are accepted because
the sources of this project only define a format for them (see rules.py).
"""

from __future__ import annotations

import json
import re
import unittest
from pathlib import Path
from unittest import mock

import tin_checker_core
from pure_python.formats import FORMAT_EN, FORMAT_TR
from pure_python.rules import RULES
from tin_checker_core import load_countries, normalize_tin, validate_tin

VECTORS = json.loads((Path(__file__).parent / "vectors.json").read_text(encoding="utf-8"))
CODES = [country["code"] for country in load_countries("en")]


class RuleTests(unittest.TestCase):
    def assert_tin(self, country: str, tin: str, expected: bool) -> None:
        with self.subTest(country=country, tin=tin):
            result = validate_tin(country, tin)
            self.assertIs(result["isValid"], expected, result["errorMsg"])

    def test_independent_vectors(self) -> None:
        for group in VECTORS:
            for tin in group["valid"]:
                self.assert_tin(group["country"], tin, True)
            for tin in group["invalid"]:
                self.assert_tin(group["country"], tin, False)
            for tin in group.get("formatOnly", []):
                self.assert_tin(group["country"], tin, True)

    def test_eu_subject_sheet_structures(self) -> None:
        for country, tin, expected in [
            ("AT", "999/9999", True), ("AT", "12345678", False),
            ("BG", "7501010011", True),
            ("AZ", "1234567891", True), ("AZ", "1234567892", True), ("AZ", "1234567893", False),
            ("BN", "01234567", True), ("BN", "01-234567", True),
            ("BZ", "123456", True), ("BZ", "1234567", True), ("BZ", "12345678", False),
            ("FO", "123456", True), ("FO", "V123456", True), ("FO", "12", False),
            ("GB", "AB123456C", True), ("GB", "AB123456E", False),
            ("GH", "GHA-123456789-1", True), ("GH", "GHA-12345678-1", True), ("GH", "GHA-1234567-1", False),
            ("JE", "100-100-1000", True), ("JE", "CC00000", True), ("JE", "JY000000A", True), ("JE", "JY0000000", False),
            ("LB", "1234567", True), ("LB", "ABC", False),
            ("LC", "123456", True), ("LC", "ABC", False), ("LC", "1234567", False),
            ("MY", "IG115002000", True), ("MY", "IG4040080091", True), ("MY", "IG56003500070", True), ("MY", "CS1234567890", True), ("MY", "IG12345678", False), ("MY", "CS1234567891", False),
            ("NR", "123-456-789", True), ("NR", "12345678", False),
            ("OM", "1234567", True), ("OM", "OM1234567890", True), ("OM", "123456789012", False),
            ("PK", "12345-1234567-1", True), ("PK", "1234567", True), ("PK", "12345678", False),
            ("QA", "5123456789", True), ("QA", "T00001", True), ("QA", "T000001", False), ("QA", "4123456789", False),
            ("UA", "12345678", True), ("UA", "1234567890", True), ("UA", "771234567", True), ("UA", "881234567", True), ("UA", "123456789", False),
            ("AG", "123456", True), ("AG", "12345", False), ("AG", "12345A", False),
            ("GG", "GY123456", True), ("GG", "1C 123456 / O", True), ("GG", "1PP 123456 / F", True), ("GG", "QQ 12 34 56 A", True), ("GG", "JY 123456 A", True), ("GG", "QQ123456E", False), ("GG", "123", True), ("GG", "1A123456", True), ("GG", "1AB123456B", True), ("GG", "CH1", True), ("GG", "NP123", True), ("GG", "GY12345", False), ("GG", "CH1234", False), ("GG", "NOTIN", False),
            ("KN", "99999", True), ("KN", "99999A", False),
            ("NU", "12345", True), ("NU", "!!!", False),
            ("PA", "8-100-678", True), ("PA", "4789-321-1515 DV: 85", True), ("PA", "155986022-2-2019", True), ("PA", "26631254-3-2020", True), ("PA", "8-100-678DV90", True), ("PA", "3-NT-3-33", True), ("PA", "155596713-2-2015", True), ("PA", "PE-1-123", True), ("PA", "8100678", False), ("PA", "8-100", False),
            ("TN", "1182431M/A/M/000", True), ("TN", "1234567P", True), ("TN", "1234567I", False), ("TN", "1234567", False), ("TN", "1182431M/A/M/00", False),
            ("VC", "123456", True), ("VC", "ABC", False),
            ("WS", "70004", True), ("WS", "7000", False), ("WS", "7000A", False),
            ("KY", "123456789", False),
            ("VG", "123456789", False),
            ("BM", "123456789", False),
            ("BS", "123456789", True), ("BS", "12345678", False),
            ("TC", "123456789", False),
            ("MS", "123456789", False),
            ("CY", "60000000A", True), ("CY", "10259033P", True), ("CY", "10259033Q", False), ("CY", "6000000A", False),
            ("RO", "9000000000000", True), ("RO", "1630615123457", True), ("RO", "8001611234567", False),
            ("RO", "1631315123457", False), ("RO", "1630615993457", False), ("RO", "0630615123457", False),
            ("DK", "010111-1114", True), ("DK", "320111-1114", False),
            ("FR", "4023217600053", False),
            ("IE", "1234567T", True), ("IE", "1497955KA", True), ("IE", "1234567A", False),
            ("LU", "1893120105732", True), ("LU", "1893120105733", False), ("LU", "1893130105732", False),
            ("MT", "123M", True), ("MT", "1234567Q", False),
            ("SE", "811228+9874", True), ("SE", "811228-9875", False),
        ]:
            self.assert_tin(country, tin, expected)

    def test_oecd_entity_formats(self) -> None:
        for country, tin, expected in [
            ("BE", "0403.019.261", True), ("BE", "9403019261", False),
            ("BG", "175074752", True), ("CZ", "25123891", True), ("CZ", "CZ25123891", True), ("CZ", "1234567", False),
            ("EE", "12345678", True), ("FI", "2077474-0", True),
            ("GE", "204378869", True), ("GE", "1234567", False), ("GE", "01001012345", True),
            ("HU", "12892312-2-42", True), ("IE", "CHY12345", True),
            ("IS", "450401-3150", True), ("IS", "990401-3150", False),
            ("LT", "119511515", True), ("LT", "119511516", False),
            ("LU", "19952403370", True), ("RO", "18547290", True), ("RO", "RO18547290", True), ("RO", "18547291", False), ("SE", "556703-7485", True), ("SK", "2022749619", True),
        ]:
            self.assert_tin(country, tin, expected)

    def test_published_numbers(self) -> None:
        for country, tin in [
            ("ES", "A28015865"), ("SE", "811228-9874"), ("PL", "44051401359"), ("DE", "86095742719"),
            ("DK", "13585628"), ("BR", "12ABC34501DE35"), ("IT", "00743110157"),
            ("KR", "124-81-00998"), ("KR", "220-81-62517"), ("KR", "120-81-47521"),
        ]:
            self.assert_tin(country, tin, True)

    def test_usual_notation_is_accepted(self) -> None:
        for country, tin in [
            ("BR", "390.533.447-05"), ("CH", "CHE-100.155.212"), ("CH", "756.9217.0769.85"),
            ("LV", "161175-19997"), ("PL", "856-734-62-15"), ("DE", "36 574 261 809"),
            ("IM", "MA123456A"), ("IM", "C654321-12"), ("MX", "AÑ&010101AB1"), ("TW", "19900115AB"),
        ]:
            self.assert_tin(country, tin, True)

    def test_new_finnish_century_signs(self) -> None:
        self.assert_tin("FI", "131052-308T", True)
        self.assert_tin("FI", "131052Y308T", True)
        self.assert_tin("FI", "131052*308T", False)

    def test_garbage_is_rejected(self) -> None:
        for country, tin in [
            ("AL", "!!!!!!!!!!"), ("SG", "--------A"), ("JP", "abc123456789012"), ("KW", "abc123456"),
            ("KW", "299023012345"), ("LI", "xx1"), ("RO", "123456789012."), ("LB", "!!!"),
            ("BR", "A1111111111"), ("ES", "A1234567Z"), ("BE", "abc"), ("CZ", "CZ"),
        ]:
            self.assert_tin(country, tin, False)

    def test_no_rule_crashes_or_accepts_unusual_digits(self) -> None:
        samples = ["²", "１", "٣", "0", "9", "A", "-", "Z", "."]
        samples = [ch * length for ch in samples for length in range(1, 21)]
        samples += ["A" + "1" * n for n in range(1, 18)] + ["1" * n + "Z" for n in range(1, 18)]
        samples += ["1e5", "nan", "inf", "1_0", "+1", "1.5", "631026-7114", "x" * 5000]
        with mock.patch.object(tin_checker_core.logger, "exception") as crashed:
            for country in CODES:
                for tin in samples:
                    result = validate_tin(country, tin)
                    if crashed.called or (result["isValid"] and tin[0] in "²１٣" and country not in FREE_TEXT):
                        self.fail(f"{country} {tin!r}: {result}")

    def test_pasted_invisible_characters_are_ignored(self) -> None:
        self.assertEqual(normalize_tin("\ufeff12\u00a034\u200b \u2013\n"), "12 34 -")
        self.assert_tin("DE", "\u00a086095742719\u200b", True)

    def test_crash_is_not_reported_as_invalid_number(self) -> None:
        def broken(_value):
            raise RuntimeError("secret detail")

        with mock.patch.dict(RULES, {"DE": broken}), self.assertLogs(tin_checker_core.logger, "ERROR"):
            result = validate_tin("DE", "86095742719")
        self.assertIn("could not be checked", result["errorMsg"])
        self.assertNotIn("secret", result["errorMsg"])


FREE_TEXT = {"LB", "LC", "LS", "LY", "MG", "SY", "TM", "YE"}


class TextTests(unittest.TestCase):
    def test_every_country_has_descriptions(self) -> None:
        self.assertEqual(set(FORMAT_EN), set(CODES))
        self.assertLessEqual(set(RULES), set(FORMAT_TR))

    def test_languages_are_not_mixed(self) -> None:
        turkish = re.compile(r"[ığüşöçİĞÜŞÖÇ]|hane|rakam|TIN'|VKN")
        for country in CODES:
            for tin in ("1", "abc", "123456789", "12345678901"):
                with self.subTest(country=country, tin=tin):
                    result = validate_tin(country, tin, "en")
                    self.assertNotRegex(result["formatInfo"] + result["errorMsg"], turkish)
                    self.assertTrue(result["isValid"] or result["errorMsg"])
                    self.assertNotIn("must", validate_tin(country, tin, "tr")["errorMsg"])

    def test_countries_without_tin_say_so(self):
        for code in ("BM", "KY", "MS", "TC", "VG"):
            self.assertIn("TIN vermiyor", validate_tin(code, "123", "tr")["errorMsg"])
            self.assertIn("does not issue", validate_tin(code, "123", "en")["errorMsg"])



if __name__ == "__main__":
    unittest.main()
