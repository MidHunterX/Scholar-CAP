"""
Unit tests for sanitize.py (standard library only).

Run from the repository root:

    python3 -m unittest discover -s tests
"""

import math
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import sanitize  # noqa: E402


DATASET = {
    "SBIN0001234": {"Branch": "Thiruvananthapuram Main"},
    "SBIN0001235": {"Branch": "Thiruvananthapuram East"},
    "SBIN0009999": {"Branch": "Kollam"},
    "HDFC0001234": {"Branch": "Ernakulam"},
}


class TestToText(unittest.TestCase):

    def test_none_and_nan(self):
        self.assertEqual(sanitize.to_text(None), "")
        self.assertEqual(sanitize.to_text(float("nan")), "")
        self.assertEqual(sanitize.to_text(float("inf")), "")

    def test_excel_floats(self):
        self.assertEqual(sanitize.to_text(1234567890.0), "1234567890")
        self.assertEqual(sanitize.to_text(1.2345678901e10), "12345678901")

    def test_int_and_str(self):
        self.assertEqual(sanitize.to_text(1234), "1234")
        self.assertEqual(sanitize.to_text(" 1234 "), " 1234 ")


class TestNormalizeAccountNumber(unittest.TestCase):

    def test_whitespace_and_separators(self):
        self.assertEqual(
            sanitize.normalize_account_number("1234 5678 9012"), "123456789012")
        self.assertEqual(
            sanitize.normalize_account_number("1234-5678-9012"), "123456789012")
        self.assertEqual(
            sanitize.normalize_account_number("1234.5678.9012"), "123456789012")

    def test_random_characters(self):
        self.assertEqual(
            sanitize.normalize_account_number("A/C No: 123456789012 (SB)"),
            "123456789012")
        self.assertEqual(
            sanitize.normalize_account_number("123456789012\n"), "123456789012")

    def test_numeric_types(self):
        self.assertEqual(
            sanitize.normalize_account_number(123456789012), "123456789012")
        self.assertEqual(
            sanitize.normalize_account_number(123456789012.0), "123456789012")

    def test_empty_values(self):
        self.assertEqual(sanitize.normalize_account_number(None), "")
        self.assertEqual(sanitize.normalize_account_number(float("nan")), "")
        self.assertEqual(sanitize.normalize_account_number("  "), "")


class TestNormalizeIfsc(unittest.TestCase):

    def test_case_and_separators(self):
        self.assertEqual(sanitize.normalize_ifsc(" sbin 0001 234 "), "SBIN0001234")
        self.assertEqual(sanitize.normalize_ifsc("sbin-0001234"), "SBIN0001234")
        self.assertEqual(sanitize.normalize_ifsc("SBIN0001234"), "SBIN0001234")

    def test_empty_values(self):
        self.assertEqual(sanitize.normalize_ifsc(None), "")
        self.assertEqual(sanitize.normalize_ifsc("   "), "")


class TestLevenshtein(unittest.TestCase):

    def test_known_distances(self):
        self.assertEqual(sanitize.levenshtein("kitten", "sitting"), 3)
        self.assertEqual(sanitize.levenshtein("", "abc"), 3)
        self.assertEqual(sanitize.levenshtein("abc", ""), 3)
        self.assertEqual(sanitize.levenshtein("abc", "abc"), 0)
        self.assertEqual(sanitize.levenshtein("SBIN0001234", "SBIN0001235"), 1)
        self.assertEqual(sanitize.levenshtein("SBIN0001234", "SBIN0001243"), 2)


class TestFindClosestIfsc(unittest.TestCase):

    def test_exact_match(self):
        self.assertEqual(
            sanitize.find_closest_ifsc("SBIN0001234", DATASET), "SBIN0001234")

    def test_exact_match_after_normalisation(self):
        self.assertEqual(
            sanitize.find_closest_ifsc(" sbin 0001 234 ", DATASET),
            "SBIN0001234")

    def test_single_typo_is_corrected(self):
        self.assertEqual(
            sanitize.find_closest_ifsc("SBIN0009990", DATASET), "SBIN0009999")

    def test_two_typos_are_refused_by_default(self):
        self.assertIsNone(sanitize.find_closest_ifsc("SBIN0009890", DATASET))

    def test_two_typos_are_corrected_when_allowed(self):
        self.assertEqual(
            sanitize.find_closest_ifsc("SBIN0009890", DATASET, max_distance=2),
            "SBIN0009999")

    def test_ambiguous_match_is_refused(self):
        # "SBIN000123X" is one edit away from both SBIN0001234 and SBIN0001235
        self.assertIsNone(sanitize.find_closest_ifsc("SBIN0001230", DATASET))

    def test_other_bank_is_never_suggested(self):
        # HDFC0001234 differs from SBIN0001234 only in the bank code
        self.assertIsNone(sanitize.find_closest_ifsc("SBIN0001234", {
            "HDFC0001234": {"Branch": "Ernakulam"},
        }))

    def test_cross_bank_search_when_explicitly_allowed(self):
        self.assertEqual(
            sanitize.find_closest_ifsc("SBIN0001234", {
                "HDFC0001234": {"Branch": "Ernakulam"},
            }, max_distance=4, same_bank_only=False),
            "HDFC0001234")

    def test_too_far_is_refused(self):
        self.assertIsNone(sanitize.find_closest_ifsc("SBIN0000000", DATASET))
        self.assertIsNone(
            sanitize.find_closest_ifsc("SBIN0000000", DATASET, max_distance=1))
    def test_length_mismatch_is_refused(self):
        self.assertIsNone(sanitize.find_closest_ifsc("SBIN000123", DATASET))

    def test_empty_inputs(self):
        self.assertIsNone(sanitize.find_closest_ifsc("", DATASET))
        self.assertIsNone(sanitize.find_closest_ifsc(None, DATASET))
        self.assertIsNone(sanitize.find_closest_ifsc("SBIN0001234", {}))

    def test_unnormalised_dataset_key(self):
        dataset = {"sbin0001234": {"Branch": "Thiruvananthapuram Main"}}
        self.assertEqual(
            sanitize.find_closest_ifsc("SBIN0001234", dataset), "sbin0001234")

    def test_index_gives_same_result(self):
        index = sanitize.build_ifsc_index(DATASET)
        self.assertEqual(
            sanitize.find_closest_ifsc("SBIN0009990", DATASET, index=index),
            "SBIN0009999")
        self.assertIsNone(
            sanitize.find_closest_ifsc("SBIN0001230", DATASET, index=index))


if __name__ == "__main__":
    unittest.main()
