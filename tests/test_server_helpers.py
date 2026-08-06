import unittest

from caseflow.server import safe_segment


class SafeSegmentTests(unittest.TestCase):
    def test_default_fallback_is_available(self) -> None:
        self.assertEqual(safe_segment(""), "БЕЗ_НАЗВИ")

    def test_invalid_path_characters_are_normalized(self) -> None:
        self.assertEqual(safe_segment('  архів: 01/02  '), "архів_ 01_02")


if __name__ == "__main__":
    unittest.main()
