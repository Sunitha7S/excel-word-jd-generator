import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools"))
from validate_jobs_csv import validate

LEVELS = [{"Job Level": "L1"}, {"Job Level": "L5"}]


def job(**overrides):
    row = {
        "Job Title": "Technician",
        "Department": "Operations",
        "Job Level": "L1",
        "Reports To": "Team Lead",
        "Location": "Bremen, DE",
        "Category 1 Name": "Daily work",
        "Category 1 Responsibilities": "Do the work.",
    }
    row.update(overrides)
    return row


class ValidateJobsCsvTest(unittest.TestCase):
    def test_clean_row_passes(self):
        self.assertEqual(validate([job()], LEVELS), [])

    def test_unknown_level_is_reported(self):
        problems = validate([job(**{"Job Level": "L99"})], LEVELS)
        self.assertTrue(any("unknown level" in p for p in problems))

    def test_named_category_without_bullets_is_reported(self):
        problems = validate([job(**{"Category 2 Name": "Safety"})], LEVELS)
        self.assertTrue(any("category 2" in p for p in problems))

    def test_blank_title_is_reported(self):
        problems = validate([job(**{"Job Title": " "})], LEVELS)
        self.assertTrue(any("blank job title" in p for p in problems))


if __name__ == "__main__":
    unittest.main()
