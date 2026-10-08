import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import app_settings  # noqa: E402
import converter  # noqa: E402


class SettingsTests(unittest.TestCase):
    def test_keeps_valid_values(self):
        data = {
            "output_mode": "chosen_folder",
            "intent_label": next(iter(converter.INTENT_CHOICES)),
            "print_style_label": "Envelope",
            "timeout_seconds": 120,
            "use_pdfa": True,
            "output_folder": "C:/out",
        }

        self.assertEqual(app_settings.sanitize_settings(data), data)

    def test_drops_invalid_and_unknown_values(self):
        data = {
            "output_mode": "somewhere_else",
            "intent_label": "A label from an older version",
            "print_style_label": ["not", "a", "string"],
            "timeout_seconds": -5,
            "use_pdfa": "yes",
            "unknown_key": 1,
        }

        self.assertEqual(app_settings.sanitize_settings(data), {})

    def test_rejects_non_dict(self):
        self.assertEqual(app_settings.sanitize_settings(["a"]), {})
        self.assertEqual(app_settings.sanitize_settings(None), {})

    def test_bool_is_not_a_timeout(self):
        self.assertEqual(app_settings.sanitize_settings({"timeout_seconds": True}), {})


if __name__ == "__main__":
    unittest.main()
