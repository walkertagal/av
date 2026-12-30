import unittest

from avito_gui import mask_sensitive_data, parse_user_id


class AvitoGUITests(unittest.TestCase):
    def test_mask_sensitive_data(self):
        text = "client-id client-secret client%20id client+secret"

        masked = mask_sensitive_data(text, ("client-id", "client-secret", "client id", "client secret"))

        self.assertNotIn("client-id", masked)
        self.assertNotIn("client-secret", masked)
        self.assertNotIn("client%20id", masked)
        self.assertNotIn("client+secret", masked)
        self.assertEqual(masked.count("[hidden]"), 4)

    def test_mask_sensitive_data_ignores_empty_secrets(self):
        self.assertEqual(mask_sensitive_data("error", ("",)), "error")

    def test_parse_user_id(self):
        self.assertIsNone(parse_user_id(" "))
        self.assertEqual(parse_user_id("42"), 42)

    def test_parse_user_id_rejects_invalid_values(self):
        for value in ("abc", "0", "-1"):
            with self.subTest(value=value), self.assertRaises(ValueError):
                parse_user_id(value)


if __name__ == "__main__":
    unittest.main()
