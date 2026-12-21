import unittest
from access import is_configured, verify_password, access_version


class TestAccess(unittest.TestCase):
    def test_missing_and_short_secret(self):
        for secret in ("", "123", " " * 12):
            self.assertFalse(is_configured(secret))
            self.assertFalse(verify_password(secret, secret))

    def test_correct_incorrect_and_changed(self):
        secret = "synthetic-only-passphrase"
        self.assertTrue(verify_password(secret, secret))
        self.assertFalse(verify_password(secret+"!", secret))
        self.assertNotEqual(access_version(secret), access_version(secret+"!"))

    def test_unicode(self):
        self.assertTrue(verify_password("проверка-учебная-123", "проверка-учебная-123"))


if __name__ == "__main__":
    unittest.main()
