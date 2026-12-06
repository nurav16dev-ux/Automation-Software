import tempfile
import unittest
from pathlib import Path

from dotenv import dotenv_values
from fastapi import HTTPException

import hub_api
from provider_credentials import (
    delete_provider_account,
    read_provider_credentials,
    save_provider_credentials,
)


class ProviderCredentialTests(unittest.TestCase):
    def setUp(self):
        self.temporary_directory = tempfile.TemporaryDirectory()
        self.env_file = Path(self.temporary_directory.name) / ".env"

    def tearDown(self):
        self.temporary_directory.cleanup()

    def test_read_reports_password_presence_without_returning_passwords(self):
        self.env_file.write_text(
            "MROBOTICS_01_USERNAME=operator\n"
            "MROBOTICS_01_PASSWORD=private-value\n",
            encoding="utf-8",
        )

        result = read_provider_credentials(self.env_file)
        mrobo = next(provider for provider in result["providers"] if provider["id"] == "mrobo")

        self.assertEqual(mrobo["accounts"][0]["username"], "operator")
        self.assertTrue(mrobo["accounts"][0]["password_configured"])
        self.assertNotIn("private-value", repr(result))

    def test_save_updates_only_requested_values_and_keeps_blank_password(self):
        lines = ["# Keep this note", "UNRELATED_SETTING=preserved"]
        for number in range(1, 5):
            account_id = f"{number:02d}"
            lines.extend(
                [
                    f"MROBOTICS_{account_id}_USERNAME=user-{account_id}",
                    f"MROBOTICS_{account_id}_PASSWORD=secret-{account_id}",
                ]
            )
        self.env_file.write_text("\n".join(lines) + "\n", encoding="utf-8")

        save_provider_credentials(
            self.env_file,
            "mrobo",
            [{"account_id": "01", "username": "updated-user", "password": ""}],
        )

        values = dotenv_values(self.env_file)
        saved_text = self.env_file.read_text(encoding="utf-8")
        self.assertEqual(values["MROBOTICS_01_USERNAME"], "updated-user")
        self.assertEqual(values["MROBOTICS_01_PASSWORD"], "secret-01")
        self.assertEqual(values["UNRELATED_SETTING"], "preserved")
        self.assertIn("# Keep this note", saved_text)

    def test_rejects_incomplete_account_without_changing_file(self):
        self.env_file.write_text(
            "MROBOTICS_01_USERNAME=operator\n"
            "MROBOTICS_02_USERNAME=user-02\nMROBOTICS_02_PASSWORD=secret-02\n"
            "MROBOTICS_03_USERNAME=user-03\nMROBOTICS_03_PASSWORD=secret-03\n"
            "MROBOTICS_04_USERNAME=user-04\nMROBOTICS_04_PASSWORD=secret-04\n",
            encoding="utf-8",
        )
        before = self.env_file.read_text(encoding="utf-8")

        with self.assertRaisesRegex(ValueError, "both a username and password"):
            save_provider_credentials(
                self.env_file,
                "mrobo",
                [{"account_id": "01", "username": "new-operator", "password": ""}],
            )

        self.assertEqual(self.env_file.read_text(encoding="utf-8"), before)

    def test_realrobo_update_preserves_passkeys(self):
        self.env_file.write_text(
            "MROBOTICS_PASSKEY=shared-pin\n"
            "ACCOUNT_15_PASSKEY=separate-pin\n"
            "ACCOUNT_01_USERNAME=old-user\n"
            "ACCOUNT_01_PASSWORD=old-secret\n",
            encoding="utf-8",
        )

        save_provider_credentials(
            self.env_file,
            "realrobo",
            [
                {
                    "account_id": "01",
                    "username": "new-user",
                    "password": "new # ' value = 7",
                }
            ],
        )

        values = dotenv_values(self.env_file)
        self.assertEqual(values["ACCOUNT_01_USERNAME"], "new-user")
        self.assertEqual(values["ACCOUNT_01_PASSWORD"], "new # ' value = 7")
        self.assertEqual(values["MROBOTICS_PASSKEY"], "shared-pin")
        self.assertEqual(values["ACCOUNT_15_PASSKEY"], "separate-pin")

    def test_account_30_can_be_saved_and_deletion_does_not_shift_ids(self):
        self.env_file.write_text(
            "ACCOUNT_01_USERNAME=first-user\n"
            "ACCOUNT_01_PASSWORD=first-password\n"
            "ACCOUNT_15_PASSKEY=separate-pin\n"
            "ACCOUNT_30_USERNAME=last-user\n"
            "ACCOUNT_30_PASSWORD=last-password\n",
            encoding="utf-8",
        )

        save_provider_credentials(
            self.env_file,
            "realrobo",
            [
                {
                    "account_id": "30",
                    "username": "updated-last-user",
                    "password": "",
                }
            ],
        )
        delete_provider_account(self.env_file, "realrobo", "01")

        values = dotenv_values(self.env_file)
        self.assertEqual(values["ACCOUNT_01_USERNAME"], "")
        self.assertEqual(values["ACCOUNT_01_PASSWORD"], "")
        self.assertEqual(values["ACCOUNT_30_USERNAME"], "updated-last-user")
        self.assertEqual(values["ACCOUNT_30_PASSWORD"], "last-password")
        self.assertEqual(values["ACCOUNT_15_PASSKEY"], "separate-pin")

        result = read_provider_credentials(self.env_file)
        realrobo = next(
            provider for provider in result["providers"]
            if provider["id"] == "realrobo"
        )
        self.assertEqual(len(realrobo["accounts"]), 30)
        self.assertEqual(realrobo["accounts"][-1]["account_id"], "30")

    def test_mrobo_allows_gaps_and_preserves_account_30_when_deleting(self):
        self.env_file.write_text(
            "MROBOTICS_02_USERNAME=second-user\n"
            "MROBOTICS_02_PASSWORD=second-password\n"
            "MROBOTICS_30_USERNAME=last-user\n"
            "MROBOTICS_30_PASSWORD=last-password\n",
            encoding="utf-8",
        )

        save_provider_credentials(
            self.env_file,
            "mrobo",
            [
                {
                    "account_id": "30",
                    "username": "updated-last-user",
                    "password": "",
                }
            ],
        )
        delete_provider_account(self.env_file, "mrobo", "02")

        values = dotenv_values(self.env_file)
        self.assertEqual(values["MROBOTICS_02_USERNAME"], "")
        self.assertEqual(values["MROBOTICS_02_PASSWORD"], "")
        self.assertEqual(values["MROBOTICS_30_USERNAME"], "updated-last-user")
        self.assertEqual(values["MROBOTICS_30_PASSWORD"], "last-password")

    def test_delete_cannot_remove_the_last_configured_account(self):
        self.env_file.write_text(
            "MROBOTICS_30_USERNAME=last-user\n"
            "MROBOTICS_30_PASSWORD=last-password\n",
            encoding="utf-8",
        )
        before = self.env_file.read_text(encoding="utf-8")

        with self.assertRaisesRegex(ValueError, "At least one account"):
            delete_provider_account(self.env_file, "mrobo", "30")

        self.assertEqual(self.env_file.read_text(encoding="utf-8"), before)


class ProviderCredentialAccessTests(unittest.TestCase):
    def setUp(self):
        self.original_password = hub_api.PROVIDER_CREDENTIALS_ACCESS_PASSWORD
        hub_api.PROVIDER_CREDENTIALS_ACCESS_PASSWORD = "test-passcode"

    def tearDown(self):
        hub_api.PROVIDER_CREDENTIALS_ACCESS_PASSWORD = self.original_password

    def test_requires_the_configured_password(self):
        with self.assertRaises(HTTPException) as error:
            hub_api.require_provider_credentials_access("incorrect")
        self.assertEqual(error.exception.status_code, 401)

        hub_api.require_provider_credentials_access("test-passcode")

    def test_fails_closed_if_no_password_is_configured(self):
        hub_api.PROVIDER_CREDENTIALS_ACCESS_PASSWORD = ""

        with self.assertRaises(HTTPException) as error:
            hub_api.require_provider_credentials_access("test-passcode")
        self.assertEqual(error.exception.status_code, 503)


if __name__ == "__main__":
    unittest.main()
