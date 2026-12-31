import tempfile
import unittest
from pathlib import Path

from dotenv import dotenv_values
from fastapi import HTTPException

import hub_api
from provider_credentials import (
    add_api_account,
    delete_provider_account,
    read_provider_credentials,
    reveal_provider_password,
    set_api_account_archived,
    set_api_slot_active,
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


class AddApiIdTests(unittest.TestCase):
    def setUp(self):
        self.temporary_directory = tempfile.TemporaryDirectory()
        self.env_file = Path(self.temporary_directory.name) / ".env"
        self.env_file.write_text(
            "ALLBILLS_01_USERNAME=u1\nALLBILLS_01_PASSWORD=p1\n"
            "NEWBANSAL_02_USERNAME=old\nNEWBANSAL_02_PASSWORD=old\n",
            encoding="utf-8",
        )

    def tearDown(self):
        self.temporary_directory.cleanup()

    def apis(self):
        result = read_provider_credentials(self.env_file)
        return next(p for p in result["providers"] if p["id"] == "apis")

    def test_added_id_gets_next_number_and_shows_under_its_api(self):
        added = add_api_account(self.env_file, "allbills", " Roam All  Allbill New_77 ", "new-user", "new-pass")
        self.assertEqual(added, {"account_id": "36", "slot": "ALLBILLS_05", "name": "Roam All Allbill New_77"})
        values = dotenv_values(self.env_file)
        self.assertEqual(values["ALLBILLS_05_USERNAME"], "new-user")
        self.assertEqual(values["ALLBILLS_05_PASSWORD"], "new-pass")
        apis = self.apis()
        row = next(a for a in apis["accounts"] if a["account_id"] == "36")
        self.assertEqual((row["name"], row["group"], row["username"], row["added"]),
                         ("Roam All Allbill New_77", "Allbill", "new-user", True))
        self.assertIn({"id": "ALLBILLS", "label": "Allbill"}, apis["groups"])
        self.assertNotIn("new-pass", repr(apis))

    def test_added_id_skips_numbers_already_holding_a_login(self):
        added = add_api_account(self.env_file, "NEWBANSAL", "Roam All Bansal II", "u", "p")
        self.assertEqual(added["slot"], "NEWBANSAL_03")
        second = add_api_account(self.env_file, "NEWBANSAL", "Roam All Bansal III", "u", "p")
        self.assertEqual((second["account_id"], second["slot"]), ("37", "NEWBANSAL_04"))

    def test_add_rejects_bad_input_without_changing_file(self):
        before = self.env_file.read_text(encoding="utf-8")
        for args in [("NOPE", "X", "u", "p"), ("ALLBILLS", "", "u", "p"), ("ALLBILLS", "X", "u", ""),
                     ("ALLBILLS", "roam airtels allbill vendolite new_55", "u", "p"), ("ALLBILLS", "A\nB", "u", "p")]:
            with self.assertRaises(ValueError):
                add_api_account(self.env_file, *args)
        self.assertEqual(self.env_file.read_text(encoding="utf-8"), before)

    def test_added_id_can_be_saved_and_deleted(self):
        add_api_account(self.env_file, "RDP", "Roam All RDP Pakhi III", "u", "p")
        save_provider_credentials(self.env_file, "apis", [{"account_id": "36", "username": "u2", "password": ""}])
        self.assertEqual(dotenv_values(self.env_file)["RDP_03_USERNAME"], "u2")
        with self.assertRaisesRegex(ValueError, "Archive first"):
            delete_provider_account(self.env_file, "apis", "36")
        set_api_account_archived(self.env_file, "36", True)
        delete_provider_account(self.env_file, "apis", "36")
        values = dotenv_values(self.env_file)
        self.assertEqual((values["RDP_03_USERNAME"], values["APIS_36_SLOT"], values["APIS_36_NAME"], values["APIS_36_STATE"]),
                         ("", "", "", ""))
        self.assertFalse(any(a["account_id"] == "36" for a in self.apis()["accounts"]))
        # The row number is free again for the next added ID.
        self.assertEqual(add_api_account(self.env_file, "RDP", "Roam All RDP Pakhi IV", "u", "p")["account_id"], "36")

    def test_archive_keeps_login_and_restore_brings_it_back(self):
        name = set_api_account_archived(self.env_file, "08", True)  # built-in Allbill 01
        self.assertEqual(name, "Roam Airtels Allbill Vendolite New_55")
        row = next(a for a in self.apis()["accounts"] if a["account_id"] == "08")
        self.assertEqual((row["state"], row["username"], row["password_configured"]), ("archived", "u1", True))
        with self.assertRaises(ValueError):
            set_api_account_archived(self.env_file, "08", True)
        set_api_account_archived(self.env_file, "08", False)
        row = next(a for a in self.apis()["accounts"] if a["account_id"] == "08")
        self.assertEqual(row["state"], "active")
        self.assertEqual(dotenv_values(self.env_file)["ALLBILLS_01_PASSWORD"], "p1")

    def test_built_in_id_deleted_from_archive_disappears(self):
        self.env_file.write_text(self.env_file.read_text() + "RDP_01_USERNAME=r\nRDP_01_PASSWORD=r\n")
        set_api_account_archived(self.env_file, "17", True)
        delete_provider_account(self.env_file, "apis", "17")
        values = dotenv_values(self.env_file)
        self.assertEqual((values["RDP_01_USERNAME"], values["APIS_17_STATE"]), ("", "deleted"))
        self.assertFalse(any(a["account_id"] == "17" for a in self.apis()["accounts"]))
        with self.assertRaises(ValueError):
            set_api_account_archived(self.env_file, "17", False)

    def test_eye_button_reveals_one_saved_password(self):
        self.assertEqual(reveal_provider_password(self.env_file, "apis", "08"), "p1")
        self.assertEqual(reveal_provider_password(self.env_file, "apis", "09"), "")
        with self.assertRaises(ValueError):
            reveal_provider_password(self.env_file, "apis", "11")  # removed row
        with self.assertRaises(ValueError):
            reveal_provider_password(self.env_file, "nope", "01")

    def test_inactive_ids_are_kept_but_listed_as_inactive(self):
        self.assertEqual(set_api_slot_active(self.env_file, "ALLBILLS_01", False), "Roam Airtels Allbill Vendolite New_55")
        row = next(a for a in self.apis()["accounts"] if a["account_id"] == "08")
        self.assertEqual((row["state"], row["username"]), ("inactive", "u1"))
        from provider_credentials import inactive_api_slots
        self.assertIn("ALLBILLS_01", inactive_api_slots(dotenv_values(self.env_file)))
        set_api_slot_active(self.env_file, "ALLBILLS_01", True)
        self.assertEqual(next(a for a in self.apis()["accounts"] if a["account_id"] == "08")["state"], "active")
        set_api_account_archived(self.env_file, "08", True)
        with self.assertRaises(ValueError):
            set_api_slot_active(self.env_file, "ALLBILLS_01", True)

    def test_hub_lists_added_ids_for_the_apis_page(self):
        add_api_account(self.env_file, "RRRECHARGE", "PB Airtel RRR II", "u", "p")
        set_api_account_archived(self.env_file, "09", True)  # Allbill 02
        set_api_slot_active(self.env_file, "ALLBILLS_03", False)
        original_file, original_password = hub_api.PROVIDER_ENV_FILE, hub_api.APIS_PAGE_PASSWORD
        hub_api.PROVIDER_ENV_FILE, hub_api.APIS_PAGE_PASSWORD = self.env_file, "pw"
        try:
            response = hub_api.list_added_api_ids(password="pw")
        finally:
            hub_api.PROVIDER_ENV_FILE, hub_api.APIS_PAGE_PASSWORD = original_file, original_password
        import json
        body = json.loads(response.body)
        self.assertEqual(body["added"], [{"name": "PB Airtel RRR II", "provider": "rr", "account": "02"}])
        self.assertEqual(body["hidden"], [{"provider": "allbills", "account": "02"}])
        self.assertEqual(body["inactive"], [{"provider": "allbills", "account": "03"}])




import provider_credentials as pc

class RenameApiIdTests(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.TemporaryDirectory()
        self.env = Path(self.dir.name) / ".env"
        self.env.write_text("KOHINOOR_01_USERNAME=u\nKOHINOOR_01_PASSWORD=p\n")
    def tearDown(self):
        self.dir.cleanup()
    def test_rename_builtin_and_back(self):
        pc.rename_api_account(self.env, "01", "Kohinoor New Name")
        v = dotenv_values(self.env)
        self.assertEqual(pc.api_portal_slots(v)["01"], ("Kohinoor New Name", "KOHINOOR_01"))
        self.assertEqual(v["KOHINOOR_01_USERNAME"], "u")
        pc.rename_api_account(self.env, "01", pc._API_PORTAL_SLOTS["01"][0])
        self.assertEqual(pc.api_portal_slots(dotenv_values(self.env))["01"], pc._API_PORTAL_SLOTS["01"])
    def test_rename_added_id(self):
        added = pc.add_api_account(self.env, "RDP", "My RDP", "a", "b")
        pc.rename_api_account(self.env, added["account_id"], "My RDP 2")
        v = dotenv_values(self.env)
        self.assertEqual(pc.api_portal_slots(v)[added["account_id"]], ("My RDP 2", added["slot"]))
    def test_duplicate_and_empty_rejected(self):
        with self.assertRaises(ValueError):
            pc.rename_api_account(self.env, "01", pc._API_PORTAL_SLOTS["02"][0].lower())
        with self.assertRaises(ValueError):
            pc.rename_api_account(self.env, "01", "  ")
        with self.assertRaises(ValueError):
            pc.rename_api_account(self.env, "98", "x")


if __name__ == "__main__":
    unittest.main()
