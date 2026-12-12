import os
import sys
import tempfile
import unittest
from datetime import date, datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "Playwright" / "DailyReport"))
import provider_folders  # noqa: E402


class ProviderFoldersTest(unittest.TestCase):
    def setUp(self):
        self.old = os.environ.get("RUPEEBIZ_Z_REPORTS_ROOT")

    def tearDown(self):
        if self.old is None:
            os.environ.pop("RUPEEBIZ_Z_REPORTS_ROOT", None)
        else:
            os.environ["RUPEEBIZ_Z_REPORTS_ROOT"] = self.old

    def test_default_root_is_desktop_for_now(self):
        os.environ.pop("RUPEEBIZ_Z_REPORTS_ROOT", None)
        from report_paths import REPORTS_ROOT
        self.assertEqual(provider_folders.files_root(), Path(REPORTS_ROOT) / "1. Reports")

    def test_provider_date_folders_use_business_date(self):
        with tempfile.TemporaryDirectory() as root:
            os.environ["RUPEEBIZ_Z_REPORTS_ROOT"] = root
            day = date(2026, 12, 7)
            mrobo = provider_folders.provider_date_folder("mrobo", day)
            real = provider_folders.provider_date_folder("realrobo", datetime(2026, 12, 7))
            api = provider_folders.api_folder(day)
            self.assertEqual(mrobo, Path(root, "2026", "12.December", "mrobo", "7-12-2026"))
            self.assertEqual(real, Path(root, "2026", "12.December", "REALROBO", "7-12-2026"))
            self.assertEqual(api, Path(root, "2026", "12.December", "API"))
            for folder in (mrobo, real, api):
                self.assertTrue(folder.is_dir())
            self.assertEqual(provider_folders.provider_date_folder("mrobo", date(2027, 1, 3)),
                             Path(root, "2027", "01.January", "mrobo", "3-1-2027"))

    def test_keep_copy_keeps_descriptive_name(self):
        with tempfile.TemporaryDirectory() as root, tempfile.TemporaryDirectory() as work:
            os.environ["RUPEEBIZ_Z_REPORTS_ROOT"] = root
            source = Path(work, "download.xls")
            source.write_bytes(b"data")
            kept = provider_folders.keep_copy(source, "realrobo", date(2026, 12, 7),
                                              "rr123 Statistics 07-12-2026.xls")
            self.assertEqual(kept, Path(root, "2026", "12.December", "REALROBO", "7-12-2026",
                                        "rr123 Statistics 07-12-2026.xls"))
            self.assertEqual(kept.read_bytes(), b"data")
            source.write_bytes(b"newer")
            again = provider_folders.keep_copy(source, "realrobo", date(2026, 12, 7),
                                               "rr123 Statistics 07-12-2026.xls")
            self.assertEqual(again, kept)  # a re-run replaces the earlier copy
            self.assertEqual(kept.read_bytes(), b"newer")

    def test_missing_drive_is_a_clear_error(self):
        os.environ["RUPEEBIZ_Z_REPORTS_ROOT"] = r"Q:\1. Reports" if os.name == "nt" else "/no/such/drive/x"
        if os.name == "nt" and Path("Q:\\").exists():
            self.skipTest("Q: exists on this PC")
        original = provider_folders._drive_of
        provider_folders._drive_of = lambda root: ("Q:", Path("/no/such/drive"))
        try:
            with self.assertRaises(provider_folders.ProviderFolderError) as caught:
                provider_folders.provider_date_folder("mrobo", date(2026, 12, 7))
        finally:
            provider_folders._drive_of = original
        self.assertIn("Q: drive is not available", str(caught.exception))
        self.assertIn("Nothing was saved elsewhere", str(caught.exception))


if __name__ == "__main__":
    unittest.main()
