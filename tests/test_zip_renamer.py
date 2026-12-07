from __future__ import annotations

import csv
import os
import tempfile
import unittest
import zipfile
from pathlib import Path

from print_assist.zip_renamer import (
    ExtractionPathTooLongError,
    choose_extracted_folder_path,
    rename_and_extract_zip_contents,
    short_name_for_sequence,
)

ZIP_STEM = "wetransfer_online-receipts-25-26_2026-09-14_1858"
# The longest path the extraction will create inside its folder.
LONGEST_RELATIVE = len("Receipts 25-26\\Bank Statements\\A2.pdf")


def create_zip(path: Path) -> None:
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("Receipts 25-26/", b"")
        archive.writestr("Receipts 25-26/fuel/Fuel receipt April.pdf", b"%PDF-fuel")
        archive.writestr("Receipts 25-26/Bank Statements/Statement March 2026.pdf", b"%PDF-bank")


def longest_full_path(folder: Path) -> int:
    return max(len(os.path.abspath(path)) for path in folder.rglob("*"))


class ZipRenamerTests(unittest.TestCase):
    def setUp(self) -> None:
        self._temp_dir = tempfile.TemporaryDirectory()
        self.root = Path(os.path.abspath(self._temp_dir.name))
        self.zip_path = self.root / f"{ZIP_STEM}.zip"
        create_zip(self.zip_path)

    def tearDown(self) -> None:
        self._temp_dir.cleanup()

    def limit_for_name_length(self, name_length: int) -> int:
        return len(str(self.root)) + 1 + name_length + 1 + LONGEST_RELATIVE

    def test_short_names_follow_letter_groups(self) -> None:
        self.assertEqual(short_name_for_sequence(1), "A1")
        self.assertEqual(short_name_for_sequence(9), "A9")
        self.assertEqual(short_name_for_sequence(10), "B1")
        self.assertEqual(short_name_for_sequence(235), "ZA1")

    def test_extracts_renamed_files_with_mapping(self) -> None:
        output = choose_extracted_folder_path(self.zip_path, self.root)
        self.assertEqual(output.name, f"{ZIP_STEM} - renamed")

        rename_and_extract_zip_contents(self.zip_path, output)

        self.assertEqual((output / "Receipts 25-26" / "fuel" / "A1.pdf").read_bytes(), b"%PDF-fuel")
        self.assertEqual((output / "Receipts 25-26" / "Bank Statements" / "A2.pdf").read_bytes(), b"%PDF-bank")
        with (output / "Name_Mapping.csv").open(newline="", encoding="utf-8") as mapping_file:
            files = [row for row in csv.DictReader(mapping_file) if row["RowType"] == "File"]
        self.assertEqual(
            [(row["NewPath"], row["OriginalName"]) for row in files],
            [
                ("Receipts 25-26/fuel/A1.pdf", "Fuel receipt April.pdf"),
                ("Receipts 25-26/Bank Statements/A2.pdf", "Statement March 2026.pdf"),
            ],
        )

    def test_shortens_folder_name_to_keep_paths_openable(self) -> None:
        limit = self.limit_for_name_length(len("wetransfer - renamed"))

        output = choose_extracted_folder_path(self.zip_path, self.root, max_path_length=limit)
        rename_and_extract_zip_contents(self.zip_path, output, max_path_length=limit)

        self.assertEqual(output.name, "wetransfer - renamed")
        self.assertLessEqual(longest_full_path(output), limit)

    def test_shortened_folder_name_stays_unique(self) -> None:
        limit = self.limit_for_name_length(len("wetransfer - renamed (2)"))
        (self.root / "wetransfer_onl - renamed").mkdir()

        output = choose_extracted_folder_path(self.zip_path, self.root, max_path_length=limit)

        self.assertEqual(output.name, "wetransfer - renamed (2)")

    def test_refuses_folder_that_cannot_fit(self) -> None:
        limit = self.limit_for_name_length(len(" - renamed"))

        with self.assertRaises(ExtractionPathTooLongError):
            choose_extracted_folder_path(self.zip_path, self.root, max_path_length=limit)

    def test_refuses_to_extract_paths_that_would_not_open(self) -> None:
        output = self.root / f"{ZIP_STEM} - renamed"
        limit = self.limit_for_name_length(len(output.name)) - 1

        with self.assertRaises(ExtractionPathTooLongError):
            rename_and_extract_zip_contents(self.zip_path, output, max_path_length=limit)
        self.assertFalse(output.exists())


if __name__ == "__main__":
    unittest.main()
