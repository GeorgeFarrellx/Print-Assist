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


def windows_length(path: Path | str) -> int:
    return len(str(path).encode("utf-16-le")) // 2


def longest_full_path(folder: Path) -> int:
    return max(windows_length(os.path.abspath(path)) for path in folder.rglob("*"))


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

    def extract_with_shortened_name(self, members: list[tuple[str, bytes]], longest_relative: str) -> Path:
        """Extract with room for only a 20-character folder name, and check every path fits."""
        with zipfile.ZipFile(self.zip_path, "w") as archive:
            for name, data in members:
                archive.writestr(name, data)
        limit = windows_length(self.root) + 1 + 20 + 1 + windows_length(longest_relative)

        output = choose_extracted_folder_path(self.zip_path, self.root, max_path_length=limit)
        rename_and_extract_zip_contents(self.zip_path, output, max_path_length=limit)

        self.assertEqual(output.name, "wetransfer - renamed")
        self.assertEqual(longest_full_path(output), limit)
        return output

    def test_counts_emoji_in_folder_names_as_windows_does(self) -> None:
        folder = "Receipts \U0001f4c1\U0001f4c1"

        output = self.extract_with_shortened_name([(f"{folder}/March.pdf", b"march")], f"{folder}/A1.pdf")

        self.assertEqual((output / folder / "A1.pdf").read_bytes(), b"march")

    def test_counts_emoji_in_zip_name_when_shortening(self) -> None:
        zip_path = self.zip_path.rename(self.root / ("\U0001f4c1" * 10 + ".zip"))
        limit = self.limit_for_name_length(len(" - renamed") + 5)

        output = choose_extracted_folder_path(zip_path, self.root, max_path_length=limit)
        rename_and_extract_zip_contents(zip_path, output, max_path_length=limit)

        self.assertEqual(output.name, "\U0001f4c1\U0001f4c1 - renamed")
        self.assertLessEqual(longest_full_path(output), limit)

    def test_length_check_includes_number_added_to_avoid_a_folder(self) -> None:
        output = self.extract_with_shortened_name(
            [("Bank Statements/A1.pdf/", b""), ("Bank Statements/March.pdf", b"march")],
            "Bank Statements/A1 (2).pdf",
        )

        self.assertTrue((output / "Bank Statements" / "A1.pdf").is_dir())
        self.assertEqual((output / "Bank Statements" / "A1 (2).pdf").read_bytes(), b"march")
        with (output / "Name_Mapping.csv").open(newline="", encoding="utf-8") as mapping_file:
            files = [row for row in csv.DictReader(mapping_file) if row["RowType"] == "File"]
        self.assertEqual([row["NewPath"] for row in files], ["Bank Statements/A1 (2).pdf"])

    def test_file_avoids_a_matching_folder_that_comes_later_in_the_zip(self) -> None:
        # The folder has no entry of its own and differs in case, which Windows ignores.
        output = self.extract_with_shortened_name(
            [("Bank Statements/March.pdf", b"march"), ("Bank Statements/a1.pdf/April.pdf", b"april")],
            "Bank Statements/a1.pdf/A2.pdf",
        )

        self.assertEqual((output / "Bank Statements" / "A1 (2).pdf").read_bytes(), b"march")
        self.assertEqual((output / "Bank Statements" / "a1.pdf" / "A2.pdf").read_bytes(), b"april")


if __name__ == "__main__":
    unittest.main()
