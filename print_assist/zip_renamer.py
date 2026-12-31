from __future__ import annotations

import csv
import io
import os
import zipfile
from dataclasses import dataclass
from pathlib import Path, PurePosixPath

# Explorer, Adobe Reader and most other Windows apps cannot open a file whose full
# path is longer than MAX_PATH (260 characters including the terminating null), even
# when long paths are enabled for the system, so extracted files must stay within it.
MAX_WINDOWS_PATH_LENGTH = 259
RENAMED_FOLDER_SUFFIX = " - renamed"
MAPPING_FILE_NAME = "Name_Mapping.csv"


class ExtractionPathTooLongError(ValueError):
    pass


@dataclass(frozen=True)
class _PlannedEntry:
    info: zipfile.ZipInfo
    original_path: PurePosixPath
    target_path: PurePosixPath
    sequence: int | None


@dataclass(frozen=True)
class _ExtractionPlan:
    entries: list[_PlannedEntry]
    unsafe_paths: list[str]

    def longest_relative_path_length(self) -> int:
        lengths = [_windows_length(MAPPING_FILE_NAME)]
        lengths.extend(_windows_length("\\".join(entry.target_path.parts)) for entry in self.entries)
        return max(lengths)


class ZipExtractionWarning(Exception):
    def __init__(self, output_folder: Path, unsafe_paths: list[str]) -> None:
        self.output_folder = output_folder
        self.unsafe_paths = unsafe_paths
        super().__init__(
            f"Skipped unsafe ZIP path(s); extracted safe files to {output_folder}:\n" + "\n".join(unsafe_paths)
        )


def short_name_for_sequence(sequence: int) -> str:
    if sequence < 1:
        raise ValueError("Sequence must be 1 or greater.")

    zero_based = sequence - 1
    group_index = zero_based // 9
    suffix = (zero_based % 9) + 1
    return f"{_letters_for_group(group_index)}{suffix}"


def _letters_for_group(group_index: int) -> str:
    if group_index < 26:
        return chr(ord("A") + group_index)

    return f"Z{_letters_for_group(group_index - 26)}"


def default_renamed_zip_path(source_zip: Path) -> Path:
    return source_zip.with_name(f"{source_zip.stem} - renamed.zip")


def choose_extracted_folder_path(
    source_zip: Path,
    parent_folder: Path | None = None,
    max_path_length: int = MAX_WINDOWS_PATH_LENGTH,
) -> Path:
    """Pick a new "<zip name> - renamed" folder, shortening the ZIP name if needed so
    that every extracted file can still be opened by Windows apps."""
    source_zip = Path(source_zip)
    parent = _absolute_path(parent_folder if parent_folder is not None else source_zip.parent)

    with zipfile.ZipFile(source_zip, "r") as source:
        longest_relative = _plan_extraction(source).longest_relative_path_length()

    # Full path = parent + separator + folder name + separator + longest relative path.
    name_budget = max_path_length - _windows_length(str(parent)) - 2 - longest_relative
    stem = source_zip.stem
    counter = 1
    while True:
        suffix = RENAMED_FOLDER_SUFFIX if counter == 1 else f"{RENAMED_FOLDER_SUFFIX} ({counter})"
        stem_budget = name_budget - len(suffix)
        if stem_budget < 1:
            raise ExtractionPathTooLongError(_path_too_long_message(source_zip))
        cut_stem = _cut_to_windows_length(stem, stem_budget)
        short_stem = cut_stem.rstrip(" ._-") or cut_stem
        candidate = parent / f"{short_stem}{suffix}"
        if not candidate.exists():
            return candidate
        counter += 1


def unique_zip_path(path: Path) -> Path:
    if not path.exists():
        return path

    counter = 2
    while True:
        candidate = path.with_name(f"{path.stem} ({counter}){path.suffix}")
        if not candidate.exists():
            return candidate
        counter += 1


def rename_zip_contents(source_zip: Path, output_zip: Path) -> Path:
    source_zip = Path(source_zip)
    output_zip = Path(output_zip)

    if source_zip.resolve() == output_zip.resolve():
        raise ValueError("Output ZIP path must be different from the original ZIP path.")

    mapping_rows: list[dict[str, str]] = []
    sequence = 0

    with zipfile.ZipFile(source_zip, "r") as source, zipfile.ZipFile(output_zip, "w") as target:
        for info in source.infolist():
            if info.is_dir():
                target.writestr(info, b"")
                continue

            sequence += 1
            original_path = PurePosixPath(info.filename)
            folder_path = original_path.parent.as_posix()
            if folder_path == ".":
                folder_path = ""
            new_name = f"{short_name_for_sequence(sequence)}{original_path.suffix}"
            new_path = new_name if not folder_path else f"{folder_path}/{new_name}"

            renamed_info = zipfile.ZipInfo(new_path, info.date_time)
            renamed_info.comment = info.comment
            renamed_info.extra = info.extra
            renamed_info.internal_attr = info.internal_attr
            renamed_info.external_attr = info.external_attr
            renamed_info.create_system = info.create_system
            renamed_info.compress_type = info.compress_type
            renamed_info._compresslevel = getattr(info, "_compresslevel", None)

            with source.open(info) as original_file:
                target.writestr(renamed_info, original_file.read())
            mapping_rows.append(
                {
                    "FolderPath": folder_path or "[ZIP ROOT]",
                    "GlobalSequence": str(sequence),
                    "NewName": new_name,
                    "NewPath": new_path,
                    "OriginalName": original_path.name,
                    "OriginalPath": info.filename,
                }
            )

        target.writestr("Name_Mapping.csv", _build_mapping_csv(mapping_rows))

    return output_zip


def rename_and_extract_zip_contents(
    source_zip: Path,
    output_folder: Path,
    max_path_length: int = MAX_WINDOWS_PATH_LENGTH,
) -> Path:
    source_zip = Path(source_zip)
    output_folder = Path(output_folder)

    mapping_rows: list[dict[str, str]] = []

    with zipfile.ZipFile(source_zip, "r") as source:
        plan = _plan_extraction(source)
        longest_path = _windows_length(str(_absolute_path(output_folder))) + 1 + plan.longest_relative_path_length()
        if longest_path > max_path_length:
            raise ExtractionPathTooLongError(_path_too_long_message(source_zip))

        output_folder.mkdir(parents=True, exist_ok=False)
        output_root = output_folder.resolve()

        for entry in plan.entries:
            if entry.sequence is None:
                _safe_output_path(output_root, entry.target_path).mkdir(parents=True, exist_ok=True)
                continue

            folder_path = entry.original_path.parent.as_posix()
            output_path = _unique_file_path(_safe_output_path(output_root, entry.target_path))
            output_path.parent.mkdir(parents=True, exist_ok=True)

            with source.open(entry.info) as original_file, output_path.open("wb") as extracted_file:
                extracted_file.write(original_file.read())
            mapping_rows.append(
                {
                    "FolderPath": "[ZIP ROOT]" if folder_path == "." else folder_path,
                    "GlobalSequence": str(entry.sequence),
                    "NewName": output_path.name,
                    "NewPath": output_path.relative_to(output_root).as_posix(),
                    "OriginalName": entry.original_path.name,
                    "OriginalPath": entry.info.filename,
                }
            )

    mapping_path = _unique_file_path(output_root / MAPPING_FILE_NAME)
    mapping_path.write_text(_build_mapping_csv(mapping_rows), encoding="utf-8", newline="")

    if plan.unsafe_paths:
        raise ZipExtractionWarning(output_folder, plan.unsafe_paths)

    return output_folder


def _plan_extraction(source: zipfile.ZipFile) -> _ExtractionPlan:
    entries: list[_PlannedEntry] = []
    unsafe_paths: list[str] = []
    folder_keys = _folder_keys(source)
    sequence = 0

    for info in source.infolist():
        original_path = _safe_zip_path(info.filename)
        if original_path is None:
            unsafe_paths.append(info.filename)
            continue

        if info.is_dir():
            entries.append(_PlannedEntry(info, original_path, original_path, None))
            continue

        sequence += 1
        new_name = f"{short_name_for_sequence(sequence)}{original_path.suffix}"
        target_path = _path_clear_of_folders(original_path.parent / new_name, folder_keys)
        entries.append(_PlannedEntry(info, original_path, target_path, sequence))

    return _ExtractionPlan(entries, unsafe_paths)


def _folder_keys(source: zipfile.ZipFile) -> set[str]:
    """Every folder the ZIP will create, including ones only implied by a file's path."""
    keys: set[str] = set()
    for info in source.infolist():
        path = _safe_zip_path(info.filename)
        if path is not None:
            folders = [path, *path.parents] if info.is_dir() else path.parents
            keys.update(_path_key(folder) for folder in folders)
    return keys


def _path_key(path: PurePosixPath) -> str:
    # Windows treats "a1.pdf" and "A1.pdf" as the same name.
    return path.as_posix().casefold()


def _path_clear_of_folders(path: PurePosixPath, folder_keys: set[str]) -> PurePosixPath:
    """A ZIP can contain a folder named like a new file, such as "A1.pdf". Number the file
    here, not while extracting, so that the length check sees its final name."""
    candidate = path
    counter = 2
    while _path_key(candidate) in folder_keys:
        candidate = path.with_name(f"{path.stem} ({counter}){path.suffix}")
        counter += 1
    return candidate


def _windows_length(text: str) -> int:
    # Windows counts UTF-16 units, so an emoji is two characters rather than one.
    return len(text.encode("utf-16-le", "surrogatepass")) // 2


def _cut_to_windows_length(text: str, max_length: int) -> str:
    while _windows_length(text) > max_length:
        text = text[:-1]
    return text


def _absolute_path(path: Path) -> Path:
    # Not resolve(): that would turn a mapped drive into its longer UNC path, but
    # people open the files through the path they chose.
    return Path(os.path.abspath(path))


def _path_too_long_message(source_zip: Path) -> str:
    return (
        f"Extracting {source_zip.name} there would make file paths longer than the "
        f"{MAX_WINDOWS_PATH_LENGTH + 1} characters Windows apps can open, so the files would not open. "
        "Choose an extraction folder with a shorter path."
    )


def _safe_zip_path(filename: str) -> PurePosixPath | None:
    path = PurePosixPath(filename)
    if path.is_absolute() or any(part in ("", "..") for part in path.parts):
        return None
    return path


def _safe_output_path(output_root: Path, zip_path: PurePosixPath) -> Path:
    target = output_root.joinpath(*zip_path.parts)
    resolved = target.resolve(strict=False)
    if resolved != output_root and output_root not in resolved.parents:
        raise ValueError(f"Unsafe ZIP path skipped: {zip_path.as_posix()}")
    return target


def _unique_file_path(path: Path) -> Path:
    if not path.exists():
        return path

    counter = 2
    while True:
        candidate = path.with_name(f"{path.stem} ({counter}){path.suffix}")
        if not candidate.exists():
            return candidate
        counter += 1


def _build_mapping_csv(mapping_rows: list[dict[str, str]]) -> str:
    output = io.StringIO(newline="")
    fieldnames = ["RowType", "FolderPath", "GlobalSequence", "NewName", "NewPath", "OriginalName", "OriginalPath"]
    writer = csv.DictWriter(output, fieldnames=fieldnames)
    writer.writeheader()

    folders = list(dict.fromkeys(row["FolderPath"] for row in mapping_rows))
    rows_by_folder = {folder: [row for row in mapping_rows if row["FolderPath"] == folder] for folder in folders}
    for folder in folders:
        writer.writerow(
            {
                "RowType": "Folder",
                "FolderPath": folder,
                "GlobalSequence": "",
                "NewName": "",
                "NewPath": "",
                "OriginalName": "",
                "OriginalPath": "",
            }
        )
        for row in rows_by_folder[folder]:
            writer.writerow({"RowType": "File", **row})

    return output.getvalue()
