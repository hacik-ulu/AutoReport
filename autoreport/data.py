"""Read, profile and clean tabular data without mutating the source."""

import csv
from dataclasses import dataclass
from io import BytesIO, StringIO
from pathlib import Path
from typing import Literal
from zipfile import BadZipFile

import pandas as pd
from openpyxl.utils.exceptions import InvalidFileException

MissingStrategy = Literal["keep", "drop", "fill"]


class DataError(ValueError):
    """The input could not be read as a supported table."""


@dataclass(frozen=True)
class Profile:
    rows: int
    columns: int
    missing_by_column: pd.Series
    duplicate_rows: int

    @property
    def missing_cells(self) -> int:
        return int(self.missing_by_column.sum())

    @property
    def completeness(self) -> float:
        total_cells = self.rows * self.columns
        return (total_cells - self.missing_cells) / total_cells if total_cells else 0.0


def date_series(values: pd.Series) -> pd.Series:
    """Parse native dates, ISO dates and day-first dates without guessing numbers."""
    if pd.api.types.is_datetime64_any_dtype(values):
        return values
    if not pd.api.types.is_string_dtype(values):
        return pd.Series(pd.NaT, index=values.index, dtype="datetime64[ns]")
    text = values.astype("string").str.strip()
    iso = text.str.fullmatch(r"\d{4}-\d{2}-\d{2}(?:[ T].*)?", na=False)
    local = text.str.fullmatch(r"\d{1,2}[./-]\d{1,2}[./-]\d{4}", na=False)
    dates = pd.to_datetime(text.where(iso), format="ISO8601", errors="coerce", utc=True)
    dates.loc[local] = pd.to_datetime(text.loc[local], format="mixed", dayfirst=True,
                                      errors="coerce", utc=True)
    return dates.dt.tz_localize(None)


def workbook_sheets(content: bytes) -> list[str]:
    try:
        with pd.ExcelFile(BytesIO(content), engine="openpyxl") as workbook:
            sheets = workbook.sheet_names
    except (BadZipFile, InvalidFileException, ValueError, KeyError, OSError, SyntaxError) as error:
        raise DataError("Invalid Excel workbook.") from error
    if not sheets:
        raise DataError("The workbook contains no worksheets.")
    return sheets


def read_table(filename: str, content: bytes, sheet: str | int = 0) -> pd.DataFrame:
    suffix = Path(filename).suffix.lower()
    try:
        if suffix == ".csv":
            try:
                source = content.decode("utf-8-sig")
            except UnicodeDecodeError:
                source = content.decode("cp1254")
            if "\x00" in source:
                raise DataError("Invalid CSV content.")
            if not source.strip():
                raise DataError("Empty input.")
            try:
                delimiter = csv.Sniffer().sniff(source[:8192], delimiters=",;\t").delimiter
            except csv.Error:
                header = next(line for line in source.splitlines() if line.strip())
                try:
                    delimiter = csv.Sniffer().sniff(header, delimiters=",;\t").delimiter
                except csv.Error:
                    delimiter = ","
            reader = csv.reader(StringIO(source), delimiter=delimiter, strict=True)
            header = next((row for row in reader if row), [])
            if any(len(row) != len(header) for row in reader if row):
                raise DataError("Inconsistent CSV column counts.")
            frame = pd.read_csv(
                StringIO(source), sep=delimiter, keep_default_na=False, na_values=[""]
            )
        elif suffix == ".xlsx":
            frame = pd.read_excel(BytesIO(content), sheet_name=sheet, engine="openpyxl",
                                  keep_default_na=False, na_values=[""])
        else:
            raise DataError("Unsupported file extension.")
    except DataError:
        raise
    except (BadZipFile, InvalidFileException, ValueError, KeyError, OSError, SyntaxError, csv.Error) as error:
        raise DataError("Unreadable input.") from error
    if frame.empty:
        raise DataError("The table contains no data rows.")
    return frame


def _missing_mask(frame: pd.DataFrame) -> pd.DataFrame:
    missing = frame.isna()
    for column in frame.select_dtypes(include=["object", "string"]).columns:
        missing[column] |= frame[column].astype("string").str.strip().eq("").fillna(False)
    return missing


def profile_table(frame: pd.DataFrame) -> Profile:
    return Profile(len(frame), len(frame.columns), _missing_mask(frame).sum(),
                   int(frame.duplicated().sum()))


def clean_table(frame: pd.DataFrame, *, remove_duplicates: bool = False,
                missing: MissingStrategy = "keep") -> pd.DataFrame:
    result = frame.copy()
    if missing == "drop":
        result = result.loc[~_missing_mask(result).any(axis=1)]
    elif missing == "fill":
        result = result.mask(_missing_mask(result))
        for column in result.columns[result.isna().any()]:
            values = result[column]
            if pd.api.types.is_numeric_dtype(values) and not pd.api.types.is_bool_dtype(values):
                median = values.median() if values.notna().any() else 0
                result[column] = values.fillna(median)
            else:
                mode = values.mode()
                if not mode.empty:
                    result[column] = values.fillna(mode.iloc[0])
                else:
                    result[column] = values.astype("object").fillna("Bilinmiyor")
    if remove_duplicates:
        result = result.drop_duplicates()
    return result.reset_index(drop=True)
