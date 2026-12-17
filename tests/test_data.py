from io import BytesIO
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import Workbook
from pandas.testing import assert_frame_equal

from autoreport.data import DataError, clean_table, date_series, profile_table, read_table, workbook_sheets


@pytest.mark.parametrize("separator, encoding", [(",", "utf-8-sig"), (";", "cp1254"), ("\t", "utf-8")])
def test_read_csv(separator, encoding):
    content = f"Şehir{separator}Tutar\nİzmir{separator}150\nBursa{separator}\n"
    frame = read_table("SALES.CSV", content.encode(encoding))
    assert frame.columns.tolist() == ["Şehir", "Tutar"]
    assert frame["Şehir"].tolist() == ["İzmir", "Bursa"]
    assert profile_table(frame).missing_cells == 1


def test_read_selected_sheet():
    workbook = Workbook()
    workbook.active.title = "Empty"
    sheet = workbook.create_sheet("Sales")
    sheet.append(["Region", "Value"])
    sheet.append(["Ege", 42])
    output = BytesIO()
    workbook.save(output)
    content = output.getvalue()
    assert workbook_sheets(content) == ["Empty", "Sales"]
    assert read_table("sales.xlsx", content, "Sales").iloc[0].tolist() == ["Ege", 42]
    with pytest.raises(DataError):
        read_table("sales.xlsx", content, "Empty")


@pytest.mark.parametrize(
    "name, content",
    [
        ("empty.csv", b""),
        ("headers.csv", b"one,two\n"),
        ("bad.csv", b"a,b\n1,2,3\n"),
        ("bad.csv", b'a,b\n1,"unterminated\n'),
        ("bad.csv", b"\x00"),
        ("bad.xlsx", b"invalid"),
        ("bad.txt", b"a,b\n1,2"),
    ],
)
def test_invalid_or_empty_file(name, content):
    with pytest.raises(DataError):
        read_table(name, content)


def test_bad_workbook_sheet_listing():
    with pytest.raises(DataError):
        workbook_sheets(b"invalid")


def test_cleanup_preserves_source_and_runs_from_original():
    original = pd.DataFrame(
        {"city": ["İzmir", "İzmir", "  ", "Ankara"], "total": [40.0, 40.0, 100.0, None]}
    )
    saved = original.copy()
    before = profile_table(original)
    assert (before.missing_cells, before.duplicate_rows) == (2, 1)
    assert_frame_equal(clean_table(original), original)
    dropped = clean_table(original, missing="drop", remove_duplicates=True)
    assert dropped.to_dict("records") == [{"city": "İzmir", "total": 40.0}]
    filled = clean_table(original, missing="fill", remove_duplicates=True)
    assert filled["city"].tolist() == ["İzmir", "İzmir", "Ankara"]
    assert filled["total"].tolist() == [40, 100, 40]
    assert profile_table(filled).missing_cells == 0
    assert_frame_equal(original, saved)


def test_fill_completely_empty_columns():
    frame = pd.DataFrame({"Text": pd.Series([None], dtype="string"), "Number": [float("nan")]})
    assert clean_table(frame, missing="fill").iloc[0].tolist() == ["Bilinmiyor", 0]


def test_sample_is_realistic_and_contains_intentional_issues():
    sample = Path(__file__).resolve().parents[1] / "data" / "sample_sales.csv"
    frame = read_table(sample.name, sample.read_bytes())
    stats = profile_table(frame)
    assert stats.rows == 1000
    assert stats.duplicate_rows == 15
    assert stats.missing_cells >= 83
    assert frame["Şehir"].nunique() > 10
    assert pd.to_datetime(frame["Tarih"]).dt.month.nunique() == 12
    assert frame["Net Satış (₺)"].sum() > 100_000


def test_completeness_counts_blank_cells_and_handles_empty_tables():
    frame = pd.DataFrame({"City": ["İzmir", " "], "Amount": [150, None]})
    assert profile_table(frame).completeness == 0.5
    assert profile_table(clean_table(frame, missing="fill")).completeness == 1
    assert profile_table(frame.iloc[:0]).completeness == 0
    assert profile_table(pd.DataFrame(index=[0])).completeness == 0


def test_dates_distinguish_iso_and_day_first_formats():
    dates = date_series(pd.Series(["2025-02-01", "01.02.2025", "5/3/2025", "123456", "2025-02-31"]))
    assert dates.iloc[:3].dt.strftime("%Y-%m-%d").tolist() == [
        "2025-02-01", "2025-02-01", "2025-03-05",
    ]
    assert dates.iloc[3:].isna().all()
