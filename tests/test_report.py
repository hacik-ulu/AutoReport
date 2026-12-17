from io import BytesIO

import pandas as pd
from openpyxl import load_workbook

from autoreport.data import clean_table, profile_table
from autoreport.report import build_report


def test_workbook_contents_formatting_and_formula_safety():
    text = ["=1+1", "+123", "-123", "@SUM(A1)", "\t=SUM(A1)", "#REF!"]
    source = pd.DataFrame({"=1+2": text + ["=1+1"], "Amount": [2] * 7})
    cleaned = clean_table(source, remove_duplicates=True)
    workbook = load_workbook(
        BytesIO(build_report(cleaned, profile_table(source), profile_table(cleaned)))
    )
    assert workbook.sheetnames == ["Özet", "Eksik Değerler", "Veri"]
    assert workbook["Özet"]["B2"].value == 7
    assert workbook["Özet"]["C2"].value == 6
    data = workbook["Veri"]
    assert data.freeze_panes == "A2"
    assert data.auto_filter.ref == "A1:B7"
    assert data["A1"].font.bold
    assert [(cell.value, cell.data_type) for cell in data["A"]] == [
        (value, "s") for value in ["=1+2", *text]
    ]
    assert data["B2"].value == 2
    assert workbook["Eksik Değerler"]["A2"].data_type == "s"


def test_export_empty_cleanup_result_keeps_headers():
    source = pd.DataFrame({"City": [None], "Total": [2]})
    cleaned = clean_table(source, missing="drop")
    workbook = load_workbook(
        BytesIO(build_report(cleaned, profile_table(source), profile_table(cleaned)))
    )
    assert workbook["Veri"].max_row == 1
    assert workbook["Veri"]["B1"].value == "Total"
    assert workbook["Özet"]["C2"].value == 0
