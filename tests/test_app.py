from base64 import b64decode
from datetime import datetime
from io import BytesIO
import json
from pathlib import Path
from struct import unpack

import pytest
from openpyxl import Workbook
from streamlit.testing.v1 import AppTest


def test_sample_cleaning_and_reset_are_session_local():
    app_file = Path(__file__).resolve().parents[1] / "app.py"
    app = AppTest.from_file(str(app_file)).run()
    assert not app.exception
    assert not app.metric

    app.button[0].click().run()
    assert not app.exception
    assert [card.value for card in app.metric][:2] == ["1.000", "12"]
    assert app.metric[3].value == "15"

    app.checkbox[0].check()
    app.radio[0].set_value("Eksik hücreleri doldur")
    next(button for button in app.button if button.label == "Temizlemeyi uygula").click().run()
    assert not app.exception
    assert [card.value for card in app.metric] == ["985", "12", "0", "0"]
    assert len(app.session_state["original"]) == 1000

    other_session = AppTest.from_file(str(app_file)).run()
    assert not other_session.metric
    next(button for button in app.button if button.label == "Orijinale dön").click().run()
    assert not app.exception
    assert app.metric[0].value == "1.000"


@pytest.fixture
def dashboard():
    return AppTest.from_file(str(Path(__file__).resolve().parents[1] / "app.py")).run()


def test_csv_numeric_aggregations_and_preview_survive_chart_changes(dashboard):
    csv = b"Date,Cost,Units\n2025-01-02,3,1\n2025-01-03,5,2\n2025-01-04,,3\n2025-02-05,6,4\n"
    dashboard.file_uploader[0].set_value(("sales.csv", csv, "text/csv")).run()
    for aggregation, binary_format, expected in (
        ("Toplam", "<2d", (8, 6)), ("Ortalama", "<2d", (4, 6)), ("Adet", "<2b", (2, 1)),
    ):
        dashboard.selectbox(key="chart_aggregation").set_value(aggregation).run()
        chart = json.loads(dashboard.get("plotly_chart")[0].proto.spec)
        assert unpack(binary_format, b64decode(chart["data"][0]["y"]["bdata"])) == expected
        title = "dolu değer adedi" if aggregation == "Adet" else aggregation.lower()
        assert any(f"Aylık {title} · Cost" in item.value for item in dashboard.markdown)

    dashboard.radio[0].set_value("Eksik satırları kaldır")
    next(button for button in dashboard.button if button.label == "Temizlemeyi uygula").click().run()
    assert dashboard.session_state.preview == "Temizleme sonucu"
    assert len(dashboard.dataframe[0].value) == 3
    dashboard.selectbox(key="chart_measure").set_value("Units").run()
    assert not dashboard.exception
    assert dashboard.session_state.preview == "Temizleme sonucu"
    assert len(dashboard.session_state.cleaned) == 3
    assert len(dashboard.session_state.original) == 4
    assert any("Önce %91,7 → Sonra %100" in item.value for item in dashboard.caption)
    dashboard.session_state.preview = "Orijinal veri"
    dashboard.run()
    assert len(dashboard.dataframe[0].value) == 4


def test_xlsx_dates_and_text_only_sheet_fallback(dashboard):
    workbook = Workbook()
    workbook.active.title = "Dates"
    workbook.active.append(["Order date"])
    workbook.active.append([datetime(2025, 1, 1)])
    words = workbook.create_sheet("Regions")
    words.append(["Region"])
    words.append(["Ege"])
    words.append(["Marmara"])
    output = BytesIO()
    workbook.save(output)
    dashboard.file_uploader[0].set_value(("sales.xlsx", output.getvalue(),
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")).run()
    assert not dashboard.exception
    assert any("Aylık satır sayısı" in item.value for item in dashboard.markdown)
    dashboard.selectbox[0].set_value("Regions").run()
    assert not dashboard.exception
    assert any("Region bazında satır sayısı" in item.value for item in dashboard.markdown)
    assert dashboard.get("plotly_chart")
    assert any("Tüm hücreler dolu" in message.value for message in dashboard.success)


def test_empty_cleanup_explains_chart_and_completeness(dashboard):
    dashboard.file_uploader[0].set_value(("sales.csv", b"City,Cost\n,1\n,2\n", "text/csv")).run()
    dashboard.radio[0].set_value("Eksik satırları kaldır")
    next(button for button in dashboard.button if button.label == "Temizlemeyi uygula").click().run()
    assert not dashboard.exception
    assert not dashboard.get("plotly_chart")
    assert any("grafik oluşturmak" in item.value.lower() for item in dashboard.info)
    assert any("Önce %50 → Sonra %0" in item.value for item in dashboard.caption)
    assert dashboard.dataframe[0].value.empty
