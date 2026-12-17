"""AutoReport's Turkish Streamlit dashboard."""

from hashlib import sha256
from html import escape
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

from autoreport.data import (
    DataError, Profile, clean_table, date_series, profile_table, read_table, workbook_sheets,
)
from autoreport.report import build_report

SAMPLE = Path(__file__).parent / "data" / "sample_sales.csv"
BLUE = "#2563eb"
ORIGINAL_TAB = "Orijinal veri"
RESULT_TAB = "Temizleme sonucu"
QUALITY_TAB = "Kalite karşılaştırması"
AGGREGATIONS = {"Toplam": "sum", "Ortalama": "mean", "Adet": "count"}
STYLES = """
<style>
.stApp { font-family: Inter, system-ui, sans-serif; }
[data-testid="stHeader"] { background: transparent; }
.block-container { max-width: 1440px; padding: 1.8rem 2.25rem 2rem; }
[data-testid="stSidebar"] { border-right: 1px solid #e6edf6; }
[data-testid="stSidebar"] [data-testid="stVerticalBlock"] { gap: 0.85rem; }
[data-testid="stFileUploaderDropzone"] button * { display: none; }
[data-testid="stFileUploaderDropzone"] button::after { content: "Dosya seç"; }
[data-testid="stFileUploaderDropzoneInstructions"] > * { display: none; }
[data-testid="stFileUploaderDropzoneInstructions"]::after {
    content: "CSV veya XLSX · En fazla 200 MB"; font-size: 0.75rem; color: #475b77;
}
.brand { display: flex; align-items: center; gap: 11px; font-size: 21px;
         font-weight: 760; letter-spacing: -0.7px; color: #142443; margin-bottom: 4px; }
.brand-mark { background: #2563eb; color: white; width: 36px; height: 36px;
              border-radius: 10px; display: grid; place-items: center; font-size: 19px; }
.hero { background: linear-gradient(112deg, #13274b 0%, #1c4284 70%, #2556a4 100%);
        color: #fff; padding: 20px 27px; border-radius: 15px;
        box-shadow: 0 6px 20px #193a6919; }
.hero h1 { color: #fff; margin: 0 0 5px; padding: 0; font-weight: 760;
           font-size: clamp(25px, 3.1vw, 36px); letter-spacing: -1.1px; }
.hero p { color: #dbe8fc; margin: 0; font-size: 15px; }
[data-testid="stMetric"] { background: #fff; padding: 12px 15px; border-radius: 12px;
    border: 1px solid #e6edf6; box-shadow: 0 3px 12px #20385f08; min-height: 94px; }
[data-testid="stMetricValue"] { color: #12254a; font-size: 29px; font-weight: 740; }
[data-testid="stMetricLabel"] { color: #475b77; font-weight: 600; }
[data-testid="stMetricLabel"] [data-testid="stIconMaterial"] {
    background: #f3f6fb; padding: 4px; border-radius: 7px; margin-right: 4px;
}
.st-key-trend-card, .st-key-quality-card {
    background: #fff; border-radius: 13px; box-shadow: 0 3px 12px #20385f08;
}
.completeness { display: flex; align-items: baseline; justify-content: space-between;
    gap: 12px; color: #475b77; font-size: 14px; }
.completeness strong { color: #173563; font-size: 23px; font-variant-numeric: tabular-nums; }
.completeness .improved { color: #147645; }
.st-key-download-row [data-testid="stDownloadButton"] button {
    font-weight: 700; box-shadow: 0 3px 9px #2563eb24;
}
h2, h3 { letter-spacing: -0.45px; }
@media (max-width: 700px) {
  .block-container { padding: 2.8rem 1rem 2rem; }
  .hero { padding: 20px; }
}
</style>
"""

MISSING_OPTIONS = {
    "Olduğu gibi bırak": "keep",
    "Eksik satırları kaldır": "drop",
    "Eksik hücreleri doldur": "fill",
}


def _set_source(key: tuple, filename: str, content: bytes, sheet: str | int = 0) -> None:
    if st.session_state.get("source_key") == key:
        return
    original = read_table(filename, content, sheet)
    st.session_state.source_key = key
    st.session_state.original = original
    st.session_state.source_name = filename if sheet == 0 else f"{filename} · {sheet}"
    st.session_state.pop("cleaned", None)
    st.session_state.preview = ORIGINAL_TAB
    st.session_state.pop("chart_measure", None)


def _sidebar() -> None:
    with st.sidebar:
        st.markdown(
            '<div class="brand"><span class="brand-mark" aria-hidden="true">A</span>AutoReport</div>',
            unsafe_allow_html=True,
        )
        st.subheader("Veri kaynağı")
        uploaded = st.file_uploader("CSV veya Excel dosyası yükleyin", type=["csv", "xlsx"])
        if st.button("Örnek veriyi aç", icon=":material/play_arrow:", width="stretch",
                     disabled=st.session_state.get("source_key") == ("sample",)):
            st.session_state.source_mode = "sample"
        if uploaded is not None:
            content = uploaded.getvalue()
            upload_key = (uploaded.name, sha256(content).hexdigest())
            if upload_key != st.session_state.get("upload_key"):
                st.session_state.update(upload_key=upload_key, source_mode="upload")
        elif st.session_state.pop("upload_key", None) is not None:
            if st.session_state.get("source_mode") == "upload":
                st.session_state.pop("source_mode", None)
                for field in ("source_key", "original", "source_name", "cleaned"):
                    st.session_state.pop(field, None)

        try:
            if st.session_state.get("source_mode") == "sample":
                _set_source(("sample",), SAMPLE.name, SAMPLE.read_bytes())
            elif uploaded is not None:
                sheet = 0
                if Path(uploaded.name).suffix.lower() == ".xlsx":
                    if st.session_state.get("sheet_key") != upload_key:
                        st.session_state.sheet_names = workbook_sheets(content)
                        st.session_state.sheet_key = upload_key
                    sheet = st.selectbox("Excel sayfası", st.session_state.sheet_names,
                                         key=f"sheet_{upload_key[1]}")
                _set_source((*upload_key, sheet), uploaded.name, content, sheet)
        except DataError:
            for field in ("source_key", "original", "source_name", "cleaned"):
                st.session_state.pop(field, None)
            st.error("Dosya okunamadı veya seçili tabloda veri satırı yok.")

        if "original" not in st.session_state:
            return
        st.divider()
        st.subheader("Temizleme seçenekleri")
        with st.form("cleaning"):
            duplicates = st.checkbox("Yinelenen satırları kaldır")
            missing = st.radio("Eksik değerler", list(MISSING_OPTIONS))
            with st.expander("Doldurma nasıl çalışır?"):
                st.caption("Sayısal sütunlarda medyan, diğer sütunlarda en sık değer kullanılır.")
            if st.form_submit_button("Temizlemeyi uygula", width="stretch", type="primary"):
                st.session_state.cleaned = clean_table(
                    st.session_state.original,
                    remove_duplicates=duplicates,
                    missing=MISSING_OPTIONS[missing],
                )
                st.session_state.preview = RESULT_TAB
        if "cleaned" in st.session_state and st.button("Orijinale dön", width="stretch"):
            st.session_state.pop("cleaned")
            st.session_state.preview = ORIGINAL_TAB


def _number(value: int) -> str:
    return f"{value:,}".replace(",", ".")


def _percentage(ratio: float) -> str:
    return f"%{ratio * 100:.1f}".replace(".", ",").removesuffix(",0")


def _metrics(before: Profile, after: Profile, applied: bool) -> None:
    metrics = (
        (":blue[:material/table_rows:] Satır sayısı", before.rows, after.rows, False),
        (":violet[:material/view_column:] Sütun sayısı", before.columns, after.columns, False),
        (":orange[:material/grid_off:] Eksik hücre", before.missing_cells, after.missing_cells, True),
        (":green[:material/content_copy:] Yinelenen satır", before.duplicate_rows,
         after.duplicate_rows, True),
    )
    for card, (label, initial, current, is_quality) in zip(st.columns(4), metrics):
        delta = f"{_number(initial)} → {_number(current)}" if applied else None
        improved = is_quality and after.rows > 0 and current < initial
        card.metric(label, _number(current), delta, delta_color="green" if improved else "off",
                    delta_arrow="down" if improved else "off")


def _draw(fig, *, horizontal: bool = False, height: int = 185) -> None:
    fig.update_layout(
        height=height, margin=dict(l=10, r=12, t=8, b=8), paper_bgcolor="white",
        plot_bgcolor="white", font=dict(family="Inter, system-ui, sans-serif", color="#475b77"),
        showlegend=False, hoverlabel=dict(bgcolor="#173563", font_color="white"),
    )
    fig.update_xaxes(showgrid=horizontal, gridcolor="#e9eef6", fixedrange=False)
    fig.update_yaxes(showgrid=not horizontal, gridcolor="#e9eef6", fixedrange=False)
    st.plotly_chart(fig, width="stretch", config={"displaylogo": False, "displayModeBar": False})


def _chart_dimensions(frame: pd.DataFrame) -> tuple[dict, dict]:
    dates, categories = {}, {}
    for column, values in frame.items():
        if pd.api.types.is_datetime64_any_dtype(values):
            if values.notna().any():
                dates[column] = values.dt.tz_localize(None)
        elif pd.api.types.is_string_dtype(values) or isinstance(values.dtype, pd.CategoricalDtype):
            cleaned = values.astype("string").str.strip()
            cleaned = cleaned.mask(cleaned.eq(""))
            sample = cleaned.dropna().head(20)
            if not sample.empty and date_series(sample).notna().mean() >= 0.8:
                dates[column] = date_series(cleaned)
            elif 1 <= cleaned.nunique() <= 30:
                categories[column] = cleaned
    return dates, categories


def _analysis_chart(frame: pd.DataFrame) -> None:
    title = st.empty()
    if frame.empty:
        title.markdown("#### Veri analizi")
        st.info("Grafik oluşturmak için veri satırı kalmadı.")
        return

    numeric = frame.select_dtypes(include="number").columns.tolist()
    dates, categories = _chart_dimensions(frame)
    monthly = bool(dates)
    dimensions = dates or categories
    if numeric:
        fields = st.columns(2)
        preferred = numeric.index("Net Satış (₺)") if "Net Satış (₺)" in numeric else 0
        measure = fields[0].selectbox("Sayısal sütun", numeric, index=preferred, key="chart_measure")
        aggregation = fields[1].selectbox("Hesaplama", list(AGGREGATIONS), key="chart_aggregation")
        values = frame[measure].replace([float("inf"), float("-inf")], float("nan"))
        operation = AGGREGATIONS[aggregation]
        axis_title = "Dolu değer adedi" if operation == "count" else f"{aggregation} · {measure}"
        label = f"{'dolu değer adedi' if operation == 'count' else aggregation.lower()} · {measure}"
    else:
        values = pd.Series(1, index=frame.index)
        operation = "count"
        axis_title, label = "Satır sayısı", "satır sayısı"

    if dimensions:
        dimension = "Tarih" if "Tarih" in dimensions else next(iter(dimensions))
        groups = dimensions[dimension]
        if monthly:
            groups = groups.dt.to_period("M")
        label = f"Aylık {label}" if monthly else f"{dimension} bazında {label}"
    else:
        groups = pd.Series("Tüm veri", index=frame.index)
        label = f"Tüm veride {label}"

    title.markdown(f"<h4>{escape(label)}</h4>", unsafe_allow_html=True)
    grouped = values.groupby(groups, sort=True)
    result = (grouped.sum(min_count=1) if operation == "sum" else grouped.agg(operation)).dropna()
    if result.empty:
        st.info("Seçilen hesaplama için kullanılabilir değer bulunamadı.")
    elif monthly:
        fig = px.area(x=result.index.to_timestamp(), y=result.values,
                      labels={"x": "Ay", "y": axis_title}, color_discrete_sequence=[BLUE])
        fig.update_traces(mode="lines+markers", line_width=2.5, fillcolor="rgba(37,99,235,0.12)")
        fig.update_xaxes(tickformat="%m/%y", hoverformat="%m/%Y")
        _draw(fig)
    else:
        result = result.nlargest(8).sort_values()
        fig = px.bar(x=result.values, y=result.index.astype(str), orientation="h",
                     labels={"x": axis_title, "y": ""}, color_discrete_sequence=[BLUE])
        _draw(fig, horizontal=True)


def _quality_card(before: Profile, after: Profile, applied: bool) -> None:
    st.markdown("#### Veri kalitesi")
    improved = after.completeness > before.completeness
    tone = ' class="improved"' if improved else ""
    st.markdown(
        '<div class="completeness"><span>Veri doluluk oranı</span>'
        f'<strong{tone}>{_percentage(after.completeness)}</strong></div>',
        unsafe_allow_html=True,
    )
    st.progress(after.completeness)
    if applied:
        comparison = f"Önce {_percentage(before.completeness)} → Sonra {_percentage(after.completeness)}"
        if after.rows and not after.missing_cells:
            comparison += " · :green[:material/check_circle:] Tüm hücreler dolu."
        st.caption(comparison)

    if not after.rows:
        st.info("Veri satırı kalmadı. Orijinal veri önizlemeden erişilebilir.")
        return

    missing = after.missing_by_column
    axis_title, color = "Sütuna göre eksik hücre", "#5a83db"
    if not after.missing_cells:
        if not applied:
            st.success("Tüm hücreler dolu.", icon=":material/check_circle:")
        if not before.missing_cells:
            st.caption(f"{_number(after.rows * after.columns)} dolu hücre · "
                       f"{_number(after.duplicate_rows)} yinelenen satır")
            return
        missing = before.missing_by_column
        axis_title, color = "Sütuna göre giderilen eksik hücre", "#29966a"

    missing = missing[missing > 0].nlargest(6).sort_values()
    fig = px.bar(x=missing.values, y=missing.index.astype(str), orientation="h",
                 labels={"x": axis_title, "y": ""}, color_discrete_sequence=[color])
    _draw(fig, horizontal=True, height=164 if applied else 185)


def _preview(original: pd.DataFrame, current: pd.DataFrame, before: Profile,
             after: Profile, applied: bool) -> None:
    st.subheader("Veri önizlemesi")
    original_tab, result_tab, quality_tab = st.tabs(
        [ORIGINAL_TAB, RESULT_TAB, QUALITY_TAB], key="preview", on_change="rerun",
    )
    if original_tab.open:
        with original_tab:
            st.dataframe(original.head(100), width="stretch", hide_index=True, height=216)
    if result_tab.open:
        with result_tab:
            if applied:
                st.dataframe(current.head(100), width="stretch", hide_index=True, height=216)
            else:
                st.info("Sonucu görmek için temizleme seçeneklerini uygulayın.")
    if quality_tab.open:
        with quality_tab:
            comparison = pd.DataFrame(
                {"Önce": before.missing_by_column, "Sonra": after.missing_by_column}
            )
            st.dataframe(comparison.rename_axis("Sütun").reset_index(),
                         width="stretch", hide_index=True, height=216)


def main() -> None:
    st.set_page_config(page_title="AutoReport | Satış ve Veri Analizi", page_icon="📊", layout="wide")
    st.markdown(STYLES, unsafe_allow_html=True)
    _sidebar()
    st.markdown(
        '<div class="hero"><h1>Veri Kalitesi ve Raporlama</h1>'
        '<p>Verinizi inceleyin, temizleme seçeneklerini uygulayın ve Excel raporunuzu indirin.</p></div>',
        unsafe_allow_html=True,
    )
    if "original" not in st.session_state:
        st.info("Başlamak için bir CSV veya Excel dosyası yükleyin ya da örnek veriyi açın.")
        return
    original = st.session_state.original
    applied = "cleaned" in st.session_state
    current = st.session_state.cleaned if applied else original
    before = profile_table(original)
    after = profile_table(current) if applied else before

    source, download = st.columns([7, 3], vertical_alignment="center")
    source.caption(f"Veri kaynağı · {st.session_state.source_name}")
    if applied:
        if current.empty:
            source.warning("Temizleme sonucunda satır kalmadı.")
        elif original.equals(current):
            source.info("Seçilen işlemler veride değişiklik yapmadı.")
        else:
            source.markdown(":green[:material/check_circle:] **Temizleme tamamlandı.**")
    with download.container(horizontal=True, horizontal_alignment="right", key="download-row"):
        st.download_button(
            "Excel raporunu indir",
            data=lambda: build_report(current, before, after),
            file_name="autoreport.xlsx",
            icon=":material/download:",
            type="primary",
            on_click="ignore",
            help="Özeti, kalite karşılaştırmasını ve ekrandaki veri setini indirir.",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    _metrics(before, after, applied)
    left, right = st.columns([3, 2])
    with left.container(border=True, key="trend-card"):
        _analysis_chart(current)
    with right.container(border=True, key="quality-card"):
        _quality_card(before, after, applied)
    _preview(original, current, before, after, applied)


if __name__ == "__main__":
    main()
