from __future__ import annotations

from io import BytesIO
from typing import Any, Iterable

import pandas as pd
import plotly.express as px
import streamlit as st


APP_VERSION = "0.1.0"
EXCEL_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
DEFAULT_OPACITY = 0.85


def clean_sheet_name(name: str) -> str:
    invalidChars = set(r"[]:*?/\\")
    cleaned = "".join("_" if char in invalidChars else char for char in name).strip()
    return (cleaned or "sheet")[:31]


def numeric_columns(df: pd.DataFrame) -> list[str]:
    return df.select_dtypes(include="number").columns.tolist()


def column_options(columns: Iterable[str], includeNone: bool = True) -> list[str]:
    options = list(columns)
    return ["None", *options] if includeNone else options


def optional_column(label: str, columns: list[str], key: str) -> str | None:
    value = st.selectbox(label, column_options(columns), key=key)
    return None if value == "None" else value


def parse_number_list(rawValue: str) -> list[float]:
    values: list[float] = []

    for item in rawValue.split(","):
        item = item.strip()
        if item:
            values.append(float(item))

    return values


def parse_range(rawValue: str) -> list[float] | None:
    values = parse_number_list(rawValue)
    return values[:2] if len(values) == 2 else None


def workbook_with_meltdown(
    sheets: dict[str, pd.DataFrame], selectedSheet: str, meltedDf: pd.DataFrame
) -> bytes:
    output = BytesIO()
    meltdownSheet = clean_sheet_name(f"{selectedSheet}- meltdown")

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheetName, df in sheets.items():
            df.to_excel(writer, index=False, sheet_name=clean_sheet_name(sheetName))
        meltedDf.to_excel(writer, index=False, sheet_name=meltdownSheet)

    output.seek(0)
    return output.getvalue()


def load_excel_workbook(uploadedFile: Any) -> dict[str, pd.DataFrame] | None:
    try:
        sheets = pd.read_excel(uploadedFile, sheet_name=None)
    except Exception as exc:
        st.error(f"Unable to read Excel file: {exc}")
        return None

    if not sheets:
        st.warning("The uploaded workbook does not contain any worksheets.")
        return None

    return sheets


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    normalizedDf = df.copy()
    normalizedDf.columns = normalizedDf.columns.astype(str).tolist()
    return normalizedDf


def render_page_header() -> None:
    st.set_page_config(page_title="p-chart", page_icon=":bar_chart:", layout="wide")
    st.title("p-chart")
    st.caption(f"by cnwang - version {APP_VERSION}")

    with st.sidebar:
        st.header("About")
        st.info(
            "Upload an Excel file, melt selected value columns, then build an "
            "interactive Plotly scatter chart. This about text can be edited later."
        )


def render_upload_section() -> Any | None:
    return st.file_uploader("Upload Excel file", type=["xlsx", "xls"])


def render_worksheet_selector(sheets: dict[str, pd.DataFrame]) -> tuple[str, pd.DataFrame] | None:
    sheetNames = list(sheets.keys())
    selectedSheet = st.selectbox("Worksheet", sheetNames)
    sourceDf = normalize_columns(sheets[selectedSheet])

    if sourceDf.empty:
        st.warning("The selected worksheet is empty.")
        return None

    return selectedSheet, sourceDf


def render_meltdown_controls(sourceDf: pd.DataFrame) -> tuple[list[str], list[str]] | None:
    columns = sourceDf.columns.tolist()
    meltCol1, meltCol2 = st.columns([2, 3])

    with meltCol1:
        defaultValues = numeric_columns(sourceDf) or columns
        valueColumns = st.multiselect(
            "Value columns",
            columns,
            default=defaultValues[: min(3, len(defaultValues))],
            help="These columns will be melted into variable/value rows.",
        )

    with meltCol2:
        availableIdColumns = [column for column in columns if column not in valueColumns]
        idColumns = st.multiselect(
            "ID columns",
            availableIdColumns,
            default=availableIdColumns,
            help="Columns kept as identifiers during melt.",
        )

    if not valueColumns:
        st.warning("Please choose at least one value column to melt.")
        return None

    return valueColumns, idColumns


def melt_source_data(
    sourceDf: pd.DataFrame, valueColumns: list[str], idColumns: list[str]
) -> pd.DataFrame:
    return sourceDf.melt(
        id_vars=idColumns,
        value_vars=valueColumns,
        var_name="variable",
        value_name="value",
    )


def render_meltdown_section(
    sheets: dict[str, pd.DataFrame],
    selectedSheet: str,
    sourceDf: pd.DataFrame,
    uploadedFileName: str,
) -> tuple[pd.DataFrame, list[str]] | None:
    st.subheader("1. Meltdown")
    controls = render_meltdown_controls(sourceDf)

    if controls is None:
        return None

    valueColumns, idColumns = controls
    meltedDf = melt_source_data(sourceDf, valueColumns, idColumns)

    previewCol, downloadCol = st.columns([3, 1])
    with previewCol:
        st.dataframe(meltedDf, use_container_width=True, height=260)

    with downloadCol:
        fileStem = uploadedFileName.rsplit(".", 1)[0]
        st.download_button(
            "Download Excel",
            data=workbook_with_meltdown(sheets, selectedSheet, meltedDf),
            file_name=f"{fileStem}_with_meltdown.xlsx",
            mime=EXCEL_MIME,
            use_container_width=True,
        )

    return meltedDf, idColumns


def render_scatter_mapping_controls(
    meltedDf: pd.DataFrame, idColumns: list[str]
) -> dict[str, Any]:
    meltedColumns = meltedDf.columns.tolist()
    plotCol1, plotCol2, plotCol3 = st.columns(3)

    with plotCol1:
        xColumn = st.selectbox("X column", meltedColumns, index=0)
        yDefault = meltedColumns.index("value") if "value" in meltedColumns else 0
        yColumn = st.selectbox("Y column", meltedColumns, index=yDefault)
        seriesColumn = optional_column("Series column", meltedColumns, "seriesColumn")

    with plotCol2:
        symbolColumn = optional_column("Symbol by", meltedColumns, "symbolColumn")
        colorColumn = optional_column("Color by", meltedColumns, "colorColumn")
        sizeColumn = optional_column("Size by", numeric_columns(meltedDf), "sizeColumn")

    with plotCol3:
        opacityColumn = optional_column("Opacity by", numeric_columns(meltedDf), "opacityColumn")
        hoverColumns = st.multiselect(
            "Hover columns",
            meltedColumns,
            default=[column for column in idColumns[:3] if column in meltedColumns],
        )

    return {
        "xColumn": xColumn,
        "yColumn": yColumn,
        "seriesColumn": seriesColumn,
        "symbolColumn": symbolColumn,
        "colorColumn": colorColumn,
        "sizeColumn": sizeColumn,
        "opacityColumn": opacityColumn,
        "hoverColumns": hoverColumns,
    }


def render_chart_options(xColumn: str, yColumn: str) -> dict[str, Any] | None:
    st.markdown("**Chart Options**")
    chartTitle = st.text_input("Title", value="p-chart")
    xAxisTitle = st.text_input("X-axis title", value=xColumn)
    yAxisTitle = st.text_input("Y-axis title", value=yColumn)
    showLegend = st.checkbox("Show legend", value=True)

    xRangeText = st.text_input("X range", placeholder="min,max")
    yRangeText = st.text_input("Y range", placeholder="min,max")
    hLinesText = st.text_input("H-line values", placeholder="10,20")
    vLinesText = st.text_input("V-line values", placeholder="5,15")

    try:
        hLines = parse_number_list(hLinesText)
        vLines = parse_number_list(vLinesText)
        xRange = parse_range(xRangeText)
        yRange = parse_range(yRangeText)
    except ValueError:
        st.error("Range, H-line, and V-line inputs must be comma-separated numbers.")
        return None

    return {
        "chartTitle": chartTitle,
        "xAxisTitle": xAxisTitle,
        "yAxisTitle": yAxisTitle,
        "showLegend": showLegend,
        "xRange": xRange,
        "yRange": yRange,
        "hLines": hLines,
        "vLines": vLines,
    }


def add_opacity_column(plotDf: pd.DataFrame, opacityColumn: str | None) -> pd.DataFrame:
    plotDf = plotDf.copy()
    plotDf["_row_id"] = range(len(plotDf))

    if not opacityColumn:
        plotDf["_opacity"] = DEFAULT_OPACITY
        return plotDf

    opacityValues = pd.to_numeric(plotDf[opacityColumn], errors="coerce")
    if opacityValues.notna().any() and opacityValues.max() != opacityValues.min():
        plotDf["_opacity"] = 0.2 + 0.8 * (
            (opacityValues - opacityValues.min()) / (opacityValues.max() - opacityValues.min())
        )
    else:
        plotDf["_opacity"] = 0.8

    return plotDf


def apply_trace_opacity(fig: Any, plotDf: pd.DataFrame, opacityColumn: str | None) -> None:
    if not opacityColumn:
        return

    for trace in fig.data:
        if trace.customdata is None:
            continue
        rowIds = [int(row[0]) for row in trace.customdata]
        trace.marker.opacity = plotDf.loc[rowIds, "_opacity"].tolist()


def add_reference_lines(fig: Any, hLines: list[float], vLines: list[float]) -> None:
    for yValue in hLines:
        fig.add_hline(y=yValue, line_color="red", line_dash="dash", line_width=1.5)
    for xValue in vLines:
        fig.add_vline(x=xValue, line_color="red", line_dash="dash", line_width=1.5)


def build_scatter_figure(
    meltedDf: pd.DataFrame, mapping: dict[str, Any], options: dict[str, Any]
) -> Any:
    plotDf = add_opacity_column(meltedDf, mapping["opacityColumn"])
    legendTitle = mapping["seriesColumn"] or mapping["colorColumn"] or ""

    fig = px.scatter(
        plotDf,
        x=mapping["xColumn"],
        y=mapping["yColumn"],
        color=mapping["colorColumn"] or mapping["seriesColumn"],
        symbol=mapping["symbolColumn"],
        size=mapping["sizeColumn"],
        custom_data=["_row_id"],
        hover_data=mapping["hoverColumns"] or None,
        opacity=DEFAULT_OPACITY,
        title=options["chartTitle"],
    )

    apply_trace_opacity(fig, plotDf, mapping["opacityColumn"])

    fig.update_layout(
        xaxis_title=options["xAxisTitle"],
        yaxis_title=options["yAxisTitle"],
        showlegend=options["showLegend"],
        legend_title_text=legendTitle,
        margin={"l": 48, "r": 24, "t": 72, "b": 48},
    )

    if options["xRange"]:
        fig.update_xaxes(range=options["xRange"])
    if options["yRange"]:
        fig.update_yaxes(range=options["yRange"])

    add_reference_lines(fig, options["hLines"], options["vLines"])
    return fig


def render_scatter_section(meltedDf: pd.DataFrame, idColumns: list[str]) -> None:
    st.subheader("2. Scatter Plot")
    mapping = render_scatter_mapping_controls(meltedDf, idColumns)
    chartCol, optionsCol = st.columns([3, 1])

    with optionsCol:
        options = render_chart_options(mapping["xColumn"], mapping["yColumn"])

    if options is None:
        return

    fig = build_scatter_figure(meltedDf, mapping, options)
    with chartCol:
        st.plotly_chart(fig, use_container_width=True)


def main() -> None:
    render_page_header()
    uploadedFile = render_upload_section()

    if uploadedFile is None:
        st.empty()
        return

    sheets = load_excel_workbook(uploadedFile)
    if sheets is None:
        return

    worksheet = render_worksheet_selector(sheets)
    if worksheet is None:
        return

    selectedSheet, sourceDf = worksheet
    meltdown = render_meltdown_section(sheets, selectedSheet, sourceDf, uploadedFile.name)
    if meltdown is None:
        return

    meltedDf, idColumns = meltdown
    render_scatter_section(meltedDf, idColumns)


if __name__ == "__main__":
    main()
