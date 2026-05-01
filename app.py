from __future__ import annotations

from io import BytesIO
from typing import Iterable

import pandas as pd
import plotly.express as px
import streamlit as st


APP_VERSION = "0.1.0"


def clean_sheet_name(name: str) -> str:
    invalidChars = set(r"[]:*?/\\")
    cleaned = "".join("_" if char in invalidChars else char for char in name).strip()
    return (cleaned or "sheet")[:31]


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


def numeric_columns(df: pd.DataFrame) -> list[str]:
    return df.select_dtypes(include="number").columns.tolist()


def column_options(columns: Iterable[str], include_none: bool = True) -> list[str]:
    options = list(columns)
    return ["None", *options] if include_none else options


def optional_column(label: str, columns: list[str], key: str) -> str | None:
    value = st.selectbox(label, column_options(columns), key=key)
    return None if value == "None" else value


def add_reference_lines(fig, hLines: list[float], vLines: list[float]) -> None:
    for yValue in hLines:
        fig.add_hline(y=yValue, line_color="red", line_dash="dash", line_width=1.5)
    for xValue in vLines:
        fig.add_vline(x=xValue, line_color="red", line_dash="dash", line_width=1.5)


st.set_page_config(page_title="p-chart", page_icon=":bar_chart:", layout="wide")

st.title("p-chart")
st.caption(f"by cnwang - version {APP_VERSION}")

with st.sidebar:
    st.header("About")
    st.info(
        "Upload an Excel file, melt selected value columns, then build an interactive "
        "Plotly scatter chart. This about text can be edited later."
    )

uploadedFile = st.file_uploader("Upload Excel file", type=["xlsx", "xls"])

if uploadedFile is None:
    st.empty()
    st.stop()

try:
    sheets = pd.read_excel(uploadedFile, sheet_name=None)
except Exception as exc:
    st.error(f"Unable to read Excel file: {exc}")
    st.stop()

if not sheets:
    st.warning("The uploaded workbook does not contain any worksheets.")
    st.stop()

sheetNames = list(sheets.keys())
selectedSheet = st.selectbox("Worksheet", sheetNames)
sourceDf = sheets[selectedSheet]

if sourceDf.empty:
    st.warning("The selected worksheet is empty.")
    st.stop()

columns = sourceDf.columns.astype(str).tolist()
sourceDf.columns = columns

st.subheader("1. Meltdown")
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
    st.stop()

meltedDf = sourceDf.melt(
    id_vars=idColumns,
    value_vars=valueColumns,
    var_name="variable",
    value_name="value",
)
meltedColumns = meltedDf.columns.tolist()

previewCol, downloadCol = st.columns([3, 1])
with previewCol:
    st.dataframe(meltedDf, use_container_width=True, height=260)

with downloadCol:
    st.download_button(
        "Download Excel",
        data=workbook_with_meltdown(sheets, selectedSheet, meltedDf),
        file_name=f"{uploadedFile.name.rsplit('.', 1)[0]}_with_meltdown.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

st.subheader("2. Scatter Plot")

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

plotDf = meltedDf.copy()
plotDf["_row_id"] = range(len(plotDf))

if opacityColumn:
    opacityValues = pd.to_numeric(plotDf[opacityColumn], errors="coerce")
    if opacityValues.notna().any() and opacityValues.max() != opacityValues.min():
        plotDf["_opacity"] = 0.2 + 0.8 * (
            (opacityValues - opacityValues.min()) / (opacityValues.max() - opacityValues.min())
        )
    else:
        plotDf["_opacity"] = 0.8
else:
    plotDf["_opacity"] = 0.85

chartCol, optionsCol = st.columns([3, 1])

with optionsCol:
    st.markdown("**Chart Options**")
    chartTitle = st.text_input("Title", value="p-chart")
    xAxisTitle = st.text_input("X-axis title", value=xColumn)
    yAxisTitle = st.text_input("Y-axis title", value=yColumn)
    showLegend = st.checkbox("Show legend", value=True)

    xRangeText = st.text_input("X range", placeholder="min,max")
    yRangeText = st.text_input("Y range", placeholder="min,max")
    hLinesText = st.text_input("H-line values", placeholder="10,20")
    vLinesText = st.text_input("V-line values", placeholder="5,15")


def parse_number_list(rawValue: str) -> list[float]:
    values: list[float] = []
    for item in rawValue.split(","):
        item = item.strip()
        if not item:
            continue
        values.append(float(item))
    return values


def parse_range(rawValue: str) -> list[float] | None:
    values = parse_number_list(rawValue)
    return values[:2] if len(values) == 2 else None


try:
    hLines = parse_number_list(hLinesText)
    vLines = parse_number_list(vLinesText)
    xRange = parse_range(xRangeText)
    yRange = parse_range(yRangeText)
except ValueError:
    st.error("Range, H-line, and V-line inputs must be comma-separated numbers.")
    st.stop()

fig = px.scatter(
    plotDf,
    x=xColumn,
    y=yColumn,
    color=colorColumn or seriesColumn,
    symbol=symbolColumn,
    size=sizeColumn,
    custom_data=["_row_id"],
    hover_data=hoverColumns or None,
    opacity=0.85,
    title=chartTitle,
)

if opacityColumn:
    for trace in fig.data:
        if trace.customdata is None:
            continue
        rowIds = [int(row[0]) for row in trace.customdata]
        trace.marker.opacity = plotDf.loc[rowIds, "_opacity"].tolist()

fig.update_layout(
    xaxis_title=xAxisTitle,
    yaxis_title=yAxisTitle,
    showlegend=showLegend,
    legend_title_text=seriesColumn or colorColumn or "",
    margin={"l": 48, "r": 24, "t": 72, "b": 48},
)

if xRange:
    fig.update_xaxes(range=xRange)
if yRange:
    fig.update_yaxes(range=yRange)

add_reference_lines(fig, hLines, vLines)

with chartCol:
    st.plotly_chart(fig, use_container_width=True)
