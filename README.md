# p-chart

Streamlit app for uploading an Excel workbook, melting selected value columns, and drawing a Plotly scatter chart.

## Run

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Features

- Upload `.xlsx` or `.xls` files.
- Select worksheet and value columns for `pandas.melt`.
- Download a workbook with an added worksheet named `{worksheet}- meltdown`.
- Build Plotly scatter charts with controls for x, y, series, symbol, color, size, and opacity.
- Edit chart title, axis titles, axis ranges, legend visibility, h-lines, and v-lines.

## Naming Style

- Variables: `camelStyle`
- Functions: `snake_style`
- Classes: `CapitalCamelStyle`
- Constants: `CAPITAL`
