import csv
import json
import shutil
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image, ImageDraw, ImageFont


SOURCE = Path("/Users/tinakralimarkova/Downloads/UFO statistics.xlsx - Sheet1.csv")
OUT_DIR = Path("/Users/tinakralimarkova/ufo_statistics/output")
WORKBOOK_PATH = OUT_DIR / "ufo_statistics_visualization.xlsx"
PNG_PATH = OUT_DIR / "ufo_statistics_timeline.png"
HTML_PATH = OUT_DIR / "ufo_statistics_plotly.html"
LOCAL_PLOTLY_JS = OUT_DIR / "plotly.min.js"
PLOTLY_JS_SOURCE = Path(
    "/Users/tinakralimarkova/.cache/uv/archive-v0/mgIQ3RIvr3Ic6wLOWeRdE/plotly/package_data/plotly.min.js"
)


SERIES = [
    ("Project Blue Book", 1, "2563eb"),
    ("NUFORC", 2, "16a34a"),
    ("USA sum", 22, "111827"),
    ("Great Britain official sightings", 24, "dc2626"),
    ("Germany sum", 26, "f59e0b"),
]


def num(value):
    value = str(value).strip()
    if not value:
        return None
    try:
        return int(float(value))
    except ValueError:
        return None


def read_data():
    with SOURCE.open(newline="", encoding="utf-8-sig") as handle:
        rows = list(csv.reader(handle))

    data = []
    for row in rows[1:]:
        year = num(row[0] if row else "")
        if year is None:
            continue
        item = {"Year": year}
        for label, col, _color in SERIES:
            item[label] = num(row[col]) if col < len(row) else None
        data.append(item)
    return rows, data


def add_sheet_header(ws, title, subtitle=None, last_col=6):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    ws["A1"] = title
    ws["A1"].font = Font(size=18, bold=True, color="111827")
    ws["A1"].fill = PatternFill("solid", fgColor="EAF2FF")
    ws["A1"].alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 28
    if subtitle:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
        ws["A2"] = subtitle
        ws["A2"].font = Font(size=10, color="475569")
        ws["A2"].alignment = Alignment(wrap_text=True)


def build_workbook(raw_rows, data):
    wb = Workbook()
    ws = wb.active
    ws.title = "Chart Data"
    add_sheet_header(
        ws,
        "UFO Sightings Timeline",
        "Annual totals extracted from the source CSV. Blank cells mean the source had no value for that year.",
        last_col=6,
    )

    headers = ["Year"] + [label for label, _col, _color in SERIES]
    for col_index, header in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col_index, value=header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1E3A8A")
        cell.alignment = Alignment(horizontal="center")

    for row_index, item in enumerate(data, 5):
        for col_index, header in enumerate(headers, 1):
            ws.cell(row=row_index, column=col_index, value=item.get(header))

    widths = [10, 20, 14, 12, 30, 14]
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.freeze_panes = "A5"

    raw = wb.create_sheet("Source CSV")
    for row_index, row in enumerate(raw_rows, 1):
        for col_index, value in enumerate(row, 1):
            raw.cell(row=row_index, column=col_index, value=value)
    raw.freeze_panes = "A2"
    for idx in range(1, 32):
        raw.column_dimensions[get_column_letter(idx)].width = 13

    charts = wb.create_sheet("Charts")
    add_sheet_header(
        charts,
        "Graphical Representation",
        "Two native Excel charts: USA reporting series and cross-country annual totals.",
        last_col=12,
    )

    max_row = 4 + len(data)

    us_chart = LineChart()
    us_chart.title = "USA UFO Sightings by Source"
    us_chart.y_axis.title = "Sightings"
    us_chart.x_axis.title = "Year"
    us_chart.height = 9
    us_chart.width = 22
    us_chart.style = 13
    us_chart.add_data(Reference(ws, min_col=2, max_col=4, min_row=4, max_row=max_row), titles_from_data=True)
    us_chart.set_categories(Reference(ws, min_col=1, min_row=5, max_row=max_row))
    us_chart.dataLabels = DataLabelList()
    us_chart.dataLabels.showVal = False
    charts.add_chart(us_chart, "A4")

    intl_chart = LineChart()
    intl_chart.title = "Annual UFO Sightings: USA, Great Britain, Germany"
    intl_chart.y_axis.title = "Sightings"
    intl_chart.x_axis.title = "Year"
    intl_chart.height = 9
    intl_chart.width = 22
    intl_chart.style = 13
    intl_chart.add_data(Reference(ws, min_col=4, max_col=6, min_row=4, max_row=max_row), titles_from_data=True)
    intl_chart.set_categories(Reference(ws, min_col=1, min_row=5, max_row=max_row))
    intl_chart.dataLabels = DataLabelList()
    intl_chart.dataLabels.showVal = False
    charts.add_chart(intl_chart, "A24")

    summary = wb.create_sheet("Highlights")
    add_sheet_header(summary, "Highlights", "Key peaks from the annual UFO sighting totals.", last_col=4)
    summary_headers = ["Series", "Peak year", "Peak sightings", "Years with data"]
    for col_index, header in enumerate(summary_headers, 1):
        cell = summary.cell(row=4, column=col_index, value=header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1E3A8A")
    for row_index, (label, _col, _color) in enumerate(SERIES, 5):
        values = [(item["Year"], item[label]) for item in data if item[label] is not None]
        peak_year, peak_value = max(values, key=lambda pair: pair[1])
        summary.cell(row=row_index, column=1, value=label)
        summary.cell(row=row_index, column=2, value=peak_year)
        summary.cell(row=row_index, column=3, value=peak_value)
        summary.cell(row=row_index, column=4, value=len(values))
    for idx, width in enumerate([32, 12, 16, 16], 1):
        summary.column_dimensions[get_column_letter(idx)].width = width

    wb.save(WORKBOOK_PATH)


def load_font(size, bold=False):
    candidates = [
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf" if bold else "/System/Library/Fonts/Supplemental/Arial.ttf",
        "/Library/Fonts/Arial Bold.ttf" if bold else "/Library/Fonts/Arial.ttf",
    ]
    for candidate in candidates:
        if candidate and Path(candidate).exists():
            return ImageFont.truetype(candidate, size)
    return ImageFont.load_default()


def draw_chart(draw, box, title, data, series_names):
    left, top, right, bottom = box
    plot_left = left + 72
    plot_top = top + 58
    plot_right = right - 30
    plot_bottom = bottom - 54
    title_font = load_font(28, bold=True)
    label_font = load_font(16)
    small_font = load_font(13)

    years = [item["Year"] for item in data]
    values = [
        item[name]
        for name in series_names
        for item in data
        if item[name] is not None
    ]
    max_value = max(values)
    y_max = ((max_value + 199) // 200) * 200

    draw.text((left, top), title, fill="#111827", font=title_font)
    draw.line((plot_left, plot_bottom, plot_right, plot_bottom), fill="#94a3b8", width=2)
    draw.line((plot_left, plot_top, plot_left, plot_bottom), fill="#94a3b8", width=2)

    for i in range(0, 6):
        value = int(y_max * i / 5)
        y = plot_bottom - (plot_bottom - plot_top) * i / 5
        draw.line((plot_left, y, plot_right, y), fill="#e2e8f0", width=1)
        draw.text((left + 10, y - 8), f"{value:,}", fill="#475569", font=small_font)

    tick_years = [1947, 1952, 1957, 1962, 1967, 1972, 1976]
    for year in tick_years:
        x = plot_left + (year - min(years)) / (max(years) - min(years)) * (plot_right - plot_left)
        draw.line((x, plot_bottom, x, plot_bottom + 6), fill="#94a3b8", width=1)
        draw.text((x - 16, plot_bottom + 12), str(year), fill="#475569", font=small_font)

    color_map = {label: f"#{color}" for label, _col, color in SERIES}
    for name in series_names:
        points = []
        for item in data:
            if item[name] is None:
                continue
            x = plot_left + (item["Year"] - min(years)) / (max(years) - min(years)) * (plot_right - plot_left)
            y = plot_bottom - item[name] / y_max * (plot_bottom - plot_top)
            points.append((x, y))
        if len(points) > 1:
            draw.line(points, fill=color_map[name], width=4, joint="curve")
        for x, y in points:
            draw.ellipse((x - 4, y - 4, x + 4, y + 4), fill=color_map[name], outline="white", width=1)

    legend_x = plot_left
    legend_y = bottom - 26
    for name in series_names:
        draw.line((legend_x, legend_y + 8, legend_x + 26, legend_y + 8), fill=color_map[name], width=4)
        draw.text((legend_x + 34, legend_y), name, fill="#334155", font=label_font)
        legend_x += draw.textlength(name, font=label_font) + 76


def build_png(data):
    img = Image.new("RGB", (1600, 1100), "white")
    draw = ImageDraw.Draw(img)
    title_font = load_font(42, bold=True)
    sub_font = load_font(20)
    draw.text((70, 42), "UFO Sightings, 1947-1976", fill="#0f172a", font=title_font)
    draw.text(
        (72, 96),
        "Annual totals from Project Blue Book, NUFORC, and selected country datasets.",
        fill="#475569",
        font=sub_font,
    )
    draw_chart(draw, (70, 150, 1530, 610), "USA source comparison", data, ["Project Blue Book", "NUFORC", "USA sum"])
    draw_chart(draw, (70, 650, 1530, 1040), "Cross-country totals", data, ["USA sum", "Great Britain official sightings", "Germany sum"])
    img.save(PNG_PATH)


def build_plotly_html(data):
    if PLOTLY_JS_SOURCE.exists():
        shutil.copyfile(PLOTLY_JS_SOURCE, LOCAL_PLOTLY_JS)
        plotly_script = "plotly.min.js"
    else:
        plotly_script = "https://cdn.plot.ly/plotly-2.35.2.min.js"

    series_payload = [
        {"name": label, "color": f"#{color}", "values": [item[label] for item in data]}
        for label, _col, color in SERIES
    ]
    years = [item["Year"] for item in data]
    highlights = []
    for label, _col, color in SERIES:
        values = [(item["Year"], item[label]) for item in data if item[label] is not None]
        peak_year, peak_value = max(values, key=lambda pair: pair[1])
        highlights.append(
            {
                "series": label,
                "peakYear": peak_year,
                "peakValue": peak_value,
                "yearsWithData": len(values),
                "color": f"#{color}",
            }
        )

    html = """<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>UFO Sightings Plotly Dashboard</title>
  <script src="__PLOTLY_SCRIPT__"></script>
  <style>
    :root {
      color-scheme: light;
      --ink: #111827;
      --muted: #475569;
      --line: #dbe3ef;
      --panel: #ffffff;
      --page: #f7f9fc;
      --accent: #1e3a8a;
    }

    * {
      box-sizing: border-box;
    }

    body {
      margin: 0;
      font-family: Arial, Helvetica, sans-serif;
      background: var(--page);
      color: var(--ink);
    }

    main {
      width: min(1180px, calc(100% - 32px));
      margin: 0 auto;
      padding: 36px 0 48px;
    }

    header {
      display: grid;
      grid-template-columns: 1fr;
      gap: 12px;
      margin-bottom: 24px;
    }

    h1 {
      margin: 0;
      font-size: 34px;
      line-height: 1.12;
      letter-spacing: 0;
    }

    .subtitle {
      margin: 0;
      color: var(--muted);
      font-size: 16px;
      line-height: 1.5;
      max-width: 840px;
    }

    .metrics {
      display: grid;
      grid-template-columns: repeat(5, minmax(0, 1fr));
      gap: 12px;
      margin: 24px 0;
    }

    .metric {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 14px;
      min-height: 112px;
    }

    .metric small {
      display: block;
      color: var(--muted);
      line-height: 1.35;
      min-height: 38px;
    }

    .metric strong {
      display: block;
      margin-top: 8px;
      font-size: 24px;
    }

    .metric span {
      display: block;
      margin-top: 2px;
      color: var(--muted);
      font-size: 13px;
    }

    .chart-panel {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 16px;
      margin-top: 16px;
    }

    .chart {
      width: 100%;
      height: 520px;
    }

    .note {
      color: var(--muted);
      font-size: 13px;
      line-height: 1.45;
      margin: 10px 0 0;
    }

    table {
      width: 100%;
      border-collapse: collapse;
      margin-top: 14px;
      font-size: 14px;
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      overflow: hidden;
    }

    th,
    td {
      padding: 9px 10px;
      border-bottom: 1px solid var(--line);
      text-align: right;
      white-space: nowrap;
    }

    th:first-child,
    td:first-child {
      text-align: left;
    }

    th {
      background: #eaf2ff;
      color: #1e3a8a;
      font-weight: 700;
    }

    tr:last-child td {
      border-bottom: 0;
    }

    @media (max-width: 900px) {
      .metrics {
        grid-template-columns: repeat(2, minmax(0, 1fr));
      }

      .chart {
        height: 460px;
      }

      table {
        display: block;
        overflow-x: auto;
      }
    }
  </style>
</head>
<body>
  <main>
    <header>
      <h1>UFO Sightings, 1947-1976</h1>
      <p class="subtitle">Interactive Plotly.js dashboard built from the annual total columns in the source CSV. Hover for exact values, drag to zoom, double-click to reset, and click legend names to hide or show a series.</p>
    </header>

    <section class="metrics" id="metrics" aria-label="Peak values"></section>

    <section class="chart-panel">
      <div id="usa-chart" class="chart" role="img" aria-label="USA UFO sightings by source"></div>
      <p class="note">The USA chart compares Project Blue Book, NUFORC, and the computed USA total available in the sheet.</p>
    </section>

    <section class="chart-panel">
      <div id="country-chart" class="chart" role="img" aria-label="Country UFO sightings totals"></div>
      <p class="note">Blank source cells are plotted as gaps, so Great Britain and Germany only appear in years where values exist.</p>
    </section>

    <section class="chart-panel">
      <div id="peak-chart" class="chart" role="img" aria-label="Peak year by UFO sighting series"></div>
      <p class="note">This bar chart summarizes the highest yearly count for each series.</p>
    </section>

    <table id="data-table" aria-label="Cleaned chart data"></table>
  </main>

  <script>
    const years = __YEARS__;
    const series = __SERIES__;
    const highlights = __HIGHLIGHTS__;
    const gridColor = "#dbe3ef";
    const axisColor = "#475569";

    function formatNumber(value) {
      return value == null ? "" : value.toLocaleString("en-US");
    }

    function makeTrace(item) {
      return {
        x: years,
        y: item.values,
        name: item.name,
        type: "scatter",
        mode: "lines+markers",
        connectgaps: false,
        line: { color: item.color, width: 3 },
        marker: { color: item.color, size: 7, line: { color: "#ffffff", width: 1 } },
        hovertemplate: "<b>%{fullData.name}</b><br>Year: %{x}<br>Sightings: %{y:,}<extra></extra>"
      };
    }

    function layout(title, yTitle) {
      return {
        title: { text: title, x: 0, xanchor: "left", font: { size: 22, color: "#111827" } },
        paper_bgcolor: "#ffffff",
        plot_bgcolor: "#ffffff",
        margin: { l: 64, r: 24, t: 62, b: 72 },
        hovermode: "x unified",
        legend: { orientation: "h", y: -0.18, x: 0, font: { size: 13 } },
        xaxis: {
          title: "Year",
          tickmode: "array",
          tickvals: [1947, 1952, 1957, 1962, 1967, 1972, 1976],
          gridcolor: gridColor,
          linecolor: axisColor,
          rangeselector: {
            buttons: [
              { count: 5, label: "5y", step: "year", stepmode: "backward" },
              { count: 10, label: "10y", step: "year", stepmode: "backward" },
              { step: "all", label: "All" }
            ]
          },
          rangeslider: { visible: true, thickness: 0.08 }
        },
        yaxis: {
          title: yTitle,
          rangemode: "tozero",
          tickformat: ",",
          gridcolor: gridColor,
          linecolor: axisColor
        }
      };
    }

    const config = {
      responsive: true,
      displaylogo: false,
      modeBarButtonsToRemove: ["lasso2d", "select2d"]
    };

    Plotly.newPlot(
      "usa-chart",
      series.filter(item => ["Project Blue Book", "NUFORC", "USA sum"].includes(item.name)).map(makeTrace),
      layout("USA Sightings by Source", "Sightings"),
      config
    );

    Plotly.newPlot(
      "country-chart",
      series.filter(item => ["USA sum", "Great Britain official sightings", "Germany sum"].includes(item.name)).map(makeTrace),
      layout("Sightings by Country Dataset", "Sightings"),
      config
    );

    Plotly.newPlot(
      "peak-chart",
      [{
        x: highlights.map(item => item.series),
        y: highlights.map(item => item.peakValue),
        customdata: highlights.map(item => item.peakYear),
        type: "bar",
        marker: { color: highlights.map(item => item.color) },
        hovertemplate: "<b>%{x}</b><br>Peak year: %{customdata}<br>Peak sightings: %{y:,}<extra></extra>"
      }],
      {
        title: { text: "Peak Sightings by Series", x: 0, xanchor: "left", font: { size: 22, color: "#111827" } },
        paper_bgcolor: "#ffffff",
        plot_bgcolor: "#ffffff",
        margin: { l: 64, r: 24, t: 62, b: 120 },
        xaxis: { tickangle: -20, gridcolor: gridColor, linecolor: axisColor },
        yaxis: { title: "Peak sightings", rangemode: "tozero", tickformat: ",", gridcolor: gridColor, linecolor: axisColor }
      },
      config
    );

    document.getElementById("metrics").innerHTML = highlights.map(item => `
      <article class="metric" style="border-top: 4px solid ${item.color}">
        <small>${item.series}</small>
        <strong>${formatNumber(item.peakValue)}</strong>
        <span>Peak in ${item.peakYear}; ${item.yearsWithData} years with data</span>
      </article>
    `).join("");

    const headers = ["Year", ...series.map(item => item.name)];
    const rows = years.map((year, yearIndex) => [
      year,
      ...series.map(item => item.values[yearIndex])
    ]);
    document.getElementById("data-table").innerHTML = `
      <thead><tr>${headers.map(header => `<th>${header}</th>`).join("")}</tr></thead>
      <tbody>${rows.map(row => `<tr>${row.map(value => `<td>${formatNumber(value)}</td>`).join("")}</tr>`).join("")}</tbody>
    `;
  </script>
</body>
</html>
"""

    html = html.replace("__PLOTLY_SCRIPT__", plotly_script)
    html = html.replace("__YEARS__", json.dumps(years))
    html = html.replace("__SERIES__", json.dumps(series_payload))
    html = html.replace("__HIGHLIGHTS__", json.dumps(highlights))
    HTML_PATH.write_text(html, encoding="utf-8")


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    raw_rows, data = read_data()
    build_workbook(raw_rows, data)
    build_png(data)
    build_plotly_html(data)
    print(WORKBOOK_PATH)
    print(PNG_PATH)
    print(HTML_PATH)


if __name__ == "__main__":
    main()
