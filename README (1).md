# YouTube Channel Analytics Dashboard (Excel + VBA)

An automated, dark-themed analytics dashboard built entirely in Excel using VBA. Running a single macro transforms raw YouTube channel export data into a fully interactive dashboard with KPI cards, pivot-powered charts, and cross-filtering slicers.

## Features

- **One-click build** — `BuildYouTubeAnalyticsDashboard()` generates the entire dashboard from a raw data sheet in seconds.
- **5 KPI cards** — Total Subscribers, Total Video Views, Watch Time Hours, Estimated Revenue, and Average View Duration, each pulled live via `GETPIVOTDATA`.
- **6 pivot tables** driving 5 charts:
  - Monthly Views Trend (line chart, year-over-year comparison)
  - Traffic Source Analysis (doughnut chart)
  - Device Type Performance (column chart)
  - Subscriber Growth Analysis (column chart)
  - Revenue by Country (bar chart, top 10)
- **Interactive slicers** for Year and Month, cross-filtering all 6 pivot tables at once.
- **Dark UI theme** with custom shapes, gradients, and a hand-built YouTube-style logo mark.
- **Robust build process** — manual calculation mode during build, structured error handling with a build-status workbook name, and automatic cleanup of prior dashboard sheets on rebuild.

## How it works

1. Reads raw export data from a `YouTube Data` sheet.
2. Normalizes and types the data into a hidden helper table (`Dashboard_Source`, very hidden after build).
3. Builds a single `PivotCache` and 6 `PivotTable`s from it on a `Pivot` sheet.
4. Constructs a `Dashboard` sheet: grid layout, header/logo, KPI cards, chart panels, and slicers — all positioned and styled programmatically.

## Requirements

- Microsoft Excel (Windows) with macros enabled — uses `Shapes`, `Slicers`, `PivotCaches`, and `TextFrame2`/gradient fill APIs that are Windows-Excel-specific.
- Source data sheet named exactly `YouTube Data` with columns in this order:

  `Date | Month | Views | Average View duration | Subscribers Gained | Watch Time Hours | Revenue $ | Age Group | Gender | Device | Source | Country`

## Usage

1. Open your workbook and press `Alt+F11` to open the VBA editor.
2. Right-click your project → **Import File** → select `YouTubeAnalyticsDashboardBuilder.bas`.
3. Make sure your raw data lives on a sheet named `YouTube Data`.
4. Run `BuildYouTubeAnalyticsDashboard` (`Alt+F8` → select it → Run).
5. The macro creates/rebuilds `Dashboard_Source`, `Pivot`, and `Dashboard` sheets automatically.

> Re-running the macro is safe — it deletes and rebuilds the three generated sheets each time, so your raw `YouTube Data` sheet is never touched.

## Project structure

```
.
├── YouTubeAnalyticsDashboardBuilder.bas   # VBA module (import into Excel)
├── README.md
└── screenshots/                           # optional: dashboard preview images
```

## Notes

- Build status is written to a hidden workbook-level name (`_YouTubeDashboardBuildStatus`) for debugging failed builds.
- The macro temporarily disables screen updating, alerts, and events, and switches calculation to manual for build speed — all restored afterward regardless of success or failure.

## License

MIT (or your license of choice — update this section before publishing).
