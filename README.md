# 📊 ExcelGraph Studio

> **An interactive visual analytics application that turns raw Excel & CSV files into rich, customizable, multi-format graphical representations.**

Built with **Modern JavaScript, Apache ECharts, SheetJS (xlsx), Tailwind CSS, and Lucide Icons**. Runs completely client-side with zero installation steps, zero backend dependencies, and full support for instant browser usage.

---

## 🚀 Quick Start

### Option 1: Direct File Open
Simply double-click [`index.html`](index.html) or open it directly in Google Chrome, Microsoft Edge, Brave, or Firefox.

### Option 2: Local Web Server
If you prefer running a local development server, you can run any simple static server:
```powershell
# Using Python
python -m http.server 3000

# Or using Node.js
npx serve .
```
Then visit `http://localhost:3000`.

---

## ✨ Core Capabilities & Features

### 1. 📂 Excel & CSV Data Intake
- **Multi-Format Support**: Reads `.xlsx`, `.xls`, and `.csv`.
- **Drag-and-Drop**: Drop files anywhere on the app for instant parsing.
- **Multi-Sheet Navigation**: Workbooks with multiple sheets display interactive pills to switch between sheets seamlessly.
- **Built-in Demo Datasets**: Test immediately without needing a local spreadsheet:
  - 📊 *Global Tech & Retail Sales*
  - 📈 *SaaS Financial & Growth Performance*
  - 👥 *Employee Engagement & Compensation*

### 2. 🎨 Visual Chart Studio (Full UI Configuration)
Choose and configure your graphical representations in real-time:
- **12 Supported Chart Types**:
  - **Bar / Column**: Vertical bars with rounded caps and data labels.
  - **Horizontal Bar (H-Bar)**: Ideal for ranking categories and long labels.
  - **Stacked Bar**: Displays cumulative totals across grouped segments.
  - **Line & Trend**: Time-series or progression line charts.
  - **Area / Stacked Area**: Continuous shaded area graphs with smooth spline curves.
  - **Donut Chart**: Radial breakdown with percentage tooltips.
  - **Nightingale Rose Chart**: Polar area proportions.
  - **Scatter Plot**: Correlation analysis across numeric metrics.
  - **Radar / Spider Chart**: Multi-variable category profile comparisons.
  - **Funnel Chart**: Stage-by-stage pipeline drop-off visualizer.
  - **Gauge Meter**: Progress / KPI speedometer needle indicator.
  - **Heatmap Matrix**: 2D categorical density grid.

- **Data Mapping Controls**:
  - **X-Axis Dimension**: Choose any categorical or date column.
  - **Y-Axis Measures**: Select one or **multiple metrics** for dual/multi-series comparisons.
  - **Group By (Sub-Category)**: Segment your measures across dimensions (e.g. Region by Segment).
  - **Aggregations**: `SUM`, `AVERAGE` (Mean), `COUNT` (Frequency), `MAX`, `MIN`, or `RAW (None)`.
  - **Sorting & Limiting**: Sort Ascending, Descending, and filter to Top 5, 10, 15, or 25 categories.

- **Styling & Aesthetics**:
  - Color palettes: *Modern Tech*, *Sunset Flame*, *Emerald Eco*, *Cyberpunk Neon*, *Deep Ocean*, *Soft Pastel*.
  - Toggles for Data Labels, Legend, Smooth Curves, and Zoom/Pan slider (`dataZoom`).
  - Custom Title and Subtitle inputs.

### 3. 📋 Interactive Data Table
- Inspect raw spreadsheet rows with pagination (25, 50, 100 rows per page).
- Global instant search across all columns.
- Click any column header to sort ascending or descending.
- Export cleaned table data directly to CSV.

### 4. 📌 Executive Multi-Chart Dashboard
- Pin customized charts from the Studio directly into a composite Dashboard grid.
- **Auto-Generate Dashboard**: 1-click button to automatically generate 4 diverse charts based on the workbook's detected columns.
- Individual chart image exports (PNG/SVG) and removal controls.
- **Print / PDF Report**: Clean printable layout formatted for executive summaries.

### 5. 💡 Smart Heuristic Insights
- Automated statistical profiling: calculates row counts, identified metric measures, dimension fields, and total aggregates.
- Recommended visual representations suggested automatically based on detected data distributions.

---

## 🛠️ Project Structure

```text
excel-visualizer/
├── index.html        # Main dashboard layout, navigation tabs, sidebar & canvas
├── app.js            # Reactive application logic, SheetJS parser, ECharts generator
├── styles.css        # Custom CSS, glassmorphism, scrollbars, responsive design
├── sample-data.js    # Preloaded sample datasets for immediate testing
└── README.md         # Documentation and feature guide
```
