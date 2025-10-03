# Proportional Explorer
**Interactive proportional & hierarchical visualizations (Heatmap, Treemap, Sunburst)**  
Plotly Analytics Vibe-a-Thon submission — Visualizing proportional data with interactive heatmaps and treemaps using Plotly.js and Excel datasets.

---

## Project Pitch (for judges)
**Hackathon:** Plotly Analytics Vibe-a-Thon  
**Idea:** Visualizing proportional data using interactive heatmaps and treemaps (plus sunburst) with user-selectable Excel datasets.  
**Value proposition:** A modern, accessible dashboard that helps users and reviewers quickly understand proportional distributions and hierarchical relationships in their data. The app combines matrix-level comparison (heatmap) with hierarchical decomposition (treemap and sunburst), enabling rapid insight discovery — ideal for education, analytics demos, and decision-making.

---

## Demo / Quick Overview
- Interactive **Heatmap** for matrix-style proportional comparison (e.g., region × quarter sales).
- Interactive **Treemap** to show hierarchical proportions (e.g., Region → Country → Product).
- **Sunburst** chart as an alternate hierarchical view.
- Dataset selector with two example datasets preloaded:
  - `Sales_by_Region_Quarter`
  - `Resources_Allocation_Department`
- Excel (.xlsx/.xls/.csv) upload to load custom datasets.
- Enhancements:
  - Export charts as PNG.
  - Download aggregated CSV (pivoted).
  - Dark / Light mode.
  - Minimum value filter (slider) to exclude small contributors.
  - Shareable link (encodes dataset & filter state).
  - Simulated AI-style insights panel (heuristic-generated summary).

---

## Files in this repo
- `index.html` — main interface and layout.
- `style.css` — modern glassmorphism-inspired responsive styles.
- `main.js` — JavaScript: data loading, parsing (SheetJS), Plotly chart rendering, controls.
- `data.xlsx` — (create / include) Excel file with two sheets:
  - `Sales_by_Region_Quarter` and `Resources_Allocation_Department` (sample rows provided in the repository).
- `README.md` — this document.

---

## How it works (technical)
- Client-only static app (no backend). Everything runs in the browser.
- Uses **Plotly.js** for charts (interactive zoom/hover/export).
- Uses **SheetJS (xlsx)** for client-side Excel parsing.
- Built-in dataset fallbacks so the app runs offline/without uploads.
- Chart rendering pipeline:
  - Detect dataset scenario (Sales / Resources / Generic) via smart heuristics.
  - Map columns (row/col/value/hierarchy) based on common header names.
  - Aggregate/pivot for heatmap; aggregate hierarchical sums for treemap/sunburst.
  - Apply min-value filter (slider) and re-render charts.
- Export features use `Plotly.toImage()` and blob downloads.

---

## How to run locally (recommended)
Browsers may restrict file IO over `file://`. For full functionality run a simple HTTP server from the project folder:

**Python 3**
```bash
# From the project root
python -m http.server 8000
# Then open http://localhost:8000 in your browser
