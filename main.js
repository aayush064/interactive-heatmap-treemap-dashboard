/**
 * main.js
 * Modular dashboard logic for Proportional Explorer
 * - Uses Plotly.js (already loaded via CDN)
 * - Uses SheetJS (XLSX) for client-side Excel parsing
 *
 * Features implemented:
 * - Two built-in example datasets (Sales & Resources)
 * - Excel/CSV upload support
 * - Automatic sheet detection heuristics
 * - Heatmap, Treemap, Sunburst charts (Plotly)
 * - Min-value filter slider
 * - Export charts as PNG
 * - Download aggregated CSV
 * - Dark / Light toggle (updates Plotly layouts)
 * - Shareable link (encodes state)
 * - Simulated AI insight summary (client-side heuristics)
 *
 * Note: For local testing, serve files over HTTP (python -m http.server) to avoid file:// restrictions.
 */

const App = (() => {
  // DOM refs
  const refs = {
    datasetSelect: document.getElementById('datasetSelect'),
    fileInput: document.getElementById('fileInput'),
    minValueSlider: document.getElementById('minValueSlider'),
    minValueLabel: document.getElementById('minValueLabel'),
    exportAllBtn: document.getElementById('exportAll'),
    downloadCSVBtn: document.getElementById('downloadCSV'),
    copyLinkBtn: document.getElementById('copyLink'),
    darkToggle: document.getElementById('darkToggle'),
    insightBox: document.getElementById('insightBox'),
    toast: document.getElementById('toast'),
    showHeatmap: document.getElementById('showHeatmap'),
    showTreemap: document.getElementById('showTreemap'),
    showSunburst: document.getElementById('showSunburst')
  };

  // Plot div ids
  const PLOTS = {
    heatmap: 'heatmap',
    treemap: 'treemap',
    sunburst: 'sunburst'
  };

  // App data store
  let state = {
    datasets: {},        // name -> {rows: [...] }
    currentName: null,
    currentRows: [],
    aggregated: null,    // latest aggregated data
    minValue: 0,
    theme: 'light'       // or 'dark'
  };

  /* --------------------
     Sample fallback datasets (so app runs without upload)
     -------------------- */
  const SAMPLE_SALES = [
    // Region, Country, Quarter, ProductCategory, Sales
    { Region: "North America", Country: "USA", Quarter: "Q1-2025", ProductCategory: "Hardware", Sales: 120000 },
    { Region: "North America", Country: "USA", Quarter: "Q1-2025", ProductCategory: "Software", Sales: 73000 },
    { Region: "Europe", Country: "Germany", Quarter: "Q1-2025", ProductCategory: "Hardware", Sales: 54000 },
    { Region: "Asia", Country: "India", Quarter: "Q1-2025", ProductCategory: "Services", Sales: 42000 },
    { Region: "Asia", Country: "China", Quarter: "Q1-2025", ProductCategory: "Hardware", Sales: 98000 },
    { Region: "North America", Country: "Canada", Quarter: "Q2-2025", ProductCategory: "Services", Sales: 32000 },
    { Region: "Europe", Country: "France", Quarter: "Q2-2025", ProductCategory: "Software", Sales: 26000 },
    { Region: "Asia", Country: "Japan", Quarter: "Q2-2025", ProductCategory: "Hardware", Sales: 76000 },
    { Region: "Africa", Country: "South Africa", Quarter: "Q2-2025", ProductCategory: "Services", Sales: 12000 },
    { Region: "North America", Country: "USA", Quarter: "Q3-2025", ProductCategory: "Hardware", Sales: 140000 },
    { Region: "Europe", Country: "UK", Quarter: "Q3-2025", ProductCategory: "Software", Sales: 67000 },
    { Region: "Asia", Country: "India", Quarter: "Q3-2025", ProductCategory: "Hardware", Sales: 54000 }
  ];

  const SAMPLE_RESOURCES = [
    // Department, Team, Project, ResourceType, AllocationHours
    { Department: "Engineering", Team: "Platform", Project: "CoreAPI", ResourceType: "Dev", AllocationHours: 4200 },
    { Department: "Engineering", Team: "Platform", Project: "CoreAPI", ResourceType: "QA", AllocationHours: 900 },
    { Department: "Engineering", Team: "Applications", Project: "MobileApp", ResourceType: "Dev", AllocationHours: 3200 },
    { Department: "Product", Team: "Data", Project: "Insights", ResourceType: "Analyst", AllocationHours: 1500 },
    { Department: "Product", Team: "Data", Project: "Insights", ResourceType: "ML", AllocationHours: 2100 },
    { Department: "HR", Team: "Ops", Project: "Recruiting", ResourceType: "HR", AllocationHours: 800 },
    { Department: "Marketing", Team: "Growth", Project: "CampaignX", ResourceType: "Designer", AllocationHours: 600 },
    { Department: "Engineering", Team: "Platform", Project: "Infra", ResourceType: "SRE", AllocationHours: 1200 },
    { Department: "Engineering", Team: "Applications", Project: "WebApp", ResourceType: "Dev", AllocationHours: 2800 },
    { Department: "Marketing", Team: "Content", Project: "Blog", ResourceType: "Writer", AllocationHours: 400 }
  ];

  /* --------------------
     Utility helpers
     -------------------- */

  function showToast(text, ms = 2200) {
    refs.toast.innerText = text;
    refs.toast.style.display = 'block';
    setTimeout(() => { refs.toast.style.display = 'none'; }, ms);
  }

  function downloadBlob(filename, blob) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  }

  function csvFromArrayRows(rows, cols) {
    const esc = v => `"${String(v ?? '').replace(/"/g,'""')}"`;
    const header = cols.map(esc).join(',');
    const body = rows.map(r => cols.map(c => esc(r[c] ?? '')).join(',')).join('\n');
    return header + '\n' + body;
  }

  function aggregatePivot(rows, rowKey, colKey, valueKey) {
    // Build sets
    const rowsSet = new Set();
    const colsSet = new Set();
    const matrix = {}; // matrix[row][col] = sum

    rows.forEach(r => {
      const R = r[rowKey];
      const C = r[colKey];
      const V = Number(r[valueKey]) || 0;
      if (R == null || C == null) return;
      rowsSet.add(R);
      colsSet.add(C);
      matrix[R] = matrix[R] || {};
      matrix[R][C] = (matrix[R][C] || 0) + V;
    });

    const rowArr = Array.from(rowsSet).sort();
    const colArr = Array.from(colsSet).sort();

    // Build z
    const z = rowArr.map(r => colArr.map(c => matrix[r]?.[c] ?? 0));
    return { rowArr, colArr, z, matrix };
  }

  function buildTreemapHierarchy(rows, hierarchyKeys, valueKey, minValue = 0) {
    // returns labels, parents, values for Plotly treemap
    const tree = {}; // nested sums
    rows.forEach(r => {
      const value = Number(r[valueKey]) || 0;
      if (value < minValue) return; // filter low values early
      let node = tree;
      hierarchyKeys.forEach((k, idx) => {
        const keyVal = r[k] || "(missing)";
        node[keyVal] = node[keyVal] || { __value: 0, __children: {} };
        node[keyVal].__value += value;
        node = node[keyVal].__children;
      });
    });

    const labels = [];
    const parents = [];
    const values = [];

    function walk(node, parentLabel = '') {
      for (const key of Object.keys(node)) {
        const meta = node[key];
        const label = key;
        labels.push(label);
        parents.push(parentLabel === '' ? '' : parentLabel);
        values.push(meta.__value);
        walk(meta.__children, label);
      }
    }
    walk(tree, '');
    return { labels, parents, values };
  }

  function buildSunburstData(rows, hierarchyKeys, valueKey, minValue = 0) {
    // Sunburst uses 'ids' and 'labels' and 'parents'
    const ids = [];
    const labels = [];
    const parents = [];
    const values = [];
    // We'll reuse treemap hierarchy building but build path ids
    const nested = {};
    rows.forEach(r => {
      const value = Number(r[valueKey]) || 0;
      if (value < minValue) return;
      let path = [];
      hierarchyKeys.forEach(k => path.push(String(r[k] ?? "(missing)")));
      // Iterate over path prefixes
      for (let depth = 0; depth < path.length; depth++) {
        const id = path.slice(0, depth + 1).join(" | ");
        nested[id] = (nested[id] || 0) + value;
      }
    });

    // Convert nested to ids/parents/labels
    Object.keys(nested).sort().forEach(id => {
      const parts = id.split(" | ");
      const label = parts[parts.length - 1];
      const parent = parts.length > 1 ? parts.slice(0, -1).join(" | ") : "";
      ids.push(id);
      labels.push(label);
      parents.push(parent);
      values.push(nested[id]);
    });

    return { ids, labels, parents, values };
  }

  /* --------------------
     Detection heuristics for uploaded sheets
     -------------------- */
  function detectScenario(rows) {
    if (!rows || rows.length === 0) return 'generic';
    const cols = Object.keys(rows[0]).map(c => c.toLowerCase());
    const has = name => cols.some(c => c.indexOf(name) !== -1);

    if ((has('region') || has('country')) && has('quarter') && has('sales')) return 'sales';
    if ((has('department') || has('team')) && (has('project') || has('allocation')) && (has('allocation') || has('hours' ) || has('allocationhours'))) return 'resources';
    // fallback: check if at least one numeric column exists
    const numericCol = Object.keys(rows[0]).find(c => rows.some(r => !isNaN(Number(r[c]))));
    if (numericCol) return 'generic';
    return 'generic';
  }

  function mapColumnsForScenario(rows, scenario) {
    // Return {rowKey, colKey, valueKey, hierarchy}
    if (scenario === 'sales') {
      // Prefer Region / Quarter / Sales
      return {
        rowKey: findKey(rows[0], ['Region', 'region', 'REGION', 'RegionName']) || Object.keys(rows[0])[0],
        colKey: findKey(rows[0], ['Quarter', 'quarter', 'Qtr', 'Period']) || Object.keys(rows[0])[1],
        valueKey: findKey(rows[0], ['Sales', 'sales', 'Amount', 'Value']) || Object.keys(rows[0]).find(k => typeof rows[0][k] === 'number') || Object.keys(rows[0])[2],
        hierarchy: [ findKey(rows[0], ['Region','region','REGION','RegionName']) || 'Region', findKey(rows[0], ['Country','country']) || 'Country', findKey(rows[0], ['ProductCategory','productcategory','Category']) || 'ProductCategory' ]
      };
    } else if (scenario === 'resources') {
      return {
        rowKey: findKey(rows[0], ['Department','department','Dept']) || Object.keys(rows[0])[0],
        colKey: findKey(rows[0], ['Project','project','ProjectName']) || Object.keys(rows[0])[1],
        valueKey: findKey(rows[0], ['AllocationHours','Allocation_Hours','Allocation','Hours']) || Object.keys(rows[0]).find(k => typeof rows[0][k] === 'number') || Object.keys(rows[0])[2],
        hierarchy: [ findKey(rows[0], ['Department','department']), findKey(rows[0], ['Team','team']), findKey(rows[0], ['Project','project']) ]
      };
    } else {
      // generic: first two categorical columns + first numeric column
      const keys = Object.keys(rows[0]);
      const numeric = keys.find(k => rows.some(r => !isNaN(Number(r[k]))));
      const cat = keys.filter(k => k !== numeric);
      return {
        rowKey: cat[0] || keys[0],
        colKey: cat[1] || keys[1] || cat[0],
        valueKey: numeric || keys[2] || keys[0],
        hierarchy: [cat[0] || keys[0], cat[1] || keys[1] || keys[0], numeric || keys[2] || keys[0]]
      };
    }
  }

  function findKey(sampleRow, variants) {
    const keys = Object.keys(sampleRow);
    for (const v of variants) {
      const found = keys.find(k => k.toLowerCase() === v.toLowerCase());
      if (found) return found;
    }
    return null;
  }

  /* --------------------
     Rendering / Plot functions
     -------------------- */

  function getPlotlyTheme() {
    return (state.theme === 'dark') ? {
      paper_bgcolor: 'rgba(0,0,0,0)',
      plot_bgcolor: 'rgba(0,0,0,0)',
      font: { color: '#e6eef8' }
    } : {
      paper_bgcolor: 'rgba(255,255,255,0)',
      plot_bgcolor: 'rgba(255,255,255,0)',
      font: { color: '#0f172a' }
    };
  }

  function renderHeatmap({ rowArr, colArr, z }) {
    if (!refs.showHeatmap.checked) {
      document.getElementById('heatmapCard').style.display = 'none';
      return;
    } else {
      document.getElementById('heatmapCard').style.display = '';
    }

    const layoutTheme = getPlotlyTheme();
    const data = [{
      z,
      x: colArr,
      y: rowArr,
      type: 'heatmap',
      colorscale: 'Viridis',
      hovertemplate: '%{y} / %{x}<br>Value: %{z}<extra></extra>'
    }];

    const layout = Object.assign({
      margin: { t: 30, l: 80, r: 20, b: 80 },
      xaxis: { ticks: '', automargin: true },
      yaxis: { ticks: '', automargin: true },
      colorbar: { title: 'Value' },
      title: ''
    }, layoutTheme);

    Plotly.react(PLOTS.heatmap, data, layout, { responsive: true });
  }

  function renderTreemap({ labels, parents, values }) {
    if (!refs.showTreemap.checked) {
      document.getElementById('treemapCard').style.display = 'none';
      return;
    } else {
      document.getElementById('treemapCard').style.display = '';
    }

    const layoutTheme = getPlotlyTheme();
    const data = [{
      type: "treemap",
      labels: labels,
      parents: parents,
      values: values,
      branchvalues: 'total',
      textinfo: 'label+value+percent parent',
      hovertemplate: '%{label}<br>Value: %{value}<br>Percentage: %{percentParent:.2%}<extra></extra>'
    }];

    const layout = Object.assign({
      margin: { t: 10, l: 10, r: 10, b: 10 }
    }, layoutTheme);

    Plotly.react(PLOTS.treemap, data, layout, { responsive: true });
  }

  function renderSunburst({ ids, labels, parents, values }) {
    if (!refs.showSunburst.checked) {
      document.getElementById('sunburstCard').style.display = 'none';
      return;
    } else {
      document.getElementById('sunburstCard').style.display = '';
    }

    const layoutTheme = getPlotlyTheme();
    const data = [{
      type: "sunburst",
      ids: ids,
      labels: labels,
      parents: parents,
      values: values,
      maxdepth: -1,
      hovertemplate: '%{label}<br>Value: %{value}<extra></extra>'
    }];

    const layout = Object.assign({
      margin: { t: 10, l: 10, r: 10, b: 10 }
    }, layoutTheme);

    Plotly.react(PLOTS.sunburst, data, layout, { responsive: true });
  }

  /* --------------------
     Higher-level update logic
     -------------------- */
  function updateCharts() {
    if (!state.currentRows || state.currentRows.length === 0) {
      // nothing to show
      renderEmptyAll();
      return;
    }
    const scenario = detectScenario(state.currentRows);
    const mapping = mapColumnsForScenario(state.currentRows, scenario);
    const minValue = state.minValue;

    // Aggregate pivot for heatmap
    const pivot = aggregatePivot(state.currentRows, mapping.rowKey, mapping.colKey, mapping.valueKey);
    // For minValue slider we can zero out values below minValue (or filter rows)
    const filteredZ = pivot.z.map(row => row.map(v => (v >= minValue ? v : 0)));

    // Treemap & sunburst
    const treemap = buildTreemapHierarchy(state.currentRows, mapping.hierarchy, mapping.valueKey, minValue);
    const sunburst = buildSunburstData(state.currentRows, mapping.hierarchy, mapping.valueKey, minValue);

    // Save aggregated for download
    state.aggregated = {
      pivot,
      treemap,
      sunburst,
      mapping
    };

    renderHeatmap({ rowArr: pivot.rowArr, colArr: pivot.colArr, z: filteredZ });
    renderTreemap(treemap);
    renderSunburst(sunburst);

    updateInsights();
    refs.minValueLabel.innerText = state.minValue;
  }

  function renderEmptyAll() {
    Plotly.purge(PLOTS.heatmap);
    Plotly.purge(PLOTS.treemap);
    Plotly.purge(PLOTS.sunburst);
  }

  /* --------------------
     File upload & loading
     -------------------- */
  function loadDefaultDatasets() {
    state.datasets['Sales_by_Region_Quarter'] = SAMPLE_SALES;
    state.datasets['Resources_Allocation_Department'] = SAMPLE_RESOURCES;
    populateDatasetSelect();
    // auto select first
    state.currentName = Object.keys(state.datasets)[0];
    setSelectedDataset(state.currentName);
  }

  function populateDatasetSelect() {
    const select = refs.datasetSelect;
    select.innerHTML = '';
    Object.keys(state.datasets).forEach(name => {
      const opt = document.createElement('option');
      opt.value = name;
      opt.textContent = prettifyName(name);
      select.appendChild(opt);
    });
  }

  function prettifyName(name) {
    return name.replace(/_/g, ' ');
  }

  function setSelectedDataset(name) {
    refs.datasetSelect.value = name;
    state.currentName = name;
    state.currentRows = state.datasets[name] || [];
    updateCharts();
  }

  function parseExcelFile(file) {
    const reader = new FileReader();
    reader.onload = function (e) {
      const data = e.target.result;
      const workbook = XLSX.read(data, { type: 'array' });

      // Load every sheet as a dataset
      workbook.SheetNames.forEach((sheetName) => {
        const sheet = workbook.Sheets[sheetName];
        const rows = XLSX.utils.sheet_to_json(sheet, { defval: null });
        // Clean up empty rows
        const cleanRows = rows.filter(r => Object.keys(r).length > 0);
        state.datasets[sheetName] = cleanRows;
      });

      populateDatasetSelect();
      // select first new sheet
      const first = workbook.SheetNames[0];
      setSelectedDataset(first);

      showToast('Excel loaded: ' + workbook.SheetNames.join(', '));
    };
    reader.readAsArrayBuffer(file);
  }

  /* --------------------
     Actions: Export, Download CSV, Copy link
     -------------------- */

  async function exportChartPNG(plotId, filename) {
    try {
      const imgData = await Plotly.toImage(plotId, { format: 'png', width: 1200, height: 800 });
      const res = await fetch(imgData);
      const blob = await res.blob();
      downloadBlob(filename, blob);
    } catch (err) {
      console.error(err);
      showToast('Export failed');
    }
  }

  function exportAllCharts() {
    // export visible charts one after another
    const tasks = [];
    if (refs.showHeatmap.checked) tasks.push(exportChartPNG(PLOTS.heatmap, `${state.currentName || 'chart'}-heatmap.png`));
    if (refs.showTreemap.checked) tasks.push(exportChartPNG(PLOTS.treemap, `${state.currentName || 'chart'}-treemap.png`));
    if (refs.showSunburst.checked) tasks.push(exportChartPNG(PLOTS.sunburst, `${state.currentName || 'chart'}-sunburst.png`));
    Promise.all(tasks).then(() => showToast('Charts exported')).catch(() => showToast('Some exports failed'));
  }

  function downloadAggregatedCSV() {
    if (!state.aggregated) {
      showToast('No aggregated data to download');
      return;
    }
    // Convert pivot matrix to rows for CSV
    const pivot = state.aggregated.pivot;
    const rows = [];
    pivot.rowArr.forEach((r, i) => {
      pivot.colArr.forEach((c, j) => {
        rows.push({ [state.aggregated.mapping.rowKey]: r, [state.aggregated.mapping.colKey]: c, Value: pivot.z[i][j] });
      });
    });

    const cols = [state.aggregated.mapping.rowKey, state.aggregated.mapping.colKey, 'Value'];
    const csv = csvFromArrayRows(rows, cols);
    const blob = new Blob([csv], { type: 'text/csv' });
    downloadBlob(`${state.currentName || 'data'}.csv`, blob);
    showToast('CSV downloaded');
  }

  function copyShareLink() {
    const params = new URLSearchParams();
    params.set('dataset', state.currentName || '');
    params.set('minValue', state.minValue || '0');
    params.set('theme', state.theme || 'light');
    const link = `${location.origin}${location.pathname}?${params.toString()}`;
    navigator.clipboard?.writeText(link).then(() => {
      showToast('Share link copied');
    }).catch(() => {
      // fallback
      prompt('Copy this link:', link);
    });
  }

  function hydrateFromURL() {
    const params = new URLSearchParams(location.search);
    const ds = params.get('dataset');
    const min = Number(params.get('minValue') || 0);
    const theme = params.get('theme') || 'light';
    if (ds && state.datasets[ds]) {
      setSelectedDataset(ds);
    }
    if (!isNaN(min)) {
      state.minValue = min;
      refs.minValueSlider.value = min;
    }
    if (theme) {
      setTheme(theme);
    }
  }

  /* --------------------
     Insights (simulated)
     -------------------- */
  function updateInsights() {
    // Use simple heuristics to generate an "AI-style" summary from aggregated data
    if (!state.aggregated) {
      refs.insightBox.innerText = 'No data loaded.';
      return;
    }

    const pivot = state.aggregated.pivot;
    // Sum per row
    const rowSums = pivot.rowArr.map((r, i) => ({ key: r, sum: pivot.z[i].reduce((a,b)=>a+b,0) }));
    rowSums.sort((a,b) => b.sum - a.sum);
    const top = rowSums.slice(0,3);
    const total = rowSums.reduce((a,b)=>a+b.sum,0);

    const mapping = state.aggregated.mapping;
    const lines = [];
    lines.push(`Top ${top.length} ${mapping.rowKey}s by total value:`);
    top.forEach((t, idx) => {
      const pct = total ? ((t.sum/total)*100).toFixed(1) : '0.0';
      lines.push(`${idx+1}. ${t.key} — ${t.sum} (${pct}% of total)`);
    });

    // add a short recommendation
    lines.push('');
    lines.push('Quick takeaways:');
    if (top[0] && (top[0].sum > total * 0.45)) {
      lines.push(`• ${top[0].key} dominates the dataset — consider investigating concentration risk or redistribution.`);
    } else {
      lines.push('• Distribution appears reasonably spread; look for mid-size clusters with growth potential.');
    }
    lines.push('• Use the min-value slider to focus on larger contributors.');

    refs.insightBox.innerText = lines.join('\n');
  }

  /* --------------------
     Theme toggle
     -------------------- */
  function setTheme(t) {
    state.theme = t;
    document.body.className = (t === 'dark') ? 'dark' : 'light';
    refs.darkToggle.innerText = (t === 'dark') ? '☀️ Light' : '🌗 Dark';
    refs.darkToggle.setAttribute('aria-pressed', t === 'dark' ? 'true' : 'false');
    // re-render charts with theme
    updateCharts();
  }

  /* --------------------
     Initialize: register events
     -------------------- */
  function init() {
    // Load defaults
    loadDefaultDatasets();

    // Event listeners
    refs.datasetSelect.addEventListener('change', (e) => setSelectedDataset(e.target.value));

    refs.fileInput.addEventListener('change', (e) => {
      const f = e.target.files[0];
      if (!f) return;
      parseExcelFile(f);
    });

    refs.minValueSlider.addEventListener('input', (e) => {
      state.minValue = Number(e.target.value);
      refs.minValueLabel.innerText = state.minValue;
      updateCharts();
    });

    refs.exportAllBtn.addEventListener('click', () => exportAllCharts());
    refs.downloadCSVBtn.addEventListener('click', () => downloadAggregatedCSV());
    refs.copyLinkBtn.addEventListener('click', () => copyShareLink());

    refs.darkToggle.addEventListener('click', () => setTheme(state.theme === 'dark' ? 'light' : 'dark'));

    // Per-card export buttons
    Array.from(document.querySelectorAll('.btn-export')).forEach(btn => {
      btn.addEventListener('click', (ev) => {
        const chart = ev.currentTarget.getAttribute('data-chart');
        if (chart === 'heatmap') exportChartPNG(PLOTS.heatmap, `${state.currentName || 'chart'}-heatmap.png`);
        if (chart === 'treemap') exportChartPNG(PLOTS.treemap, `${state.currentName || 'chart'}-treemap.png`);
        if (chart === 'sunburst') exportChartPNG(PLOTS.sunburst, `${state.currentName || 'chart'}-sunburst.png`);
      });
    });

    // show/hide toggles update charts
    [refs.showHeatmap, refs.showTreemap, refs.showSunburst].forEach(cb => {
      cb.addEventListener('change', () => updateCharts());
    });

    // hydrate from url if params exist
    hydrateFromURL();

    // initial render
    updateCharts();
  }

  // Public API
  return {
    init
  };
})();

// init after DOM
document.addEventListener('DOMContentLoaded', () => App.init());
