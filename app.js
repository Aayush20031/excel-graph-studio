/**
 * ExcelGraph Studio — Core Engine with Universal Data Normalization
 * Handles:
 * - Inconsistent headers across different departments & machines
 * - Shifted / delayed header rows (skipping metadata/titles)
 * - Trailing ghost columns (e.g. thousands of empty commas)
 * - Forward-filling missing values (merged date cells)
 * - Filtering summary/footer rows ("TOTAL", "PREPARED BY", etc.)
 * - Matrix unpivoting (wide defect tables to standard log format)
 * - Unified chart generation (Pareto, defect ranking, machine load, etc.)
 */

// Application Global State
const state = {
  fileName: "All 4 Rejection Files (Consolidated)",
  workbook: null,
  sheetNames: [],
  activeSheet: "",
  rawGrid: [], // 2D raw array of arrays
  detectedHeaderRowIndex: 0,
  isMatrixFormat: false,
  isUnpivoted: false,
  rawRecords: [],
  columns: [],
  columnTypes: {}, // column -> 'numeric' | 'date' | 'categorical' | 'text'

  // Chart Studio Active Configuration
  chartConfig: {
    chartType: 'hbar', // default to Horizontal Bar (ideal for Pareto & rankings)
    xCol: '',
    yCols: [],
    groupCol: '',
    aggregation: 'SUM', // default to SUM for rejection quantities
    topLimit: 10,
    sortOrder: 'desc',
    title: '',
    palette: 'sunset',
    dataLabels: true,
    legend: true,
    smooth: true,
    zoom: false
  },

  // Multi-Chart Dashboard Storage
  dashboardCharts: [],

  // Filter State
  filters: {
    selectedDate: ''
  },
  availableDates: [],

  // Data Table Pagination & Filtering State
  table: {
    search: '',
    page: 1,
    pageSize: 50,
    filteredRecords: []
  },

  // ECharts instances
  mainChartInstance: null,
  dashboardChartInstances: {},
  insightChartInstances: {},

  // Theme
  isDarkMode: false
};

// Color Palettes
const COLOR_PALETTES = {
  modern: ['#6366f1', '#a855f7', '#06b6d4', '#10b981', '#f59e0b', '#ec4899', '#3b82f6', '#8b5cf6'],
  sunset: ['#ef4444', '#f97316', '#f59e0b', '#ec4899', '#8b5cf6', '#6366f1', '#e11d48', '#d946ef'],
  emerald: ['#10b981', '#14b8a6', '#06b6d4', '#059669', '#34d399', '#84cc16', '#22c55e', '#0d9488'],
  cyberpunk: ['#00f0ff', '#ff003c', '#fcee0a', '#00ff66', '#9d00ff', '#ff00a0', '#00b8ff', '#ff6c00'],
  ocean: ['#0284c7', '#0ea5e9', '#38bdf8', '#0369a1', '#2563eb', '#1d4ed8', '#14b8a6', '#0891b2'],
  pastel: ['#a78bfa', '#f472b6', '#38bdf8', '#4ade80', '#fbbf24', '#fb7185', '#c084fc', '#818cf8']
};

// Initialization on DOM Ready
document.addEventListener('DOMContentLoaded', () => {
  initTheme();
  initLucideIcons();
  initDragAndDrop();
  initFileInput();
  initResizeHandler();

  // Load consolidated rejection dataset by default
  loadSampleData('rejection_unified_all');
});

function initLucideIcons() {
  if (window.lucide) {
    window.lucide.createIcons();
  }
}

// ----------------------------------------------------
// THEME & RESIZE
// ----------------------------------------------------
function initTheme() {
  const prefersDark = window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches;
  if (prefersDark) {
    document.documentElement.classList.add('dark');
    state.isDarkMode = true;
  }
}

function toggleDarkMode() {
  state.isDarkMode = !state.isDarkMode;
  document.documentElement.classList.toggle('dark', state.isDarkMode);
  updateChart();
  renderDashboard();
  renderSmartInsights();
}

function initResizeHandler() {
  window.addEventListener('resize', () => {
    if (state.mainChartInstance) state.mainChartInstance.resize();
    Object.values(state.dashboardChartInstances).forEach(c => c && c.resize());
    Object.values(state.insightChartInstances).forEach(c => c && c.resize());
  });
}

// ----------------------------------------------------
// NAVIGATION TABS
// ----------------------------------------------------
function switchTab(tabId) {
  const tabs = ['studio', 'table', 'dashboard', 'insights'];
  tabs.forEach(t => {
    const view = document.getElementById(`view-${t}`);
    const btn = document.getElementById(`tab-${t}`);
    if (t === tabId) {
      view.classList.remove('hidden');
      btn.classList.add('bg-white', 'dark:bg-slate-700', 'shadow-sm', 'text-indigo-600', 'dark:text-indigo-300', 'font-semibold');
      btn.classList.remove('text-slate-600', 'dark:text-slate-400');
    } else {
      view.classList.add('hidden');
      btn.classList.remove('bg-white', 'dark:bg-slate-700', 'shadow-sm', 'text-indigo-600', 'dark:text-indigo-300', 'font-semibold');
      btn.classList.add('text-slate-600', 'dark:text-slate-400');
    }
  });

  setTimeout(() => {
    if (tabId === 'studio' && state.mainChartInstance) state.mainChartInstance.resize();
    if (tabId === 'dashboard') renderDashboard();
    if (tabId === 'insights') renderSmartInsights();
    if (tabId === 'table') renderDataTable();
  }, 50);
}

// ----------------------------------------------------
// FILE LOADING & INTELLIGENT 2D GRID PARSER
// ----------------------------------------------------
function initFileInput() {
  const input = document.getElementById('file-input');
  input.addEventListener('change', (e) => {
    const files = Array.from(e.target.files);
    if (files.length === 1) {
      handleUploadedFile(files[0]);
    } else if (files.length > 1) {
      handleMultipleFiles(files);
    }
  });
}

function initDragAndDrop() {
  const overlay = document.getElementById('drop-overlay');
  
  window.addEventListener('dragenter', (e) => {
    e.preventDefault();
    overlay.classList.remove('hidden');
  });

  overlay.addEventListener('dragover', (e) => e.preventDefault());

  overlay.addEventListener('dragleave', (e) => {
    if (e.relatedTarget === null) {
      overlay.classList.add('hidden');
    }
  });

  overlay.addEventListener('drop', (e) => {
    e.preventDefault();
    overlay.classList.add('hidden');
    const files = Array.from(e.dataTransfer.files);
    if (files.length === 1) {
      handleUploadedFile(files[0]);
    } else if (files.length > 1) {
      handleMultipleFiles(files);
    }
  });
}

function handleUploadedFile(file) {
  state.fileName = file.name;
  document.getElementById('current-filename').textContent = file.name;

  const reader = new FileReader();
  reader.onload = (e) => {
    try {
      const data = new Uint8Array(e.target.result);
      const workbook = XLSX.read(data, { type: 'array', cellDates: true });
      state.workbook = workbook;
      state.sheetNames = workbook.SheetNames;
      
      renderSheetTabs();
      loadSheetData(workbook.SheetNames[0]);

      if (window.confetti) {
        confetti({ particleCount: 40, spread: 60, origin: { y: 0.1 } });
      }
    } catch (err) {
      alert("Error parsing file: " + err.message);
      console.error(err);
    }
  };
  reader.readAsArrayBuffer(file);
}

// Multi-file batch handler
function handleMultipleFiles(files) {
  const allParsedSets = [];
  let filesProcessed = 0;

  files.forEach(file => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const wb = XLSX.read(data, { type: 'array', cellDates: true });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const rawGrid = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
        const headerIdx = detectHeaderRow(rawGrid);
        const parsed = convertGridToRecords(rawGrid, headerIdx, true);
        
        // Tag with file/department
        const dept = file.name.replace(/\.[^/.]+$/, "").replace(/[-_]/g, " ");
        parsed.records.forEach(r => {
          if (!r["Department"] && !r["Source"]) {
            r["Source File"] = dept;
          }
        });
        allParsedSets.push({ name: file.name, records: parsed.records });
      } catch (err) {
        console.error("Error reading file:", file.name, err);
      } finally {
        filesProcessed++;
        if (filesProcessed === files.length) {
          // Flatten into combined
          const mergedRecords = allParsedSets.flatMap(s => s.records);
          state.fileName = `Merged (${files.length} files: ${mergedRecords.length} rows)`;
          document.getElementById('current-filename').textContent = state.fileName;
          state.sheetNames = allParsedSets.map(s => s.name);
          renderSheetTabs();
          processDataset(mergedRecords);
          if (window.confetti) {
            confetti({ particleCount: 60, spread: 80, origin: { y: 0.2 } });
          }
        }
      }
    };
    reader.readAsArrayBuffer(file);
  });
}

function renderSheetTabs() {
  const container = document.getElementById('sheets-container');
  container.innerHTML = '';

  if (state.sheetNames.length <= 1) return;

  const label = document.createElement('span');
  label.className = "text-slate-400 font-medium mr-1";
  label.textContent = "Sheets/Files:";
  container.appendChild(label);

  state.sheetNames.forEach(sheetName => {
    const btn = document.createElement('button');
    const isActive = sheetName === state.activeSheet;
    btn.className = `px-2.5 py-0.5 rounded-md font-medium text-xs transition ${
      isActive
        ? 'bg-indigo-600 text-white shadow-sm'
        : 'bg-slate-200 dark:bg-slate-800 text-slate-700 dark:text-slate-300 hover:bg-slate-300 dark:hover:bg-slate-700'
    }`;
    btn.textContent = sheetName;
    btn.onclick = () => {
      if (state.workbook) loadSheetData(sheetName);
    };
    container.appendChild(btn);
  });
}

function loadSheetData(sheetName) {
  state.activeSheet = sheetName;
  renderSheetTabs();

  const worksheet = state.workbook.Sheets[sheetName];
  const rawGrid = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: "" });
  state.rawGrid = rawGrid;

  const detectedIndex = detectHeaderRow(rawGrid);
  state.detectedHeaderRowIndex = detectedIndex;

  populateHeaderRowDropdown(rawGrid, detectedIndex);
  reparseCurrentDataset();
}

function reparseCurrentDataset() {
  const forwardFill = document.getElementById('check-forward-fill').checked;
  const result = convertGridToRecords(state.rawGrid, state.detectedHeaderRowIndex, forwardFill);
  
  // Check if wide defect matrix (e.g. File 4 with multiple defect columns)
  const defectKeywords = ['defect', 'reject', 'damage', 'problem', 'burr', 'crack', 'drilling', 'grooving'];
  const potentialDefectCols = result.columns.filter(c => 
    defectKeywords.some(kw => c.toLowerCase().includes(kw))
  );

  const unpivotBtn = document.getElementById('btn-unpivot-matrix');
  if (potentialDefectCols.length >= 3) {
    state.isMatrixFormat = true;
    unpivotBtn.classList.remove('hidden');
    unpivotBtn.textContent = state.isUnpivoted ? '↩ Show Original Matrix' : '⚡ Unpivot Defect Matrix';
  } else {
    state.isMatrixFormat = false;
    unpivotBtn.classList.add('hidden');
  }

  processDataset(result.records);
}

// ----------------------------------------------------
// SMART HEADER ROW DETECTION ALGORITHM
// ----------------------------------------------------
function detectHeaderRow(rawGrid) {
  if (!rawGrid || rawGrid.length === 0) return 0;

  let bestRowIndex = 0;
  let bestScore = -1;
  const maxScan = Math.min(rawGrid.length, 25);

  const headerKeywords = ['date', 'part', 'machine', 'm/c', 'operator', 'oprator', 'qty', 'quantity', 'reject', 'reason', 'remarks', 'defect', 'inspector'];

  for (let r = 0; r < maxScan; r++) {
    const row = rawGrid[r];
    if (!row || !Array.isArray(row)) continue;

    const nonEmptyCells = row
      .map(val => String(val).trim())
      .filter(val => val !== "");

    if (nonEmptyCells.length < 2) continue; // Skip title / banner / blank rows

    // Count text-based cells
    const textHeaders = nonEmptyCells.filter(v => isNaN(Number(v))).length;
    
    // Check keyword matches in headers
    let keywordMatches = 0;
    nonEmptyCells.forEach(v => {
      if (headerKeywords.some(kw => v.toLowerCase().includes(kw))) {
        keywordMatches += 4;
      }
    });

    // Check data consistency in rows immediately following
    let dataFollowScore = 0;
    for (let offset = 1; offset <= 3 && (r + offset) < rawGrid.length; offset++) {
      const nextRow = rawGrid[r + offset];
      if (nextRow && Array.isArray(nextRow)) {
        const nextFilled = nextRow.filter(c => c !== undefined && c !== null && String(c).trim() !== "").length;
        if (nextFilled >= nonEmptyCells.length - 2) {
          dataFollowScore += 5;
        }
      }
    }

    const score = (textHeaders * 2) + (nonEmptyCells.length * 2) + keywordMatches + dataFollowScore;

    if (score > bestScore) {
      bestScore = score;
      bestRowIndex = r;
    }
  }

  return bestRowIndex;
}

function populateHeaderRowDropdown(rawGrid, selectedIndex) {
  const select = document.getElementById('select-header-row');
  const badgeLabel = document.getElementById('header-detected-label');
  select.innerHTML = '';

  const maxOptions = Math.min(rawGrid.length, 15);
  for (let r = 0; r < maxOptions; r++) {
    const row = rawGrid[r] || [];
    const previewText = row
      .map(c => String(c).trim())
      .filter(c => c !== "")
      .slice(0, 4)
      .join(', ');

    const opt = document.createElement('option');
    opt.value = r;
    const isSelected = r === selectedIndex;
    opt.textContent = `Row ${r + 1}: ${previewText || '(Empty)'}${isSelected ? ' ★ Auto-Detected' : ''}`;
    if (isSelected) opt.selected = true;
    select.appendChild(opt);
  }

  badgeLabel.textContent = `Header: Row ${selectedIndex + 1}${selectedIndex > 0 ? ` (Skipped ${selectedIndex} title/empty rows)` : ''}`;
}

function onManualHeaderRowChange() {
  const selectedIndex = parseInt(document.getElementById('select-header-row').value, 10);
  state.detectedHeaderRowIndex = selectedIndex;

  const badgeLabel = document.getElementById('header-detected-label');
  badgeLabel.textContent = `Header: Row ${selectedIndex + 1} (Custom Override)`;

  reparseCurrentDataset();
}

// ----------------------------------------------------
// 2D GRID TO CLEAN TYPED OBJECTS (NORMALIZER)
// ----------------------------------------------------
function convertGridToRecords(rawGrid, headerRowIndex, forwardFillDate = true) {
  if (!rawGrid || rawGrid.length <= headerRowIndex) {
    return { records: [], columns: [] };
  }

  const rawHeaderRow = rawGrid[headerRowIndex] || [];
  
  // Find last non-empty header column to chop off ghost trailing commas/cells (fixes File 2)
  let lastValidColIdx = -1;
  for (let c = rawHeaderRow.length - 1; c >= 0; c--) {
    if (rawHeaderRow[c] !== undefined && rawHeaderRow[c] !== null && String(rawHeaderRow[c]).trim() !== "") {
      lastValidColIdx = c;
      break;
    }
  }

  if (lastValidColIdx === -1) {
    lastValidColIdx = rawHeaderRow.length - 1;
  }

  // Build clean column list (only up to lastValidColIdx)
  const validColIndices = [];
  const colNames = [];

  for (let c = 0; c <= lastValidColIdx; c++) {
    const rawVal = rawHeaderRow[c] !== undefined && rawHeaderRow[c] !== null ? String(rawHeaderRow[c]).trim() : "";
    if (rawVal !== "") {
      validColIndices.push(c);
      colNames.push(rawVal);
    }
  }

  // Deduplicate column names
  const uniqueCols = [];
  const seen = {};
  colNames.forEach(name => {
    if (!seen[name]) {
      seen[name] = 1;
      uniqueCols.push(name);
    } else {
      seen[name]++;
      uniqueCols.push(`${name}_${seen[name]}`);
    }
  });

  // Identify date column index for forward-filling
  const dateColIdx = uniqueCols.findIndex(c => /date/i.test(c));

  // Parse data rows
  const records = [];
  let lastKnownDate = "";

  const footerKeywords = ['total', 'prepared by', 'approved by', 'inhouse reject', 'total reject', 'grand total'];

  for (let r = headerRowIndex + 1; r < rawGrid.length; r++) {
    const row = rawGrid[r];
    if (!row || !Array.isArray(row)) continue;

    // Check if entire row or any column matches footer/summary keywords
    const entireRowText = row.slice(0, lastValidColIdx + 1).map(c => String(c).trim().toLowerCase()).join(' ');
    const isFooter = footerKeywords.some(kw => entireRowText.includes(kw));
    if (isFooter) continue;

    // Filter trailing summary rows where all descriptor/dimension columns are blank, e.g. ['', '', '', '', '', '5259', '']
    const filledCells = row.slice(0, lastValidColIdx + 1).filter(c => c !== undefined && c !== null && String(c).trim() !== "");
    if (filledCells.length === 0) continue;
    if (filledCells.length <= 1) {
      // If the lone filled cell is numeric (like total sum 5259) or matches a keyword, skip it
      const singleClean = String(filledCells[0]).trim().replace(/,/g, '');
      if (/^-?\d+(\.\d+)?$/.test(singleClean)) {
        continue;
      }
    }

    const record = {};
    validColIndices.forEach((colIdx, i) => {
      const colName = uniqueCols[i];
      let val = row[colIdx];

      if (val === undefined || val === null) {
        val = "";
      }

      // Convert Excel serial date numbers (e.g. 46204.46 -> 2026-07-01)
      if (/date/i.test(colName)) {
        const numVal = typeof val === 'number' ? val : parseFloat(val);
        if (!isNaN(numVal) && numVal > 30000 && numVal < 60000) {
          try {
            const dateObj = new Date(Math.round((numVal - 25569) * 86400 * 1000));
            val = dateObj.toISOString().split('T')[0];
          } catch (e) {}
        }
      }

      if (val instanceof Date) {
        val = val.toISOString().split('T')[0];
      } else if (typeof val === 'string') {
        val = val.trim();

        // Date format normalization: DD.MM.YYYY or DD-MM-YYYY -> YYYY-MM-DD
        const dmyMatch = val.match(/^(\d{2})[.\/-](\d{2})[.\/-](\d{4})$/);
        if (dmyMatch) {
          val = `${dmyMatch[3]}-${dmyMatch[2]}-${dmyMatch[1]}`;
        }

        // Percentage conversion
        if (/^-?\d+(\.\d+)?%$/.test(val)) {
          val = parseFloat(val.replace('%', ''));
        } else {
          // Numeric cleanup (remove commas, currency)
          const cleanNum = val.replace(/[\$,€£]/g, '').replace(/,/g, '');
          if (/^-?\d+(\.\d+)?$/.test(cleanNum) && cleanNum !== "") {
            val = parseFloat(cleanNum);
          }
        }
      }

      record[colName] = val;
    });

    // Forward fill Date column
    if (forwardFillDate && dateColIdx !== -1) {
      const dateKey = uniqueCols[dateColIdx];
      if (record[dateKey]) {
        lastKnownDate = record[dateKey];
      } else if (lastKnownDate) {
        record[dateKey] = lastKnownDate;
      }
    }

    records.push(record);
  }

  return { records, columns: uniqueCols };
}

// Unpivot Matrix (Transforms File 4 into standardized rows)
function toggleUnpivotMatrix() {
  state.isUnpivoted = !state.isUnpivoted;
  const btn = document.getElementById('btn-unpivot-matrix');
  btn.textContent = state.isUnpivoted ? '↩ Show Original Matrix' : '⚡ Unpivot Defect Matrix';

  if (state.isUnpivoted) {
    // Detect defect columns
    const defectKeywords = ['defect', 'reject', 'damage', 'problem', 'burr', 'crack', 'drilling', 'grooving', 'threading', 'peel'];
    const defectCols = state.columns.filter(c => defectKeywords.some(kw => c.toLowerCase().includes(kw)));
    const fixedCols = state.columns.filter(c => !defectCols.includes(c));

    const unpivotedRecords = [];
    state.rawRecords.forEach(row => {
      defectCols.forEach(dCol => {
        const qty = parseFloat(row[dCol]);
        if (!isNaN(qty) && qty > 0) {
          const newRow = {};
          fixedCols.forEach(fc => newRow[fc] = row[fc]);
          newRow['Defect Reason'] = dCol;
          newRow['Reject Quantity'] = qty;
          unpivotedRecords.push(newRow);
        }
      });
    });

    processDataset(unpivotedRecords);
  } else {
    reparseCurrentDataset();
  }
}

// ----------------------------------------------------
// SAMPLE DATASETS LOADER
// ----------------------------------------------------
function toggleSampleMenu() {
  const menu = document.getElementById('sample-menu');
  menu.classList.toggle('hidden');
}

document.addEventListener('click', (e) => {
  const menu = document.getElementById('sample-menu');
  const btn = document.getElementById('sample-menu-btn');
  if (menu && btn && !menu.contains(e.target) && !btn.contains(e.target)) {
    menu.classList.add('hidden');
  }
});

function loadSampleData(sampleKey) {
  const menu = document.getElementById('sample-menu');
  if (menu) menu.classList.add('hidden');

  const sample = window.SAMPLE_DATASETS[sampleKey];
  if (!sample) return;

  state.fileName = sample.name;
  document.getElementById('current-filename').textContent = state.fileName;
  state.workbook = null;
  state.sheetNames = [sample.name];
  state.activeSheet = sample.name;

  renderSheetTabs();

  // Reset header UI for sample
  const badgeLabel = document.getElementById('header-detected-label');
  badgeLabel.textContent = `Cleaned & Standardized (${sample.name.split(':')[0]})`;
  const select = document.getElementById('select-header-row');
  select.innerHTML = `<option value="0">Row 1: Header Row</option>`;

  // Check if unpivot button should show for File 4
  const unpivotBtn = document.getElementById('btn-unpivot-matrix');
  if (sampleKey === 'rejection_inspection_matrix') {
    unpivotBtn.classList.remove('hidden');
    unpivotBtn.textContent = '⚡ Unpivot Defect Matrix';
  } else {
    unpivotBtn.classList.add('hidden');
  }

  processDataset(sample.data);
}

// ----------------------------------------------------
// DATASET PROFILING & SETUP
// ----------------------------------------------------
function processDataset(records) {
  if (!records || records.length === 0) {
    alert("The selected dataset contains no valid records.");
    return;
  }

  state.rawRecords = records;
  state.table.filteredRecords = [...records];
  state.table.page = 1;

  // Extract columns
  state.columns = Object.keys(records[0]);
  state.columnTypes = {};

  // Infer column types
  state.columns.forEach(col => {
    let numericCount = 0;
    let dateCount = 0;
    let nonNullCount = 0;

    for (let i = 0; i < Math.min(records.length, 50); i++) {
      const val = records[i][col];
      if (val !== undefined && val !== null && val !== "") {
        nonNullCount++;
        if (typeof val === 'number') {
          numericCount++;
        } else if (!isNaN(Number(val)) && typeof val === 'string' && val.trim() !== "") {
          numericCount++;
        } else if (val instanceof Date || (typeof val === 'string' && !isNaN(Date.parse(val)) && (val.includes('-') || val.includes('.')))) {
          dateCount++;
        }
      }
    }

    if (numericCount / nonNullCount > 0.6) {
      state.columnTypes[col] = 'numeric';
    } else if (dateCount / nonNullCount > 0.6) {
      state.columnTypes[col] = 'date';
    } else {
      state.columnTypes[col] = 'categorical';
    }
  });

  // Update status bar counts
  document.getElementById('stat-row-count').textContent = records.length.toLocaleString();
  document.getElementById('stat-col-count').textContent = state.columns.length;

  // Populate Dropdowns in Studio
  populateStudioDropdowns();
  populateDateFilterDropdown();

  // Reset or initialize default chart options
  autoConfigureChartDefaults();

  // Render Studio Chart
  updateChart();

  // Render Table
  renderDataTable();

  // Reset Dashboard & Insights instances
  state.insightChartInstances = {};
}

function populateStudioDropdowns() {
  const xSelect = document.getElementById('select-x-col');
  const groupSelect = document.getElementById('select-group-col');
  const yContainer = document.getElementById('y-metrics-container');

  xSelect.innerHTML = '';
  groupSelect.innerHTML = '<option value="">(None - Single Series)</option>';
  yContainer.innerHTML = '';

  state.columns.forEach(col => {
    const type = state.columnTypes[col];
    const typeBadge = type === 'numeric' ? '🔢' : (type === 'date' ? '📅' : '🏷️');

    // X axis options
    const optX = document.createElement('option');
    optX.value = col;
    optX.textContent = `${typeBadge} ${col}`;
    xSelect.appendChild(optX);

    // Group By options
    const optG = document.createElement('option');
    optG.value = col;
    optG.textContent = `${typeBadge} ${col}`;
    groupSelect.appendChild(optG);

    // Y Axis metric checkboxes
    const label = document.createElement('label');
    label.className = "flex items-center justify-between text-xs p-1.5 rounded hover:bg-slate-200/60 dark:hover:bg-slate-700/60 cursor-pointer";
    label.innerHTML = `
      <div class="flex items-center gap-2">
        <input type="checkbox" value="${col}" class="y-metric-cb rounded text-indigo-600 focus:ring-indigo-500" onchange="onYMetricCheckboxChange()">
        <span class="font-medium text-slate-700 dark:text-slate-300">${col}</span>
      </div>
      <span class="text-[10px] font-mono px-1.5 py-0.5 rounded ${type === 'numeric' ? 'bg-emerald-100 dark:bg-emerald-950/60 text-emerald-700 dark:text-emerald-400 font-semibold' : 'bg-slate-200 dark:bg-slate-700 text-slate-500'}">${type}</span>
    `;
    yContainer.appendChild(label);
  });
}

function populateDateFilterDropdown() {
  const dateCol = state.columns.find(c => /date/i.test(c));
  const filterSection = document.getElementById('date-filter-section');
  const select = document.getElementById('select-date-filter');
  const topSelect = document.getElementById('chart-top-date-filter');

  if (!dateCol) {
    if (filterSection) filterSection.classList.add('hidden');
    const topContainer = document.getElementById('chart-top-date-container');
    if (topContainer) topContainer.classList.add('hidden');
    return;
  }

  if (filterSection) filterSection.classList.remove('hidden');
  const topContainer = document.getElementById('chart-top-date-container');
  if (topContainer) topContainer.classList.remove('hidden');

  // Extract unique dates and stats
  const dateMap = {};
  state.rawRecords.forEach(r => {
    const d = r[dateCol];
    if (d && String(d).trim() !== "") {
      const dStr = String(d).trim();
      if (!dateMap[dStr]) {
        dateMap[dStr] = { count: 0, sumQty: 0 };
      }
      dateMap[dStr].count++;
      const numCol = state.columns.find(c => /reject|rej|qty|quantity/i.test(c) && state.columnTypes[c] === 'numeric');
      if (numCol && r[numCol] !== undefined) {
        const val = parseFloat(r[numCol]);
        if (!isNaN(val)) dateMap[dStr].sumQty += val;
      }
    }
  });

  const sortedDates = Object.keys(dateMap).sort((a, b) => {
    const tA = Date.parse(a);
    const tB = Date.parse(b);
    if (!isNaN(tA) && !isNaN(tB)) return tA - tB;
    return a.localeCompare(b);
  });

  state.availableDates = sortedDates;

  // Build options HTML
  let optionsHtml = `<option value="">All Days / Entire Month (${state.rawRecords.length} records)</option>`;
  sortedDates.forEach(d => {
    const info = dateMap[d];
    const qtyText = info.sumQty > 0 ? `, ${info.sumQty} pcs` : '';
    optionsHtml += `<option value="${d}">${d} (${info.count} logs${qtyText})</option>`;
  });

  if (select) select.innerHTML = optionsHtml;
  if (topSelect) topSelect.innerHTML = `<option value="">All Days</option>` + sortedDates.map(d => `<option value="${d}">${d}</option>`).join('');

  syncDateFilterUI();
}

function onDateFilterChange() {
  const select = document.getElementById('select-date-filter');
  const selectedDate = select ? select.value : '';
  setDateFilter(selectedDate);
}

function setDateFilter(dateStr) {
  state.filters.selectedDate = dateStr;

  const machineCol = state.columns.find(c => /m\/c|machine/i.test(c)) || state.columns.find(c => state.columnTypes[c] !== 'numeric');
  const dateCol = state.columns.find(c => /date/i.test(c));

  if (dateStr) {
    // If a specific day is selected and X was Date, switch X to Machine so the user sees the breakdown for that day!
    if (state.chartConfig.xCol === dateCol && machineCol) {
      state.chartConfig.xCol = machineCol;
      state.chartConfig.groupCol = "";
      state.chartConfig.chartType = 'bar';
      state.chartConfig.zoom = false;
    }
  } else {
    // Resetting to All Days: restore Option 1 timeline view
    if (dateCol && machineCol && state.chartConfig.xCol === machineCol) {
      state.chartConfig.xCol = dateCol;
      state.chartConfig.groupCol = machineCol;
      state.chartConfig.chartType = 'stacked-bar';
      state.chartConfig.zoom = true;
    }
  }

  syncControlsToConfig();
  syncDateFilterUI();
  updateChartTitleDefault();
  updateChart();
}

function stepDateFilter(direction) {
  if (!state.availableDates || state.availableDates.length === 0) return;
  const currentIdx = state.availableDates.indexOf(state.filters.selectedDate);

  let nextIdx = 0;
  if (currentIdx === -1) {
    nextIdx = direction > 0 ? 0 : state.availableDates.length - 1;
  } else {
    nextIdx = currentIdx + direction;
    if (nextIdx < 0) nextIdx = state.availableDates.length - 1;
    if (nextIdx >= state.availableDates.length) nextIdx = 0;
  }

  setDateFilter(state.availableDates[nextIdx]);
}

function clearDateFilter() {
  setDateFilter('');
}

function syncDateFilterUI() {
  const select = document.getElementById('select-date-filter');
  const topSelect = document.getElementById('chart-top-date-filter');
  const clearBtn = document.getElementById('btn-clear-date-filter');
  const statusElem = document.getElementById('date-filter-status');

  const curDate = state.filters.selectedDate;
  if (select) select.value = curDate;
  if (topSelect) topSelect.value = curDate;

  if (clearBtn) {
    if (curDate) clearBtn.classList.remove('hidden');
    else clearBtn.classList.add('hidden');
  }

  if (statusElem) {
    if (curDate) {
      const dateCol = state.columns.find(c => /date/i.test(c));
      const count = state.rawRecords.filter(r => String(r[dateCol]).trim() === curDate).length;
      statusElem.innerHTML = `<span class="text-indigo-600 dark:text-indigo-400 font-bold">Filtered: ${curDate}</span> <span class="font-semibold text-slate-700 dark:text-slate-300">${count} records</span>`;
    } else {
      statusElem.innerHTML = `<span>Showing all days</span> <span class="font-semibold text-slate-700 dark:text-slate-300">${state.rawRecords.length} records</span>`;
    }
  }
}

function autoConfigureChartDefaults() {
  const dateCol = state.columns.find(c => /date/i.test(c));
  const numericCols = state.columns.filter(c => state.columnTypes[c] === 'numeric');
  const qtyCol = numericCols.find(c => /reject|rej|qty|quantity/i.test(c)) || numericCols[0];

  if (dateCol && qtyCol) {
    applyPreset('daily_total'); // Default to clean Image 1 view
  } else {
    applyPreset('operator_ranking');
  }
}

function applyPreset(presetKey) {
  const dateCol = state.columns.find(c => /date/i.test(c)) || state.columns[0];
  const machineCol = state.columns.find(c => /m\/c|machine/i.test(c)) || state.columns.find(c => c !== dateCol && state.columnTypes[c] !== 'numeric') || "";
  const operatorCol = state.columns.find(c => /operator|oprator/i.test(c)) || machineCol || state.columns[0];
  const numericCols = state.columns.filter(c => state.columnTypes[c] === 'numeric');
  const qtyCol = numericCols.find(c => /reject|rej|qty|quantity/i.test(c)) || numericCols[0] || state.columns[0];
  const defectCol = state.columns.find(c => /defect|reason|remarks|part/i.test(c)) || state.columns[0];

  switch (presetKey) {
    case 'daily_total':
      // Image 1: Clean daily total rejections (Single Series, no clutter!)
      state.chartConfig.xCol = dateCol;
      state.chartConfig.yCols = [qtyCol];
      state.chartConfig.groupCol = ""; // (None - Single Series)
      state.chartConfig.chartType = 'stacked-bar';
      state.chartConfig.topLimit = 0; // Show all dates
      state.chartConfig.sortOrder = 'none'; // Chronological
      state.chartConfig.zoom = true; // Timeline zoom slider
      break;

    case 'daily_machine':
      // Multi-machine stacked breakdown
      state.chartConfig.xCol = dateCol;
      state.chartConfig.yCols = [qtyCol];
      state.chartConfig.groupCol = machineCol;
      state.chartConfig.chartType = 'stacked-bar';
      state.chartConfig.topLimit = 0;
      state.chartConfig.sortOrder = 'none';
      state.chartConfig.zoom = true;
      break;

    case 'operator_ranking':
      state.chartConfig.xCol = operatorCol;
      state.chartConfig.yCols = [qtyCol];
      state.chartConfig.groupCol = "";
      state.chartConfig.chartType = 'bar';
      state.chartConfig.topLimit = 10;
      state.chartConfig.sortOrder = 'desc';
      state.chartConfig.zoom = false;
      break;

    case 'pareto_defects':
      state.chartConfig.xCol = defectCol;
      state.chartConfig.yCols = [qtyCol];
      state.chartConfig.groupCol = "";
      state.chartConfig.chartType = 'pareto';
      state.chartConfig.topLimit = 10;
      state.chartConfig.sortOrder = 'desc';
      state.chartConfig.zoom = false;
      break;

    case 'heatmap_matrix':
      state.chartConfig.xCol = dateCol;
      state.chartConfig.yCols = [qtyCol];
      state.chartConfig.groupCol = machineCol || operatorCol;
      state.chartConfig.chartType = 'heatmap';
      state.chartConfig.topLimit = 0;
      state.chartConfig.sortOrder = 'none';
      state.chartConfig.zoom = false;
      break;
  }

  syncControlsToConfig();
  updateChart();
}

function syncControlsToConfig() {
  const xSelect = document.getElementById('select-x-col');
  if (xSelect) xSelect.value = state.chartConfig.xCol;

  const groupSelect = document.getElementById('select-group-col');
  if (groupSelect) groupSelect.value = state.chartConfig.groupCol || "";

  const limitSelect = document.getElementById('select-top-limit');
  if (limitSelect) limitSelect.value = String(state.chartConfig.topLimit);

  const zoomCheck = document.getElementById('check-zoom');
  if (zoomCheck) zoomCheck.checked = state.chartConfig.zoom;

  // Sync Y-axis checkboxes
  const checkboxes = document.querySelectorAll('.y-metric-cb');
  checkboxes.forEach(cb => {
    cb.checked = state.chartConfig.yCols.includes(cb.value);
  });

  // Sync chart type button active state
  document.querySelectorAll('.chart-type-btn').forEach(btn => btn.classList.remove('active'));
  const activeBtn = document.querySelector(`.chart-type-btn[onclick="setChartType('${state.chartConfig.chartType}')"]`);
  if (activeBtn) activeBtn.classList.add('active');

  const labels = {
    'pareto': 'Pareto Chart (80/20 Rule)',
    'bar': 'Vertical Bar',
    'hbar': 'Horizontal Bar',
    'stacked-bar': 'Stacked Bar',
    'line': 'Line Chart',
    'area': 'Area Chart',
    'donut': 'Donut Chart',
    'rose': 'Nightingale Rose',
    'scatter': 'Scatter Plot',
    'radar': 'Radar / Spider',
    'funnel': 'Funnel Chart',
    'gauge': 'KPI Gauge Meter',
    'heatmap': 'Heatmap Matrix'
  };
  const badge = document.getElementById('active-chart-badge');
  if (badge) badge.textContent = labels[state.chartConfig.chartType] || state.chartConfig.chartType;

  // Sync sort buttons
  ['desc', 'asc', 'none'].forEach(o => {
    const btn = document.getElementById(`sort-${o}`);
    if (btn) {
      if (o === state.chartConfig.sortOrder) {
        btn.className = "px-2.5 py-1 bg-indigo-50 dark:bg-indigo-900/40 text-indigo-600 dark:text-indigo-400 font-semibold border-r border-slate-200 dark:border-slate-700";
      } else {
        btn.className = "px-2.5 py-1 hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-600 dark:text-slate-400 border-r border-slate-200 dark:border-slate-700";
      }
    }
  });

  updateChartTitleDefault();
}

function onXColChange() {
  state.chartConfig.xCol = document.getElementById('select-x-col').value;
  // If groupCol equals xCol, clear groupCol
  if (state.chartConfig.groupCol === state.chartConfig.xCol) {
    state.chartConfig.groupCol = "";
    document.getElementById('select-group-col').value = "";
  }
  updateChartTitleDefault();
  updateChart();
}

function onYMetricCheckboxChange() {
  const checkboxes = document.querySelectorAll('.y-metric-cb:checked');
  const selected = Array.from(checkboxes).map(cb => cb.value);
  // User can freely uncheck ANY column (even all of them!)
  state.chartConfig.yCols = selected;

  updateChartTitleDefault();
  updateChart();
}

function selectAllYMetrics(selectAll = true) {
  const checkboxes = document.querySelectorAll('.y-metric-cb');
  checkboxes.forEach(cb => cb.checked = selectAll);
  const selected = selectAll ? Array.from(checkboxes).map(cb => cb.value) : [];
  state.chartConfig.yCols = selected;

  updateChartTitleDefault();
  updateChart();
}

function swapXYAxes() {
  const currentX = document.getElementById('select-x-col').value;
  const currentPrimaryY = state.chartConfig.yCols[0] || state.columns.find(c => c !== currentX) || state.columns[0];

  // Set new X to current primary Y
  document.getElementById('select-x-col').value = currentPrimaryY;
  state.chartConfig.xCol = currentPrimaryY;

  // Set new Y to current X
  state.chartConfig.yCols = [currentX];
  const checkboxes = document.querySelectorAll('.y-metric-cb');
  checkboxes.forEach(cb => {
    cb.checked = (cb.value === currentX);
  });

  // If groupCol matches new X, reset groupCol
  if (state.chartConfig.groupCol === currentPrimaryY) {
    state.chartConfig.groupCol = "";
    document.getElementById('select-group-col').value = "";
  }

  updateChartTitleDefault();
  updateChart();
}

function updateChartTitleDefault() {
  const titleInput = document.getElementById('input-chart-title');
  const yName = state.chartConfig.yCols.length > 0 ? state.chartConfig.yCols.join(' & ') : 'No Metric';
  let newDefault = `${yName} by ${state.chartConfig.xCol}`;
  if (state.filters.selectedDate) {
    newDefault += ` (${state.filters.selectedDate})`;
  }
  titleInput.value = newDefault;
  state.chartConfig.title = newDefault;
}

// ----------------------------------------------------
// STUDIO CONFIGURATOR CONTROLS
// ----------------------------------------------------
function setChartType(type) {
  state.chartConfig.chartType = type;

  document.querySelectorAll('.chart-type-btn').forEach(btn => btn.classList.remove('active'));
  const activeBtn = document.querySelector(`.chart-type-btn[onclick="setChartType('${type}')"]`);
  if (activeBtn) activeBtn.classList.add('active');

  const labels = {
    'pareto': 'Pareto Chart (80/20 Rule)',
    'bar': 'Vertical Bar',
    'hbar': 'Horizontal Bar',
    'stacked-bar': 'Stacked Bar',
    'line': 'Line Chart',
    'area': 'Area Chart',
    'donut': 'Donut Chart',
    'rose': 'Nightingale Rose',
    'scatter': 'Scatter Plot',
    'radar': 'Radar / Spider',
    'funnel': 'Funnel Chart',
    'gauge': 'KPI Gauge Meter',
    'heatmap': 'Heatmap Matrix'
  };
  document.getElementById('active-chart-badge').textContent = labels[type] || type;

  updateChart();
}

function setSortOrder(order) {
  state.chartConfig.sortOrder = order;
  ['desc', 'asc', 'none'].forEach(o => {
    const btn = document.getElementById(`sort-${o}`);
    if (o === order) {
      btn.className = "px-2.5 py-1 bg-indigo-50 dark:bg-indigo-900/40 text-indigo-600 dark:text-indigo-400 font-semibold border-r border-slate-200 dark:border-slate-700";
    } else {
      btn.className = "px-2.5 py-1 hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-600 dark:text-slate-400 border-r border-slate-200 dark:border-slate-700";
    }
  });
  updateChart();
}

function readStudioFormInputs() {
  state.chartConfig.xCol = document.getElementById('select-x-col').value;
  state.chartConfig.groupCol = document.getElementById('select-group-col').value;
  state.chartConfig.aggregation = document.getElementById('select-aggregation').value;
  state.chartConfig.topLimit = parseInt(document.getElementById('select-top-limit').value, 10);
  state.chartConfig.title = document.getElementById('input-chart-title').value;
  state.chartConfig.palette = document.getElementById('select-color-palette').value;
  state.chartConfig.dataLabels = document.getElementById('check-data-labels').checked;
  state.chartConfig.legend = document.getElementById('check-legend').checked;
  state.chartConfig.smooth = document.getElementById('check-smooth').checked;
  state.chartConfig.zoom = document.getElementById('check-zoom').checked;
}

// ----------------------------------------------------
// AGGREGATION & DATA PROCESSING ENGINE
// ----------------------------------------------------
function computeAggregatedData(config = state.chartConfig) {
  const { xCol, yCols, groupCol, aggregation, topLimit, sortOrder } = config;
  let records = state.rawRecords;

  // Apply Date Filter if set
  if (state.filters.selectedDate) {
    const dateCol = state.columns.find(c => /date/i.test(c));
    if (dateCol) {
      records = records.filter(r => String(r[dateCol]).trim() === state.filters.selectedDate);
    }
  }

  if (!records || records.length === 0 || !xCol || !yCols || yCols.length === 0) {
    return { categories: [], seriesList: [], summary: {} };
  }

  const hasGroup = groupCol && groupCol !== xCol;
  const xCategoriesSet = new Set();
  const groupSet = new Set();
  const grouped = {};

  records.forEach(row => {
    const xVal = row[xCol] !== undefined && row[xCol] !== null && String(row[xCol]).trim() !== "" ? String(row[xCol]).trim() : "(Blank)";
    xCategoriesSet.add(xVal);

    let gVal = "__default__";
    if (hasGroup) {
      gVal = row[groupCol] !== undefined && row[groupCol] !== null && String(row[groupCol]).trim() !== "" ? String(row[groupCol]).trim() : "(None)";
      groupSet.add(gVal);
    }

    const key = `${xVal}:::${gVal}`;
    if (!grouped[key]) {
      grouped[key] = { count: 0, metrics: {} };
      yCols.forEach(y => grouped[key].metrics[y] = []);
    }

    grouped[key].count++;
    yCols.forEach(y => {
      const isNumericCol = state.columnTypes[y] === 'numeric';
      const rawVal = row[y];
      if (!isNumericCol || aggregation === 'COUNT') {
        // Non-numeric metric or COUNT aggregation: count valid non-empty items
        if (rawVal !== undefined && rawVal !== null && String(rawVal).trim() !== "") {
          grouped[key].metrics[y].push(1);
        }
      } else {
        const num = typeof rawVal === 'number' ? rawVal : parseFloat(rawVal);
        if (!isNaN(num)) {
          grouped[key].metrics[y].push(num);
        }
      }
    });
  });

  function reduceMetric(values) {
    if (!values || values.length === 0) return 0;
    switch (aggregation) {
      case 'SUM':
        return values.reduce((a, b) => a + b, 0);
      case 'AVG':
        return values.reduce((a, b) => a + b, 0) / values.length;
      case 'COUNT':
        return values.length;
      case 'MAX':
        return Math.max(...values);
      case 'MIN':
        return Math.min(...values);
      case 'NONE':
        return values[0] || 0;
      default:
        return values.reduce((a, b) => a + b, 0);
    }
  }

  let categories = Array.from(xCategoriesSet);
  const primaryY = yCols[0];

  const categoryTotals = {};
  categories.forEach(cat => {
    let catVal = 0;
    if (hasGroup) {
      groupSet.forEach(g => {
        const item = grouped[`${cat}:::${g}`];
        if (item) catVal += reduceMetric(item.metrics[primaryY]);
      });
    } else {
      const item = grouped[`${cat}:::__default__`];
      if (item) catVal = reduceMetric(item.metrics[primaryY]);
    }
    categoryTotals[cat] = catVal;
  });

  if (sortOrder === 'desc') {
    categories.sort((a, b) => categoryTotals[b] - categoryTotals[a]);
  } else if (sortOrder === 'asc') {
    categories.sort((a, b) => categoryTotals[a] - categoryTotals[b]);
  } else if (/date/i.test(xCol) || state.columnTypes[xCol] === 'date') {
    // Chronological date sort (YYYY-MM-DD or parseable dates)
    categories.sort((a, b) => {
      const tA = Date.parse(a);
      const tB = Date.parse(b);
      if (!isNaN(tA) && !isNaN(tB)) return tA - tB;
      return String(a).localeCompare(String(b));
    });
  }

  if (topLimit > 0 && categories.length > topLimit) {
    categories = categories.slice(0, topLimit);
  }

  let seriesList = [];
  let grandTotal = 0;
  let allNumericVals = [];

  if (hasGroup) {
    const groups = Array.from(groupSet);
    groups.forEach(g => {
      yCols.forEach(y => {
        const seriesName = yCols.length > 1 ? `${g} - ${y}` : g;
        const dataPoints = categories.map(cat => {
          const item = grouped[`${cat}:::${g}`];
          const val = item ? reduceMetric(item.metrics[y]) : 0;
          const cleanVal = Number(val.toFixed(2));
          grandTotal += cleanVal;
          allNumericVals.push(cleanVal);
          return cleanVal;
        });

        seriesList.push({
          name: seriesName,
          data: dataPoints,
          groupName: g,
          metricName: y
        });
      });
    });
  } else {
    yCols.forEach(y => {
      const dataPoints = categories.map(cat => {
        const item = grouped[`${cat}:::__default__`];
        const val = item ? reduceMetric(item.metrics[y]) : 0;
        const cleanVal = Number(val.toFixed(2));
        grandTotal += cleanVal;
        allNumericVals.push(cleanVal);
        return cleanVal;
      });

      seriesList.push({
        name: y,
        data: dataPoints,
        metricName: y
      });
    });
  }

  const summary = {
    totalRecords: records.length,
    grandTotal: grandTotal,
    mean: allNumericVals.length > 0 ? (grandTotal / allNumericVals.length) : 0,
    peakCategory: categories[0] || "N/A",
    peakValue: allNumericVals.length > 0 ? Math.max(...allNumericVals) : 0,
    minVal: allNumericVals.length > 0 ? Math.min(...allNumericVals) : 0,
    categoriesCount: categories.length
  };

  return { categories, seriesList, summary };
}

// ----------------------------------------------------
// ECHARTS GENERATOR BUILDER
// ----------------------------------------------------
function buildEChartOption(config, aggregated) {
  const { chartType, title, palette, dataLabels, legend, smooth, zoom } = config;
  const { categories, seriesList, summary } = aggregated;

  const isDark = state.isDarkMode;

  if (!config.yCols || config.yCols.length === 0) {
    return {
      backgroundColor: 'transparent',
      title: {
        text: 'No Y-Axis Metric Selected',
        subtext: 'Check one or more columns from Y-Axis (Metrics) on the left panel to display data.',
        left: 'center',
        top: 'middle',
        textStyle: { color: isDark ? '#f8fafc' : '#0f172a', fontSize: 16, fontWeight: 'bold' },
        subtextStyle: { color: isDark ? '#94a3b8' : '#64748b', fontSize: 13 }
      },
      xAxis: { show: false },
      yAxis: { show: false },
      series: []
    };
  }

  const colors = COLOR_PALETTES[palette] || COLOR_PALETTES.sunset;

  const textColor = isDark ? '#cbd5e1' : '#334155';
  const axisColor = isDark ? '#475569' : '#cbd5e1';
  const splitLineColor = isDark ? 'rgba(255,255,255,0.06)' : 'rgba(0,0,0,0.06)';

  const option = {
    backgroundColor: 'transparent',
    color: colors,
    title: {
      text: title || `${config.yCols.join(' & ')} by ${config.xCol}`,
      left: 'center',
      top: 5,
      textStyle: {
        color: isDark ? '#f8fafc' : '#0f172a',
        fontSize: 16,
        fontWeight: 'bold',
        fontFamily: 'inherit'
      }
    },
    tooltip: {
      trigger: (chartType === 'donut' || chartType === 'rose' || chartType === 'funnel' || chartType === 'gauge') ? 'item' : 'axis',
      axisPointer: { type: 'shadow' },
      backgroundColor: isDark ? '#1e293b' : '#ffffff',
      borderColor: isDark ? '#334155' : '#e2e8f0',
      textStyle: { color: isDark ? '#f8fafc' : '#0f172a' }
    },
    legend: {
      show: legend,
      top: 36,
      textStyle: { color: textColor, fontSize: 11 }
    },
    grid: {
      top: legend ? 75 : 55,
      left: '3%',
      right: '5%',
      bottom: zoom ? '18%' : '8%',
      containLabel: true
    }
  };

  if (zoom && chartType !== 'donut' && chartType !== 'rose' && chartType !== 'radar' && chartType !== 'gauge') {
    option.dataZoom = [
      { type: 'slider', start: 0, end: 100, bottom: 5, textStyle: { color: textColor } },
      { type: 'inside' }
    ];
  }

  switch (chartType) {
    case 'pareto': {
      option.grid.right = '8%';
      const primaryData = seriesList[0] ? [...seriesList[0].data] : [];
      let paired = categories.map((cat, i) => ({
        cat,
        val: primaryData[i] || 0
      })).sort((a, b) => b.val - a.val);

      if (config.topLimit > 0 && paired.length > config.topLimit) {
        paired = paired.slice(0, config.topLimit);
      }

      const pCats = paired.map(p => p.cat);
      const pVals = paired.map(p => p.val);
      const totalSum = pVals.reduce((acc, v) => acc + v, 0) || 1;

      let cumulative = 0;
      const pCumPcts = pVals.map(v => {
        cumulative += v;
        return Number(((cumulative / totalSum) * 100).toFixed(1));
      });

      option.tooltip = {
        trigger: 'axis',
        axisPointer: { type: 'cross' },
        formatter: function (params) {
          if (!params || params.length === 0) return '';
          let res = `<b>${params[0].name}</b><br/>`;
          params.forEach(p => {
            if (p.seriesType === 'bar') {
              res += `${p.marker} ${p.seriesName}: <b>${p.value}</b><br/>`;
            } else if (p.seriesType === 'line') {
              res += `${p.marker} Cumulative: <b>${p.value}%</b><br/>`;
            }
          });
          return res;
        }
      };

      option.xAxis = {
        type: 'category',
        data: pCats,
        axisLine: { lineStyle: { color: axisColor } },
        axisLabel: { color: textColor, rotate: pCats.length > 6 ? 30 : 0 }
      };

      const primaryYCol = config.yCols[0] || 'Quantity';
      const isPrimaryNumeric = state.columnTypes[primaryYCol] === 'numeric';
      const yAxisDisplayName = isPrimaryNumeric ? primaryYCol : `Count of ${primaryYCol} (Records)`;

      option.yAxis = [
        {
          type: 'value',
          name: yAxisDisplayName,
          nameTextStyle: { color: textColor, fontSize: 11 },
          axisLine: { lineStyle: { color: axisColor } },
          axisLabel: { color: textColor },
          splitLine: { lineStyle: { color: splitLineColor } }
        },
        {
          type: 'value',
          name: 'Cumulative %',
          min: 0,
          max: 100,
          nameTextStyle: { color: textColor, fontSize: 11 },
          axisLine: { lineStyle: { color: axisColor } },
          axisLabel: { color: textColor, formatter: '{value}%' },
          splitLine: { show: false }
        }
      ];

      option.series = [
        {
          name: config.yCols[0] || 'Quantity',
          type: 'bar',
          yAxisIndex: 0,
          data: pVals,
          barMaxWidth: 45,
          itemStyle: {
            borderRadius: [6, 6, 0, 0],
            color: colors[0] || '#6366f1'
          },
          label: {
            show: dataLabels,
            position: 'top',
            color: textColor,
            fontSize: 10
          }
        },
        {
          name: 'Cumulative %',
          type: 'line',
          yAxisIndex: 1,
          data: pCumPcts,
          smooth: true,
          symbolSize: 7,
          itemStyle: { color: '#f59e0b' },
          lineStyle: { width: 3, color: '#f59e0b' },
          markLine: {
            symbol: 'none',
            data: [
              {
                yAxis: 80,
                name: '80% Pareto',
                lineStyle: { type: 'dashed', color: '#ef4444', width: 2 },
                label: { formatter: '80% (80/20 Rule)', position: 'insideEndTop', color: '#ef4444', fontSize: 11 }
              }
            ]
          },
          label: {
            show: dataLabels,
            position: 'top',
            formatter: '{c}%',
            color: '#f59e0b',
            fontSize: 10
          }
        }
      ];
      break;
    }
    case 'bar':
      option.xAxis = {
        type: 'category',
        data: categories,
        axisLine: { lineStyle: { color: axisColor } },
        axisLabel: { color: textColor, rotate: categories.length > 7 ? 35 : 0 }
      };
      option.yAxis = {
        type: 'value',
        axisLine: { lineStyle: { color: axisColor } },
        axisLabel: { color: textColor },
        splitLine: { lineStyle: { color: splitLineColor } }
      };
      option.series = seriesList.map(s => ({
        name: s.name,
        type: 'bar',
        data: s.data,
        barMaxWidth: 48,
        itemStyle: { borderRadius: [6, 6, 0, 0] },
        label: {
          show: dataLabels,
          position: 'top',
          color: textColor,
          fontSize: 10
        }
      }));
      break;

    case 'hbar':
      option.yAxis = {
        type: 'category',
        data: categories,
        inverse: true,
        axisLine: { lineStyle: { color: axisColor } },
        axisLabel: { color: textColor }
      };
      option.xAxis = {
        type: 'value',
        axisLine: { lineStyle: { color: axisColor } },
        axisLabel: { color: textColor },
        splitLine: { lineStyle: { color: splitLineColor } }
      };
      option.series = seriesList.map(s => ({
        name: s.name,
        type: 'bar',
        data: s.data,
        barMaxWidth: 26,
        itemStyle: { borderRadius: [0, 6, 6, 0] },
        label: {
          show: dataLabels,
          position: 'right',
          color: textColor,
          fontSize: 10
        }
      }));
      break;

    case 'stacked-bar':
      option.xAxis = {
        type: 'category',
        data: categories,
        axisLine: { lineStyle: { color: axisColor } },
        axisLabel: { color: textColor, rotate: categories.length > 7 ? 35 : 0 }
      };
      option.yAxis = {
        type: 'value',
        axisLine: { lineStyle: { color: axisColor } },
        axisLabel: { color: textColor },
        splitLine: { lineStyle: { color: splitLineColor } }
      };
      option.series = seriesList.map(s => ({
        name: s.name,
        type: 'bar',
        stack: seriesList.length > 1 ? 'total' : undefined,
        data: s.data,
        barMaxWidth: 45,
        itemStyle: { borderRadius: seriesList.length > 1 ? [0, 0, 0, 0] : [6, 6, 0, 0] },
        label: {
          show: dataLabels,
          position: seriesList.length > 1 ? 'inside' : 'top',
          formatter: (params) => (params.value > 0 ? params.value : ''),
          color: seriesList.length > 1 ? '#ffffff' : textColor,
          fontSize: 10
        }
      }));
      break;

    case 'line':
      option.xAxis = {
        type: 'category',
        data: categories,
        boundaryGap: false,
        axisLine: { lineStyle: { color: axisColor } },
        axisLabel: { color: textColor, rotate: categories.length > 7 ? 35 : 0 }
      };
      option.yAxis = {
        type: 'value',
        axisLine: { lineStyle: { color: axisColor } },
        axisLabel: { color: textColor },
        splitLine: { lineStyle: { color: splitLineColor } }
      };
      option.series = seriesList.map(s => ({
        name: s.name,
        type: 'line',
        smooth: smooth,
        symbolSize: 8,
        data: s.data,
        label: {
          show: dataLabels,
          position: 'top',
          color: textColor,
          fontSize: 10
        }
      }));
      break;

    case 'area':
      option.xAxis = {
        type: 'category',
        data: categories,
        boundaryGap: false,
        axisLine: { lineStyle: { color: axisColor } },
        axisLabel: { color: textColor }
      };
      option.yAxis = {
        type: 'value',
        axisLine: { lineStyle: { color: axisColor } },
        axisLabel: { color: textColor },
        splitLine: { lineStyle: { color: splitLineColor } }
      };
      option.series = seriesList.map(s => ({
        name: s.name,
        type: 'line',
        smooth: smooth,
        symbolSize: 6,
        areaStyle: { opacity: 0.35 },
        data: s.data,
        label: {
          show: dataLabels,
          position: 'top',
          color: textColor,
          fontSize: 10
        }
      }));
      break;

    case 'donut':
    case 'rose':
      const primarySeries = seriesList[0] || { data: [] };
      const pieData = categories.map((cat, idx) => ({
        name: cat,
        value: primarySeries.data[idx] || 0
      }));

      option.tooltip = {
        trigger: 'item',
        formatter: '{b}: <b>{c}</b> ({d}%)'
      };

      option.series = [{
        name: config.yCols[0],
        type: 'pie',
        radius: chartType === 'rose' ? ['20%', '70%'] : ['45%', '72%'],
        center: ['50%', '55%'],
        roseType: chartType === 'rose' ? 'area' : false,
        itemStyle: {
          borderRadius: 8,
          borderColor: isDark ? '#0f172a' : '#ffffff',
          borderWidth: 2
        },
        label: {
          show: dataLabels,
          formatter: '{b}: {d}%',
          color: textColor,
          fontSize: 11
        },
        data: pieData
      }];
      delete option.xAxis;
      delete option.yAxis;
      break;

    case 'scatter':
      const scatterData = [];
      const primaryX = config.xCol;
      const primaryYMetric = config.yCols[0];

      state.rawRecords.slice(0, 200).forEach(r => {
        const xVal = parseFloat(r[primaryX]);
        const yVal = parseFloat(r[primaryYMetric]);
        if (!isNaN(xVal) && !isNaN(yVal)) {
          scatterData.push([xVal, yVal]);
        }
      });

      const isXNumeric = state.columnTypes[primaryX] === 'numeric';

      option.xAxis = {
        name: primaryX,
        type: isXNumeric ? 'value' : 'category',
        data: isXNumeric ? undefined : categories,
        axisLine: { lineStyle: { color: axisColor } },
        axisLabel: { color: textColor },
        splitLine: { lineStyle: { color: splitLineColor } }
      };
      option.yAxis = {
        name: primaryYMetric,
        type: 'value',
        axisLine: { lineStyle: { color: axisColor } },
        axisLabel: { color: textColor },
        splitLine: { lineStyle: { color: splitLineColor } }
      };
      option.series = [{
        name: `${primaryYMetric} vs ${primaryX}`,
        type: 'scatter',
        symbolSize: 14,
        data: isXNumeric ? scatterData : categories.map((cat, i) => [cat, seriesList[0]?.data[i] || 0]),
        itemStyle: {
          color: colors[0],
          opacity: 0.8
        }
      }];
      break;

    case 'radar':
      const maxVal = summary.peakValue > 0 ? summary.peakValue * 1.15 : 100;
      option.radar = {
        indicator: categories.map(cat => ({ name: cat, max: maxVal })),
        splitArea: {
          show: true,
          areaStyle: {
            color: isDark ? ['rgba(30,41,59,0.4)', 'rgba(15,23,42,0.6)'] : ['rgba(241,245,249,0.7)', 'rgba(255,255,255,0.7)']
          }
        },
        axisLine: { lineStyle: { color: splitLineColor } },
        splitLine: { lineStyle: { color: splitLineColor } },
        axisName: { color: textColor, fontWeight: 'bold' }
      };
      option.series = [{
        type: 'radar',
        data: seriesList.map(s => ({
          name: s.name,
          value: s.data
        }))
      }];
      delete option.xAxis;
      delete option.yAxis;
      break;

    case 'funnel':
      const funnelData = categories.map((cat, idx) => ({
        name: cat,
        value: seriesList[0]?.data[idx] || 0
      })).sort((a, b) => b.value - a.value);

      option.series = [{
        name: config.yCols[0],
        type: 'funnel',
        left: '10%',
        top: 60,
        bottom: 30,
        width: '80%',
        minSize: '0%',
        maxSize: '100%',
        sort: 'descending',
        gap: 3,
        label: {
          show: true,
          position: 'inside',
          color: '#ffffff',
          fontWeight: 'bold',
          formatter: '{b}: {c}'
        },
        data: funnelData
      }];
      delete option.xAxis;
      delete option.yAxis;
      break;

    case 'gauge':
      const gaugeVal = summary.grandTotal ? Number((summary.grandTotal / (summary.categoriesCount || 1)).toFixed(1)) : 0;
      const gaugeMax = summary.peakValue > 0 ? Math.ceil(summary.peakValue * 1.25) : 100;

      option.series = [{
        type: 'gauge',
        startAngle: 180,
        endAngle: 0,
        min: 0,
        max: gaugeMax,
        splitNumber: 5,
        itemStyle: { color: colors[0] },
        progress: { show: true, width: 22 },
        pointer: { show: true, length: '60%', width: 5 },
        axisLine: { lineStyle: { width: 22, color: [[1, isDark ? '#334155' : '#e2e8f0']] } },
        axisTick: { show: false },
        splitLine: { length: 8, lineStyle: { width: 2, color: '#999' } },
        axisLabel: { distance: 28, color: textColor, fontSize: 10 },
        title: { offsetCenter: [0, '25%'], fontSize: 14, color: textColor },
        detail: {
          valueAnimation: true,
          offsetCenter: [0, '-10%'],
          fontSize: 28,
          fontWeight: 'bolder',
          formatter: '{value}',
          color: colors[0]
        },
        data: [{ value: gaugeVal, name: `Avg ${config.yCols[0]}` }]
      }];
      delete option.xAxis;
      delete option.yAxis;
      break;

    case 'heatmap':
      option.xAxis = {
        type: 'category',
        data: categories,
        axisLine: { lineStyle: { color: axisColor } },
        axisLabel: { color: textColor, rotate: 30 }
      };
      option.yAxis = {
        type: 'category',
        data: seriesList.map(s => s.name),
        axisLine: { lineStyle: { color: axisColor } },
        axisLabel: { color: textColor }
      };
      const heatmapData = [];
      seriesList.forEach((s, yIdx) => {
        s.data.forEach((val, xIdx) => {
          heatmapData.push([xIdx, yIdx, val]);
        });
      });
      option.visualMap = {
        min: summary.minVal,
        max: summary.peakValue,
        calculable: true,
        orient: 'horizontal',
        left: 'center',
        bottom: '2%',
        textStyle: { color: textColor }
      };
      option.series = [{
        name: 'Heatmap',
        type: 'heatmap',
        data: heatmapData,
        label: { show: dataLabels, color: '#fff' }
      }];
      break;
  }

  return option;
}

// ----------------------------------------------------
// CHART STUDIO RENDERING
// ----------------------------------------------------
function updateChart() {
  readStudioFormInputs();

  const container = document.getElementById('main-chart');
  if (!container) return;

  if (!state.mainChartInstance) {
    state.mainChartInstance = echarts.init(container);
  }

  const aggregated = computeAggregatedData(state.chartConfig);
  const option = buildEChartOption(state.chartConfig, aggregated);

  state.mainChartInstance.setOption(option, true);

  document.getElementById('display-chart-title').textContent = state.chartConfig.title || `${state.chartConfig.yCols.join(' & ')} by ${state.chartConfig.xCol}`;
  const areAllYNumeric = state.chartConfig.yCols.every(y => state.columnTypes[y] === 'numeric');
  const aggLabel = areAllYNumeric ? state.chartConfig.aggregation : 'COUNT (Occurrences)';
  document.getElementById('display-chart-desc').textContent = `${aggLabel} of ${state.chartConfig.yCols.join(', ')} grouped by ${state.chartConfig.xCol} (${aggregated.categories.length} categories)`;

  // Toggle date-axis-hint if Date is selected on Y-Axis
  const hintElem = document.getElementById('date-axis-hint');
  if (hintElem) {
    const hasDateOnY = state.chartConfig.yCols.some(y => /date/i.test(y) || state.columnTypes[y] === 'date');
    if (hasDateOnY && state.chartConfig.chartType !== 'hbar' && state.chartConfig.chartType !== 'heatmap') {
      hintElem.classList.remove('hidden');
    } else {
      hintElem.classList.add('hidden');
    }
  }

  renderQuickMetricsStrip(aggregated.summary);
}

function renderQuickMetricsStrip(summary) {
  const strip = document.getElementById('quick-metrics-strip');
  if (!summary || !strip) return;

  const formatNum = (n) => Number(n).toLocaleString(undefined, { maximumFractionDigits: 1 });

  strip.innerHTML = `
    <div class="p-2.5 rounded-xl bg-slate-50 dark:bg-slate-800/60 border border-slate-200 dark:border-slate-800 flex flex-col">
      <span class="text-[10px] text-slate-400 font-medium">TOTAL REJECTIONS</span>
      <span class="text-sm font-bold text-indigo-600 dark:text-indigo-400">${formatNum(summary.grandTotal)}</span>
    </div>
    <div class="p-2.5 rounded-xl bg-slate-50 dark:bg-slate-800/60 border border-slate-200 dark:border-slate-800 flex flex-col">
      <span class="text-[10px] text-slate-400 font-medium">AVG PER CATEGORY</span>
      <span class="text-sm font-bold text-slate-700 dark:text-slate-200">${formatNum(summary.mean)}</span>
    </div>
    <div class="p-2.5 rounded-xl bg-slate-50 dark:bg-slate-800/60 border border-slate-200 dark:border-slate-800 flex flex-col">
      <span class="text-[10px] text-slate-400 font-medium">TOP DEFECT / ITEM</span>
      <span class="text-xs font-bold text-slate-700 dark:text-slate-200 truncate" title="${summary.peakCategory}">${summary.peakCategory} (${formatNum(summary.peakValue)})</span>
    </div>
    <div class="p-2.5 rounded-xl bg-slate-50 dark:bg-slate-800/60 border border-slate-200 dark:border-slate-800 flex flex-col">
      <span class="text-[10px] text-slate-400 font-medium">CATEGORIES / ROWS</span>
      <span class="text-sm font-bold text-slate-700 dark:text-slate-200">${summary.categoriesCount} / ${summary.totalRecords}</span>
    </div>
  `;
}

// ----------------------------------------------------
// EXPORT & INTERACTION UTILITIES
// ----------------------------------------------------
function exportChartImage(format = 'png') {
  if (!state.mainChartInstance) return;
  const url = state.mainChartInstance.getDataURL({
    type: format,
    pixelRatio: 2,
    backgroundColor: state.isDarkMode ? '#0f172a' : '#ffffff'
  });

  const a = document.createElement('a');
  a.download = `${(state.chartConfig.title || 'rejection-chart').replace(/\s+/g, '_')}.${format}`;
  a.href = url;
  a.click();
}

function resetChartZoom() {
  if (state.mainChartInstance) {
    state.mainChartInstance.dispatchAction({ type: 'dataZoom', start: 0, end: 100 });
  }
}

function toggleChartFullscreen() {
  const elem = document.getElementById('main-chart').parentElement;
  if (!document.fullscreenElement) {
    elem.requestFullscreen().catch(err => alert("Error entering fullscreen: " + err.message));
  } else {
    document.exitFullscreen();
  }
}

// ----------------------------------------------------
// DASHBOARD MANAGEMENT
// ----------------------------------------------------
function pinChartToDashboard() {
  readStudioFormInputs();
  const newChartConfig = JSON.parse(JSON.stringify(state.chartConfig));
  newChartConfig.id = 'dash_' + Date.now();

  state.dashboardCharts.push(newChartConfig);
  document.getElementById('dash-badge').textContent = state.dashboardCharts.length;

  if (window.confetti) {
    confetti({ particleCount: 30, spread: 50, origin: { y: 0.8 } });
  }

  alert(`Chart "${newChartConfig.title || 'Custom Chart'}" pinned to your Dashboard!`);
}

function renderDashboard() {
  const grid = document.getElementById('dashboard-grid');
  const emptyState = document.getElementById('dashboard-empty');

  document.getElementById('dash-badge').textContent = state.dashboardCharts.length;

  if (state.dashboardCharts.length === 0) {
    grid.innerHTML = '';
    emptyState.classList.remove('hidden');
    return;
  }

  emptyState.classList.add('hidden');
  grid.innerHTML = '';

  state.dashboardCharts.forEach(cfg => {
    const card = document.createElement('div');
    card.className = "bg-white dark:bg-slate-900 rounded-2xl border border-slate-200 dark:border-slate-800 shadow-sm p-4 flex flex-col";
    card.innerHTML = `
      <div class="flex items-center justify-between pb-2 mb-2 border-b border-slate-100 dark:border-slate-800">
        <div>
          <h4 class="font-bold text-xs text-slate-800 dark:text-slate-100">${cfg.title || 'Metric Visualization'}</h4>
          <span class="text-[10px] text-slate-400 uppercase tracking-wider">${cfg.chartType} · ${cfg.aggregation}</span>
        </div>
        <div class="flex items-center gap-1">
          <button onclick="downloadDashboardCardImage('${cfg.id}')" class="p-1 hover:bg-slate-100 dark:hover:bg-slate-800 rounded text-slate-500" title="Export PNG">
            <i data-lucide="download" class="w-3.5 h-3.5"></i>
          </button>
          <button onclick="removeDashboardChart('${cfg.id}')" class="p-1 hover:bg-red-50 dark:hover:bg-red-950/40 rounded text-slate-400 hover:text-red-500" title="Remove">
            <i data-lucide="x" class="w-3.5 h-3.5"></i>
          </button>
        </div>
      </div>
      <div id="chart-container-${cfg.id}" class="dashboard-card-chart"></div>
    `;
    grid.appendChild(card);

    setTimeout(() => {
      const container = document.getElementById(`chart-container-${cfg.id}`);
      if (container) {
        const chartInst = echarts.init(container);
        state.dashboardChartInstances[cfg.id] = chartInst;
        const aggregated = computeAggregatedData(cfg);
        const option = buildEChartOption(cfg, aggregated);
        option.title.text = "";
        option.grid.top = cfg.legend ? 40 : 20;
        chartInst.setOption(option);
      }
    }, 20);
  });

  initLucideIcons();
}

function removeDashboardChart(id) {
  if (state.dashboardChartInstances[id]) {
    state.dashboardChartInstances[id].dispose();
    delete state.dashboardChartInstances[id];
  }
  state.dashboardCharts = state.dashboardCharts.filter(c => c.id !== id);
  renderDashboard();
}

function clearDashboard() {
  if (state.dashboardCharts.length === 0) return;
  if (confirm("Are you sure you want to clear all charts from the dashboard?")) {
    Object.values(state.dashboardChartInstances).forEach(inst => inst && inst.dispose());
    state.dashboardChartInstances = {};
    state.dashboardCharts = [];
    renderDashboard();
  }
}

function downloadDashboardCardImage(id) {
  const chartInst = state.dashboardChartInstances[id];
  if (!chartInst) return;
  const url = chartInst.getDataURL({
    type: 'png',
    pixelRatio: 2,
    backgroundColor: state.isDarkMode ? '#0f172a' : '#ffffff'
  });
  const a = document.createElement('a');
  a.download = `dashboard-chart-${id}.png`;
  a.href = url;
  a.click();
}

function autoGenerateSampleDashboard() {
  const numericCols = state.columns.filter(c => state.columnTypes[c] === 'numeric');
  const categoricalCols = state.columns.filter(c => state.columnTypes[c] !== 'numeric');

  if (numericCols.length === 0 || categoricalCols.length === 0) {
    alert("Unable to auto-generate: Dataset requires at least 1 categorical and 1 numeric column.");
    return;
  }

  const primaryCat = categoricalCols.find(c => /reason|defect|part/i.test(c)) || categoricalCols[0];
  const secondaryCat = categoricalCols.find(c => c !== primaryCat && /machine|operator|dept/i.test(c)) || categoricalCols[1] || primaryCat;
  const metric1 = numericCols.find(c => /reject|qty/i.test(c)) || numericCols[0];
  const dateCol = categoricalCols.find(c => /date/i.test(c)) || state.columns.find(c => state.columnTypes[c] === 'date');

  state.dashboardCharts = [
    {
      id: 'dash_auto_1',
      chartType: 'pareto',
      xCol: primaryCat,
      yCols: [metric1],
      groupCol: '',
      aggregation: 'SUM',
      topLimit: 8,
      sortOrder: 'desc',
      title: `Pareto Analysis of ${primaryCat}`,
      palette: 'sunset',
      dataLabels: true,
      legend: false,
      smooth: true,
      zoom: false
    },
    {
      id: 'dash_auto_2',
      chartType: 'donut',
      xCol: secondaryCat,
      yCols: [metric1],
      groupCol: '',
      aggregation: 'SUM',
      topLimit: 6,
      sortOrder: 'desc',
      title: `Distribution by ${secondaryCat}`,
      palette: 'modern',
      dataLabels: true,
      legend: true,
      smooth: true,
      zoom: false
    },
    {
      id: 'dash_auto_3',
      chartType: 'stacked-bar',
      xCol: primaryCat,
      yCols: [metric1],
      groupCol: secondaryCat !== primaryCat ? secondaryCat : '',
      aggregation: 'SUM',
      topLimit: 6,
      sortOrder: 'desc',
      title: `${primaryCat} across ${secondaryCat}`,
      palette: 'cyberpunk',
      dataLabels: false,
      legend: true,
      smooth: true,
      zoom: false
    },
    {
      id: 'dash_auto_4',
      chartType: dateCol ? 'line' : 'rose',
      xCol: dateCol || primaryCat,
      yCols: [metric1],
      groupCol: '',
      aggregation: 'SUM',
      topLimit: 12,
      sortOrder: dateCol ? 'none' : 'desc',
      title: dateCol ? `Daily Rejection Trend` : `Defect Proportions`,
      palette: 'emerald',
      dataLabels: true,
      legend: false,
      smooth: true,
      zoom: true
    }
  ];

  renderDashboard();
  if (window.confetti) {
    confetti({ particleCount: 50, spread: 70 });
  }
}

// ----------------------------------------------------
// SMART INSIGHTS GENERATOR
// ----------------------------------------------------
function renderSmartInsights() {
  const statsGrid = document.getElementById('insights-stats-grid');
  const recoGrid = document.getElementById('insights-recommendations-grid');
  if (!statsGrid || !recoGrid) return;

  const numericCols = state.columns.filter(c => state.columnTypes[c] === 'numeric');
  const categoricalCols = state.columns.filter(c => state.columnTypes[c] !== 'numeric');

  const totalRows = state.rawRecords.length;
  const numColCount = numericCols.length;
  const catColCount = categoricalCols.length;

  let totalNumericSum = 0;
  const primaryMetric = numericCols.find(c => /reject|qty/i.test(c)) || numericCols[0];
  if (primaryMetric) {
    state.rawRecords.forEach(r => {
      const v = parseFloat(r[primaryMetric]);
      if (!isNaN(v)) totalNumericSum += v;
    });
  }

  statsGrid.innerHTML = `
    <div class="p-4 rounded-2xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 shadow-sm flex items-center gap-3">
      <div class="w-10 h-10 rounded-xl bg-indigo-50 dark:bg-indigo-950/60 flex items-center justify-center text-indigo-600">
        <i data-lucide="layers" class="w-5 h-5"></i>
      </div>
      <div>
        <span class="text-[11px] text-slate-400 font-medium">CLEAN RECORDS</span>
        <h4 class="text-base font-bold text-slate-800 dark:text-slate-100">${totalRows.toLocaleString()} Rows</h4>
      </div>
    </div>
    <div class="p-4 rounded-2xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 shadow-sm flex items-center gap-3">
      <div class="w-10 h-10 rounded-xl bg-purple-50 dark:bg-purple-950/60 flex items-center justify-center text-purple-600">
        <i data-lucide="binary" class="w-5 h-5"></i>
      </div>
      <div>
        <span class="text-[11px] text-slate-400 font-medium">QUANTITATIVE METRICS</span>
        <h4 class="text-base font-bold text-slate-800 dark:text-slate-100">${numColCount} Measures</h4>
      </div>
    </div>
    <div class="p-4 rounded-2xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 shadow-sm flex items-center gap-3">
      <div class="w-10 h-10 rounded-xl bg-emerald-50 dark:bg-emerald-950/60 flex items-center justify-center text-emerald-600">
        <i data-lucide="hash" class="w-5 h-5"></i>
      </div>
      <div>
        <span class="text-[11px] text-slate-400 font-medium">DIMENSIONS / FIELDS</span>
        <h4 class="text-base font-bold text-slate-800 dark:text-slate-100">${catColCount} Fields</h4>
      </div>
    </div>
    <div class="p-4 rounded-2xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 shadow-sm flex items-center gap-3">
      <div class="w-10 h-10 rounded-xl bg-rose-50 dark:bg-rose-950/60 flex items-center justify-center text-rose-600">
        <i data-lucide="alert-triangle" class="w-5 h-5"></i>
      </div>
      <div>
        <span class="text-[11px] text-slate-400 font-medium">TOTAL REJECTS</span>
        <h4 class="text-base font-bold text-slate-800 dark:text-slate-100">${Number(totalNumericSum.toFixed(0)).toLocaleString()}</h4>
      </div>
    </div>
  `;

  recoGrid.innerHTML = '';
  if (numericCols.length === 0 || categoricalCols.length === 0) return;

  const targetCat = categoricalCols.find(c => /reason|defect|part/i.test(c)) || categoricalCols[0];
  const targetMetric = primaryMetric;

  const recoConfigs = [
    {
      id: 'reco_1',
      chartType: 'hbar',
      xCol: targetCat,
      yCols: [targetMetric],
      groupCol: '',
      aggregation: 'SUM',
      topLimit: 8,
      sortOrder: 'desc',
      title: `Top Defects by ${targetMetric}`,
      palette: 'sunset',
      dataLabels: true,
      legend: false,
      smooth: true,
      zoom: false
    },
    {
      id: 'reco_2',
      chartType: 'rose',
      xCol: targetCat,
      yCols: [targetMetric],
      groupCol: '',
      aggregation: 'SUM',
      topLimit: 6,
      sortOrder: 'desc',
      title: `Proportion of Major Rejections`,
      palette: 'modern',
      dataLabels: true,
      legend: true,
      smooth: true,
      zoom: false
    }
  ];

  recoConfigs.forEach(cfg => {
    const card = document.createElement('div');
    card.className = "bg-white dark:bg-slate-900 rounded-2xl border border-slate-200 dark:border-slate-800 shadow-sm p-4 flex flex-col";
    card.innerHTML = `
      <div class="flex items-center justify-between pb-2 mb-2 border-b border-slate-100 dark:border-slate-800">
        <h4 class="font-bold text-xs text-slate-800 dark:text-slate-100">${cfg.title}</h4>
        <button onclick="loadInsightToStudio('${cfg.id}')" class="px-2.5 py-1 rounded-lg bg-indigo-50 dark:bg-indigo-950/60 text-indigo-600 dark:text-indigo-400 text-[11px] font-semibold hover:bg-indigo-100 flex items-center gap-1">
          <i data-lucide="edit-3" class="w-3 h-3"></i> Open in Studio
        </button>
      </div>
      <div id="chart-container-${cfg.id}" class="dashboard-card-chart"></div>
    `;
    recoGrid.appendChild(card);

    setTimeout(() => {
      const container = document.getElementById(`chart-container-${cfg.id}`);
      if (container) {
        const inst = echarts.init(container);
        state.insightChartInstances[cfg.id] = inst;
        const aggregated = computeAggregatedData(cfg);
        const option = buildEChartOption(cfg, aggregated);
        option.title.text = "";
        inst.setOption(option);
      }
    }, 20);
  });

  initLucideIcons();
}

function loadInsightToStudio(id) {
  const numericCols = state.columns.filter(c => state.columnTypes[c] === 'numeric');
  const categoricalCols = state.columns.filter(c => state.columnTypes[c] !== 'numeric');
  const targetCat = categoricalCols.find(c => /reason|defect|part/i.test(c)) || categoricalCols[0];
  const targetMetric = numericCols.find(c => /reject|qty/i.test(c)) || numericCols[0];

  if (id === 'reco_1') {
    setChartType('hbar');
    document.getElementById('select-x-col').value = targetCat;
    state.chartConfig.yCols = [targetMetric];
  } else {
    setChartType('rose');
    document.getElementById('select-x-col').value = targetCat;
    state.chartConfig.yCols = [targetMetric];
  }

  const checkboxes = document.querySelectorAll('.y-metric-cb');
  checkboxes.forEach(cb => {
    cb.checked = state.chartConfig.yCols.includes(cb.value);
  });

  switchTab('studio');
  updateChart();
}

// ----------------------------------------------------
// DATA TABLE RENDERING & PAGINATION
// ----------------------------------------------------
function renderDataTable() {
  const theadRow = document.getElementById('table-header-row');
  const tbody = document.getElementById('table-body');
  if (!theadRow || !tbody) return;

  theadRow.innerHTML = '';
  state.columns.forEach(col => {
    const th = document.createElement('th');
    th.className = "px-4 py-3 border-b border-slate-200 dark:border-slate-800 text-slate-700 dark:text-slate-300 font-semibold";
    th.innerHTML = `
      <div class="flex items-center gap-1.5 cursor-pointer select-none" onclick="sortTableByColumn('${col}')">
        <span>${col}</span>
        <span class="text-[10px] text-slate-400 font-normal">(${state.columnTypes[col] || 'text'})</span>
      </div>
    `;
    theadRow.appendChild(th);
  });

  const query = state.table.search.toLowerCase().trim();
  if (query) {
    state.table.filteredRecords = state.rawRecords.filter(row => {
      return state.columns.some(col => String(row[col]).toLowerCase().includes(query));
    });
  } else {
    state.table.filteredRecords = [...state.rawRecords];
  }

  const totalFiltered = state.table.filteredRecords.length;
  document.getElementById('table-filter-stats').textContent = `Showing ${totalFiltered} of ${state.rawRecords.length} clean records`;

  const pageSize = state.table.pageSize;
  const totalPages = Math.max(1, Math.ceil(totalFiltered / pageSize));
  if (state.table.page > totalPages) state.table.page = totalPages;

  const startIdx = (state.table.page - 1) * pageSize;
  const pageRows = state.table.filteredRecords.slice(startIdx, startIdx + pageSize);

  tbody.innerHTML = '';
  pageRows.forEach((row, rIdx) => {
    const tr = document.createElement('tr');
    tr.className = rIdx % 2 === 0 ? "bg-white dark:bg-slate-900" : "bg-slate-50/50 dark:bg-slate-900/50";
    
    state.columns.forEach(col => {
      const td = document.createElement('td');
      td.className = "px-4 py-2 border-b border-slate-100 dark:border-slate-800/60 whitespace-nowrap";
      const val = row[col];
      td.textContent = (val !== null && val !== undefined) ? val : "";
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });

  document.getElementById('table-page-indicator').textContent = `Page ${state.table.page} of ${totalPages}`;
  document.getElementById('btn-prev-page').disabled = state.table.page <= 1;
  document.getElementById('btn-next-page').disabled = state.table.page >= totalPages;
}

function filterTableData() {
  state.table.search = document.getElementById('table-search-input').value;
  state.table.page = 1;
  renderDataTable();
}

function changeTablePageSize() {
  state.table.pageSize = parseInt(document.getElementById('table-page-size').value, 10);
  state.table.page = 1;
  renderDataTable();
}

function prevTablePage() {
  if (state.table.page > 1) {
    state.table.page--;
    renderDataTable();
  }
}

function nextTablePage() {
  const totalPages = Math.ceil(state.table.filteredRecords.length / state.table.pageSize);
  if (state.table.page < totalPages) {
    state.table.page++;
    renderDataTable();
  }
}

let tableSortCol = '';
let tableSortAsc = true;
function sortTableByColumn(col) {
  if (tableSortCol === col) {
    tableSortAsc = !tableSortAsc;
  } else {
    tableSortCol = col;
    tableSortAsc = true;
  }

  state.rawRecords.sort((a, b) => {
    let valA = a[col];
    let valB = b[col];
    if (typeof valA === 'number' && typeof valB === 'number') {
      return tableSortAsc ? valA - valB : valB - valA;
    }
    valA = String(valA || '');
    valB = String(valB || '');
    return tableSortAsc ? valA.localeCompare(valB) : valB.localeCompare(valA);
  });

  renderDataTable();
}

function exportTableToCSV() {
  if (!state.rawRecords || state.rawRecords.length === 0) return;
  const worksheet = XLSX.utils.json_to_sheet(state.rawRecords);
  const csv = XLSX.utils.sheet_to_csv(worksheet);
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.download = `${state.fileName.replace(/\.[^/.]+$/, "")}_clean.csv`;
  a.href = url;
  a.click();
}
