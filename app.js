/**
 * Excel 3D — Application Controller
 * Connects workbook state, formula evaluation, multi-tab ribbon, undo/redo,
 * multi-cell range selection, clipboard TSV copy/paste, live What-If sensitivity,
 * formula autocomplete, 3D canvas interactions, context menu, and CSV import/export.
 */
(function () {
  const FALLBACK_FORMULA_CATALOG = [
    { name: "SUM", syntax: "SUM(range)", desc: "Adds all numbers in a range of cells" },
    { name: "AVERAGE", syntax: "AVERAGE(range)", desc: "Returns the average (mean) of numbers" },
    { name: "MIN", syntax: "MIN(range)", desc: "Returns the smallest number in a range" },
    { name: "MAX", syntax: "MAX(range)", desc: "Returns the largest number in a range" },
    { name: "COUNT", syntax: "COUNT(range)", desc: "Counts how many cells contain numbers" },
    { name: "COUNTA", syntax: "COUNTA(range)", desc: "Counts how many cells are non-empty" },
    { name: "MEDIAN", syntax: "MEDIAN(range)", desc: "Returns the middle value of a range" },
    { name: "STDEV", syntax: "STDEV(range)", desc: "Calculates sample standard deviation" },
    { name: "NPV", syntax: "NPV(rate, cf1, ...)", desc: "Net Present Value of future cash flows" },
    { name: "IRR", syntax: "IRR(cashflows)", desc: "Internal Rate of Return for cash flows" },
    { name: "PMT", syntax: "PMT(rate, nper, pv)", desc: "Periodic loan or debt payment amount" },
    { name: "FV", syntax: "FV(rate, nper, pmt, pv)", desc: "Future value of an investment" },
    { name: "PV", syntax: "PV(rate, nper, pmt)", desc: "Present value of periodic payments" },
    { name: "IF", syntax: "IF(test, if_true, if_false)", desc: "Returns one value if true, another if false" },
    { name: "AND", syntax: "AND(test1, test2)", desc: "Returns TRUE if all conditions are true" },
    { name: "OR", syntax: "OR(test1, test2)", desc: "Returns TRUE if any condition is true" },
    { name: "IFERROR", syntax: "IFERROR(value, fallback)", desc: "Returns fallback if a formula errors" },
    { name: "SUMIF", syntax: "SUMIF(range, criteria, sum_range)", desc: "Sums cells matching a condition" },
    { name: "COUNTIF", syntax: "COUNTIF(range, criteria)", desc: "Counts cells matching a condition" },
    { name: "VLOOKUP", syntax: "VLOOKUP(key, table, col)", desc: "Looks up a value in a table by first column" },
    { name: "INDEX", syntax: "INDEX(range, row, col)", desc: "Returns value at row/col inside a range" },
    { name: "MATCH", syntax: "MATCH(key, range)", desc: "Finds position of a value in a range" },
    { name: "ROUND", syntax: "ROUND(number, digits)", desc: "Rounds a number to specified decimals" },
    { name: "ABS", syntax: "ABS(number)", desc: "Returns the absolute (positive) value" },
    { name: "SQRT", syntax: "SQRT(number)", desc: "Returns the square root of a number" },
    { name: "POWER", syntax: "POWER(base, exponent)", desc: "Raises a number to a power" }
  ];

  const MODE_NAMES = {
    pillars: "3D Pillars",
    surface: "3D Surface",
    stacked: "3D Stacked Sheets",
    cube: "3D Data Cube",
    flat: "Flat 2D"
  };

  const SHEET_PALETTE = ["#22c55e", "#f59e0b", "#38bdf8", "#a855f7", "#ec4899", "#14b8a6"];

  const state = {
    workbook: null,
    evaluated: null,
    activeSheetIndex: 0,
    selected: { sheetIndex: 0, row: 1, col: 1 },
    selectionAnchor: { sheetIndex: 0, row: 1, col: 1 },
    selectionRange: { sheetIndex: 0, r1: 1, c1: 1, r2: 1, c2: 1 },
    viewMode: "pillars",
    undoStack: [],
    redoStack: [],
    isInlineEditing: false,
    isGridDragging: false,
    clipboardText: "",
    clipboardMatrix: null,
    clipboardSource: null, // { sheetIndex, r1, c1, r2, c2, mode: "copy" | "cut" }
    showFormulas: false,
    jumpBackStack: [],
    keytip: {
      active: false,
      seq: "",
      altDownAlone: false
    },
    whatIf: {
      cellKey: null,
      baseValue: 0,
      pct: 0,
      undoPushed: false,
      isScrubbing: false
    },
    acItems: [],
    acIndex: 0,
    acTokenStart: 0,
    acTokenEnd: 0,
    lastRippleTs: 0,
    toastTimer: null
  };

  // DOM Elements
  const appShell = document.querySelector(".app-shell");
  const canvas = document.getElementById("canvas3d");
  const viewportWrap = document.getElementById("viewportWrap");
  const inlineEditor = document.getElementById("inlineEditor");
  const hoverTooltip = document.getElementById("hoverTooltip");
  const nameBox = document.getElementById("nameBox");
  const btnFx = document.getElementById("btnFx");
  const formulaInput = document.getElementById("formulaInput");
  const formulaAutocomplete = document.getElementById("formulaAutocomplete");
  const formulaHint = document.getElementById("formulaHint");
  const workbookTitle = document.getElementById("workbookTitle");
  const docTitleWrap = document.getElementById("docTitleWrap");
  const keytipPrompt = document.getElementById("keytipPrompt");
  const statusToast = document.getElementById("statusToast");
  const presetSelect = document.getElementById("presetSelect");
  const sheetTabs = document.getElementById("sheetTabs");
  const grid2d = document.getElementById("grid2d");
  const drawerSheetName = document.getElementById("drawerSheetName");
  const inspectorContent = document.getElementById("inspectorContent");
  const sideDrawer = document.getElementById("sideDrawer");
  const drawerResizer = document.getElementById("drawerResizer");
  const btnThemePicker = document.getElementById("btnThemePicker");
  const themeMenu = document.getElementById("themeMenu");
  const activeThemeDot = document.getElementById("activeThemeDot");
  const activeThemeName = document.getElementById("activeThemeName");
  const btnShortcuts = document.getElementById("btnShortcuts");
  const btnToggleGrid = document.getElementById("btnToggleGrid");
  const btnUndo = document.getElementById("btnUndo");
  const btnRedo = document.getElementById("btnRedo");
  const ribbonUndo = document.getElementById("ribbonUndo");
  const ribbonRedo = document.getElementById("ribbonRedo");
  const btnCopy = document.getElementById("btnCopy");
  const btnCut = document.getElementById("btnCut");
  const btnPaste = document.getElementById("btnPaste");
  const btnBold = document.getElementById("btnBold");
  const btnDecInc = document.getElementById("btnDecInc");
  const btnDecDec = document.getElementById("btnDecDec");
  const btnAddRow = document.getElementById("btnAddRow");
  const btnAddCol = document.getElementById("btnAddCol");
  const btnClearCell = document.getElementById("btnClearCell");
  const btnFocus = document.getElementById("btnFocus");
  const btnOrbit = document.getElementById("btnOrbit");
  const btnFormulaLinks = document.getElementById("btnFormulaLinks");
  const btnAuditLinks = document.getElementById("btnAuditLinks");
  const btnShowFormulas = document.getElementById("btnShowFormulas");
  const btnLabels = document.getElementById("btnLabels");
  const heightScale = document.getElementById("heightScale");
  const statusFormulasBadge = document.getElementById("statusFormulasBadge");
  const statusMode = document.getElementById("statusMode");
  const statusSummary = document.getElementById("statusSummary");
  const stackLegend = document.getElementById("stackLegend");
  const stackLegendTitle = document.getElementById("stackLegendTitle");
  const stackLegendItems = document.getElementById("stackLegendItems");
  const csvInput = document.getElementById("csvInput");
  const btnExportCsv = document.getElementById("btnExportCsv");
  const btnAddSheet = document.getElementById("btnAddSheet");
  const contextMenu = document.getElementById("contextMenu");
  const goToModal = document.getElementById("goToModal");
  const goToInput = document.getElementById("goToInput");
  const goToHistory = document.getElementById("goToHistory");
  const btnGoToConfirm = document.getElementById("btnGoToConfirm");
  const btnGoToCancel = document.getElementById("btnGoToCancel");
  const shortcutsModal = document.getElementById("shortcutsModal");
  const btnCloseShortcuts = document.getElementById("btnCloseShortcuts");

  const renderer = new Excel3DRenderer(canvas);

  // Utility helpers
  function cloneWorkbook(wb) {
    return JSON.parse(JSON.stringify(wb));
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function formatValueSafe(evalRes, fmt, decimals) {
    if (!evalRes) return "";
    const hasDec = Number.isInteger(decimals) && decimals >= 0;
    if (fmt === "multiple" && evalRes.numericValue !== null && !evalRes.error) {
      const out = hasDec
        ? ExcelEngine.formatCellValue(evalRes, fmt, decimals)
        : ExcelEngine.formatCellValue(evalRes, fmt);
      if (out && /x$/i.test(out)) return out;
      return `${evalRes.numericValue.toFixed(hasDec ? decimals : 1)}x`;
    }
    return hasDec
      ? ExcelEngine.formatCellValue(evalRes, fmt, decimals)
      : ExcelEngine.formatCellValue(evalRes, fmt);
  }

  function shiftRefsSafe(raw, dRow, dCol) {
    if (typeof ExcelEngine.shiftFormulaRefs === "function") {
      return ExcelEngine.shiftFormulaRefs(raw, dRow, dCol);
    }
    return raw;
  }

  function cycleRefLockSafe(text, cursorPos) {
    if (typeof ExcelEngine.cycleRefLock === "function") {
      return ExcelEngine.cycleRefLock(text, cursorPos);
    }
    return null;
  }

  function showToast(msg) {
    if (!statusToast) return;
    statusToast.textContent = msg;
    statusToast.classList.remove("hidden");
    clearTimeout(state.toastTimer);
    state.toastTimer = setTimeout(() => {
      statusToast.classList.add("hidden");
    }, 2400);
  }

  function getFormulaCatalog() {
    if (typeof ExcelEngine.getFormulaCatalog === "function") {
      const cat = ExcelEngine.getFormulaCatalog();
      if (Array.isArray(cat) && cat.length > 0) return cat;
    }
    return FALLBACK_FORMULA_CATALOG;
  }

  function isMultiCellRange() {
    const rg = state.selectionRange;
    return !!rg && (rg.r2 > rg.r1 || rg.c2 > rg.c1);
  }

  function isCellInRange(sIdx, r, c) {
    const rg = state.selectionRange;
    return rg && rg.sheetIndex === sIdx && r >= rg.r1 && r <= rg.r2 && c >= rg.c1 && c <= rg.c2;
  }

  function getRangeAddress(rg) {
    const start = ExcelEngine.cellAddress(rg.r1, rg.c1);
    if (rg.r1 === rg.r2 && rg.c1 === rg.c2) return start;
    return `${start}:${ExcelEngine.cellAddress(rg.r2, rg.c2)}`;
  }

  function triggerRippleSafe() {
    if (typeof renderer.triggerRipple !== "function") return;
    const now = performance.now();
    if (now - state.lastRippleTs < 250) return;
    state.lastRippleTs = now;
    renderer.triggerRipple();
  }

  function syncRangeToRenderer() {
    if (typeof renderer.setSelectedRange === "function") {
      renderer.setSelectedRange(isMultiCellRange() ? { ...state.selectionRange } : null);
    }
  }

  // Undo / Redo
  function pushUndo() {
    state.undoStack.push(cloneWorkbook(state.workbook));
    if (state.undoStack.length > 50) state.undoStack.shift();
    state.redoStack = [];
    updateUndoRedoButtons();
  }

  function updateUndoRedoButtons() {
    const noUndo = state.undoStack.length === 0;
    const noRedo = state.redoStack.length === 0;
    btnUndo.disabled = noUndo;
    btnRedo.disabled = noRedo;
    if (ribbonUndo) ribbonUndo.disabled = noUndo;
    if (ribbonRedo) ribbonRedo.disabled = noRedo;
  }

  function doUndo() {
    if (!state.undoStack.length) return;
    state.redoStack.push(cloneWorkbook(state.workbook));
    state.workbook = state.undoStack.pop();
    clampSelectionToWorkbook();
    resetWhatIfTracking();
    updateUndoRedoButtons();
    recalcAndSync();
    showToast("Undid last change");
  }

  function doRedo() {
    if (!state.redoStack.length) return;
    state.undoStack.push(cloneWorkbook(state.workbook));
    state.workbook = state.redoStack.pop();
    clampSelectionToWorkbook();
    resetWhatIfTracking();
    updateUndoRedoButtons();
    recalcAndSync();
    showToast("Redid change");
  }

  function clampSelectionToWorkbook() {
    const maxS = Math.max(0, state.workbook.sheets.length - 1);
    state.activeSheetIndex = Math.max(0, Math.min(maxS, state.activeSheetIndex));
    const sheet = state.workbook.sheets[state.activeSheetIndex];
    const r = Math.max(0, Math.min(sheet.rows - 1, state.selected.row));
    const c = Math.max(0, Math.min(sheet.cols - 1, state.selected.col));
    state.selected = { sheetIndex: state.activeSheetIndex, row: r, col: c };
    state.selectionAnchor = { sheetIndex: state.activeSheetIndex, row: r, col: c };
    state.selectionRange = { sheetIndex: state.activeSheetIndex, r1: r, c1: c, r2: r, c2: c };
  }

  function resetWhatIfTracking() {
    state.whatIf.cellKey = null;
    state.whatIf.undoPushed = false;
    state.whatIf.isScrubbing = false;
  }

  // Core Sync Pipeline
  function recalcAndSync(opts) {
    const preserveInspector = opts && opts.preserveInspector;
    state.evaluated = ExcelEngine.evaluateWorkbook(state.workbook);
    renderer.setData(state.workbook, state.evaluated, state.activeSheetIndex, state.selected);
    syncRangeToRenderer();
    renderSheetTabs();
    render2DGrid();
    syncFormulaBar();
    if (!preserveInspector) {
      updateInspector();
    } else {
      updateInspectorLiveReadout();
    }
    updateStatusBar();
    renderStackLegend();
  }

  // Ribbon Tab Switching
  function switchRibbonTab(tabName) {
    document.querySelectorAll(".ribbon-tab").forEach((tab) => {
      const isMatch = tab.dataset.tab === tabName;
      tab.classList.toggle("active", isMatch);
      tab.setAttribute("aria-selected", String(isMatch));
    });
    document.querySelectorAll(".ribbon-panel").forEach((panel) => {
      panel.classList.toggle("hidden", panel.dataset.panel !== tabName);
    });
  }

  document.querySelectorAll(".ribbon-tab").forEach((tab) => {
    tab.addEventListener("click", () => switchRibbonTab(tab.dataset.tab));
  });

  if (docTitleWrap) {
    docTitleWrap.addEventListener("click", () => {
      switchRibbonTab("data");
      presetSelect.focus();
    });
  }

  // Presets & View Modes
  function loadPreset(presetKey) {
    state.workbook = ExcelPresets.getPresetWorkbook(presetKey);
    state.activeSheetIndex = 0;
    state.undoStack = [];
    state.redoStack = [];
    state.clipboardSource = null;
    state.jumpBackStack = [];
    resetWhatIfTracking();
    workbookTitle.textContent = state.workbook.title;
    if (presetSelect.value !== presetKey) presetSelect.value = presetKey;
    updateUndoRedoButtons();

    const mode = state.workbook.recommendedMode || "pillars";
    setViewMode(mode, true);

    // Choose a compelling default showcase cell for each financial model
    let sIdx = 0;
    let r = 1;
    let c = Math.min(5, state.workbook.sheets[0].cols - 1);
    if (presetKey === "pnl") {
      sIdx = 0; r = 1; c = 5; // FY Total =SUM(B2:E2)
    } else if (presetKey === "lbo") {
      const lastIdx = state.workbook.sheets.length - 1;
      sIdx = lastIdx;
      const s = state.workbook.sheets[lastIdx];
      r = Math.min(2, s.rows - 1);
      c = Math.min(2, s.cols - 1);
      // Try to find a cross-sheet formula cell on the Returns sheet
      const found = findShowcaseFormulaCell(lastIdx);
      if (found) { r = found.row; c = found.col; }
    } else if (presetKey === "volsurface") {
      sIdx = 0; r = 4; c = 3;
    } else if (presetKey === "dcf") {
      sIdx = 0; r = 3; c = 3;
    } else if (presetKey === "portfolio") {
      sIdx = 0; r = 1; c = 6;
    }

    const targetSheet = state.workbook.sheets[sIdx] || state.workbook.sheets[0];
    r = Math.max(0, Math.min(targetSheet.rows - 1, r));
    c = Math.max(0, Math.min(targetSheet.cols - 1, c));
    state.activeSheetIndex = sIdx;
    state.selected = { sheetIndex: sIdx, row: r, col: c };
    state.selectionAnchor = { sheetIndex: sIdx, row: r, col: c };
    state.selectionRange = { sheetIndex: sIdx, r1: r, c1: c, r2: r, c2: c };

    recalcAndSync();
    triggerRippleSafe();
  }

  function findShowcaseFormulaCell(sheetIdx) {
    const sheet = state.workbook?.sheets?.[sheetIdx];
    if (!sheet) return null;
    // Prefer a cross-sheet formula (contains "!")
    for (let r = 1; r < sheet.rows; r++) {
      for (let c = 1; c < sheet.cols; c++) {
        const raw = String(sheet.cells[r][c].raw || "");
        if (raw.startsWith("=") && raw.includes("!")) {
          return { row: r, col: c };
        }
      }
    }
    // Otherwise any formula
    for (let r = 1; r < sheet.rows; r++) {
      for (let c = 1; c < sheet.cols; c++) {
        const raw = String(sheet.cells[r][c].raw || "");
        if (raw.startsWith("=")) return { row: r, col: c };
      }
    }
    return null;
  }

  function setViewMode(mode, skipAutoSelect) {
    const prevMode = state.viewMode;
    state.viewMode = mode;
    renderer.setViewMode(mode);
    document.querySelectorAll(".mode-btn").forEach((b) => {
      b.classList.toggle("active", b.dataset.mode === mode);
    });
    statusMode.textContent = MODE_NAMES[mode] || mode;

    const showLegend = mode === "stacked" || (mode === "cube" && state.workbook && state.workbook.sheets.length > 1);
    stackLegend.classList.toggle("hidden", !showLegend);
    if (stackLegendTitle) {
      stackLegendTitle.textContent = mode === "cube" ? "3D Data Cube Layers" : "3D Workbook Stack";
    }

    // Highlight a cross-sheet formula cell when switching to stacked or cube mode on multi-sheet workbooks
    if (!skipAutoSelect && (mode === "stacked" || mode === "cube") && state.workbook && state.workbook.sheets.length >= 2) {
      const curEval = state.evaluated?.[state.selected.sheetIndex]?.[state.selected.row]?.[state.selected.col];
      const hasCrossSheet = (curEval?.precedents || []).some((p) => p.sheetIndex !== state.selected.sheetIndex);
      if (!hasCrossSheet) {
        const topIdx = state.workbook.sheets.length - 1;
        const hit = findShowcaseFormulaCell(topIdx);
        if (hit) {
          selectCell(topIdx, hit.row, hit.col);
        }
      }
    }

    if (!skipAutoSelect && mode !== prevMode && mode !== "flat") {
      triggerRippleSafe();
    }
  }

  // Selection Management
  function selectCell(sheetIndex, row, col) {
    const sheet = state.workbook.sheets[sheetIndex];
    if (!sheet) return;
    const r = Math.max(0, Math.min(sheet.rows - 1, row));
    const c = Math.max(0, Math.min(sheet.cols - 1, col));
    state.activeSheetIndex = sheetIndex;
    state.selected = { sheetIndex, row: r, col: c };
    state.selectionAnchor = { sheetIndex, row: r, col: c };
    state.selectionRange = { sheetIndex, r1: r, c1: c, r2: r, c2: c };
    closeInlineEditor(false);
    hideContextMenu();
    recalcAndSync();
  }

  function extendSelectionTo(sheetIndex, row, col) {
    const sheet = state.workbook.sheets[sheetIndex];
    if (!sheet) return;
    if (state.selectionAnchor.sheetIndex !== sheetIndex) {
      selectCell(sheetIndex, row, col);
      return;
    }
    const r = Math.max(0, Math.min(sheet.rows - 1, row));
    const c = Math.max(0, Math.min(sheet.cols - 1, col));
    const a = state.selectionAnchor;
    state.activeSheetIndex = sheetIndex;
    state.selected = { sheetIndex, row: r, col: c };
    state.selectionRange = {
      sheetIndex,
      r1: Math.min(a.row, r),
      c1: Math.min(a.col, c),
      r2: Math.max(a.row, r),
      c2: Math.max(a.col, c)
    };
    closeInlineEditor(false);
    hideContextMenu();
    renderer.setData(state.workbook, state.evaluated, state.activeSheetIndex, state.selected);
    syncRangeToRenderer();
    update2DGridSelectionClasses();
    syncFormulaBar();
    updateInspector();
    updateStatusBar();
  }

  function commitCellEdit(sheetIndex, row, col, newRaw) {
    const cell = state.workbook.sheets[sheetIndex]?.cells?.[row]?.[col];
    if (!cell) return;
    const cleaned = String(newRaw);
    if (cell.raw === cleaned) return;
    pushUndo();
    cell.raw = cleaned;
    resetWhatIfTracking();
    recalcAndSync();
  }

  function clearSelectedRange() {
    const rg = state.selectionRange;
    const sheet = state.workbook.sheets[rg.sheetIndex];
    if (!sheet) return;
    let changed = false;
    for (let r = rg.r1; r <= rg.r2; r++) {
      for (let c = rg.c1; c <= rg.c2; c++) {
        if (sheet.cells[r][c].raw !== "") changed = true;
      }
    }
    if (!changed) return;
    pushUndo();
    for (let r = rg.r1; r <= rg.r2; r++) {
      for (let c = rg.c1; c <= rg.c2; c++) {
        sheet.cells[r][c].raw = "";
      }
    }
    resetWhatIfTracking();
    recalcAndSync();
    const count = (rg.r2 - rg.r1 + 1) * (rg.c2 - rg.c1 + 1);
    showToast(count > 1 ? `Cleared ${count} cells` : "Cell cleared");
  }

  function applyFormatToSelection(fmt) {
    const rg = state.selectionRange;
    const sheet = state.workbook.sheets[rg.sheetIndex];
    if (!sheet) return;
    let allSame = true;
    for (let r = rg.r1; r <= rg.r2; r++) {
      for (let c = rg.c1; c <= rg.c2; c++) {
        if (sheet.cells[r][c].fmt !== fmt) {
          allSame = false;
          break;
        }
      }
    }
    const targetFmt = allSame ? "auto" : fmt;
    pushUndo();
    for (let r = rg.r1; r <= rg.r2; r++) {
      for (let c = rg.c1; c <= rg.c2; c++) {
        sheet.cells[r][c].fmt = targetFmt;
      }
    }
    recalcAndSync();
  }

  function applyFillToSelection(fillColor) {
    const rg = state.selectionRange;
    const sheet = state.workbook.sheets[rg.sheetIndex];
    if (!sheet) return;
    pushUndo();
    for (let r = rg.r1; r <= rg.r2; r++) {
      for (let c = rg.c1; c <= rg.c2; c++) {
        sheet.cells[r][c].bg = fillColor || "";
      }
    }
    recalcAndSync();
    showToast(fillColor ? "Applied cell highlight" : "Cleared fill color");
  }

  function addRowToActiveSheet() {
    const sheet = state.workbook.sheets[state.activeSheetIndex];
    if (!sheet) return;
    if (sheet.rows >= 24) {
      showToast("Maximum 24 rows reached for smooth 3D view");
      return;
    }
    pushUndo();
    const defaultFmt = sheet.cells[Math.max(0, sheet.rows - 1)]?.[1]?.fmt || "auto";
    const newRow = Array.from({ length: sheet.cols }, (_, c) => ({
      raw: c === 0 ? `Row ${sheet.rows}` : "",
      fmt: c === 0 ? "auto" : defaultFmt
    }));
    sheet.cells.push(newRow);
    sheet.rows += 1;
    selectCell(state.activeSheetIndex, sheet.rows - 1, Math.min(1, sheet.cols - 1));
    showToast(`Added row ${sheet.rows}`);
  }

  function addColToActiveSheet() {
    const sheet = state.workbook.sheets[state.activeSheetIndex];
    if (!sheet) return;
    if (sheet.cols >= 16) {
      showToast("Maximum 16 columns reached for smooth 3D view");
      return;
    }
    pushUndo();
    const colLetter = ExcelEngine.colToLetter(sheet.cols);
    const defaultFmt = sheet.cells[1]?.[Math.max(0, sheet.cols - 1)]?.fmt || "auto";
    for (let r = 0; r < sheet.rows; r++) {
      sheet.cells[r].push({
        raw: r === 0 ? `Col ${colLetter}` : "",
        fmt: r === 0 ? "auto" : defaultFmt
      });
    }
    sheet.cols += 1;
    selectCell(state.activeSheetIndex, Math.min(1, sheet.rows - 1), sheet.cols - 1);
    showToast(`Added column ${colLetter}`);
  }

  // Copy, Cut & Paste (TSV compatible with Microsoft Excel & Google Sheets + relative ref shifting)
  function copySelection(isCut) {
    const rg = state.selectionRange;
    const sheet = state.workbook.sheets[rg.sheetIndex];
    if (!sheet) return;
    const lines = [];
    const matrix = [];
    for (let r = rg.r1; r <= rg.r2; r++) {
      const rowVals = [];
      const rowMeta = [];
      for (let c = rg.c1; c <= rg.c2; c++) {
        const cell = sheet.cells[r][c];
        rowVals.push(String(cell.raw ?? ""));
        rowMeta.push({
          raw: String(cell.raw ?? ""),
          fmt: cell.fmt,
          decimals: cell.decimals,
          bold: Boolean(cell.bold),
          bg: cell.bg || ""
        });
      }
      lines.push(rowVals.join("\t"));
      matrix.push(rowMeta);
    }
    const tsv = lines.join("\n");
    state.clipboardText = tsv;
    state.clipboardMatrix = matrix;
    state.clipboardSource = {
      sheetIndex: rg.sheetIndex,
      r1: rg.r1,
      c1: rg.c1,
      r2: rg.r2,
      c2: rg.c2,
      mode: isCut ? "cut" : "copy"
    };

    if (navigator.clipboard && typeof navigator.clipboard.writeText === "function") {
      navigator.clipboard.writeText(tsv).catch(() => {});
    }

    render2DGrid();
    const rows = rg.r2 - rg.r1 + 1;
    const cols = rg.c2 - rg.c1 + 1;
    const verb = isCut ? "Cut" : "Copied";
    showToast(rows * cols > 1 ? `${verb} ${rows}×${cols} cells` : `${verb} cell`);
  }

  function cutSelection() {
    copySelection(true);
  }

  function clearClipboardAnts() {
    if (!state.clipboardSource) return;
    state.clipboardSource = null;
    render2DGrid();
  }

  function pasteTextAtSelection(rawText) {
    const text = String(rawText || "").replace(/\r\n/g, "\n").replace(/\r/g, "\n").replace(/\n$/, "");
    if (!text) return;

    const parsedRows = text.split("\n").map((line) => line.split("\t"));
    if (!parsedRows.length) return;

    const sIdx = state.activeSheetIndex;
    const sheet = state.workbook.sheets[sIdx];
    const startR = state.selectionRange.r1;
    const startC = state.selectionRange.c1;

    const useMeta = text === state.clipboardText && Array.isArray(state.clipboardMatrix);
    const src = useMeta ? state.clipboardSource : null;
    const dRow = src ? startR - src.r1 : 0;
    const dCol = src ? startC - src.c1 : 0;

    const neededRows = Math.min(24, startR + parsedRows.length);
    const maxLineCols = Math.max(...parsedRows.map((r) => r.length));
    const neededCols = Math.min(16, startC + maxLineCols);

    pushUndo();

    // Auto-expand sheet if pasted Excel/Sheets block is larger
    while (sheet.rows < neededRows) {
      sheet.cells.push(Array.from({ length: sheet.cols }, () => ({ raw: "", fmt: "auto" })));
      sheet.rows++;
    }
    while (sheet.cols < neededCols) {
      for (let r = 0; r < sheet.rows; r++) {
        sheet.cells[r].push({ raw: "", fmt: "auto" });
      }
      sheet.cols++;
    }

    const writtenKeys = new Set();
    let pastedRows = 0;
    let pastedCols = 0;
    for (let dr = 0; dr < parsedRows.length; dr++) {
      const tr = startR + dr;
      if (tr >= sheet.rows) break;
      pastedRows = dr + 1;
      for (let dc = 0; dc < parsedRows[dr].length; dc++) {
        const tc = startC + dc;
        if (tc >= sheet.cols) break;
        pastedCols = Math.max(pastedCols, dc + 1);
        const dest = sheet.cells[tr][tc];
        const rawVal = parsedRows[dr][dc].trim();
        if (useMeta && src && src.mode === "copy") {
          dest.raw = shiftRefsSafe(rawVal, dRow, dCol);
        } else {
          dest.raw = rawVal;
        }
        if (useMeta && state.clipboardMatrix[dr]?.[dc]) {
          const meta = state.clipboardMatrix[dr][dc];
          dest.fmt = meta.fmt;
          if (meta.decimals !== undefined) dest.decimals = meta.decimals;
          else delete dest.decimals;
          dest.bold = Boolean(meta.bold);
          dest.bg = meta.bg || "";
        }
        writtenKeys.add(`${sIdx}:${tr}:${tc}`);
      }
    }

    // If cutting, clear original source cells that were not overwritten
    if (src && src.mode === "cut") {
      const srcSheet = state.workbook.sheets[src.sheetIndex];
      if (srcSheet) {
        for (let r = src.r1; r <= src.r2 && r < srcSheet.rows; r++) {
          for (let c = src.c1; c <= src.c2 && c < srcSheet.cols; c++) {
            if (!writtenKeys.has(`${src.sheetIndex}:${r}:${c}`)) {
              srcSheet.cells[r][c].raw = "";
              srcSheet.cells[r][c].bg = "";
              srcSheet.cells[r][c].bold = false;
            }
          }
        }
      }
      state.clipboardSource = null;
    }

    const endR = Math.min(sheet.rows - 1, startR + Math.max(0, pastedRows - 1));
    const endC = Math.min(sheet.cols - 1, startC + Math.max(0, pastedCols - 1));
    state.selected = { sheetIndex: sIdx, row: startR, col: startC };
    state.selectionAnchor = { sheetIndex: sIdx, row: startR, col: startC };
    state.selectionRange = { sheetIndex: sIdx, r1: startR, c1: startC, r2: endR, c2: endC };

    resetWhatIfTracking();
    recalcAndSync();
    if (pastedRows * pastedCols > 1) triggerRippleSafe();
    showToast(pastedRows * pastedCols > 1 ? `Pasted ${pastedRows}×${pastedCols} cells` : "Pasted cell");
  }

  // Windows Excel Financial Modeling Actions (Bold, Decimals, Clear All, Fill Right/Down, AutoSum, Show Formulas)
  function toggleBoldOnSelection() {
    const rg = state.selectionRange;
    const sheet = state.workbook.sheets[rg.sheetIndex];
    if (!sheet) return;
    let allBold = true;
    for (let r = rg.r1; r <= rg.r2; r++) {
      for (let c = rg.c1; c <= rg.c2; c++) {
        if (!sheet.cells[r][c].bold) {
          allBold = false;
          break;
        }
      }
    }
    const nextBold = !allBold;
    pushUndo();
    for (let r = rg.r1; r <= rg.r2; r++) {
      for (let c = rg.c1; c <= rg.c2; c++) {
        sheet.cells[r][c].bold = nextBold;
      }
    }
    recalcAndSync();
    showToast(nextBold ? "Bold on" : "Bold off");
  }

  function adjustDecimals(delta) {
    const rg = state.selectionRange;
    const sheet = state.workbook.sheets[rg.sheetIndex];
    if (!sheet) return;
    pushUndo();
    for (let r = rg.r1; r <= rg.r2; r++) {
      for (let c = rg.c1; c <= rg.c2; c++) {
        const cell = sheet.cells[r][c];
        const defaultDec = cell.fmt === "percent" || cell.fmt === "multiple" ? 1 : cell.fmt === "currency" ? 0 : 2;
        const cur = Number.isInteger(cell.decimals) ? cell.decimals : defaultDec;
        cell.decimals = Math.max(0, Math.min(6, cur + delta));
      }
    }
    recalcAndSync();
    showToast(delta > 0 ? "Increased decimal places" : "Decreased decimal places");
  }

  function clearAllSelectedRange() {
    const rg = state.selectionRange;
    const sheet = state.workbook.sheets[rg.sheetIndex];
    if (!sheet) return;
    pushUndo();
    for (let r = rg.r1; r <= rg.r2; r++) {
      for (let c = rg.c1; c <= rg.c2; c++) {
        sheet.cells[r][c] = { raw: "", fmt: "auto", bold: false, bg: "" };
      }
    }
    resetWhatIfTracking();
    recalcAndSync();
    showToast("Cleared cell contents & formatting");
  }

  function fillRight() {
    const rg = state.selectionRange;
    const sheet = state.workbook.sheets[rg.sheetIndex];
    if (!sheet) return;
    const isSingleCol = rg.c1 === rg.c2;
    if (isSingleCol && rg.c1 === 0) {
      showToast("No column to the left to fill from");
      return;
    }
    pushUndo();
    for (let r = rg.r1; r <= rg.r2; r++) {
      const srcCol = isSingleCol ? rg.c1 - 1 : rg.c1;
      const srcCell = sheet.cells[r][srcCol];
      const targetStart = isSingleCol ? rg.c1 : rg.c1 + 1;
      for (let c = targetStart; c <= rg.c2; c++) {
        const dest = sheet.cells[r][c];
        dest.raw = shiftRefsSafe(String(srcCell.raw ?? ""), 0, c - srcCol);
        dest.fmt = srcCell.fmt;
        if (srcCell.decimals !== undefined) dest.decimals = srcCell.decimals;
        else delete dest.decimals;
        dest.bold = Boolean(srcCell.bold);
        dest.bg = srcCell.bg || "";
      }
    }
    resetWhatIfTracking();
    recalcAndSync();
    showToast("Filled right (Ctrl+R)");
  }

  function fillDown() {
    const rg = state.selectionRange;
    const sheet = state.workbook.sheets[rg.sheetIndex];
    if (!sheet) return;
    const isSingleRow = rg.r1 === rg.r2;
    if (isSingleRow && rg.r1 === 0) {
      showToast("No row above to fill from");
      return;
    }
    pushUndo();
    for (let c = rg.c1; c <= rg.c2; c++) {
      const srcRow = isSingleRow ? rg.r1 - 1 : rg.r1;
      const srcCell = sheet.cells[srcRow][c];
      const targetStart = isSingleRow ? rg.r1 : rg.r1 + 1;
      for (let r = targetStart; r <= rg.r2; r++) {
        const dest = sheet.cells[r][c];
        dest.raw = shiftRefsSafe(String(srcCell.raw ?? ""), r - srcRow, 0);
        dest.fmt = srcCell.fmt;
        if (srcCell.decimals !== undefined) dest.decimals = srcCell.decimals;
        else delete dest.decimals;
        dest.bold = Boolean(srcCell.bold);
        dest.bg = srcCell.bg || "";
      }
    }
    resetWhatIfTracking();
    recalcAndSync();
    showToast("Filled down (Ctrl+D)");
  }

  function autoSum() {
    const { sheetIndex, row, col } = state.selected;
    const evalSheet = state.evaluated[sheetIndex];
    if (!evalSheet) return;

    // 1) Look for contiguous numeric cells directly above
    let topR = row - 1;
    while (topR >= 0 && evalSheet[topR][col].numericValue !== null) topR--;
    topR++;
    if (topR <= row - 1) {
      const formula = `=SUM(${ExcelEngine.cellAddress(topR, col)}:${ExcelEngine.cellAddress(row - 1, col)})`;
      commitCellEdit(sheetIndex, row, col, formula);
      showToast(`AutoSum: ${formula}`);
      return;
    }

    // 2) Otherwise look for contiguous numeric cells directly to the left
    let leftC = col - 1;
    while (leftC >= 0 && evalSheet[row][leftC].numericValue !== null) leftC--;
    leftC++;
    if (leftC <= col - 1) {
      const formula = `=SUM(${ExcelEngine.cellAddress(row, leftC)}:${ExcelEngine.cellAddress(row, col - 1)})`;
      commitCellEdit(sheetIndex, row, col, formula);
      showToast(`AutoSum: ${formula}`);
      return;
    }

    // 3) Fallback: open formula bar with =SUM(
    insertQuickFormula("SUM");
  }

  function toggleShowFormulas() {
    state.showFormulas = !state.showFormulas;
    if (btnShowFormulas) btnShowFormulas.classList.toggle("active", state.showFormulas);
    if (statusFormulasBadge) statusFormulasBadge.classList.toggle("hidden", !state.showFormulas);
    render2DGrid();
    showToast(state.showFormulas ? "Showing raw formulas (Ctrl+`)" : "Showing calculated values");
  }

  // Exact Excel Navigation Helpers (Ctrl+Arrows, Ctrl+Home/End, Ctrl+Space, Shift+Space, Ctrl+A, Sheet Switch)
  function isCellFilled(sheet, r, c) {
    return String(sheet.cells[r]?.[c]?.raw ?? "").trim() !== "";
  }

  function jumpToDataEdge(dr, dc, extend) {
    const { sheetIndex, row, col } = state.selected;
    const sheet = state.workbook.sheets[sheetIndex];
    if (!sheet) return;
    const inBounds = (r, c) => r >= 0 && r < sheet.rows && c >= 0 && c < sheet.cols;

    let nr = row + dr;
    let nc = col + dc;
    if (!inBounds(nr, nc)) return;

    const curFilled = isCellFilled(sheet, row, col);
    const nextFilled = isCellFilled(sheet, nr, nc);

    if (curFilled && nextFilled) {
      while (inBounds(nr + dr, nc + dc) && isCellFilled(sheet, nr + dr, nc + dc)) {
        nr += dr;
        nc += dc;
      }
    } else {
      while (inBounds(nr, nc) && !isCellFilled(sheet, nr, nc)) {
        if (!inBounds(nr + dr, nc + dc)) break;
        nr += dr;
        nc += dc;
      }
    }

    if (extend) extendSelectionTo(sheetIndex, nr, nc);
    else selectCell(sheetIndex, nr, nc);
  }

  function findLastUsedCell(sheet) {
    let maxR = 0;
    let maxC = 0;
    for (let r = 0; r < sheet.rows; r++) {
      for (let c = 0; c < sheet.cols; c++) {
        if (isCellFilled(sheet, r, c)) {
          if (r > maxR) maxR = r;
          if (c > maxC) maxC = c;
        }
      }
    }
    return { row: maxR, col: maxC };
  }

  function setCustomRange(sheetIndex, r1, c1, r2, c2) {
    const sheet = state.workbook.sheets[sheetIndex];
    if (!sheet) return;
    const nr1 = Math.max(0, Math.min(sheet.rows - 1, Math.min(r1, r2)));
    const nr2 = Math.max(0, Math.min(sheet.rows - 1, Math.max(r1, r2)));
    const nc1 = Math.max(0, Math.min(sheet.cols - 1, Math.min(c1, c2)));
    const nc2 = Math.max(0, Math.min(sheet.cols - 1, Math.max(c1, c2)));
    state.activeSheetIndex = sheetIndex;
    state.selectionAnchor = { sheetIndex, row: nr1, col: nc1 };
    state.selected = { sheetIndex, row: state.selected.row, col: state.selected.col };
    state.selectionRange = { sheetIndex, r1: nr1, c1: nc1, r2: nr2, c2: nc2 };
    renderer.setData(state.workbook, state.evaluated, state.activeSheetIndex, state.selected);
    syncRangeToRenderer();
    update2DGridSelectionClasses();
    syncFormulaBar();
    updateStatusBar();
  }

  function selectWholeColumn() {
    const rg = state.selectionRange;
    const sheet = state.workbook.sheets[rg.sheetIndex];
    if (!sheet) return;
    setCustomRange(rg.sheetIndex, 0, rg.c1, sheet.rows - 1, rg.c2);
  }

  function selectWholeRow() {
    const rg = state.selectionRange;
    const sheet = state.workbook.sheets[rg.sheetIndex];
    if (!sheet) return;
    setCustomRange(rg.sheetIndex, rg.r1, 0, rg.r2, sheet.cols - 1);
  }

  function selectSmartAll() {
    const sIdx = state.activeSheetIndex;
    const sheet = state.workbook.sheets[sIdx];
    if (!sheet) return;
    const { row, col } = state.selected;
    const rg = state.selectionRange;

    if (isCellFilled(sheet, row, col)) {
      // Find contiguous filled block bounding box
      let r1 = row, r2 = row, c1 = col, c2 = col;
      let expanded = true;
      while (expanded) {
        expanded = false;
        if (r1 > 0) {
          for (let c = c1; c <= c2; c++) if (isCellFilled(sheet, r1 - 1, c)) { r1--; expanded = true; break; }
        }
        if (r2 < sheet.rows - 1) {
          for (let c = c1; c <= c2; c++) if (isCellFilled(sheet, r2 + 1, c)) { r2++; expanded = true; break; }
        }
        if (c1 > 0) {
          for (let r = r1; r <= r2; r++) if (isCellFilled(sheet, r, c1 - 1)) { c1--; expanded = true; break; }
        }
        if (c2 < sheet.cols - 1) {
          for (let r = r1; r <= r2; r++) if (isCellFilled(sheet, r, c2 + 1)) { c2++; expanded = true; break; }
        }
      }
      const alreadyBlock = rg.r1 === r1 && rg.r2 === r2 && rg.c1 === c1 && rg.c2 === c2;
      if (!alreadyBlock) {
        setCustomRange(sIdx, r1, c1, r2, c2);
        return;
      }
    }
    setCustomRange(sIdx, 0, 0, sheet.rows - 1, sheet.cols - 1);
  }

  function switchSheetRelative(delta) {
    const n = state.workbook.sheets.length;
    if (n <= 1) return;
    const nextIdx = (state.activeSheetIndex + delta + n) % n;
    const sheet = state.workbook.sheets[nextIdx];
    selectCell(nextIdx, Math.min(state.selected.row, sheet.rows - 1), Math.min(state.selected.col, sheet.cols - 1));
    showToast(`Sheet: ${sheet.name}`);
  }

  // Formula Auditing Jump-Back (Ctrl+[ / Ctrl+] / F5 Go To)
  function formatFullCellRef(pos) {
    const sheet = state.workbook.sheets[pos.sheetIndex];
    if (!sheet) return "A1";
    const addr = ExcelEngine.cellAddress(pos.row, pos.col);
    if (state.workbook.sheets.length <= 1) return addr;
    const sName = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheet.name)
      ? sheet.name
      : `'${sheet.name.replace(/'/g, "''")}'`;
    return `${sName}!${addr}`;
  }

  function pushJumpBack(pos) {
    state.jumpBackStack.push({ sheetIndex: pos.sheetIndex, row: pos.row, col: pos.col });
    if (state.jumpBackStack.length > 20) state.jumpBackStack.shift();
  }

  function setLinksVisible(visible) {
    renderer.showLinks = visible;
    btnFormulaLinks.classList.toggle("active", visible);
    if (btnAuditLinks) btnAuditLinks.classList.toggle("active", visible);
  }

  function jumpToAuditCell(kind) {
    const { sheetIndex, row, col } = state.selected;
    const res = state.evaluated[sheetIndex]?.[row]?.[col];
    const list = kind === "precedent" ? (res?.precedents || []) : (res?.dependents || []);
    if (!list.length) {
      showToast(kind === "precedent" ? "No direct precedents for this cell" : "No downstream dependents for this cell");
      return;
    }
    pushJumpBack(state.selected);
    setLinksVisible(true);
    const target = list[0];
    selectCell(target.sheetIndex, target.row, target.col);
    if (typeof renderer.focusSelected === "function") renderer.focusSelected();
    showToast(`Jumped to ${kind} ${formatFullCellRef(target)} (F5 → Enter to return)`);
  }

  function parseCellRefString(inputStr) {
    const raw = String(inputStr || "").trim();
    if (!raw) return null;
    let targetSheetIdx = state.activeSheetIndex;
    let cellPart = raw;
    const bangIdx = raw.lastIndexOf("!");
    if (bangIdx !== -1) {
      const sheetPart = raw.slice(0, bangIdx).trim().replace(/^'|'$/g, "").replace(/''/g, "'").toLowerCase();
      targetSheetIdx = state.workbook.sheets.findIndex((s) => s.name.toLowerCase() === sheetPart);
      if (targetSheetIdx === -1) return null;
      cellPart = raw.slice(bangIdx + 1).trim();
    }
    const m = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(cellPart);
    if (!m) return null;
    const col = ExcelEngine.letterToCol(m[1]);
    const row = parseInt(m[2], 10) - 1;
    const sheet = state.workbook.sheets[targetSheetIdx];
    if (!sheet || row < 0 || col < 0 || row >= sheet.rows || col >= sheet.cols) return null;
    return { sheetIndex: targetSheetIdx, row, col };
  }

  function openGoToModal() {
    if (!goToModal) return;
    hideContextMenu();
    exitKeyTips();
    const last = state.jumpBackStack.length
      ? state.jumpBackStack[state.jumpBackStack.length - 1]
      : state.selected;
    goToInput.value = formatFullCellRef(last);

    if (goToHistory) {
      const recent = [...state.jumpBackStack].reverse().slice(0, 6);
      goToHistory.innerHTML = recent.length
        ? `<span class="inspector-links-label">Jump-back history:</span>` +
          recent
            .map((p) => {
              const ref = formatFullCellRef(p);
              return `<button type="button" class="inspector-pill prec-pill" data-goto-ref="${escapeHtml(ref)}">${escapeHtml(ref)}</button>`;
            })
            .join("")
        : "";
    }

    goToModal.classList.remove("hidden");
    goToInput.focus();
    goToInput.select();
  }

  function closeGoToModal() {
    if (goToModal) goToModal.classList.add("hidden");
  }

  function executeGoTo(refText) {
    const parsed = parseCellRefString(refText);
    if (!parsed) {
      showToast(`Invalid cell reference: "${refText}"`);
      return;
    }
    const top = state.jumpBackStack[state.jumpBackStack.length - 1];
    if (top && top.sheetIndex === parsed.sheetIndex && top.row === parsed.row && top.col === parsed.col) {
      state.jumpBackStack.pop();
    } else {
      pushJumpBack(state.selected);
    }
    closeGoToModal();
    selectCell(parsed.sheetIndex, parsed.row, parsed.col);
    if (typeof renderer.focusSelected === "function") renderer.focusSelected();
    showToast(`Went to ${formatFullCellRef(parsed)}`);
  }

  function openShortcutsModal() {
    if (!shortcutsModal) return;
    hideContextMenu();
    exitKeyTips();
    shortcutsModal.classList.remove("hidden");
  }

  function closeShortcutsModal() {
    if (shortcutsModal) shortcutsModal.classList.add("hidden");
  }

  // Authentic Windows Alt KeyTips Engine
  function updateKeyTipUI() {
    if (!appShell || !keytipPrompt) return;
    if (!state.keytip.active) {
      appShell.classList.remove("keytips-active");
      appShell.removeAttribute("data-kt-stage");
      keytipPrompt.classList.add("hidden");
      return;
    }

    const seq = state.keytip.seq;
    appShell.classList.add("keytips-active");
    appShell.setAttribute("data-kt-stage", seq || "root");

    const prompts = {
      "": "Alt KeyTips: H Home · 3 3D View · M Formulas · A Data · I Insert · Esc cancel",
      H: "Alt→H: P Percent · K Comma · 0 +Dec · 9 -Dec · B Bold · E→A Clear All",
      HE: "Alt→H→E: Press A to Clear All",
      M: "Alt→M: P Trace Precedents · D Trace Dependents · A→A Hide Links",
      MA: "Alt→M→A: Press A to Hide Formula Links",
      I: "Alt→I: R Insert Row · C Insert Column"
    };
    keytipPrompt.textContent = prompts[seq] || `Alt→${seq}`;
    keytipPrompt.classList.remove("hidden");
  }

  function enterKeyTips() {
    state.keytip.active = true;
    state.keytip.seq = "";
    updateKeyTipUI();
  }

  function exitKeyTips() {
    if (!state.keytip.active) return;
    state.keytip.active = false;
    state.keytip.seq = "";
    updateKeyTipUI();
  }

  function handleKeyTipKey(rawKey) {
    const k = rawKey.toUpperCase();
    const seq = state.keytip.seq;

    if (seq === "") {
      if (k === "H") { switchRibbonTab("home"); state.keytip.seq = "H"; updateKeyTipUI(); return true; }
      if (k === "3") { switchRibbonTab("view3d"); exitKeyTips(); return true; }
      if (k === "M") { switchRibbonTab("formulas"); state.keytip.seq = "M"; updateKeyTipUI(); return true; }
      if (k === "A") { switchRibbonTab("data"); exitKeyTips(); return true; }
      if (k === "I") { state.keytip.seq = "I"; updateKeyTipUI(); return true; }
      exitKeyTips();
      return false;
    }

    if (seq === "H") {
      if (k === "P") { applyFormatToSelection("percent"); exitKeyTips(); return true; }
      if (k === "K") { applyFormatToSelection("number"); exitKeyTips(); return true; }
      if (k === "0") { adjustDecimals(1); exitKeyTips(); return true; }
      if (k === "9") { adjustDecimals(-1); exitKeyTips(); return true; }
      if (k === "B") { toggleBoldOnSelection(); exitKeyTips(); return true; }
      if (k === "E") { state.keytip.seq = "HE"; updateKeyTipUI(); return true; }
      exitKeyTips();
      return true;
    }

    if (seq === "HE") {
      if (k === "A") { clearAllSelectedRange(); }
      exitKeyTips();
      return true;
    }

    if (seq === "M") {
      if (k === "P") { setLinksVisible(true); jumpToAuditCell("precedent"); exitKeyTips(); return true; }
      if (k === "D") { setLinksVisible(true); jumpToAuditCell("dependent"); exitKeyTips(); return true; }
      if (k === "A") { state.keytip.seq = "MA"; updateKeyTipUI(); return true; }
      exitKeyTips();
      return true;
    }

    if (seq === "MA") {
      if (k === "A") { setLinksVisible(false); showToast("Formula links hidden"); }
      exitKeyTips();
      return true;
    }

    if (seq === "I") {
      if (k === "R") { addRowToActiveSheet(); exitKeyTips(); return true; }
      if (k === "C") { addColToActiveSheet(); exitKeyTips(); return true; }
      exitKeyTips();
      return true;
    }

    exitKeyTips();
    return false;
  }

  async function triggerPasteButton() {
    if (navigator.clipboard && typeof navigator.clipboard.readText === "function") {
      try {
        const clip = await navigator.clipboard.readText();
        if (clip) {
          pasteTextAtSelection(clip);
          return;
        }
      } catch (_) {
        // Fallback to internal clipboard if browser blocks clipboard permission
      }
    }
    if (state.clipboardText) {
      pasteTextAtSelection(state.clipboardText);
    } else {
      showToast("Press Ctrl+V to paste from Excel or Sheets");
    }
  }

  // Formula Bar & Autocomplete
  function syncFormulaBar() {
    const { sheetIndex, row, col } = state.selected;
    const sheet = state.workbook.sheets[sheetIndex];
    const cell = sheet.cells[row][col];
    const evalRes = state.evaluated[sheetIndex][row][col];
    const rangeAddr = getRangeAddress(state.selectionRange);

    nameBox.textContent =
      state.workbook.sheets.length > 1 ? `${sheet.name}!${rangeAddr}` : rangeAddr;
    if (document.activeElement !== formulaInput) {
      formulaInput.value = cell.raw;
    }

    if (evalRes.isFormula) {
      const formatted = formatValueSafe(evalRes, cell.fmt, cell.decimals);
      formulaHint.textContent = `= ${formatted}`;
    } else {
      formulaHint.textContent = "";
    }

    document.querySelectorAll(".fmt-btn[data-fmt]").forEach((b) => {
      b.classList.toggle("active", cell.fmt === b.dataset.fmt);
    });
    if (btnBold) {
      btnBold.classList.toggle("active", Boolean(cell.bold));
    }
  }

  function hideAutocomplete() {
    state.acItems = [];
    state.acIndex = 0;
    formulaAutocomplete.classList.add("hidden");
    formulaAutocomplete.innerHTML = "";
  }

  function updateFormulaAutocomplete() {
    const val = formulaInput.value;
    if (!val.startsWith("=")) {
      hideAutocomplete();
      return;
    }

    const caret = formulaInput.selectionStart ?? val.length;
    const beforeCaret = val.slice(0, caret);
    const match = /(?:^|[=+\-*/^,(;\s])([A-Za-z_]*)$/.exec(beforeCaret);
    if (!match) {
      hideAutocomplete();
      return;
    }

    const token = match[1].toUpperCase();
    const tokenStart = caret - match[1].length;
    const catalog = getFormulaCatalog();

    let matches;
    if (token === "" && beforeCaret.trim() === "=") {
      const priority = ["SUM", "AVERAGE", "NPV", "IRR", "IF", "PMT", "VLOOKUP", "IFERROR"];
      matches = priority
        .map((n) => catalog.find((item) => item.name === n))
        .filter(Boolean);
    } else if (token.length > 0) {
      const starts = catalog.filter((item) => item.name.startsWith(token));
      const includes = catalog.filter(
        (item) => !item.name.startsWith(token) && item.name.includes(token)
      );
      matches = [...starts, ...includes].slice(0, 8);
    } else {
      hideAutocomplete();
      return;
    }

    if (!matches.length) {
      hideAutocomplete();
      return;
    }

    state.acItems = matches;
    state.acIndex = Math.min(state.acIndex, matches.length - 1);
    state.acTokenStart = tokenStart;
    state.acTokenEnd = caret;

    renderAutocompleteList();
  }

  function renderAutocompleteList() {
    formulaAutocomplete.innerHTML = state.acItems
      .map(
        (item, idx) => `
        <div class="ac-item ${idx === state.acIndex ? "active" : ""}" data-ac-idx="${idx}" role="option">
          <div class="ac-head">
            <span class="ac-name">=${escapeHtml(item.name)}</span>
            <span class="ac-syntax">${escapeHtml(item.syntax)}</span>
          </div>
          <div class="ac-desc">${escapeHtml(item.desc)}</div>
        </div>
      `
      )
      .join("");
    formulaAutocomplete.classList.remove("hidden");
  }

  function applyAutocompleteItem(idx) {
    const item = state.acItems[idx];
    if (!item) return;
    const val = formulaInput.value;
    const prefix = val.slice(0, state.acTokenStart);
    const suffix = val.slice(state.acTokenEnd);
    const insertion = `${item.name}(`;
    formulaInput.value = `${prefix}${insertion}${suffix}`;
    const newPos = prefix.length + insertion.length;
    formulaInput.focus();
    formulaInput.setSelectionRange(newPos, newPos);
    formulaHint.textContent = item.syntax;
    hideAutocomplete();
  }

  formulaAutocomplete.addEventListener("mousedown", (e) => {
    const itemEl = e.target.closest(".ac-item");
    if (!itemEl) return;
    e.preventDefault(); // Keep focus in formulaInput
    const idx = parseInt(itemEl.dataset.acIdx, 10);
    applyAutocompleteItem(idx);
  });

  function insertQuickFormula(fnName) {
    const rg = state.selectionRange;
    const multi = isMultiCellRange();
    let starter = `=${fnName}(`;
    if (multi && (fnName === "SUM" || fnName === "AVERAGE" || fnName === "IRR")) {
      // Put formula right below or right of selection if possible, or replace anchor
      starter = `=${fnName}(${getRangeAddress(rg)})`;
    }
    formulaInput.focus();
    formulaInput.value = starter;
    const pos = starter.length;
    formulaInput.setSelectionRange(pos, pos);
    const cat = getFormulaCatalog().find((x) => x.name === fnName);
    if (cat) formulaHint.textContent = cat.syntax;
    hideAutocomplete();
  }

  // Sheet Tabs (Click, Double-Click to Rename, Close Button to Remove)
  function renderSheetTabs() {
    sheetTabs.innerHTML = "";
    const canDelete = state.workbook.sheets.length > 1;

    state.workbook.sheets.forEach((sheet, idx) => {
      const tab = document.createElement("div");
      tab.className = `sheet-tab ${idx === state.activeSheetIndex ? "active" : ""}`;
      tab.title = "Click to switch · Double-click to rename";

      const dot = document.createElement("span");
      dot.className = "sheet-dot";
      dot.style.background = sheet.color;
      tab.appendChild(dot);

      const label = document.createElement("span");
      label.className = "sheet-name-label";
      label.textContent = sheet.name;
      tab.appendChild(label);

      tab.addEventListener("click", (e) => {
        if (e.target.closest(".sheet-close-btn") || e.target.closest(".sheet-rename-input")) return;
        state.activeSheetIndex = idx;
        const r = Math.min(state.selected.row, sheet.rows - 1);
        const c = Math.min(state.selected.col, sheet.cols - 1);
        selectCell(idx, r, c);
      });

      tab.addEventListener("dblclick", (e) => {
        if (e.target.closest(".sheet-close-btn")) return;
        e.stopPropagation();
        startSheetRename(tab, label, idx);
      });

      if (canDelete) {
        const closeBtn = document.createElement("button");
        closeBtn.className = "sheet-close-btn";
        closeBtn.type = "button";
        closeBtn.title = `Remove ${sheet.name}`;
        closeBtn.textContent = "×";
        closeBtn.addEventListener("click", (e) => {
          e.stopPropagation();
          removeSheet(idx);
        });
        tab.appendChild(closeBtn);
      }

      sheetTabs.appendChild(tab);
    });
  }

  function startSheetRename(tabEl, labelEl, sheetIdx) {
    const sheet = state.workbook.sheets[sheetIdx];
    if (!sheet) return;
    const oldName = sheet.name;
    const input = document.createElement("input");
    input.type = "text";
    input.className = "sheet-rename-input";
    input.value = oldName;
    input.maxLength = 24;

    labelEl.replaceWith(input);
    input.focus();
    input.select();

    let finished = false;
    const finish = (save) => {
      if (finished) return;
      finished = true;
      const nextName = input.value.trim();
      if (save && nextName && nextName !== oldName) {
        const duplicate = state.workbook.sheets.some(
          (s, i) => i !== sheetIdx && s.name.toLowerCase() === nextName.toLowerCase()
        );
        if (duplicate) {
          showToast(`A sheet named "${nextName}" already exists`);
        } else {
          pushUndo();
          renameSheetAndUpdateRefs(sheetIdx, oldName, nextName);
          recalcAndSync();
          showToast(`Renamed sheet to "${nextName}"`);
          return;
        }
      }
      renderSheetTabs();
    };

    input.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        finish(true);
      } else if (e.key === "Escape") {
        e.preventDefault();
        finish(false);
      }
    });
    input.addEventListener("blur", () => finish(true));
  }

  function renameSheetAndUpdateRefs(sheetIdx, oldName, newName) {
    state.workbook.sheets[sheetIdx].name = newName;
    const escapedOldPlain = oldName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const escapedOldQuoted = oldName.replace(/'/g, "''").replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const formattedNew = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(newName)
      ? newName
      : `'${newName.replace(/'/g, "''")}'`;
    const refPattern = new RegExp(`(?:'${escapedOldQuoted}'|\\b${escapedOldPlain})!`, "gi");

    for (const s of state.workbook.sheets) {
      for (let r = 0; r < s.rows; r++) {
        for (let c = 0; c < s.cols; c++) {
          const raw = s.cells[r][c].raw;
          if (typeof raw === "string" && raw.startsWith("=")) {
            s.cells[r][c].raw = raw.replace(refPattern, `${formattedNew}!`);
          }
        }
      }
    }
  }

  function removeSheet(sheetIdx) {
    if (state.workbook.sheets.length <= 1) return;
    const removedName = state.workbook.sheets[sheetIdx].name;
    pushUndo();
    state.workbook.sheets.splice(sheetIdx, 1);
    if (state.activeSheetIndex >= state.workbook.sheets.length) {
      state.activeSheetIndex = state.workbook.sheets.length - 1;
    }
    clampSelectionToWorkbook();
    resetWhatIfTracking();
    recalcAndSync();
    showToast(`Removed "${removedName}" — Undo to restore`);
  }

  function renderStackLegend() {
    stackLegendItems.innerHTML = "";
    for (let i = state.workbook.sheets.length - 1; i >= 0; i--) {
      const s = state.workbook.sheets[i];
      const item = document.createElement("div");
      item.className = `legend-item ${i === state.activeSheetIndex ? "active" : ""}`;
      item.innerHTML = `<span class="legend-dot" style="background:${s.color}"></span><span>Layer ${i + 1}: ${escapeHtml(s.name)}</span>`;
      item.addEventListener("click", () => {
        selectCell(i, Math.min(1, s.rows - 1), Math.min(4, s.cols - 1));
      });
      stackLegendItems.appendChild(item);
    }
  }

  // 2D Side Spreadsheet Grid (with multi-cell drag & Shift+Click + Precedents/Dependents)
  function render2DGrid() {
    const sIdx = state.activeSheetIndex;
    const sheet = state.workbook.sheets[sIdx];
    const evalSheet = state.evaluated[sIdx];
    drawerSheetName.textContent = `2D Grid — ${sheet.name}`;

    const selEval = state.evaluated[state.selected.sheetIndex]?.[state.selected.row]?.[state.selected.col];
    const precSet = new Set(
      (selEval?.precedents || []).map((p) => `${p.sheetIndex}:${p.row}:${p.col}`)
    );
    const depSet = new Set(
      (selEval?.dependents || []).map((d) => `${d.sheetIndex}:${d.row}:${d.col}`)
    );

    const rg = state.selectionRange;
    const multi = isMultiCellRange() && rg.sheetIndex === sIdx;
    const clipSrc = state.clipboardSource && state.clipboardSource.sheetIndex === sIdx ? state.clipboardSource : null;

    const frag = document.createDocumentFragment();
    const thead = document.createElement("thead");
    const hRow = document.createElement("tr");
    const corner = document.createElement("th");
    corner.className = "corner-hdr";
    corner.textContent = "";
    hRow.appendChild(corner);

    for (let c = 0; c < sheet.cols; c++) {
      const th = document.createElement("th");
      th.textContent = ExcelEngine.colToLetter(c);
      hRow.appendChild(th);
    }
    thead.appendChild(hRow);
    frag.appendChild(thead);

    const tbody = document.createElement("tbody");
    for (let r = 0; r < sheet.rows; r++) {
      const tr = document.createElement("tr");
      const rTh = document.createElement("th");
      rTh.className = "row-hdr";
      rTh.textContent = String(r + 1);
      tr.appendChild(rTh);

      for (let c = 0; c < sheet.cols; c++) {
        const td = document.createElement("td");
        td.dataset.r = String(r);
        td.dataset.c = String(c);
        const cell = sheet.cells[r][c];
        const res = evalSheet[r][c];
        const showingRawFormula = state.showFormulas && res.isFormula;
        const display = showingRawFormula
          ? String(cell.raw ?? "")
          : formatValueSafe(res, cell.fmt, cell.decimals);
        td.textContent = display;

        if (cell.bg) {
          td.style.backgroundColor = cell.bg;
        }
        if (cell.bold) {
          td.classList.add("is-bold");
        }
        if (showingRawFormula) {
          td.classList.add("is-showing-formula");
        } else if (res.numericValue !== null) {
          td.classList.add("is-num");
          if (res.numericValue < 0) td.classList.add("is-neg");
        } else if ((r === 0 || c === 0) && display !== "") {
          td.classList.add("is-header-text");
        }

        if (res.isFormula) td.classList.add("is-formula");

        if (multi && r >= rg.r1 && r <= rg.r2 && c >= rg.c1 && c <= rg.c2) {
          td.classList.add("in-range");
          if (r === rg.r1) td.classList.add("range-top");
          if (r === rg.r2) td.classList.add("range-bottom");
          if (c === rg.c1) td.classList.add("range-left");
          if (c === rg.c2) td.classList.add("range-right");
        }

        if (clipSrc && r >= clipSrc.r1 && r <= clipSrc.r2 && c >= clipSrc.c1 && c <= clipSrc.c2) {
          if (r === clipSrc.r1) td.classList.add("copy-top");
          if (r === clipSrc.r2) td.classList.add("copy-bottom");
          if (c === clipSrc.c1) td.classList.add("copy-left");
          if (c === clipSrc.c2) td.classList.add("copy-right");
          if (clipSrc.mode === "cut") td.classList.add("cut-cell");
        }

        if (state.selected.sheetIndex === sIdx && state.selected.row === r && state.selected.col === c) {
          td.classList.add("selected");
        }
        if (precSet.has(`${sIdx}:${r}:${c}`)) {
          td.classList.add("is-precedent");
        } else if (depSet.has(`${sIdx}:${r}:${c}`)) {
          td.classList.add("is-dependent");
        }

        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }
    frag.appendChild(tbody);

    grid2d.innerHTML = "";
    grid2d.appendChild(frag);
  }

  function update2DGridSelectionClasses() {
    const sIdx = state.activeSheetIndex;
    const rg = state.selectionRange;
    const multi = isMultiCellRange() && rg.sheetIndex === sIdx;

    const selEval = state.evaluated[state.selected.sheetIndex]?.[state.selected.row]?.[state.selected.col];
    const precSet = new Set(
      (selEval?.precedents || []).map((p) => `${p.sheetIndex}:${p.row}:${p.col}`)
    );
    const depSet = new Set(
      (selEval?.dependents || []).map((d) => `${d.sheetIndex}:${d.row}:${d.col}`)
    );

    grid2d.querySelectorAll("td[data-r]").forEach((td) => {
      const r = parseInt(td.dataset.r, 10);
      const c = parseInt(td.dataset.c, 10);
      const inRange = multi && r >= rg.r1 && r <= rg.r2 && c >= rg.c1 && c <= rg.c2;
      td.classList.toggle("in-range", inRange);
      td.classList.toggle("range-top", inRange && r === rg.r1);
      td.classList.toggle("range-bottom", inRange && r === rg.r2);
      td.classList.toggle("range-left", inRange && c === rg.c1);
      td.classList.toggle("range-right", inRange && c === rg.c2);
      td.classList.toggle(
        "selected",
        state.selected.sheetIndex === sIdx && state.selected.row === r && state.selected.col === c
      );
      td.classList.toggle("is-precedent", precSet.has(`${sIdx}:${r}:${c}`));
      td.classList.toggle("is-dependent", !precSet.has(`${sIdx}:${r}:${c}`) && depSet.has(`${sIdx}:${r}:${c}`));
    });
  }

  // Delegated 2D Grid Mouse / Drag / Right-Click
  grid2d.addEventListener("mousedown", (e) => {
    const td = e.target.closest("td[data-r]");
    if (!td) return;
    const r = parseInt(td.dataset.r, 10);
    const c = parseInt(td.dataset.c, 10);
    const sIdx = state.activeSheetIndex;

    if (e.button === 2) {
      // Right-click: keep range if already inside it, otherwise select clicked cell
      if (!isCellInRange(sIdx, r, c)) {
        selectCell(sIdx, r, c);
      }
      return;
    }

    if (e.button !== 0) return;

    if (e.shiftKey) {
      e.preventDefault();
      extendSelectionTo(sIdx, r, c);
      return;
    }

    state.isGridDragging = true;
    state.selected = { sheetIndex: sIdx, row: r, col: c };
    state.selectionAnchor = { sheetIndex: sIdx, row: r, col: c };
    state.selectionRange = { sheetIndex: sIdx, r1: r, c1: c, r2: r, c2: c };
    closeInlineEditor(false);
    hideContextMenu();
    renderer.setData(state.workbook, state.evaluated, state.activeSheetIndex, state.selected);
    syncRangeToRenderer();
    update2DGridSelectionClasses();
    syncFormulaBar();
    updateInspector();
    updateStatusBar();
  });

  grid2d.addEventListener("mouseover", (e) => {
    if (!state.isGridDragging) return;
    const td = e.target.closest("td[data-r]");
    if (!td) return;
    const r = parseInt(td.dataset.r, 10);
    const c = parseInt(td.dataset.c, 10);
    extendSelectionTo(state.activeSheetIndex, r, c);
  });

  window.addEventListener("mouseup", () => {
    state.isGridDragging = false;
  });

  grid2d.addEventListener("dblclick", (e) => {
    const td = e.target.closest("td[data-r]");
    if (!td) return;
    const r = parseInt(td.dataset.r, 10);
    const c = parseInt(td.dataset.c, 10);
    selectCell(state.activeSheetIndex, r, c);
    formulaInput.focus();
    formulaInput.select();
  });

  grid2d.addEventListener("contextmenu", (e) => {
    const td = e.target.closest("td[data-r]");
    if (!td) return;
    e.preventDefault();
    const r = parseInt(td.dataset.r, 10);
    const c = parseInt(td.dataset.c, 10);
    if (!isCellInRange(state.activeSheetIndex, r, c)) {
      selectCell(state.activeSheetIndex, r, c);
    }
    openContextMenu(e.clientX, e.clientY);
  });

  // Selected Cell Inspector + Live What-If Sensitivity Scrub Slider + Clickable Jump Pills
  function formatScrubNumber(val, baseVal, fmt) {
    if (fmt === "percent" || (Math.abs(baseVal) > 0 && Math.abs(baseVal) < 1)) {
      return String(Math.round(val * 10000) / 10000);
    }
    if (Number.isInteger(baseVal) && Math.abs(baseVal) >= 10) {
      return String(Math.round(val));
    }
    return String(Math.round(val * 100) / 100);
  }

  function applyWhatIfPercent(pct, fromButton) {
    const { sheetIndex, row, col } = state.selected;
    const cell = state.workbook.sheets[sheetIndex]?.cells?.[row]?.[col];
    if (!cell) return;

    const clamped = Math.max(-50, Math.min(100, Math.round(pct)));
    if (!state.whatIf.undoPushed) {
      pushUndo();
      state.whatIf.undoPushed = true;
    }

    state.whatIf.pct = clamped;
    const base = state.whatIf.baseValue;
    const newVal = base === 0 ? clamped : base * (1 + clamped / 100);
    cell.raw = formatScrubNumber(newVal, base, cell.fmt);

    if (fromButton) {
      // Sync slider value too
      const sliderEl = document.getElementById("whatIfSlider");
      if (sliderEl) sliderEl.value = String(clamped);
    }

    recalcAndSync({ preserveInspector: true });
  }

  function updateInspectorLiveReadout() {
    const { sheetIndex, row, col } = state.selected;
    const sheet = state.workbook.sheets[sheetIndex];
    const cell = sheet.cells[row][col];
    const res = state.evaluated[sheetIndex][row][col];
    const valStr = formatValueSafe(res, cell.fmt, cell.decimals) || "(empty)";

    const valEl = document.getElementById("inspectorValDisplay");
    if (valEl) valEl.textContent = valStr;

    const deltaEl = document.getElementById("whatIfDelta");
    if (deltaEl) {
      const p = state.whatIf.pct;
      const isZeroBase = state.whatIf.baseValue === 0;
      deltaEl.textContent = p === 0 ? "Base" : `${p > 0 ? "+" : ""}${p}${isZeroBase ? "" : "%"}`;
      deltaEl.className = `whatif-delta ${p > 0 ? "pos" : p < 0 ? "neg" : ""}`;
    }
  }

  function buildJumpPillsHtml(list, currentSheetIdx, pillClass) {
    return list
      .slice(0, 10)
      .map((item) => {
        const sObj = state.workbook.sheets[item.sheetIndex];
        if (!sObj) return "";
        const addr = ExcelEngine.cellAddress(item.row, item.col);
        const label = item.sheetIndex !== currentSheetIdx ? `${sObj.name}!${addr}` : addr;
        return `<button type="button" class="inspector-pill ${pillClass}" data-jump-sheet="${item.sheetIndex}" data-jump-row="${item.row}" data-jump-col="${item.col}" title="Click to jump to ${escapeHtml(label)}">${escapeHtml(label)}</button>`;
      })
      .join("");
  }

  function updateInspector() {
    const { sheetIndex, row, col } = state.selected;
    const sheet = state.workbook.sheets[sheetIndex];
    const cell = sheet.cells[row][col];
    const res = state.evaluated[sheetIndex][row][col];
    const addr = ExcelEngine.cellAddress(row, col);
    const valStr = formatValueSafe(res, cell.fmt, cell.decimals) || "(empty)";
    const cellKey = `${sheetIndex}:${row}:${col}`;

    const isNumericInput = !res.isFormula && res.numericValue !== null;
    if (isNumericInput && state.whatIf.cellKey !== cellKey) {
      state.whatIf = {
        cellKey,
        baseValue: res.numericValue,
        pct: 0,
        undoPushed: false,
        isScrubbing: false
      };
    } else if (!isNumericInput) {
      resetWhatIfTracking();
    }

    const typeLabel = res.isFormula ? "Formula" : isNumericInput ? "Input" : cell.raw ? "Label" : "Empty";
    const typeClass = res.isFormula ? "is-fx" : "";

    let html = `
      <div class="inspector-head">
        <div><strong>${escapeHtml(sheet.name)}!${addr}</strong> &nbsp;→&nbsp; <strong id="inspectorValDisplay">${escapeHtml(valStr)}</strong></div>
        <span class="inspector-type-badge ${typeClass}">${typeLabel}</span>
      </div>
    `;

    if (res.isFormula) {
      html += `<div class="inspector-formula">${escapeHtml(cell.raw)}</div>`;
    }

    // Live What-If Sensitivity Scrub Slider for plain numeric inputs
    if (isNumericInput) {
      const p = state.whatIf.pct;
      const isZeroBase = state.whatIf.baseValue === 0;
      const deltaText = p === 0 ? "Base" : `${p > 0 ? "+" : ""}${p}${isZeroBase ? "" : "%"}`;
      const deltaClass = p > 0 ? "pos" : p < 0 ? "neg" : "";
      html += `
        <div class="whatif-box">
          <div class="whatif-header">
            <span class="whatif-label">What-If Sensitivity Scrub</span>
            <span id="whatIfDelta" class="whatif-delta ${deltaClass}">${deltaText}</span>
          </div>
          <input id="whatIfSlider" class="whatif-slider" type="range" min="-50" max="100" step="1" value="${p}" />
          <div class="whatif-actions">
            <span class="whatif-scale-note">-50% to +100%</span>
            <div class="whatif-btn-group">
              <button type="button" class="whatif-btn" data-step="-10">-10%</button>
              <button type="button" class="whatif-btn" data-step="10">+10%</button>
              <button type="button" class="whatif-btn" data-step="reset">Reset</button>
            </div>
          </div>
        </div>
      `;
    }

    const precedents = res.precedents || [];
    const dependents = res.dependents || [];

    if (precedents.length > 0) {
      const pills = buildJumpPillsHtml(precedents, sheetIndex, "prec-pill");
      html += `<div class="inspector-links-row"><span class="inspector-links-label">Inputs:</span>${pills}${precedents.length > 10 ? " …" : ""}</div>`;
    }

    if (dependents.length > 0) {
      const pills = buildJumpPillsHtml(dependents, sheetIndex, "dep-pill");
      html += `<div class="inspector-links-row"><span class="inspector-links-label">Feeds into:</span>${pills}${dependents.length > 10 ? " …" : ""}</div>`;
    }

    if (!res.isFormula && !isNumericInput && dependents.length === 0) {
      html += `<div style="margin-top:4px;">Type any number or formula like <code>=SUM(B2:E2)</code> to watch 3D update live.</div>`;
    }

    inspectorContent.innerHTML = html;

    // Bind live What-If controls
    const sliderEl = document.getElementById("whatIfSlider");
    if (sliderEl) {
      sliderEl.addEventListener("pointerdown", () => {
        state.whatIf.isScrubbing = true;
      });
      sliderEl.addEventListener("input", () => {
        applyWhatIfPercent(parseFloat(sliderEl.value), false);
      });
      sliderEl.addEventListener("change", () => {
        state.whatIf.isScrubbing = false;
      });
    }

    inspectorContent.querySelectorAll(".whatif-btn").forEach((btn) => {
      btn.addEventListener("click", () => {
        const step = btn.dataset.step;
        if (step === "reset") {
          applyWhatIfPercent(0, true);
        } else {
          applyWhatIfPercent(state.whatIf.pct + parseInt(step, 10), true);
        }
      });
    });

    // Bind clickable Precedent & Dependent jump pills
    inspectorContent.querySelectorAll(".inspector-pill[data-jump-sheet]").forEach((pill) => {
      pill.addEventListener("click", () => {
        const js = parseInt(pill.dataset.jumpSheet, 10);
        const jr = parseInt(pill.dataset.jumpRow, 10);
        const jc = parseInt(pill.dataset.jumpCol, 10);
        selectCell(js, jr, jc);
        if (typeof renderer.focusSelected === "function") {
          renderer.focusSelected();
        }
      });
    });
  }

  // Excel Bottom Status Bar (Range stats when multi-cell, sheet stats when single cell)
  function updateStatusBar() {
    const multi = isMultiCellRange();
    const rg = state.selectionRange;
    const sIdx = multi ? rg.sheetIndex : state.activeSheetIndex;
    const evalSheet = state.evaluated[sIdx];
    const sheet = state.workbook.sheets[sIdx];

    const rStart = multi ? rg.r1 : 0;
    const rEnd = multi ? rg.r2 : sheet.rows - 1;
    const cStart = multi ? rg.c1 : 0;
    const cEnd = multi ? rg.c2 : sheet.cols - 1;

    let sum = 0;
    let numCount = 0;
    let nonEmptyCount = 0;
    let minVal = Infinity;
    let maxVal = -Infinity;
    let detectedFmt = null;

    for (let r = rStart; r <= rEnd; r++) {
      for (let c = cStart; c <= cEnd; c++) {
        const res = evalSheet[r][c];
        const cell = sheet.cells[r][c];
        if (res.value !== "" && res.value !== null && res.value !== undefined) {
          nonEmptyCount++;
        }
        const v = res.numericValue;
        if (v !== null) {
          sum += v;
          numCount++;
          if (v < minVal) minVal = v;
          if (v > maxVal) maxVal = v;
          if (!detectedFmt && cell.fmt && cell.fmt !== "auto") detectedFmt = cell.fmt;
        }
      }
    }

    const fmt = detectedFmt || sheet.cells[1]?.[1]?.fmt || "number";
    const prefix = multi ? `${getRangeAddress(rg)}  |  ` : "";

    if (numCount === 0) {
      statusSummary.textContent = `${prefix}Count: ${nonEmptyCount}`;
      return;
    }

    const avg = sum / numCount;
    const avgText = formatValueSafe({ numericValue: avg, value: avg }, fmt);
    const minText = formatValueSafe({ numericValue: minVal, value: minVal }, fmt);
    const maxText = formatValueSafe({ numericValue: maxVal, value: maxVal }, fmt);
    const sumText = formatValueSafe({ numericValue: sum, value: sum }, fmt);

    statusSummary.textContent =
      `${prefix}Count: ${numCount}  |  Avg: ${avgText}  |  Min: ${minText}  |  Max: ${maxText}  |  Sum: ${sumText}`;
  }

  // Right-Click Context Menu
  function openContextMenu(clientX, clientY) {
    if (!contextMenu) return;
    contextMenu.classList.remove("hidden");
    const menuW = contextMenu.offsetWidth || 200;
    const menuH = contextMenu.offsetHeight || 290;
    const x = Math.min(window.innerWidth - menuW - 8, Math.max(8, clientX));
    const y = Math.min(window.innerHeight - menuH - 8, Math.max(8, clientY));
    contextMenu.style.left = `${x}px`;
    contextMenu.style.top = `${y}px`;
  }

  function hideContextMenu() {
    if (contextMenu) contextMenu.classList.add("hidden");
  }

  contextMenu.addEventListener("click", (e) => {
    const btn = e.target.closest(".ctx-item[data-action]");
    if (!btn) return;
    const action = btn.dataset.action;
    hideContextMenu();

    if (action === "copy") copySelection(false);
    else if (action === "cut") cutSelection();
    else if (action === "paste") triggerPasteButton();
    else if (action === "fill-right") fillRight();
    else if (action === "fill-down") fillDown();
    else if (action === "bold") toggleBoldOnSelection();
    else if (action === "fmt-currency") applyFormatToSelection("currency");
    else if (action === "fmt-percent") applyFormatToSelection("percent");
    else if (action === "fmt-number") applyFormatToSelection("number");
    else if (action === "fmt-multiple") applyFormatToSelection("multiple");
    else if (action === "focus-3d") {
      if (typeof renderer.focusSelected === "function") renderer.focusSelected();
    } else if (action === "add-row") addRowToActiveSheet();
    else if (action === "add-col") addColToActiveSheet();
    else if (action === "clear") clearSelectedRange();
  });

  window.addEventListener("mousedown", (e) => {
    if (!e.target.closest("#contextMenu")) hideContextMenu();
    if (!e.target.closest(".theme-picker-wrap") && themeMenu) {
      themeMenu.classList.add("hidden");
      if (btnThemePicker) btnThemePicker.setAttribute("aria-expanded", "false");
    }
    if (state.keytip.active && !e.target.closest(".ribbon-shell")) {
      exitKeyTips();
    }
  });

  // Inline 3D cell editor
  function openInlineEditor(initialChar) {
    const pt = renderer.getSelectedScreenPoint();
    if (!pt) return;
    const { sheetIndex, row, col } = state.selected;
    const cell = state.workbook.sheets[sheetIndex].cells[row][col];

    state.isInlineEditing = true;
    inlineEditor.classList.remove("hidden");
    inlineEditor.style.left = `${Math.max(12, Math.min(viewportWrap.clientWidth - 160, pt.x - 60))}px`;
    inlineEditor.style.top = `${Math.max(12, Math.min(viewportWrap.clientHeight - 48, pt.y - 18))}px`;
    inlineEditor.value = initialChar !== undefined ? initialChar : cell.raw;
    inlineEditor.focus();
    if (initialChar === undefined) inlineEditor.select();
  }

  function closeInlineEditor(save) {
    if (!state.isInlineEditing) return;
    state.isInlineEditing = false;
    const val = inlineEditor.value;
    inlineEditor.classList.add("hidden");
    if (save) {
      const { sheetIndex, row, col } = state.selected;
      commitCellEdit(sheetIndex, row, col, val);
    }
  }

  function handleF4CycleOnInput(inputEl) {
    const val = inputEl.value;
    if (!val.startsWith("=")) return false;
    const pos = inputEl.selectionStart ?? val.length;
    const cycled = cycleRefLockSafe(val, pos);
    if (!cycled) return false;
    inputEl.value = cycled.text;
    inputEl.setSelectionRange(cycled.start, cycled.end);
    return true;
  }

  inlineEditor.addEventListener("keydown", (e) => {
    if (e.key === "F4") {
      e.preventDefault();
      handleF4CycleOnInput(inlineEditor);
      return;
    }
    if (e.key === "Enter") {
      e.preventDefault();
      closeInlineEditor(true);
      selectCell(state.selected.sheetIndex, state.selected.row + 1, state.selected.col);
    } else if (e.key === "Tab") {
      e.preventDefault();
      closeInlineEditor(true);
      selectCell(state.selected.sheetIndex, state.selected.row, state.selected.col + 1);
    } else if (e.key === "Escape") {
      e.preventDefault();
      closeInlineEditor(false);
    }
  });

  inlineEditor.addEventListener("blur", () => {
    if (state.isInlineEditing) closeInlineEditor(true);
  });

  // Formula Bar Interactions
  let suppressFormulaBlur = false;

  btnFx.addEventListener("click", () => {
    formulaInput.focus();
    if (!formulaInput.value.startsWith("=")) {
      formulaInput.value = "=";
    }
    formulaInput.setSelectionRange(formulaInput.value.length, formulaInput.value.length);
    updateFormulaAutocomplete();
  });

  formulaInput.addEventListener("input", () => {
    updateFormulaAutocomplete();
  });

  formulaInput.addEventListener("click", () => {
    updateFormulaAutocomplete();
  });

  formulaInput.addEventListener("keydown", (e) => {
    if (e.key === "F4") {
      e.preventDefault();
      handleF4CycleOnInput(formulaInput);
      return;
    }

    const acOpen = state.acItems.length > 0 && !formulaAutocomplete.classList.contains("hidden");

    if (acOpen) {
      if (e.key === "ArrowDown") {
        e.preventDefault();
        state.acIndex = (state.acIndex + 1) % state.acItems.length;
        renderAutocompleteList();
        return;
      }
      if (e.key === "ArrowUp") {
        e.preventDefault();
        state.acIndex = (state.acIndex - 1 + state.acItems.length) % state.acItems.length;
        renderAutocompleteList();
        return;
      }
      if (e.key === "Tab") {
        e.preventDefault();
        applyAutocompleteItem(state.acIndex);
        return;
      }
      if (e.key === "Enter" && !formulaInput.value.includes("(")) {
        e.preventDefault();
        applyAutocompleteItem(state.acIndex);
        return;
      }
      if (e.key === "Escape") {
        e.preventDefault();
        hideAutocomplete();
        return;
      }
    }

    if (e.key === "Enter") {
      e.preventDefault();
      hideAutocomplete();
      const { sheetIndex, row, col } = state.selected;
      const val = formulaInput.value;
      suppressFormulaBlur = true;
      formulaInput.blur();
      commitCellEdit(sheetIndex, row, col, val);
      selectCell(sheetIndex, row + 1, col);
      suppressFormulaBlur = false;
    } else if (e.key === "Escape") {
      e.preventDefault();
      hideAutocomplete();
      suppressFormulaBlur = true;
      formulaInput.blur();
      syncFormulaBar();
      suppressFormulaBlur = false;
    }
  });

  formulaInput.addEventListener("blur", () => {
    hideAutocomplete();
    if (suppressFormulaBlur) return;
    const { sheetIndex, row, col } = state.selected;
    commitCellEdit(sheetIndex, row, col, formulaInput.value);
  });

  // 3D Viewport Mouse / Pointer Controls
  let pointerDown = false;
  let pointerBtn = 0;
  let dragMoved = false;
  let isPanning = false;
  let startX = 0;
  let startY = 0;
  let lastX = 0;
  let lastY = 0;

  canvas.addEventListener("contextmenu", (e) => e.preventDefault());

  canvas.addEventListener("pointerdown", (e) => {
    hideContextMenu();
    pointerDown = true;
    pointerBtn = e.button;
    dragMoved = false;
    isPanning = e.button === 2 || e.shiftKey;
    startX = e.clientX;
    startY = e.clientY;
    lastX = e.clientX;
    lastY = e.clientY;
    viewportWrap.classList.add("dragging");
    canvas.setPointerCapture(e.pointerId);
  });

  canvas.addEventListener("pointermove", (e) => {
    if (pointerDown) {
      const dx = e.clientX - lastX;
      const dy = e.clientY - lastY;
      if (Math.hypot(e.clientX - startX, e.clientY - startY) > 3) dragMoved = true;
      lastX = e.clientX;
      lastY = e.clientY;

      if (dragMoved) {
        if (isPanning) {
          renderer.panBy(dx, dy);
        } else {
          renderer.orbitBy(dx, dy);
          btnOrbit.classList.remove("active");
        }
        hoverTooltip.classList.add("hidden");
      }
      return;
    }

    // Hover hit test
    const hit = renderer.hitTest(e.clientX, e.clientY);
    renderer.hovered = hit;
    if (hit) {
      canvas.style.cursor = "pointer";
      const sheet = state.workbook.sheets[hit.sheetIndex];
      const cell = sheet.cells[hit.row][hit.col];
      const res = state.evaluated[hit.sheetIndex][hit.row][hit.col];
      const addr = ExcelEngine.cellAddress(hit.row, hit.col);
      const val = formatValueSafe(res, cell.fmt, cell.decimals) || "(empty)";

      hoverTooltip.innerHTML = `
        <div class="tooltip-addr">${escapeHtml(sheet.name)}!${addr}</div>
        <div class="tooltip-val">${escapeHtml(val)}</div>
        ${res.isFormula ? `<div class="tooltip-formula">${escapeHtml(cell.raw)}</div>` : ""}
      `;
      const rect = viewportWrap.getBoundingClientRect();
      const tx = Math.min(rect.width - 210, e.clientX - rect.left + 16);
      const ty = Math.max(10, e.clientY - rect.top - 12);
      hoverTooltip.style.left = `${tx}px`;
      hoverTooltip.style.top = `${ty}px`;
      hoverTooltip.classList.remove("hidden");
    } else {
      canvas.style.cursor = "grab";
      hoverTooltip.classList.add("hidden");
    }
  });

  canvas.addEventListener("pointerup", (e) => {
    const wasMoved = dragMoved;
    const btn = pointerBtn;
    pointerDown = false;
    viewportWrap.classList.remove("dragging");

    if (!wasMoved && btn === 0) {
      const hit = renderer.hitTest(e.clientX, e.clientY);
      if (hit) {
        if (e.shiftKey) {
          extendSelectionTo(hit.sheetIndex, hit.row, hit.col);
        } else {
          selectCell(hit.sheetIndex, hit.row, hit.col);
        }
      }
    } else if (!wasMoved && btn === 2) {
      const hit = renderer.hitTest(e.clientX, e.clientY);
      if (hit) {
        if (!isCellInRange(hit.sheetIndex, hit.row, hit.col)) {
          selectCell(hit.sheetIndex, hit.row, hit.col);
        }
        openContextMenu(e.clientX, e.clientY);
      }
    }
  });

  canvas.addEventListener("dblclick", (e) => {
    const hit = renderer.hitTest(e.clientX, e.clientY);
    if (hit) {
      selectCell(hit.sheetIndex, hit.row, hit.col);
      openInlineEditor();
    }
  });

  canvas.addEventListener(
    "wheel",
    (e) => {
      e.preventDefault();
      hideContextMenu();
      renderer.zoomBy(e.deltaY);
    },
    { passive: false }
  );

  // Global Windows Excel Keyboard Engine & Clipboard Paste
  window.addEventListener("paste", (e) => {
    const activeTag = document.activeElement?.tagName;
    if (activeTag === "INPUT" || activeTag === "SELECT" || activeTag === "TEXTAREA") return;
    const text = e.clipboardData?.getData("text/plain");
    if (text) {
      e.preventDefault();
      pasteTextAtSelection(text);
    }
  });

  window.addEventListener("keyup", (e) => {
    if (e.key === "Alt" && state.keytip.altDownAlone) {
      state.keytip.altDownAlone = false;
      const activeTag = document.activeElement?.tagName;
      if (activeTag === "INPUT" || activeTag === "SELECT" || activeTag === "TEXTAREA") return;
      if ((goToModal && !goToModal.classList.contains("hidden")) || (shortcutsModal && !shortcutsModal.classList.contains("hidden"))) return;
      if (state.keytip.active) exitKeyTips();
      else enterKeyTips();
    }
  });

  window.addEventListener("keydown", (e) => {
    // Modal Escape handling works even when modal input is focused
    if (e.key === "Escape") {
      if (goToModal && !goToModal.classList.contains("hidden")) {
        e.preventDefault();
        closeGoToModal();
        return;
      }
      if (shortcutsModal && !shortcutsModal.classList.contains("hidden")) {
        e.preventDefault();
        closeShortcutsModal();
        return;
      }
    }

    const activeTag = document.activeElement?.tagName;
    if (activeTag === "INPUT" || activeTag === "SELECT" || activeTag === "TEXTAREA") return;

    // Track standalone Alt press for Windows KeyTips
    if (e.key === "Alt" && !e.ctrlKey && !e.metaKey && !e.shiftKey) {
      state.keytip.altDownAlone = true;
      return;
    }
    if (state.keytip.altDownAlone && e.key !== "Alt") {
      state.keytip.altDownAlone = false;
    }

    if (e.key === "Escape") {
      hideContextMenu();
      exitKeyTips();
      clearClipboardAnts();
      return;
    }

    // Active Alt KeyTips sequence handler
    if (state.keytip.active && !e.ctrlKey && !e.metaKey && !e.altKey && e.key.length === 1) {
      e.preventDefault();
      handleKeyTipKey(e.key);
      return;
    }

    const isMod = e.ctrlKey || e.metaKey;
    const keyLower = e.key.toLowerCase();

    // F1 or Ctrl+/ -> Shortcuts Reference Modal
    if (e.key === "F1" || (isMod && (e.code === "Slash" || e.key === "/"))) {
      e.preventDefault();
      if (shortcutsModal && !shortcutsModal.classList.contains("hidden")) closeShortcutsModal();
      else openShortcutsModal();
      return;
    }

    // F5 or Ctrl+G -> Go To / Jump-Back Modal
    if (e.key === "F5" || (isMod && keyLower === "g")) {
      e.preventDefault();
      openGoToModal();
      return;
    }

    // Alt+= -> AutoSum
    if (e.altKey && !isMod && (e.key === "=" || e.code === "Equal")) {
      e.preventDefault();
      autoSum();
      return;
    }

    // Sheet Tab Switching: Ctrl+PageUp / Ctrl+PageDown (and Ctrl+Alt+ArrowLeft/Right fallback)
    if (e.ctrlKey && (e.key === "PageUp" || (e.altKey && e.key === "ArrowLeft"))) {
      e.preventDefault();
      switchSheetRelative(-1);
      return;
    }
    if (e.ctrlKey && (e.key === "PageDown" || (e.altKey && e.key === "ArrowRight"))) {
      e.preventDefault();
      switchSheetRelative(1);
      return;
    }

    // Ctrl+Shift+Number Formats: 4 ($), 5 (%), 1 (,), Backquote (General)
    if (isMod && e.shiftKey) {
      if (e.code === "Digit4" || e.key === "$") {
        e.preventDefault();
        applyFormatToSelection("currency");
        return;
      }
      if (e.code === "Digit5" || e.key === "%") {
        e.preventDefault();
        applyFormatToSelection("percent");
        return;
      }
      if (e.code === "Digit1" || e.key === "!") {
        e.preventDefault();
        applyFormatToSelection("number");
        return;
      }
      if (e.code === "Backquote" || e.key === "~") {
        e.preventDefault();
        applyFormatToSelection("auto");
        return;
      }
    }

    // Ctrl+` -> Show Formulas toggle
    if (isMod && !e.shiftKey && (e.code === "Backquote" || e.key === "`")) {
      e.preventDefault();
      toggleShowFormulas();
      return;
    }

    // Ctrl+[ -> Jump to Precedent | Ctrl+] -> Jump to Dependent
    if (isMod && (e.code === "BracketLeft" || e.key === "[")) {
      e.preventDefault();
      jumpToAuditCell("precedent");
      return;
    }
    if (isMod && (e.code === "BracketRight" || e.key === "]")) {
      e.preventDefault();
      jumpToAuditCell("dependent");
      return;
    }

    // Undo / Redo / Copy / Cut / Bold / Fill Right / Fill Down / Select All
    if (isMod && keyLower === "z") {
      e.preventDefault();
      if (e.shiftKey) doRedo();
      else doUndo();
      return;
    }
    if (isMod && keyLower === "y") {
      e.preventDefault();
      doRedo();
      return;
    }
    if (isMod && keyLower === "c") {
      e.preventDefault();
      copySelection(false);
      return;
    }
    if (isMod && keyLower === "x") {
      e.preventDefault();
      cutSelection();
      return;
    }
    if (e.ctrlKey && !e.metaKey && keyLower === "v" && /Mac|iPhone|iPad/i.test(navigator.platform || navigator.userAgent || "")) {
      e.preventDefault();
      triggerPasteButton();
      return;
    }
    if (isMod && keyLower === "b") {
      e.preventDefault();
      toggleBoldOnSelection();
      return;
    }
    if (isMod && keyLower === "r") {
      e.preventDefault();
      fillRight();
      return;
    }
    if (isMod && keyLower === "d") {
      e.preventDefault();
      fillDown();
      return;
    }
    if (isMod && keyLower === "a") {
      e.preventDefault();
      selectSmartAll();
      return;
    }

    // Ctrl+Home / Ctrl+End
    if (isMod && e.key === "Home") {
      e.preventDefault();
      if (e.shiftKey) extendSelectionTo(state.activeSheetIndex, 0, 0);
      else selectCell(state.activeSheetIndex, 0, 0);
      return;
    }
    if (isMod && e.key === "End") {
      e.preventDefault();
      const last = findLastUsedCell(state.workbook.sheets[state.activeSheetIndex]);
      if (e.shiftKey) extendSelectionTo(state.activeSheetIndex, last.row, last.col);
      else selectCell(state.activeSheetIndex, last.row, last.col);
      return;
    }

    // Ctrl+Space -> Entire Column | Shift+Space -> Entire Row
    if (e.code === "Space" || e.key === " ") {
      if (isMod) {
        e.preventDefault();
        selectWholeColumn();
        return;
      }
      if (e.shiftKey) {
        e.preventDefault();
        selectWholeRow();
        return;
      }
    }

    // Navigation Arrows (Plain, Shift+Arrow, Ctrl+Arrow, Ctrl+Shift+Arrow)
    const { sheetIndex, row, col } = state.selected;
    if (e.key === "ArrowUp") {
      e.preventDefault();
      if (isMod) jumpToDataEdge(-1, 0, e.shiftKey);
      else if (e.shiftKey) extendSelectionTo(sheetIndex, row - 1, col);
      else selectCell(sheetIndex, row - 1, col);
    } else if (e.key === "ArrowDown") {
      e.preventDefault();
      if (isMod) jumpToDataEdge(1, 0, e.shiftKey);
      else if (e.shiftKey) extendSelectionTo(sheetIndex, row + 1, col);
      else selectCell(sheetIndex, row + 1, col);
    } else if (e.key === "ArrowLeft") {
      e.preventDefault();
      if (isMod) jumpToDataEdge(0, -1, e.shiftKey);
      else if (e.shiftKey) extendSelectionTo(sheetIndex, row, col - 1);
      else selectCell(sheetIndex, row, col - 1);
    } else if (e.key === "ArrowRight") {
      e.preventDefault();
      if (isMod) jumpToDataEdge(0, 1, e.shiftKey);
      else if (e.shiftKey) extendSelectionTo(sheetIndex, row, col + 1);
      else selectCell(sheetIndex, row, col + 1);
    } else if (e.key === "Tab") {
      e.preventDefault();
      selectCell(sheetIndex, row, col + (e.shiftKey ? -1 : 1));
    } else if (e.key === "F2") {
      e.preventDefault();
      formulaInput.focus();
      const len = formulaInput.value.length;
      formulaInput.setSelectionRange(len, len);
    } else if (e.key === "Enter") {
      e.preventDefault();
      openInlineEditor();
    } else if (e.key === "Backspace" || e.key === "Delete") {
      e.preventDefault();
      clearSelectedRange();
    } else if (!isMod && !e.altKey && e.key.length === 1) {
      e.preventDefault();
      openInlineEditor(e.key);
    }
  });

  // Ribbon & Toolbar Bindings
  btnUndo.addEventListener("click", doUndo);
  btnRedo.addEventListener("click", doRedo);
  if (ribbonUndo) ribbonUndo.addEventListener("click", doUndo);
  if (ribbonRedo) ribbonRedo.addEventListener("click", doRedo);

  if (btnCopy) btnCopy.addEventListener("click", () => copySelection(false));
  if (btnCut) btnCut.addEventListener("click", cutSelection);
  if (btnPaste) btnPaste.addEventListener("click", triggerPasteButton);
  if (btnBold) btnBold.addEventListener("click", toggleBoldOnSelection);
  if (btnDecInc) btnDecInc.addEventListener("click", () => adjustDecimals(1));
  if (btnDecDec) btnDecDec.addEventListener("click", () => adjustDecimals(-1));
  if (btnAddRow) btnAddRow.addEventListener("click", addRowToActiveSheet);
  if (btnAddCol) btnAddCol.addEventListener("click", addColToActiveSheet);
  if (btnClearCell) btnClearCell.addEventListener("click", clearSelectedRange);
  if (btnShowFormulas) btnShowFormulas.addEventListener("click", toggleShowFormulas);

  // Go To Modal Bindings
  if (goToInput) {
    goToInput.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        executeGoTo(goToInput.value);
      } else if (e.key === "Escape") {
        e.preventDefault();
        closeGoToModal();
      }
    });
  }
  if (btnGoToConfirm) btnGoToConfirm.addEventListener("click", () => executeGoTo(goToInput.value));
  if (btnGoToCancel) btnGoToCancel.addEventListener("click", closeGoToModal);
  if (goToModal) {
    goToModal.addEventListener("mousedown", (e) => {
      if (e.target === goToModal) closeGoToModal();
    });
  }
  if (goToHistory) {
    goToHistory.addEventListener("click", (e) => {
      const btn = e.target.closest("[data-goto-ref]");
      if (btn) executeGoTo(btn.dataset.gotoRef);
    });
  }

  // Shortcuts Reference Modal Bindings
  if (btnShortcuts) btnShortcuts.addEventListener("click", openShortcutsModal);
  if (btnCloseShortcuts) btnCloseShortcuts.addEventListener("click", closeShortcutsModal);
  if (shortcutsModal) {
    shortcutsModal.addEventListener("mousedown", (e) => {
      if (e.target === shortcutsModal) closeShortcutsModal();
    });
  }

  document.querySelectorAll(".fill-swatch").forEach((swatch) => {
    swatch.addEventListener("click", () => applyFillToSelection(swatch.dataset.fill || ""));
  });

  document.querySelectorAll(".mode-btn").forEach((btn) => {
    btn.addEventListener("click", () => setViewMode(btn.dataset.mode));
  });

  document.querySelectorAll(".cam-btn[data-cam]").forEach((btn) => {
    btn.addEventListener("click", () => {
      renderer.setCameraPreset(btn.dataset.cam);
      btnOrbit.classList.remove("active");
    });
  });

  if (btnFocus) {
    btnFocus.addEventListener("click", () => {
      if (typeof renderer.focusSelected === "function") {
        renderer.focusSelected();
      } else {
        renderer.setCameraPreset("iso");
      }
      btnOrbit.classList.remove("active");
    });
  }

  btnOrbit.addEventListener("click", () => {
    renderer.autoOrbit = !renderer.autoOrbit;
    btnOrbit.classList.toggle("active", renderer.autoOrbit);
  });

  heightScale.addEventListener("input", () => {
    renderer.heightScale = parseFloat(heightScale.value);
  });

  function toggleFormulaLinks() {
    renderer.showLinks = !renderer.showLinks;
    btnFormulaLinks.classList.toggle("active", renderer.showLinks);
    if (btnAuditLinks) btnAuditLinks.classList.toggle("active", renderer.showLinks);
  }

  btnFormulaLinks.addEventListener("click", toggleFormulaLinks);
  if (btnAuditLinks) btnAuditLinks.addEventListener("click", toggleFormulaLinks);

  btnLabels.addEventListener("click", () => {
    renderer.showLabels = !renderer.showLabels;
    btnLabels.classList.toggle("active", renderer.showLabels);
  });

  document.querySelectorAll(".fn-insert-btn").forEach((btn) => {
    btn.addEventListener("click", () => insertQuickFormula(btn.dataset.fn));
  });

  presetSelect.addEventListener("change", () => {
    loadPreset(presetSelect.value);
  });

  document.querySelectorAll(".fmt-btn[data-fmt]").forEach((btn) => {
    btn.addEventListener("click", () => applyFormatToSelection(btn.dataset.fmt));
  });

  // Curated 7-Theme Picker Popover (persisted to localStorage)
  const THEME_STORAGE_KEY = "excel3d_theme";
  const VALID_THEMES = new Set(["dark", "light", "neon", "bloomberg", "ivory", "obsidian", "arctic"]);

  function applyTheme(theme, persist) {
    const t = VALID_THEMES.has(theme) ? theme : "dark";
    document.documentElement.setAttribute("data-theme", t);
    renderer.setTheme(t);
    let matchedOpt = null;
    document.querySelectorAll(".theme-option").forEach((opt) => {
      const isMatch = opt.dataset.theme === t;
      opt.classList.toggle("active", isMatch);
      if (isMatch) matchedOpt = opt;
    });
    if (matchedOpt) {
      if (activeThemeDot) activeThemeDot.style.background = matchedOpt.dataset.dot || "#21a366";
      if (activeThemeName) activeThemeName.textContent = matchedOpt.dataset.label || t;
    }
    if (persist) {
      try {
        localStorage.setItem(THEME_STORAGE_KEY, t);
      } catch (_) {}
    }
  }

  if (btnThemePicker && themeMenu) {
    btnThemePicker.addEventListener("click", (e) => {
      e.stopPropagation();
      const willOpen = themeMenu.classList.contains("hidden");
      themeMenu.classList.toggle("hidden", !willOpen);
      btnThemePicker.setAttribute("aria-expanded", String(willOpen));
    });

    document.querySelectorAll(".theme-option").forEach((opt) => {
      opt.addEventListener("click", () => {
        applyTheme(opt.dataset.theme, true);
        themeMenu.classList.add("hidden");
        btnThemePicker.setAttribute("aria-expanded", "false");
        showToast(`Theme: ${opt.dataset.label}`);
      });
    });
  }

  try {
    const savedTheme = localStorage.getItem(THEME_STORAGE_KEY);
    if (savedTheme && VALID_THEMES.has(savedTheme)) {
      applyTheme(savedTheme, false);
    }
  } catch (_) {}

  // Side 2D grid drawer toggle & smooth split-pane resizer
  const DEFAULT_DRAWER_WIDTH = 410;
  const DRAWER_WIDTH_KEY = "excel3d_drawer_width";

  function clampDrawerWidth(w) {
    const maxByRatio = Math.round(window.innerWidth * 0.75);
    const maxByViewport = Math.max(240, window.innerWidth - 266);
    const maxW = Math.max(240, Math.min(maxByRatio, maxByViewport));
    return Math.max(240, Math.min(maxW, Math.round(w)));
  }

  function applyDrawerWidth(w, persist) {
    const clamped = clampDrawerWidth(w);
    sideDrawer.style.width = `${clamped}px`;
    if (persist) {
      try {
        localStorage.setItem(DRAWER_WIDTH_KEY, String(clamped));
      } catch (_) {}
    }
  }

  try {
    const savedW = parseInt(localStorage.getItem(DRAWER_WIDTH_KEY) || "", 10);
    if (Number.isFinite(savedW) && savedW >= 240) {
      applyDrawerWidth(savedW, false);
    }
  } catch (_) {}

  window.addEventListener("resize", () => {
    const currentW = parseInt(sideDrawer.style.width, 10) || sideDrawer.offsetWidth || DEFAULT_DRAWER_WIDTH;
    if (!sideDrawer.classList.contains("collapsed")) {
      applyDrawerWidth(currentW, false);
    }
  });

  if (drawerResizer) {
    let isResizingDrawer = false;
    let resizeStartX = 0;
    let resizeStartWidth = DEFAULT_DRAWER_WIDTH;

    drawerResizer.addEventListener("pointerdown", (e) => {
      if (e.button !== 0) return;
      e.preventDefault();
      isResizingDrawer = true;
      resizeStartX = e.clientX;
      resizeStartWidth = sideDrawer.getBoundingClientRect().width || DEFAULT_DRAWER_WIDTH;
      drawerResizer.classList.add("dragging");
      document.body.classList.add("is-resizing-drawer");
      drawerResizer.setPointerCapture(e.pointerId);
    });

    drawerResizer.addEventListener("pointermove", (e) => {
      if (!isResizingDrawer) return;
      const dx = resizeStartX - e.clientX;
      applyDrawerWidth(resizeStartWidth + dx, false);
    });

    const stopDrawerResize = () => {
      if (!isResizingDrawer) return;
      isResizingDrawer = false;
      drawerResizer.classList.remove("dragging");
      document.body.classList.remove("is-resizing-drawer");
      const finalW = parseInt(sideDrawer.style.width, 10) || sideDrawer.offsetWidth || DEFAULT_DRAWER_WIDTH;
      applyDrawerWidth(finalW, true);
    };

    drawerResizer.addEventListener("pointerup", stopDrawerResize);
    drawerResizer.addEventListener("pointercancel", stopDrawerResize);

    drawerResizer.addEventListener("dblclick", () => {
      applyDrawerWidth(DEFAULT_DRAWER_WIDTH, true);
      showToast("Reset 2D Grid width");
    });
  }

  btnToggleGrid.addEventListener("click", () => {
    const collapsed = sideDrawer.classList.toggle("collapsed");
    if (drawerResizer) drawerResizer.classList.toggle("collapsed", collapsed);
    btnToggleGrid.classList.toggle("active", !collapsed);
  });

  // Add new sheet
  btnAddSheet.addEventListener("click", () => {
    pushUndo();
    const num = state.workbook.sheets.length + 1;
    const color = SHEET_PALETTE[(num - 1) % SHEET_PALETTE.length];
    const newSheet = ExcelPresets.makeSheet(
      `Sheet${num}`,
      color,
      7,
      7,
      [
        ["Item", "Q1", "Q2", "Q3", "Q4", "Total", "Avg"],
        ["Series A", 120, 150, 180, 210, "=SUM(B2:E2)", "=AVERAGE(B2:E2)"],
        ["Series B", 90, 110, 140, 165, "=SUM(B3:E3)", "=AVERAGE(B3:E3)"]
      ],
      "number"
    );
    state.workbook.sheets.push(newSheet);
    selectCell(state.workbook.sheets.length - 1, 1, 1);
    showToast(`Added ${newSheet.name}`);
  });

  // CSV Import (file picker + drag-and-drop onto viewport)
  function importCsvText(text, fileName) {
    const rows = text
      .trim()
      .split(/\r?\n/)
      .map((line) => line.split(",").map((v) => v.trim().replace(/^"|"$/g, "")))
      .slice(0, 18);
    if (!rows.length) return;

    const numRows = Math.max(6, rows.length);
    const numCols = Math.max(5, Math.min(14, Math.max(...rows.map((r) => r.length))));

    pushUndo();
    const sheetName = (fileName || "Imported").replace(/\.csv$/i, "").slice(0, 18);
    const color = SHEET_PALETTE[state.workbook.sheets.length % SHEET_PALETTE.length];
    const newSheet = ExcelPresets.makeSheet(sheetName, color, numRows, numCols, rows, "auto");
    state.workbook.sheets.push(newSheet);
    selectCell(state.workbook.sheets.length - 1, 1, 1);
    triggerRippleSafe();
    showToast(`Imported "${sheetName}"`);
  }

  csvInput.addEventListener("change", (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => importCsvText(String(reader.result || ""), file.name);
    reader.readAsText(file);
    csvInput.value = "";
  });

  viewportWrap.addEventListener("dragover", (e) => e.preventDefault());
  viewportWrap.addEventListener("drop", (e) => {
    e.preventDefault();
    const file = e.dataTransfer?.files?.[0];
    if (!file || !file.name.toLowerCase().endsWith(".csv")) return;
    const reader = new FileReader();
    reader.onload = () => importCsvText(String(reader.result || ""), file.name);
    reader.readAsText(file);
  });

  // CSV Export
  btnExportCsv.addEventListener("click", () => {
    const sheet = state.workbook.sheets[state.activeSheetIndex];
    const evalSheet = state.evaluated[state.activeSheetIndex];
    const lines = [];
    for (let r = 0; r < sheet.rows; r++) {
      const vals = [];
      for (let c = 0; c < sheet.cols; c++) {
        const v = evalSheet[r][c].value;
        const s = String(v ?? "");
        vals.push(s.includes(",") ? `"${s}"` : s);
      }
      lines.push(vals.join(","));
    }
    const blob = new Blob([lines.join("\n")], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${sheet.name.replace(/\s+/g, "_")}.csv`;
    a.click();
    URL.revokeObjectURL(url);
    showToast(`Exported ${sheet.name}.csv`);
  });

  // Boot with the 3-sheet linked P&L financial model
  loadPreset("pnl");
})();
