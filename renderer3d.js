/**
 * Excel 3D — High-DPI Perspective 3D Spreadsheet Renderer
 * Pure Canvas2D + 3D Projection Engine (zero external dependencies)
 * Features:
 *  - 3D Pillars (positive towers above plane with cast shadows & specular bevels,
 *    negative bars plunging below glass plane with translucent waterline cues)
 *  - 3D Surface / Terrain Mesh (yield curve & volatility surface style with floor shadow)
 *  - 3D Stacked Sheets (multi-sheet glass layers + bidirectional cross-sheet formula arcs)
 *  - 3D Data Cube (volumetric 3D voxel matrix: Columns=X, Rows=Z, Sheets=Y + XYZ axis rails)
 *  - Flat 2D animated transition
 *  - Multi-cell glowing Excel-green 3D range selection box
 *  - Bidirectional 3D formula dependency arcs (Precedents: cyan/amber -> selected;
 *    Dependents: selected -> emerald/violet downstream targets)
 *  - Smooth spring animations, entrance ripple wave, camera focus glide,
 *    and exact polygon hit-testing across every view mode.
 */
(function (global) {
  function clamp(v, lo, hi) {
    return Math.max(lo, Math.min(hi, v));
  }

  function lerp(a, b, t) {
    return a + (b - a) * t;
  }

  function pointInPoly(px, py, pts) {
    let inside = false;
    for (let i = 0, j = pts.length - 1; i < pts.length; j = i++) {
      const xi = pts[i].x, yi = pts[i].y;
      const xj = pts[j].x, yj = pts[j].y;
      const intersect =
        yi > py !== yj > py &&
        px < ((xj - xi) * (py - yi)) / (yj - yi + 1e-9) + xi;
      if (intersect) inside = !inside;
    }
    return inside;
  }

  // Screen-space signed area test for outward-wound quads (+x right, +y down)
  function isFrontFacing(pts) {
    return (
      (pts[1].x - pts[0].x) * (pts[2].y - pts[0].y) -
      (pts[1].y - pts[0].y) * (pts[2].x - pts[0].x)
    ) > 0;
  }

  function hexToRgb(hex) {
    const clean = String(hex || "#22c55e").replace("#", "");
    const full =
      clean.length === 3
        ? clean[0] + clean[0] + clean[1] + clean[1] + clean[2] + clean[2]
        : clean;
    const n = parseInt(full, 16);
    if (Number.isNaN(n)) return { r: 34, g: 197, b: 94 };
    return { r: (n >> 16) & 255, g: (n >> 8) & 255, b: n & 255 };
  }

  function rgbStr(r, g, b, a) {
    const rr = Math.round(clamp(r, 0, 255));
    const gg = Math.round(clamp(g, 0, 255));
    const bb = Math.round(clamp(b, 0, 255));
    return a === undefined ? `rgb(${rr},${gg},${bb})` : `rgba(${rr},${gg},${bb},${a})`;
  }

  function shadeColor(rgb, factor, alpha) {
    return rgbStr(rgb.r * factor, rgb.g * factor, rgb.b * factor, alpha);
  }

  function mixRgb(a, b, t) {
    return {
      r: lerp(a.r, b.r, t),
      g: lerp(a.g, b.g, t),
      b: lerp(a.b, b.b, t)
    };
  }

  function drawRoundRect(ctx, x, y, w, h, r) {
    if (typeof ctx.roundRect === "function") {
      ctx.beginPath();
      ctx.roundRect(x, y, w, h, r);
      return;
    }
    const rad = Math.min(r, w * 0.5, h * 0.5);
    ctx.beginPath();
    ctx.moveTo(x + rad, y);
    ctx.lineTo(x + w - rad, y);
    ctx.quadraticCurveTo(x + w, y, x + w, y + rad);
    ctx.lineTo(x + w, y + h - rad);
    ctx.quadraticCurveTo(x + w, y + h, x + w - rad, y + h);
    ctx.lineTo(x + rad, y + h);
    ctx.quadraticCurveTo(x, y + h, x, y + h - rad);
    ctx.lineTo(x, y + rad);
    ctx.quadraticCurveTo(x, y, x + rad, y);
    ctx.closePath();
  }

  class Excel3DRenderer {
    constructor(canvas, callbacks) {
      this.canvas = canvas;
      this.ctx = canvas.getContext("2d");
      this.callbacks = callbacks || {};

      // Camera state — grounded architectural isometric framing
      this.cam = {
        yaw: -0.60,
        pitch: 0.54,
        zoom: 1.04,
        panX: 0,
        panY: 22,
        targetYaw: -0.60,
        targetPitch: 0.54,
        targetZoom: 1.04,
        targetPanX: 0,
        targetPanY: 22
      };

      this.viewMode = "pillars"; // pillars | surface | stacked | cube | flat
      this.theme = "dark";       // light | dark | neon | bloomberg | ivory | obsidian | arctic
      this.heightScale = 1.0;
      this.autoOrbit = false;
      this.showLinks = true;
      this.showLabels = true;

      this.workbook = null;
      this.evaluated = null;
      this.activeSheetIndex = 0;
      this.selected = { sheetIndex: 0, row: 1, col: 1 };
      this.selectedRange = null; // { sheetIndex, r1, c1, r2, c2 } | null
      this.hovered = null;

      this.animHeights = new Map();
      this.hitRegions = [];
      this.time = 0;
      this.rippleStartTime = -999;
      this.rippleDuration = 0.85;
      this.lastTs = typeof performance !== "undefined" ? performance.now() : Date.now();

      this.width = 800;
      this.height = 600;
      this.dpr = Math.min((typeof window !== "undefined" && window.devicePixelRatio) || 1, 2);

      this._bindResize();
      this._startLoop();
    }

    _bindResize() {
      const updateSize = () => {
        if (!this.canvas || !this.canvas.parentElement) return;
        const rect = this.canvas.parentElement.getBoundingClientRect();
        this.width = Math.max(300, rect.width);
        this.height = Math.max(240, rect.height);
        this.dpr = Math.min((typeof window !== "undefined" && window.devicePixelRatio) || 1, 2);
        this.canvas.width = Math.round(this.width * this.dpr);
        this.canvas.height = Math.round(this.height * this.dpr);
      };
      updateSize();
      if (typeof window !== "undefined") {
        window.addEventListener("resize", updateSize);
      }
      if (typeof ResizeObserver !== "undefined" && this.canvas && this.canvas.parentElement) {
        this.resizeObserver = new ResizeObserver(updateSize);
        this.resizeObserver.observe(this.canvas.parentElement);
      }
    }

    setData(workbook, evaluated, activeSheetIndex, selected) {
      this.workbook = workbook;
      this.evaluated = evaluated;
      this.activeSheetIndex = activeSheetIndex;
      this.selected = selected || { sheetIndex: activeSheetIndex || 0, row: 0, col: 0 };
    }

    setSelectedRange(range) {
      if (!range || range.r1 === undefined || range.c1 === undefined || range.r2 === undefined || range.c2 === undefined) {
        this.selectedRange = null;
        return;
      }
      this.selectedRange = {
        sheetIndex: range.sheetIndex !== undefined ? range.sheetIndex : this.activeSheetIndex,
        r1: Math.min(range.r1, range.r2),
        c1: Math.min(range.c1, range.c2),
        r2: Math.max(range.r1, range.r2),
        c2: Math.max(range.c1, range.c2)
      };
    }

    setTheme(theme) {
      this.theme = theme;
    }

    setViewMode(mode) {
      const prev = this.viewMode;
      this.viewMode = mode;
      if (mode === "flat") {
        this.setCameraPreset("top");
      } else if (mode === "stacked") {
        this.autoOrbit = false;
        this.cam.targetYaw = -0.58;
        this.cam.targetPitch = 0.44;
        this.cam.targetZoom = 0.88;
        this.cam.targetPanX = 0;
        this.cam.targetPanY = 10;
      } else if (mode === "cube") {
        this.autoOrbit = false;
        this.cam.targetYaw = -0.68;
        this.cam.targetPitch = 0.42;
        this.cam.targetZoom = 0.9;
        this.cam.targetPanX = 0;
        this.cam.targetPanY = 6;
      } else if (mode === "surface") {
        this.autoOrbit = false;
        this.cam.targetYaw = -0.68;
        this.cam.targetPitch = 0.52;
        this.cam.targetZoom = 1.02;
        this.cam.targetPanX = 0;
        this.cam.targetPanY = 0;
      } else if (prev === "flat" || prev === "stacked" || prev === "cube") {
        this.setCameraPreset("iso");
      }
    }

    setCameraPreset(preset) {
      this.autoOrbit = false;
      if (preset === "iso") {
        this.cam.targetYaw = -0.60;
        this.cam.targetPitch = 0.54;
        this.cam.targetZoom = 1.04;
        this.cam.targetPanX = 0;
        this.cam.targetPanY = 22;
      } else if (preset === "front") {
        this.cam.targetYaw = -0.08;
        this.cam.targetPitch = 0.24;
        this.cam.targetZoom = 1.08;
        this.cam.targetPanX = 0;
        this.cam.targetPanY = 28;
      } else if (preset === "top") {
        this.cam.targetYaw = 0;
        this.cam.targetPitch = 1.44;
        this.cam.targetZoom = 1.12;
        this.cam.targetPanX = 0;
        this.cam.targetPanY = 0;
      } else if (preset === "focus") {
        this.focusSelected();
      }
    }

    focusSelected() {
      if (!this.workbook || !this.selected) return;
      const sIdx = this.selected.sheetIndex;
      const sheet = this.workbook.sheets[sIdx];
      if (!sheet) return;

      this.autoOrbit = false;
      const pos = this._cellCenterWorld(sheet, this.selected.row, this.selected.col);
      const yBase = this._getSheetBaseY(sIdx);
      const h = this._getAnimatedHeight(sIdx, this.selected.row, this.selected.col);
      const wy =
        this.viewMode === "cube"
          ? yBase
          : yBase + (h >= 0 ? Math.max(0.15, h * 0.5) : h * 0.4);

      const desiredZoom = clamp(Math.max(this.cam.targetZoom, 1.32), 1.15, 1.85);
      const cosY = Math.cos(this.cam.targetYaw);
      const sinY = Math.sin(this.cam.targetYaw);
      const cosP = Math.cos(this.cam.targetPitch);
      const sinP = Math.sin(this.cam.targetPitch);

      const rx = pos.x * cosY - pos.z * sinY;
      const rz = pos.x * sinY + pos.z * cosY;
      const ry2 = wy * cosP - rz * sinP;
      const rz2 = wy * sinP + rz * cosP;

      const camDist = 17.5 / desiredZoom;
      const depth = camDist - rz2;
      const fov = Math.min(this.width, this.height) * 1.28;
      const scale = fov / Math.max(2.2, depth);

      this.cam.targetZoom = desiredZoom;
      this.cam.targetPanX = clamp(-rx * scale, -this.width * 0.72, this.width * 0.72);
      this.cam.targetPanY = clamp(ry2 * scale, -this.height * 0.72, this.height * 0.72);
    }

    triggerRipple() {
      this.rippleStartTime = this.time;
      this.animHeights.clear();
    }

    orbitBy(dx, dy) {
      this.autoOrbit = false;
      this.cam.targetYaw -= dx * 0.0075;
      this.cam.targetPitch = clamp(this.cam.targetPitch + dy * 0.0065, 0.14, 1.48);
    }

    panBy(dx, dy) {
      this.cam.targetPanX += dx;
      this.cam.targetPanY += dy;
    }

    zoomBy(deltaY) {
      const factor = deltaY > 0 ? 0.91 : 1.09;
      this.cam.targetZoom = clamp(this.cam.targetZoom * factor, 0.45, 2.5);
    }

    project(wx, wy, wz) {
      // Right-handed Y-up world -> camera space (camera sits at +Y, +Z looking toward origin)
      const cosY = Math.cos(this.cam.yaw);
      const sinY = Math.sin(this.cam.yaw);
      const cosP = Math.cos(this.cam.pitch);
      const sinP = Math.sin(this.cam.pitch);

      // Rotate around Y (yaw)
      const rx = wx * cosY - wz * sinY;
      const rz = wx * sinY + wz * cosY;
      const ry = wy;

      // Rotate around X (pitch): rz2 points toward camera, so depth decreases as rz2 increases
      const ry2 = ry * cosP - rz * sinP;
      const rz2 = ry * sinP + rz * cosP;

      const camDist = 17.5 / this.cam.zoom;
      const depth = camDist - rz2;
      const fov = Math.min(this.width, this.height) * 1.28;
      const scale = fov / Math.max(2.2, depth);

      return {
        x: this.width * 0.5 + this.cam.panX + rx * scale,
        y: this.height * 0.54 + this.cam.panY - ry2 * scale,
        depth,
        scale
      };
    }

    hitTest(clientX, clientY) {
      const rect = this.canvas.getBoundingClientRect();
      const x = clientX - rect.left;
      const y = clientY - rect.top;

      // Check closest polygons first (end of array is front-most)
      for (let i = this.hitRegions.length - 1; i >= 0; i--) {
        const reg = this.hitRegions[i];
        if (pointInPoly(x, y, reg.poly)) {
          return reg;
        }
      }
      return null;
    }

    getSelectedScreenPoint() {
      if (!this.workbook || !this.selected) return null;
      const sIdx = this.selected.sheetIndex;
      const sheet = this.workbook.sheets[sIdx];
      if (!sheet) return null;
      const yBase = this._getSheetBaseY(sIdx);
      const pos = this._cellCenterWorld(sheet, this.selected.row, this.selected.col);
      const h = this._getAnimatedHeight(sIdx, this.selected.row, this.selected.col);
      if (this.viewMode === "cube") {
        const vh = clamp(0.14 + Math.abs(h) * 0.28, 0.14, 0.44);
        return this.project(pos.x, yBase + vh, pos.z);
      }
      return this.project(pos.x, yBase + Math.max(0.1, h), pos.z);
    }

    _getCubeBounds() {
      const sheets = this.workbook ? this.workbook.sheets : [];
      let maxCols = 1;
      let maxRows = 1;
      for (let i = 0; i < sheets.length; i++) {
        if (sheets[i].cols > maxCols) maxCols = sheets[i].cols;
        if (sheets[i].rows > maxRows) maxRows = sheets[i].rows;
      }
      return { maxCols, maxRows, nSheets: Math.max(1, sheets.length) };
    }

    _getSheetBaseY(sheetIdx) {
      if (!this.workbook) return 0;
      const n = this.workbook.sheets.length;
      if (this.viewMode === "stacked") {
        const spacing = 3.1;
        const total = (n - 1) * spacing;
        return sheetIdx * spacing - total * 0.5 - 0.3;
      }
      if (this.viewMode === "cube") {
        const spacing = 1.55;
        const total = (n - 1) * spacing;
        return sheetIdx * spacing - total * 0.5;
      }
      return 0;
    }

    _cellCenterWorld(sheet, r, c) {
      const cellSize = 1.05;
      let cols = sheet.cols;
      let rows = sheet.rows;
      if (this.viewMode === "cube" && this.workbook) {
        const bounds = this._getCubeBounds();
        cols = bounds.maxCols;
        rows = bounds.maxRows;
      }
      const ox = -((cols - 1) * cellSize) * 0.5;
      const oz = -((rows - 1) * cellSize) * 0.5;
      return {
        x: ox + c * cellSize,
        z: oz + r * cellSize,
        size: cellSize
      };
    }

    _computeMaxAbs(sheetIdx) {
      const evalSheet = this.evaluated[sheetIdx];
      if (!evalSheet) return 1;
      let maxAbs = 1;
      for (let r = 0; r < evalSheet.length; r++) {
        for (let c = 0; c < evalSheet[r].length; c++) {
          const v = evalSheet[r][c].numericValue;
          if (v !== null && Math.abs(v) > maxAbs) {
            maxAbs = Math.abs(v);
          }
        }
      }
      return maxAbs;
    }

    _getRippleFactor(sIdx, r, c) {
      const elapsed = this.time - this.rippleStartTime;
      if (elapsed < 0 || elapsed > this.rippleDuration + 1.2) return 1;
      const delay = (r + c + sIdx * 2) * 0.032;
      if (elapsed < delay) return 0;
      const localT = clamp((elapsed - delay) / 0.38, 0, 1);
      // Smooth ease-out with subtle elastic bloom
      const easeOut = 1 - Math.pow(1 - localT, 3);
      const overshoot = Math.sin(localT * Math.PI) * 0.11 * (1 - localT);
      return easeOut + overshoot;
    }

    _getTargetHeight(sheetIdx, r, c, maxAbs) {
      if (this.viewMode === "flat") return 0.02;
      const res = this.evaluated[sheetIdx]?.[r]?.[c];
      if (!res || res.numericValue === null) return 0;
      const maxBar =
        this.viewMode === "cube"
          ? 1.0
          : this.viewMode === "stacked"
          ? 1.55
          : 3.25;
      const norm = res.numericValue / (maxAbs || 1);
      // Slight perceptual curve so small non-zero values stay visible
      const shaped = Math.sign(norm) * Math.pow(Math.abs(norm), 0.78);
      const scaleFactor =
        this.viewMode === "cube"
          ? clamp(0.65 + this.heightScale * 0.35, 0.55, 1.35)
          : this.heightScale;
      const ripple = this._getRippleFactor(sheetIdx, r, c);
      return shaped * maxBar * scaleFactor * ripple;
    }

    _getAnimatedHeight(sheetIdx, r, c) {
      return this.animHeights.get(`${sheetIdx}:${r}:${c}`) || 0;
    }

    _getNormalizedRange(sIdx) {
      if (!this.selectedRange || !this.workbook) return null;
      if (this.selectedRange.sheetIndex !== sIdx) return null;
      const sheet = this.workbook.sheets[sIdx];
      if (!sheet) return null;
      return {
        r1: clamp(this.selectedRange.r1, 0, sheet.rows - 1),
        c1: clamp(this.selectedRange.c1, 0, sheet.cols - 1),
        r2: clamp(this.selectedRange.r2, 0, sheet.rows - 1),
        c2: clamp(this.selectedRange.c2, 0, sheet.cols - 1)
      };
    }

    _isInRange(range, r, c) {
      return !!range && r >= range.r1 && r <= range.r2 && c >= range.c1 && c <= range.c2;
    }

    _isLightTheme() {
      return this.theme === "light" || this.theme === "ivory" || this.theme === "arctic";
    }

    _getPalette() {
      if (this.theme === "light") {
        return {
          isLight: true,
          bgTop: "#eef3f8",
          bgBottom: "#d8e3ef",
          floorFill: "rgba(255, 255, 255, 0.84)",
          floorStroke: "rgba(16, 124, 65, 0.34)",
          slabSideFront: "rgba(195, 209, 224, 0.96)",
          slabSideLeft: "rgba(216, 227, 238, 0.96)",
          slabSideRight: "rgba(172, 189, 208, 0.96)",
          slabSideBack: "rgba(160, 178, 198, 0.96)",
          slabRimHighlight: "rgba(16, 124, 65, 0.45)",
          stageFill: "rgba(198, 212, 228, 0.28)",
          stageBorder: "rgba(15, 35, 65, 0.14)",
          wallFill: "rgba(255, 255, 255, 0.32)",
          wallGrid: "rgba(35, 55, 80, 0.10)",
          wallLine: "rgba(16, 124, 65, 0.28)",
          wallLabel: "#334155",
          pillarSupport: "rgba(100, 116, 139, 0.38)",
          gridLine: "rgba(35, 55, 80, 0.13)",
          headerBg: "rgba(232, 240, 248, 0.95)",
          headerText: "#31445c",
          cellText: "#1c2a3a",
          labelBg: "rgba(255,255,255,0.88)",
          labelText: "#102030",
          posLow: { r: 26, g: 168, b: 108 },
          posHigh: { r: 12, g: 112, b: 196 },
          negLow: { r: 235, g: 92, b: 92 },
          negHigh: { r: 190, g: 32, b: 56 },
          selectStroke: "#107c41",
          selectText: "#ffffff",
          selectRgb: { r: 16, g: 124, b: 65 },
          rangeFill: "rgba(16, 124, 65, 0.14)",
          rangeStroke: "#107c41",
          hoverStroke: "#0284c7",
          arcColor: "#0284c7",
          arcCrossColor: "#d97706",
          depArcColor: "#059669",
          depCrossColor: "#7c3aed",
          surfaceLow: { r: 14, g: 116, b: 144 },
          surfaceMid: { r: 16, g: 185, b: 129 },
          surfaceHigh: { r: 250, g: 204, b: 21 },
          vertexColor: "#107c41",
          shadowAlpha: 0.15,
          axisText: "#334155",
          ambientGrid: "rgba(15, 35, 65, 0.07)"
        };
      }
      if (this.theme === "neon") {
        return {
          isLight: false,
          bgTop: "#030610",
          bgBottom: "#0a1228",
          floorFill: "rgba(10, 18, 38, 0.74)",
          floorStroke: "rgba(0, 230, 138, 0.48)",
          slabSideFront: "rgba(12, 24, 52, 0.94)",
          slabSideLeft: "rgba(18, 34, 70, 0.94)",
          slabSideRight: "rgba(8, 16, 38, 0.94)",
          slabSideBack: "rgba(6, 12, 30, 0.94)",
          slabRimHighlight: "rgba(0, 255, 157, 0.55)",
          stageFill: "rgba(8, 18, 42, 0.35)",
          stageBorder: "rgba(0, 230, 138, 0.18)",
          wallFill: "rgba(8, 18, 42, 0.24)",
          wallGrid: "rgba(56, 189, 248, 0.12)",
          wallLine: "rgba(0, 230, 138, 0.32)",
          wallLabel: "#7dd3fc",
          pillarSupport: "rgba(56, 189, 248, 0.35)",
          gridLine: "rgba(56, 189, 248, 0.18)",
          headerBg: "rgba(15, 26, 54, 0.92)",
          headerText: "#7dd3fc",
          cellText: "#d9f0ff",
          labelBg: "rgba(5, 10, 24, 0.82)",
          labelText: "#e6f9ff",
          posLow: { r: 0, g: 224, b: 142 },
          posHigh: { r: 56, g: 189, b: 248 },
          negLow: { r: 251, g: 113, b: 133 },
          negHigh: { r: 244, g: 63, b: 94 },
          selectStroke: "#00ff9d",
          selectText: "#030610",
          selectRgb: { r: 0, g: 230, b: 138 },
          rangeFill: "rgba(0, 255, 157, 0.14)",
          rangeStroke: "#00ff9d",
          hoverStroke: "#38bdf8",
          arcColor: "#38bdf8",
          arcCrossColor: "#fbbf24",
          depArcColor: "#00ff9d",
          depCrossColor: "#c084fc",
          surfaceLow: { r: 14, g: 116, b: 144 },
          surfaceMid: { r: 16, g: 185, b: 129 },
          surfaceHigh: { r: 250, g: 204, b: 21 },
          vertexColor: "#00e68a",
          shadowAlpha: 0.38,
          axisText: "#7dd3fc",
          ambientGrid: "rgba(0, 230, 138, 0.08)"
        };
      }
      if (this.theme === "bloomberg") {
        return {
          isLight: false,
          bgTop: "#08090c",
          bgBottom: "#111318",
          floorFill: "rgba(18, 20, 26, 0.84)",
          floorStroke: "rgba(255, 149, 0, 0.45)",
          slabSideFront: "rgba(22, 24, 31, 0.96)",
          slabSideLeft: "rgba(29, 32, 41, 0.96)",
          slabSideRight: "rgba(15, 17, 22, 0.96)",
          slabSideBack: "rgba(12, 13, 18, 0.96)",
          slabRimHighlight: "rgba(255, 159, 28, 0.62)",
          stageFill: "rgba(12, 14, 19, 0.48)",
          stageBorder: "rgba(255, 149, 0, 0.16)",
          wallFill: "rgba(16, 18, 24, 0.34)",
          wallGrid: "rgba(255, 149, 0, 0.11)",
          wallLine: "rgba(255, 149, 0, 0.28)",
          wallLabel: "#fbbf24",
          pillarSupport: "rgba(255, 149, 0, 0.32)",
          gridLine: "rgba(255, 176, 59, 0.14)",
          headerBg: "rgba(24, 27, 35, 0.95)",
          headerText: "#ffb74d",
          cellText: "#f3f4f6",
          labelBg: "rgba(10, 11, 15, 0.86)",
          labelText: "#fff7ed",
          posLow: { r: 255, g: 149, b: 0 },
          posHigh: { r: 255, g: 209, b: 102 },
          negLow: { r: 255, g: 92, b: 118 },
          negHigh: { r: 255, g: 59, b: 92 },
          selectStroke: "#ff9f1c",
          selectText: "#08090c",
          selectRgb: { r: 255, g: 159, b: 28 },
          rangeFill: "rgba(255, 159, 28, 0.16)",
          rangeStroke: "#ff9f1c",
          hoverStroke: "#38bdf8",
          arcColor: "#38bdf8",
          arcCrossColor: "#ffd166",
          depArcColor: "#22c55e",
          depCrossColor: "#c084fc",
          surfaceLow: { r: 180, g: 83, b: 9 },
          surfaceMid: { r: 255, g: 149, b: 0 },
          surfaceHigh: { r: 255, g: 209, b: 102 },
          vertexColor: "#ffd166",
          shadowAlpha: 0.38,
          axisText: "#ffb74d",
          ambientGrid: "rgba(255, 149, 0, 0.08)"
        };
      }
      if (this.theme === "ivory") {
        return {
          isLight: true,
          bgTop: "#f6f2ea",
          bgBottom: "#e9e2d3",
          floorFill: "rgba(252, 249, 243, 0.88)",
          floorStroke: "rgba(27, 94, 67, 0.36)",
          slabSideFront: "rgba(205, 198, 185, 0.96)",
          slabSideLeft: "rgba(222, 216, 204, 0.96)",
          slabSideRight: "rgba(182, 175, 162, 0.96)",
          slabSideBack: "rgba(168, 160, 148, 0.96)",
          slabRimHighlight: "rgba(27, 94, 67, 0.48)",
          stageFill: "rgba(218, 210, 196, 0.30)",
          stageBorder: "rgba(55, 65, 81, 0.14)",
          wallFill: "rgba(252, 249, 243, 0.42)",
          wallGrid: "rgba(45, 55, 72, 0.10)",
          wallLine: "rgba(27, 94, 67, 0.28)",
          wallLabel: "#1a202c",
          pillarSupport: "rgba(74, 85, 104, 0.36)",
          gridLine: "rgba(45, 55, 72, 0.14)",
          headerBg: "rgba(238, 232, 220, 0.96)",
          headerText: "#334155",
          cellText: "#1a202c",
          labelBg: "rgba(255, 253, 248, 0.92)",
          labelText: "#1a202c",
          posLow: { r: 27, g: 94, b: 67 },
          posHigh: { r: 29, g: 78, b: 137 },
          negLow: { r: 196, g: 78, b: 92 },
          negHigh: { r: 178, g: 58, b: 72 },
          selectStroke: "#1b5e43",
          selectText: "#ffffff",
          selectRgb: { r: 27, g: 94, b: 67 },
          rangeFill: "rgba(27, 94, 67, 0.15)",
          rangeStroke: "#1b5e43",
          hoverStroke: "#1d4e89",
          arcColor: "#1d4e89",
          arcCrossColor: "#b45309",
          depArcColor: "#1b5e43",
          depCrossColor: "#6d28d9",
          surfaceLow: { r: 27, g: 94, b: 67 },
          surfaceMid: { r: 42, g: 122, b: 108 },
          surfaceHigh: { r: 29, g: 78, b: 137 },
          vertexColor: "#1b5e43",
          shadowAlpha: 0.16,
          axisText: "#2d3748",
          ambientGrid: "rgba(45, 55, 72, 0.07)"
        };
      }
      if (this.theme === "obsidian") {
        return {
          isLight: false,
          bgTop: "#090807",
          bgBottom: "#161310",
          floorFill: "rgba(22, 19, 16, 0.84)",
          floorStroke: "rgba(212, 175, 55, 0.45)",
          slabSideFront: "rgba(26, 22, 18, 0.96)",
          slabSideLeft: "rgba(35, 30, 24, 0.96)",
          slabSideRight: "rgba(18, 15, 12, 0.96)",
          slabSideBack: "rgba(14, 12, 9, 0.96)",
          slabRimHighlight: "rgba(212, 175, 55, 0.62)",
          stageFill: "rgba(16, 13, 10, 0.48)",
          stageBorder: "rgba(212, 175, 55, 0.16)",
          wallFill: "rgba(20, 17, 13, 0.34)",
          wallGrid: "rgba(212, 175, 55, 0.11)",
          wallLine: "rgba(212, 175, 55, 0.28)",
          wallLabel: "#e8cf86",
          pillarSupport: "rgba(212, 175, 55, 0.32)",
          gridLine: "rgba(212, 175, 55, 0.15)",
          headerBg: "rgba(28, 24, 19, 0.95)",
          headerText: "#d8c38a",
          cellText: "#f6efe2",
          labelBg: "rgba(12, 10, 8, 0.86)",
          labelText: "#fdf6e7",
          posLow: { r: 212, g: 175, b: 55 },
          posHigh: { r: 245, g: 213, b: 122 },
          negLow: { r: 214, g: 72, b: 92 },
          negHigh: { r: 201, g: 42, b: 66 },
          selectStroke: "#f5d57a",
          selectText: "#090807",
          selectRgb: { r: 212, g: 175, b: 55 },
          rangeFill: "rgba(212, 175, 55, 0.16)",
          rangeStroke: "#f5d57a",
          hoverStroke: "#38bdf8",
          arcColor: "#38bdf8",
          arcCrossColor: "#f5d57a",
          depArcColor: "#34d399",
          depCrossColor: "#c084fc",
          surfaceLow: { r: 146, g: 108, b: 44 },
          surfaceMid: { r: 212, g: 175, b: 55 },
          surfaceHigh: { r: 245, g: 213, b: 122 },
          vertexColor: "#f5d57a",
          shadowAlpha: 0.40,
          axisText: "#d8c38a",
          ambientGrid: "rgba(212, 175, 55, 0.075)"
        };
      }
      if (this.theme === "arctic") {
        return {
          isLight: true,
          bgTop: "#e8f1fa",
          bgBottom: "#d2e3f5",
          floorFill: "rgba(248, 252, 255, 0.88)",
          floorStroke: "rgba(29, 78, 216, 0.36)",
          slabSideFront: "rgba(191, 214, 238, 0.96)",
          slabSideLeft: "rgba(214, 231, 248, 0.96)",
          slabSideRight: "rgba(165, 194, 224, 0.96)",
          slabSideBack: "rgba(150, 181, 214, 0.96)",
          slabRimHighlight: "rgba(29, 78, 216, 0.50)",
          stageFill: "rgba(186, 212, 238, 0.28)",
          stageBorder: "rgba(29, 78, 216, 0.18)",
          wallFill: "rgba(248, 252, 255, 0.44)",
          wallGrid: "rgba(29, 78, 216, 0.12)",
          wallLine: "rgba(29, 78, 216, 0.30)",
          wallLabel: "#1e3a8a",
          pillarSupport: "rgba(29, 78, 216, 0.34)",
          gridLine: "rgba(29, 78, 216, 0.16)",
          headerBg: "rgba(226, 239, 252, 0.96)",
          headerText: "#1e3a8a",
          cellText: "#0f172a",
          labelBg: "rgba(255, 255, 255, 0.92)",
          labelText: "#0f172a",
          posLow: { r: 29, g: 78, b: 216 },
          posHigh: { r: 6, g: 182, b: 212 },
          negLow: { r: 244, g: 63, b: 94 },
          negHigh: { r: 225, g: 29, b: 72 },
          selectStroke: "#1d4ed8",
          selectText: "#ffffff",
          selectRgb: { r: 29, g: 78, b: 216 },
          rangeFill: "rgba(29, 78, 216, 0.14)",
          rangeStroke: "#1d4ed8",
          hoverStroke: "#06b6d4",
          arcColor: "#0284c7",
          arcCrossColor: "#d97706",
          depArcColor: "#059669",
          depCrossColor: "#7c3aed",
          surfaceLow: { r: 29, g: 78, b: 216 },
          surfaceMid: { r: 14, g: 132, b: 214 },
          surfaceHigh: { r: 6, g: 182, b: 212 },
          vertexColor: "#06b6d4",
          shadowAlpha: 0.15,
          axisText: "#1e3a8a",
          ambientGrid: "rgba(29, 78, 216, 0.09)"
        };
      }
      // Executive Dark (default)
      return {
        isLight: false,
        bgTop: "#0a1019",
        bgBottom: "#121e2e",
        floorFill: "rgba(20, 30, 44, 0.80)",
        floorStroke: "rgba(33, 163, 102, 0.46)",
        slabSideFront: "rgba(22, 33, 49, 0.96)",
        slabSideLeft: "rgba(30, 44, 64, 0.96)",
        slabSideRight: "rgba(16, 24, 37, 0.96)",
        slabSideBack: "rgba(13, 20, 31, 0.96)",
        slabRimHighlight: "rgba(34, 197, 94, 0.50)",
        stageFill: "rgba(15, 23, 36, 0.42)",
        stageBorder: "rgba(148, 163, 184, 0.14)",
        wallFill: "rgba(15, 23, 36, 0.28)",
        wallGrid: "rgba(148, 163, 184, 0.12)",
        wallLine: "rgba(34, 197, 94, 0.28)",
        wallLabel: "#94a3b8",
        pillarSupport: "rgba(148, 163, 184, 0.32)",
        gridLine: "rgba(148, 163, 184, 0.16)",
        headerBg: "rgba(25, 36, 52, 0.94)",
        headerText: "#94a3b8",
        cellText: "#e2e8f0",
        labelBg: "rgba(12, 18, 28, 0.82)",
        labelText: "#f1f5f9",
        posLow: { r: 24, g: 175, b: 110 },
        posHigh: { r: 56, g: 189, b: 248 },
        negLow: { r: 244, g: 100, b: 100 },
        negHigh: { r: 220, g: 38, b: 68 },
        selectStroke: "#22c55e",
        selectText: "#ffffff",
        selectRgb: { r: 34, g: 197, b: 94 },
        rangeFill: "rgba(34, 197, 94, 0.16)",
        rangeStroke: "#22c55e",
        hoverStroke: "#38bdf8",
        arcColor: "#38bdf8",
        arcCrossColor: "#f59e0b",
        depArcColor: "#10b981",
        depCrossColor: "#a855f7",
        surfaceLow: { r: 14, g: 116, b: 144 },
        surfaceMid: { r: 16, g: 185, b: 129 },
        surfaceHigh: { r: 250, g: 204, b: 21 },
        vertexColor: "#00e68a",
        shadowAlpha: 0.30,
        axisText: "#94a3b8",
        ambientGrid: "rgba(148, 163, 184, 0.065)"
      };
    }

    _startLoop() {
      if (typeof requestAnimationFrame === "undefined") return;
      const tick = (ts) => {
        const dt = Math.min(0.05, Math.max(0.001, (ts - this.lastTs) / 1000));
        this.lastTs = ts;
        this.time += dt;

        // Smooth camera interpolation
        const ease = 1 - Math.pow(0.001, dt);
        if (this.autoOrbit) {
          this.cam.targetYaw += dt * 0.34;
        }
        this.cam.yaw = lerp(this.cam.yaw, this.cam.targetYaw, ease);
        this.cam.pitch = lerp(this.cam.pitch, this.cam.targetPitch, ease);
        this.cam.zoom = lerp(this.cam.zoom, this.cam.targetZoom, ease);
        this.cam.panX = lerp(this.cam.panX, this.cam.targetPanX, ease);
        this.cam.panY = lerp(this.cam.panY, this.cam.targetPanY, ease);

        this.render(dt);
        requestAnimationFrame(tick);
      };
      requestAnimationFrame(tick);
    }

    render(dt) {
      const ctx = this.ctx;
      const pal = this._getPalette();

      ctx.save();
      ctx.scale(this.dpr, this.dpr);

      // Background radial glow
      const grad = ctx.createRadialGradient(
        this.width * 0.5,
        this.height * 0.4,
        40,
        this.width * 0.5,
        this.height * 0.5,
        Math.max(this.width, this.height) * 0.78
      );
      grad.addColorStop(0, pal.bgBottom);
      grad.addColorStop(1, pal.bgTop);
      ctx.fillStyle = grad;
      ctx.fillRect(0, 0, this.width, this.height);

      if (!this.workbook || !this.evaluated) {
        ctx.restore();
        return;
      }

      // Subtle infinite horizon floor grid for 3D depth cue
      this._drawAmbientHorizon(ctx, pal);

      // Update animated heights
      const hEase = 1 - Math.pow(0.0005, dt || 0.016);
      const isMultiSheetMode = this.viewMode === "stacked" || this.viewMode === "cube";
      const sheetIndices = isMultiSheetMode
        ? this.workbook.sheets.map((_, i) => i)
        : [this.activeSheetIndex];

      const maxAbsBySheet = new Map();
      for (const sIdx of sheetIndices) {
        const m = this._computeMaxAbs(sIdx);
        maxAbsBySheet.set(sIdx, m);
        const sheet = this.workbook.sheets[sIdx];
        for (let r = 0; r < sheet.rows; r++) {
          for (let c = 0; c < sheet.cols; c++) {
            const k = `${sIdx}:${r}:${c}`;
            const target = this._getTargetHeight(sIdx, r, c, m);
            const cur = this.animHeights.has(k) ? this.animHeights.get(k) : 0;
            this.animHeights.set(k, lerp(cur, target, hEase));
          }
        }
      }

      // Reset hit regions for this frame (drawn back-to-front -> end of array is closest)
      this.hitRegions = [];

      // Build precedent & dependent lookup maps for bidirectional highlights & arcs
      const selEval = this.evaluated[this.selected.sheetIndex]?.[this.selected.row]?.[this.selected.col];
      const precedentMap = new Map();
      const dependentMap = new Map();
      if (this.showLinks && selEval) {
        if (selEval.precedents) {
          for (const p of selEval.precedents) {
            precedentMap.set(`${p.sheetIndex}:${p.row}:${p.col}`, {
              isCrossSheet: p.sheetIndex !== this.selected.sheetIndex
            });
          }
        }
        if (selEval.dependents) {
          for (const d of selEval.dependents) {
            dependentMap.set(`${d.sheetIndex}:${d.row}:${d.col}`, {
              isCrossSheet: d.sheetIndex !== this.selected.sheetIndex
            });
          }
        }
      }

      if (this.viewMode === "cube") {
        this._drawCubeMode(ctx, pal, maxAbsBySheet, precedentMap, dependentMap);
      } else if (this.viewMode === "surface") {
        this._drawSheetBase(ctx, pal, this.activeSheetIndex, 0, 1.0, precedentMap, dependentMap);
        this._drawValueScaleWall(ctx, pal, this.activeSheetIndex, 0, maxAbsBySheet.get(this.activeSheetIndex));
        this._drawRippleRing(ctx, pal, 0);
        this._drawSurfaceMode(ctx, pal, this.activeSheetIndex, maxAbsBySheet.get(this.activeSheetIndex), precedentMap, dependentMap);
        this._drawSelectedRangeBox(ctx, pal, this.activeSheetIndex, 0, 1.0);
      } else {
        if (this.viewMode === "stacked") {
          this._drawStackedSupportColumns(ctx, pal, "back");
        }
        // Draw sheets bottom-to-top in stacked mode (or just active sheet)
        for (const sIdx of sheetIndices) {
          const yBase = this._getSheetBaseY(sIdx);
          const isCurrent = sIdx === this.activeSheetIndex;
          const alpha = this.viewMode === "stacked" ? (isCurrent ? 0.96 : 0.78) : 1.0;

          // Pass 1: Negative bars plunging BELOW the translucent glass floor
          this._drawPillarsOnSheet(ctx, pal, sIdx, yBase, maxAbsBySheet.get(sIdx), alpha, precedentMap, dependentMap, "negative");
          // Pass 2: Solid 3D extruded plinth + glass floor slab, headers, grid lines & text tiles
          this._drawSheetBase(ctx, pal, sIdx, yBase, alpha, precedentMap, dependentMap);
          // Vertical value scale back-wall in Pillars mode (camera-aware, always behind bars)
          if (this.viewMode === "pillars") {
            this._drawValueScaleWall(ctx, pal, sIdx, yBase, maxAbsBySheet.get(sIdx));
          }
          if (isCurrent) this._drawRippleRing(ctx, pal, yBase);
          // Pass 3: Waterline collars for negative bars + Positive pillars rising ABOVE floor + labels
          this._drawPillarsOnSheet(ctx, pal, sIdx, yBase, maxAbsBySheet.get(sIdx), alpha, precedentMap, dependentMap, "positive");
          // Pass 4: Multi-cell glowing Excel-green 3D range selection box
          this._drawSelectedRangeBox(ctx, pal, sIdx, yBase, alpha);
        }
        if (this.viewMode === "stacked") {
          this._drawStackedSupportColumns(ctx, pal, "front");
        }
      }

      // Draw bidirectional glowing 3D formula dependency arcs on top!
      if (this.showLinks && selEval) {
        const hasPrec = selEval.precedents && selEval.precedents.length > 0;
        const hasDep = selEval.dependents && selEval.dependents.length > 0;
        if (hasPrec || hasDep) {
          this._drawFormulaArcs(ctx, pal, selEval);
        }
      }

      ctx.restore();
    }

    _drawRippleRing(ctx, pal, yBase) {
      const elapsed = this.time - this.rippleStartTime;
      if (elapsed < 0 || elapsed > 0.85) return;
      const t = elapsed / 0.85;
      const radius = 0.6 + t * 6.5;
      const alpha = (1 - t) * (1 - t) * 0.55;
      const steps = 40;
      ctx.save();
      ctx.beginPath();
      for (let i = 0; i <= steps; i++) {
        const ang = (i / steps) * Math.PI * 2;
        const pt = this.project(Math.cos(ang) * radius, yBase + 0.03, Math.sin(ang) * radius);
        if (i === 0) ctx.moveTo(pt.x, pt.y);
        else ctx.lineTo(pt.x, pt.y);
      }
      ctx.strokeStyle = pal.selectStroke;
      ctx.globalAlpha = alpha;
      ctx.lineWidth = 2.4 * (1 - t * 0.5);
      ctx.stroke();
      ctx.restore();
    }

    _getGroundY() {
      if (!this.workbook) return -0.32;
      if (this.viewMode === "stacked") {
        return this._getSheetBaseY(0) - 0.65;
      }
      if (this.viewMode === "cube") {
        return this._getSheetBaseY(0) - 0.92;
      }
      return this.viewMode === "flat" ? -0.10 : -0.32;
    }

    _getDominantFormat(sIdx) {
      const sheet = this.workbook?.sheets?.[sIdx];
      const evalSheet = this.evaluated?.[sIdx];
      if (!sheet || !evalSheet) return "number";
      const counts = { currency: 0, percent: 0, multiple: 0, number: 0 };
      for (let r = 0; r < sheet.rows; r++) {
        for (let c = 0; c < sheet.cols; c++) {
          if (evalSheet[r][c].numericValue === null) continue;
          const fmt = sheet.cells[r][c].fmt;
          if (fmt && counts[fmt] !== undefined) counts[fmt]++;
        }
      }
      let best = "number";
      let bestCount = 0;
      for (const k of ["currency", "percent", "multiple", "number"]) {
        if (counts[k] > bestCount) {
          bestCount = counts[k];
          best = k;
        }
      }
      return best;
    }

    _getNiceTicks(maxAbs) {
      if (!maxAbs || maxAbs <= 0) return [0, 1];
      const rawStep = maxAbs / 4;
      const pow10 = Math.pow(10, Math.floor(Math.log10(rawStep)));
      const norm = rawStep / pow10;
      let mult = 1;
      if (norm <= 1.1) mult = 1;
      else if (norm <= 2.2) mult = 2;
      else if (norm <= 3.0) mult = 2.5;
      else if (norm <= 5.5) mult = 5;
      else mult = 10;
      const step = pow10 * mult;
      const ticks = [0];
      for (let v = step; v <= maxAbs * 1.01 && ticks.length < 6; v += step) {
        ticks.push(v);
      }
      if (ticks[ticks.length - 1] < maxAbs * 0.82) {
        ticks.push(maxAbs);
      }
      return ticks;
    }

    _formatScaleTick(val, fmt) {
      if (Math.abs(val) < 1e-9) {
        if (fmt === "currency") return "$0";
        if (fmt === "percent") return "0%";
        if (fmt === "multiple") return "0x";
        return "0";
      }
      if (typeof ExcelEngine !== "undefined" && ExcelEngine.formatCompact) {
        return ExcelEngine.formatCompact({ numericValue: val, value: val, error: null }, fmt);
      }
      return String(Math.round(val));
    }

    _drawAmbientHorizon(ctx, pal) {
      const yFloor = this._getGroundY();
      const extent = 11.5;
      const step = 1.65;

      // Grounded architectural stage floor plane
      const stagePts = [
        this.project(-extent, yFloor, -extent),
        this.project(extent, yFloor, -extent),
        this.project(extent, yFloor, extent),
        this.project(-extent, yFloor, extent)
      ];
      this._drawQuad(ctx, stagePts, pal.stageFill, pal.stageBorder, 1.2);

      // Perspective stage grid lines
      ctx.strokeStyle = pal.ambientGrid;
      ctx.lineWidth = 1;
      ctx.beginPath();
      for (let i = -extent; i <= extent + 0.01; i += step) {
        const a = this.project(i, yFloor, -extent);
        const b = this.project(i, yFloor, extent);
        ctx.moveTo(a.x, a.y);
        ctx.lineTo(b.x, b.y);

        const c = this.project(-extent, yFloor, i);
        const d = this.project(extent, yFloor, i);
        ctx.moveTo(c.x, c.y);
        ctx.lineTo(d.x, d.y);
      }
      ctx.stroke();

      // Soft architectural stage drop-shadow directly beneath the workbook footprint
      if (this.workbook && this.workbook.sheets.length > 0) {
        const cellSize = 1.05;
        let maxCols = 1, maxRows = 1;
        if (this.viewMode === "stacked" || this.viewMode === "cube") {
          const b = this._getCubeBounds();
          maxCols = b.maxCols;
          maxRows = b.maxRows;
        } else {
          const s = this.workbook.sheets[this.activeSheetIndex] || this.workbook.sheets[0];
          maxCols = s.cols;
          maxRows = s.rows;
        }
        const halfW = (maxCols * cellSize) * 0.5;
        const halfD = (maxRows * cellSize) * 0.5;
        const hdrPad = this.viewMode === "cube" ? 0.45 : 0.72;
        const pad = 0.36;

        // Soft diffused outer shadow + crisp inner ambient occlusion under plinth
        const outerSh = [
          this.project(-halfW - hdrPad - pad, yFloor + 0.004, -halfD - hdrPad - pad),
          this.project(halfW + 0.25 + pad, yFloor + 0.004, -halfD - hdrPad - pad),
          this.project(halfW + 0.25 + pad, yFloor + 0.004, halfD + 0.25 + pad),
          this.project(-halfW - hdrPad - pad, yFloor + 0.004, halfD + 0.25 + pad)
        ];
        const innerSh = [
          this.project(-halfW - hdrPad - 0.04, yFloor + 0.006, -halfD - hdrPad - 0.04),
          this.project(halfW + 0.24, yFloor + 0.006, -halfD - hdrPad - 0.04),
          this.project(halfW + 0.24, yFloor + 0.006, halfD + 0.24),
          this.project(-halfW - hdrPad - 0.04, yFloor + 0.006, halfD + 0.24)
        ];
        this._drawQuad(ctx, outerSh, `rgba(0, 0, 0, ${(pal.shadowAlpha * 0.55).toFixed(3)})`, null, 0);
        this._drawQuad(ctx, innerSh, `rgba(0, 0, 0, ${(pal.shadowAlpha * 0.95).toFixed(3)})`, null, 0);
      }
    }

    _drawStackedSupportColumns(ctx, pal, layerSide) {
      if (!this.workbook || this.workbook.sheets.length === 0) return;
      const { maxCols, maxRows, nSheets } = this._getCubeBounds();
      const cellSize = 1.05;
      const halfW = (maxCols * cellSize) * 0.5;
      const halfD = (maxRows * cellSize) * 0.5;
      const hdrPad = 0.68;

      const xMin = -halfW - hdrPad + 0.08;
      const xMax = halfW + 0.12;
      const zMin = -halfD - hdrPad + 0.08;
      const zMax = halfD + 0.12;
      const yGround = this._getGroundY();
      const yTop = this._getSheetBaseY(nSheets - 1) + 0.55;

      const centerDepth = this.project(0, yGround, 0).depth;
      const corners = [
        { x: xMin, z: zMin, isPrimary: true },
        { x: xMax, z: zMin, isPrimary: false },
        { x: xMax, z: zMax, isPrimary: false },
        { x: xMin, z: zMax, isPrimary: false }
      ];

      ctx.save();
      for (const col of corners) {
        const d = this.project(col.x, yGround, col.z).depth;
        const isBack = d >= centerDepth;
        if ((layerSide === "back" && !isBack) || (layerSide === "front" && isBack)) continue;

        const pBot = this.project(col.x, yGround, col.z);
        const pTop = this.project(col.x, yTop, col.z);

        // Grounded architectural base foot-pad on stage floor
        const fp = 0.16;
        const padPts = [
          this.project(col.x - fp, yGround + 0.01, col.z - fp),
          this.project(col.x + fp, yGround + 0.01, col.z - fp),
          this.project(col.x + fp, yGround + 0.01, col.z + fp),
          this.project(col.x - fp, yGround + 0.01, col.z + fp)
        ];
        this._drawQuad(ctx, padPts, pal.pillarSupport, pal.floorStroke, 1);

        // Vertical glass support column shaft
        ctx.strokeStyle = pal.pillarSupport;
        ctx.lineWidth = layerSide === "back" ? 2.4 : 1.5;
        ctx.globalAlpha = layerSide === "back" ? 0.85 : 0.42;
        ctx.beginPath();
        ctx.moveTo(pBot.x, pBot.y);
        ctx.lineTo(pTop.x, pTop.y);
        ctx.stroke();

        // Subtle luminous sheet-mount collar rings at every sheet level
        for (let sIdx = 0; sIdx < nSheets; sIdx++) {
          const sy = this._getSheetBaseY(sIdx);
          const ringPt = this.project(col.x, sy - 0.02, col.z);
          const sRgb = hexToRgb(this.workbook.sheets[sIdx].color || "#22c55e");
          ctx.fillStyle = rgbStr(sRgb.r, sRgb.g, sRgb.b, layerSide === "back" ? 0.78 : 0.48);
          ctx.beginPath();
          ctx.arc(ringPt.x, ringPt.y, 2.8, 0, Math.PI * 2);
          ctx.fill();
        }

        // Clean Y-axis label atop the primary back-left vertical column
        if (col.isPrimary) {
          ctx.globalAlpha = 0.92;
          ctx.fillStyle = pal.axisText;
          ctx.font = `700 10px -apple-system, sans-serif`;
          ctx.textAlign = "center";
          ctx.textBaseline = "bottom";
          ctx.fillText("SHEETS (Y)", pTop.x, pTop.y - 6);
        }
      }
      ctx.restore();
    }

    _drawValueScaleWall(ctx, pal, sIdx, yBase, maxAbs) {
      const sheet = this.workbook?.sheets?.[sIdx];
      if (!sheet || !maxAbs || maxAbs <= 0) return;
      const maxH = 3.25 * this.heightScale;
      if (maxH < 0.15) return;

      const cellSize = 1.05;
      const halfW = (sheet.cols * cellSize) * 0.5;
      const halfD = (sheet.rows * cellSize) * 0.5;

      // Pick the two table edges FARTHEST from camera so scale walls never occlude pillars
      const depthN = this.project(0, yBase, -halfD).depth;
      const depthS = this.project(0, yBase, halfD).depth;
      const depthW = this.project(-halfW, yBase, 0).depth;
      const depthE = this.project(halfW, yBase, 0).depth;

      const zBack = depthN >= depthS ? -halfD : halfD;
      const zFront = -zBack;
      const xBack = depthW >= depthE ? -halfW : halfW;
      const xFront = -xBack;

      const yTop = yBase + maxH;

      ctx.save();

      // 1. Two translucent vertical glass backdrop panels meeting at back corner (xBack, zBack)
      const wallA = [
        this.project(xFront, yBase, zBack),
        this.project(xBack, yBase, zBack),
        this.project(xBack, yTop, zBack),
        this.project(xFront, yTop, zBack)
      ];
      const wallB = [
        this.project(xBack, yBase, zBack),
        this.project(xBack, yBase, zFront),
        this.project(xBack, yTop, zFront),
        this.project(xBack, yTop, zBack)
      ];
      this._drawQuad(ctx, wallA, pal.wallFill, pal.wallGrid, 1);
      this._drawQuad(ctx, wallB, pal.wallFill, pal.wallGrid, 1);

      // 2. Subtle vertical architectural column/row guidelines on the back walls
      ctx.strokeStyle = pal.wallGrid;
      ctx.lineWidth = 0.8;
      ctx.beginPath();
      for (let c = 1; c < sheet.cols; c++) {
        const gx = -halfW + c * cellSize;
        const p0 = this.project(gx, yBase, zBack);
        const p1 = this.project(gx, yTop, zBack);
        ctx.moveTo(p0.x, p0.y);
        ctx.lineTo(p1.x, p1.y);
      }
      for (let r = 1; r < sheet.rows; r++) {
        const gz = -halfD + r * cellSize;
        const p0 = this.project(xBack, yBase, gz);
        const p1 = this.project(xBack, yTop, gz);
        ctx.moveTo(p0.x, p0.y);
        ctx.lineTo(p1.x, p1.y);
      }
      ctx.stroke();

      // 3. Real formatted elevation tick marks matching exact pillar height mapping
      const fmt = this._getDominantFormat(sIdx);
      const ticks = this._getNiceTicks(maxAbs);

      // Choose the left-most outer corner on screen for clean non-overlapping tick labels
      const leftCornerA = this.project(xFront, yBase, zBack);
      const leftCornerB = this.project(xBack, yBase, zFront);
      const labelOnWallA = leftCornerA.x <= leftCornerB.x;

      for (let i = 0; i < ticks.length; i++) {
        const val = ticks[i];
        const norm = clamp(val / maxAbs, 0, 1);
        const yTick = yBase + Math.pow(norm, 0.78) * maxH;

        const pa0 = this.project(xFront, yTick, zBack);
        const pCorner = this.project(xBack, yTick, zBack);
        const pb1 = this.project(xBack, yTick, zFront);

        ctx.strokeStyle = i === 0 ? pal.floorStroke : pal.wallLine;
        ctx.lineWidth = i === 0 ? 1.4 : 1.0;
        ctx.beginPath();
        ctx.moveTo(pa0.x, pa0.y);
        ctx.lineTo(pCorner.x, pCorner.y);
        ctx.lineTo(pb1.x, pb1.y);
        ctx.stroke();

        // Crisp formatted elevation tick label on the outer left vertical post
        const anchor = labelOnWallA ? pa0 : pb1;
        const label = this._formatScaleTick(val, fmt);
        ctx.fillStyle = pal.wallLabel;
        ctx.font = `700 10px "SF Mono", ui-monospace, monospace`;
        ctx.textAlign = "right";
        ctx.textBaseline = "middle";
        ctx.fillText(label, anchor.x - 8, anchor.y);

        // Short tick notch
        ctx.beginPath();
        ctx.moveTo(anchor.x - 4, anchor.y);
        ctx.lineTo(anchor.x, anchor.y);
        ctx.strokeStyle = pal.wallLabel;
        ctx.lineWidth = 1.2;
        ctx.stroke();
      }

      // Vertical axis title atop the labeled outer post
      const topAnchor = labelOnWallA
        ? this.project(xFront, yTop + 0.25, zBack)
        : this.project(xBack, yTop + 0.25, zFront);
      const unitHint =
        fmt === "currency" ? "VALUE ($)" : fmt === "percent" ? "VALUE (%)" : fmt === "multiple" ? "VALUE (x)" : "VALUE (Y)";
      ctx.fillStyle = pal.selectStroke;
      ctx.font = `800 10px -apple-system, sans-serif`;
      ctx.textAlign = "right";
      ctx.textBaseline = "bottom";
      ctx.fillText(unitHint, topAnchor.x - 4, topAnchor.y);

      ctx.restore();
    }

    _drawQuad(ctx, pts, fill, stroke, lineWidth) {
      ctx.beginPath();
      ctx.moveTo(pts[0].x, pts[0].y);
      for (let i = 1; i < pts.length; i++) ctx.lineTo(pts[i].x, pts[i].y);
      ctx.closePath();
      if (fill) {
        ctx.fillStyle = fill;
        ctx.fill();
      }
      if (stroke) {
        ctx.strokeStyle = stroke;
        ctx.lineWidth = lineWidth || 1;
        ctx.stroke();
      }
    }

    _drawSheetBase(ctx, pal, sIdx, yBase, alpha, precedentMap, dependentMap) {
      const sheet = this.workbook.sheets[sIdx];
      const evalSheet = this.evaluated[sIdx];
      const cellSize = 1.05;
      const halfW = (sheet.cols * cellSize) * 0.5;
      const halfD = (sheet.rows * cellSize) * 0.5;
      const hdrPad = 0.68;

      const sheetRgb = hexToRgb(sheet.color || "#22c55e");
      const range = this._getNormalizedRange(sIdx);
      const maxAbs = this.viewMode === "flat" ? this._computeMaxAbs(sIdx) : 1;

      // Solid 3D extruded architectural base slab (with visible front/side bevel thickness)
      const xMin = -halfW - hdrPad;
      const xMax = halfW + 0.2;
      const zMin = -halfD - hdrPad;
      const zMax = halfD + 0.2;
      const ySlabTop = yBase - 0.02;
      const slabThick = this.viewMode === "stacked" ? 0.14 : this.viewMode === "flat" ? 0.08 : 0.28;
      const ySlabBot = ySlabTop - slabThick;

      const t00 = this.project(xMin, ySlabTop, zMin);
      const t10 = this.project(xMax, ySlabTop, zMin);
      const t11 = this.project(xMax, ySlabTop, zMax);
      const t01 = this.project(xMin, ySlabTop, zMax);

      const b00 = this.project(xMin, ySlabBot, zMin);
      const b10 = this.project(xMax, ySlabBot, zMin);
      const b11 = this.project(xMax, ySlabBot, zMax);
      const b01 = this.project(xMin, ySlabBot, zMax);

      const slabPts = [t00, t10, t11, t01];

      ctx.save();
      ctx.globalAlpha = alpha;
      const strokeCol =
        this.viewMode === "stacked"
          ? rgbStr(sheetRgb.r, sheetRgb.g, sheetRgb.b, sIdx === this.activeSheetIndex ? 0.85 : 0.45)
          : pal.floorStroke;

      // Draw visible extruded side skirt faces of the 3D plinth (outward-wound)
      const skirtFaces = [
        { pts: [t01, t11, b11, b01], fill: pal.slabSideFront }, // front (+z)
        { pts: [t10, t00, b00, b10], fill: pal.slabSideBack },  // back (-z)
        { pts: [t11, t10, b10, b11], fill: pal.slabSideRight }, // right (+x)
        { pts: [t00, t01, b01, b00], fill: pal.slabSideLeft }   // left (-x)
      ];
      for (const sf of skirtFaces) {
        if (!isFrontFacing(sf.pts)) continue;
        this._drawQuad(ctx, sf.pts, sf.fill, strokeCol, 1.0);
        // Subtle machined top chamfer accent along visible front/side edge
        ctx.beginPath();
        ctx.moveTo(sf.pts[0].x, sf.pts[0].y);
        ctx.lineTo(sf.pts[1].x, sf.pts[1].y);
        ctx.strokeStyle = this.viewMode === "stacked"
          ? rgbStr(sheetRgb.r, sheetRgb.g, sheetRgb.b, 0.72)
          : pal.slabRimHighlight;
        ctx.lineWidth = 1.6;
        ctx.stroke();
      }

      // Top glass deck of the extruded slab
      this._drawQuad(ctx, slabPts, pal.floorFill, strokeCol, sIdx === this.activeSheetIndex ? 2 : 1.2);

      // Subtle glass bevel rim along lit left/front edges of deck
      ctx.beginPath();
      ctx.moveTo(t00.x, t00.y);
      ctx.lineTo(t01.x, t01.y);
      ctx.lineTo(t11.x, t11.y);
      ctx.strokeStyle = pal.isLight ? "rgba(255,255,255,0.75)" : "rgba(255,255,255,0.16)";
      ctx.lineWidth = 1;
      ctx.stroke();

      // Clean X (Columns) & Z (Rows) axis labels along the grounded deck edges
      if (this.viewMode === "pillars" || this.viewMode === "surface" || (this.viewMode === "stacked" && sIdx === 0)) {
        const colAxisPt = this.project(0, yBase + 0.02, zMin - 0.34);
        const rowAxisPt = this.project(xMin - 0.42, yBase + 0.02, 0);
        ctx.fillStyle = pal.axisText;
        ctx.font = `700 10px -apple-system, sans-serif`;
        ctx.textAlign = "center";
        ctx.textBaseline = "middle";
        ctx.fillText("COLS (X)", colAxisPt.x, colAxisPt.y);
        ctx.fillText("ROWS (Z)", rowAxisPt.x, rowAxisPt.y);
      }

      const selRgb = pal.selectRgb || { r: 34, g: 197, b: 94 };

      // Column headers (A, B, C...)
      for (let c = 0; c < sheet.cols; c++) {
        const cx = -halfW + (c + 0.5) * cellSize;
        const z0 = -halfD - hdrPad + 0.06;
        const z1 = -halfD - 0.03;
        const q = [
          this.project(cx - cellSize * 0.48, yBase, z0),
          this.project(cx + cellSize * 0.48, yBase, z0),
          this.project(cx + cellSize * 0.48, yBase, z1),
          this.project(cx - cellSize * 0.48, yBase, z1)
        ];
        const isColSel =
          (this.selected.sheetIndex === sIdx && this.selected.col === c) ||
          (range && c >= range.c1 && c <= range.c2);
        this._drawQuad(
          ctx,
          q,
          isColSel ? rgbStr(selRgb.r, selRgb.g, selRgb.b, 0.32) : pal.headerBg,
          pal.gridLine,
          1
        );
        const center = this.project(cx, yBase, (z0 + z1) * 0.5);
        ctx.fillStyle = isColSel ? pal.selectStroke : pal.headerText;
        ctx.font = `700 ${clamp(Math.round(center.scale * 0.26), 9, 14)}px -apple-system, sans-serif`;
        ctx.textAlign = "center";
        ctx.textBaseline = "middle";
        ctx.fillText(ExcelEngine.colToLetter(c), center.x, center.y);
      }

      // Row headers (1, 2, 3...)
      for (let r = 0; r < sheet.rows; r++) {
        const cz = -halfD + (r + 0.5) * cellSize;
        const x0 = -halfW - hdrPad + 0.06;
        const x1 = -halfW - 0.03;
        const q = [
          this.project(x0, yBase, cz - cellSize * 0.48),
          this.project(x1, yBase, cz - cellSize * 0.48),
          this.project(x1, yBase, cz + cellSize * 0.48),
          this.project(x0, yBase, cz + cellSize * 0.48)
        ];
        const isRowSel =
          (this.selected.sheetIndex === sIdx && this.selected.row === r) ||
          (range && r >= range.r1 && r <= range.r2);
        this._drawQuad(
          ctx,
          q,
          isRowSel ? rgbStr(selRgb.r, selRgb.g, selRgb.b, 0.32) : pal.headerBg,
          pal.gridLine,
          1
        );
        const center = this.project((x0 + x1) * 0.5, yBase, cz);
        ctx.fillStyle = isRowSel ? pal.selectStroke : pal.headerText;
        ctx.font = `700 ${clamp(Math.round(center.scale * 0.25), 9, 13)}px -apple-system, sans-serif`;
        ctx.textAlign = "center";
        ctx.textBaseline = "middle";
        ctx.fillText(String(r + 1), center.x, center.y);
      }

      // Sheet floating tab tag in Stacked 3D mode
      if (this.viewMode === "stacked") {
        const tagPt = this.project(halfW + 0.85, yBase + 0.1, -halfD * 0.5);
        ctx.fillStyle = rgbStr(sheetRgb.r, sheetRgb.g, sheetRgb.b, 0.92);
        const fontSize = clamp(Math.round(tagPt.scale * 0.26), 11, 15);
        ctx.font = `800 ${fontSize}px -apple-system, sans-serif`;
        ctx.textAlign = "left";
        ctx.textBaseline = "middle";
        ctx.fillText(`▸ ${sheet.name}`, tagPt.x, tagPt.y);
      }

      // Individual cell tiles on the glass floor (and text labels for non-numeric header cells)
      for (let r = 0; r < sheet.rows; r++) {
        for (let c = 0; c < sheet.cols; c++) {
          const cx = -halfW + (c + 0.5) * cellSize;
          const cz = -halfD + (r + 0.5) * cellSize;
          const pad = cellSize * 0.49;

          const tilePts = [
            this.project(cx - pad, yBase, cz - pad),
            this.project(cx + pad, yBase, cz - pad),
            this.project(cx + pad, yBase, cz + pad),
            this.project(cx - pad, yBase, cz + pad)
          ];

          const cellKey = `${sIdx}:${r}:${c}`;
          const isSel = this.selected.sheetIndex === sIdx && this.selected.row === r && this.selected.col === c;
          const isInRng = this._isInRange(range, r, c);
          const isHov = this.hovered && this.hovered.sheetIndex === sIdx && this.hovered.row === r && this.hovered.col === c;
          const precInfo = precedentMap.get(cellKey);
          const depInfo = dependentMap.get(cellKey);
          const res = evalSheet[r][c];
          const isTextHeader = (r === 0 || c === 0) && res.numericValue === null && res.value !== "";

          let fill = null;
          if (isSel) {
            fill = rgbStr(selRgb.r, selRgb.g, selRgb.b, 0.30);
          } else if (isInRng) {
            fill = pal.rangeFill;
          } else if (precInfo) {
            fill = precInfo.isCrossSheet ? "rgba(245, 158, 11, 0.26)" : "rgba(56, 189, 248, 0.24)";
          } else if (depInfo) {
            fill = depInfo.isCrossSheet ? "rgba(168, 85, 247, 0.24)" : "rgba(16, 185, 129, 0.24)";
          } else if (isHov) {
            fill = "rgba(56, 189, 248, 0.14)";
          } else if (isTextHeader) {
            fill = rgbStr(selRgb.r, selRgb.g, selRgb.b, pal.isLight ? 0.08 : 0.10);
          } else if (this.viewMode === "flat" && res.numericValue !== null) {
            const norm = clamp(res.numericValue / (maxAbs || 1), -1, 1);
            fill =
              norm >= 0
                ? rgbStr(pal.posLow.r, pal.posLow.g, pal.posLow.b, 0.12 + Math.abs(norm) * 0.42)
                : rgbStr(pal.negHigh.r, pal.negHigh.g, pal.negHigh.b, 0.15 + Math.abs(norm) * 0.42);
          }

          let stroke = pal.gridLine;
          let lw = 1;
          if (isSel) {
            stroke = pal.selectStroke;
            lw = 2.4;
          } else if (precInfo) {
            stroke = precInfo.isCrossSheet ? pal.arcCrossColor : pal.arcColor;
            lw = 1.8;
          } else if (depInfo) {
            stroke = depInfo.isCrossSheet ? pal.depCrossColor : pal.depArcColor;
            lw = 1.8;
          } else if (isHov) {
            stroke = pal.hoverStroke;
            lw = 1.6;
          }

          this._drawQuad(ctx, tilePts, fill, stroke, lw);

          // Register floor cell hit region
          const depthAvg = (tilePts[0].depth + tilePts[1].depth + tilePts[2].depth + tilePts[3].depth) * 0.25;
          this.hitRegions.push({
            sheetIndex: sIdx,
            row: r,
            col: c,
            depth: depthAvg,
            poly: tilePts
          });

          // Render cell label on floor if text cell OR flat mode
          if (res.value !== "" && (res.numericValue === null || this.viewMode === "flat")) {
            const center = this.project(cx, yBase + 0.02, cz);
            const label =
              res.numericValue !== null
                ? ExcelEngine.formatCompact(res, sheet.cells[r][c].fmt)
                : String(res.value).slice(0, 10);
            const fontSize = clamp(Math.round(center.scale * 0.20), 8, 13);
            ctx.fillStyle = isTextHeader ? pal.cellText : pal.labelText;
            ctx.font = `${isTextHeader ? "700" : "600"} ${fontSize}px -apple-system, sans-serif`;
            ctx.textAlign = "center";
            ctx.textBaseline = "middle";
            ctx.fillText(label, center.x, center.y);
          }
        }
      }

      ctx.restore();
    }

    _drawSelectedRangeBox(ctx, pal, sIdx, yBase, alpha) {
      const range = this._getNormalizedRange(sIdx);
      if (!range) return;

      const sheet = this.workbook.sheets[sIdx];
      if (!sheet) return;
      const isMulti = range.r2 > range.r1 || range.c2 > range.c1;

      const pStart = this._cellCenterWorld(sheet, range.r1, range.c1);
      const pEnd = this._cellCenterWorld(sheet, range.r2, range.c2);
      const halfCell = pStart.size * 0.49;

      const x0 = pStart.x - halfCell;
      const x1 = pEnd.x + halfCell;
      const z0 = pStart.z - halfCell;
      const z1 = pEnd.z + halfCell;

      const pulse = 0.78 + Math.sin(this.time * 4.2) * 0.22;

      ctx.save();
      ctx.globalAlpha = alpha;

      // Floor glowing Excel-green selection frame
      const b0 = this.project(x0, yBase + 0.015, z0);
      const b1 = this.project(x1, yBase + 0.015, z0);
      const b2 = this.project(x1, yBase + 0.015, z1);
      const b3 = this.project(x0, yBase + 0.015, z1);

      const selRgb = pal.selectRgb || { r: 34, g: 197, b: 94 };

      // Soft outer accent aura
      ctx.save();
      ctx.shadowColor = pal.rangeStroke;
      ctx.shadowBlur = 12 * pulse;
      this._drawQuad(
        ctx,
        [b0, b1, b2, b3],
        isMulti ? rgbStr(selRgb.r, selRgb.g, selRgb.b, 0.09) : null,
        pal.rangeStroke,
        isMulti ? 2.6 : 2.0
      );
      ctx.restore();

      // Authentic Excel fill-handle dot at bottom-right corner
      const fh = this.project(x1, yBase + 0.02, z1);
      ctx.fillStyle = pal.rangeStroke;
      ctx.strokeStyle = "#ffffff";
      ctx.lineWidth = 1.2;
      ctx.fillRect(fh.x - 3.5, fh.y - 3.5, 7, 7);
      ctx.strokeRect(fh.x - 3.5, fh.y - 3.5, 7, 7);

      // Volumetric 3D glowing selection enclosure for multi-cell ranges in 3D modes
      if (isMulti && this.viewMode !== "flat") {
        let minY = yBase;
        let maxY = yBase + 0.36;
        if (this.viewMode === "cube") {
          minY = yBase - 0.5;
          maxY = yBase + 0.5;
        } else {
          for (let r = range.r1; r <= range.r2; r++) {
            for (let c = range.c1; c <= range.c2; c++) {
              const h = this._getAnimatedHeight(sIdx, r, c);
              if (yBase + h + 0.24 > maxY) maxY = yBase + h + 0.24;
              if (yBase + h - 0.1 < minY) minY = yBase + h - 0.1;
            }
          }
        }

        const lb0 = this.project(x0, minY, z0);
        const lb1 = this.project(x1, minY, z0);
        const lb2 = this.project(x1, minY, z1);
        const lb3 = this.project(x0, minY, z1);

        const t0 = this.project(x0, maxY, z0);
        const t1 = this.project(x1, maxY, z0);
        const t2 = this.project(x1, maxY, z1);
        const t3 = this.project(x0, maxY, z1);

        // Translucent accent glass side walls
        const wallFill = rgbStr(selRgb.r, selRgb.g, selRgb.b, 0.045 * pulse);
        this._drawQuad(ctx, [lb0, lb1, t1, t0], wallFill, null, 0);
        this._drawQuad(ctx, [lb1, lb2, t2, t1], wallFill, null, 0);
        this._drawQuad(ctx, [lb2, lb3, t3, t2], wallFill, null, 0);
        this._drawQuad(ctx, [lb3, lb0, t0, t3], wallFill, null, 0);

        // Crisp vertical corner rails
        ctx.strokeStyle = rgbStr(selRgb.r, selRgb.g, selRgb.b, 0.55 * pulse);
        ctx.lineWidth = 1.4;
        ctx.setLineDash([4, 3]);
        ctx.beginPath();
        ctx.moveTo(lb0.x, lb0.y); ctx.lineTo(t0.x, t0.y);
        ctx.moveTo(lb1.x, lb1.y); ctx.lineTo(t1.x, t1.y);
        ctx.moveTo(lb2.x, lb2.y); ctx.lineTo(t2.x, t2.y);
        ctx.moveTo(lb3.x, lb3.y); ctx.lineTo(t3.x, t3.y);
        ctx.stroke();
        ctx.setLineDash([]);

        // Glowing top marquee ring
        ctx.save();
        ctx.shadowColor = pal.rangeStroke;
        ctx.shadowBlur = 10 * pulse;
        this._drawQuad(ctx, [t0, t1, t2, t3], null, pal.rangeStroke, 2.0);
        ctx.restore();
      }

      ctx.restore();
    }

    _drawPillarFloorEffects(ctx, pal, pos, yBase, half, h, baseRgb, isSel, precInfo, depInfo) {
      if (h >= 0.02) {
        // Soft directional cast floor shadow shifted opposite our top-left light source
        const shOffX = Math.min(0.45, 0.08 + h * 0.13);
        const shOffZ = Math.min(0.45, 0.10 + h * 0.14);
        const sPts = [
          this.project(pos.x - half + shOffX * 0.35, yBase + 0.004, pos.z - half + shOffZ * 0.35),
          this.project(pos.x + half + shOffX, yBase + 0.004, pos.z - half + shOffZ * 0.35),
          this.project(pos.x + half + shOffX, yBase + 0.004, pos.z + half + shOffZ),
          this.project(pos.x - half + shOffX * 0.35, yBase + 0.004, pos.z + half + shOffZ)
        ];
        this._drawQuad(ctx, sPts, `rgba(0, 0, 0, ${(pal.shadowAlpha * clamp(0.45 + h * 0.22, 0.35, 1.0)).toFixed(3)})`, null, 0);

        // Contact AO pad right under the pillar base
        const aoHalf = half * 1.12;
        const aoPts = [
          this.project(pos.x - aoHalf, yBase + 0.003, pos.z - aoHalf),
          this.project(pos.x + aoHalf, yBase + 0.003, pos.z - aoHalf),
          this.project(pos.x + aoHalf, yBase + 0.003, pos.z + aoHalf),
          this.project(pos.x - aoHalf, yBase + 0.003, pos.z + aoHalf)
        ];
        this._drawQuad(ctx, aoPts, `rgba(0, 0, 0, ${(pal.shadowAlpha * 0.65).toFixed(3)})`, null, 0);

        // Soft colored base glow aura for highlighted or prominent towers
        if (isSel || precInfo || depInfo || h > 0.75) {
          const glowCenter = this.project(pos.x, yBase + 0.008, pos.z);
          const glowR = clamp(glowCenter.scale * half * 1.65, 8, 42);
          let gRgb = baseRgb;
          if (isSel) gRgb = pal.selectRgb || { r: 34, g: 197, b: 94 };
          else if (precInfo) gRgb = precInfo.isCrossSheet ? { r: 245, g: 158, b: 11 } : { r: 56, g: 189, b: 248 };
          else if (depInfo) gRgb = depInfo.isCrossSheet ? { r: 168, g: 85, b: 247 } : { r: 16, g: 185, b: 129 };

          const gAlpha = isSel ? 0.34 : precInfo || depInfo ? 0.26 : pal.isLight ? 0.10 : 0.18;
          const rg = ctx.createRadialGradient(glowCenter.x, glowCenter.y, 1, glowCenter.x, glowCenter.y, glowR);
          rg.addColorStop(0, rgbStr(gRgb.r, gRgb.g, gRgb.b, gAlpha));
          rg.addColorStop(1, rgbStr(gRgb.r, gRgb.g, gRgb.b, 0));
          ctx.fillStyle = rg;
          ctx.beginPath();
          ctx.arc(glowCenter.x, glowCenter.y, glowR, 0, Math.PI * 2);
          ctx.fill();
        }
      }
    }

    _drawNegativeWaterlineCue(ctx, pos, yBase, half) {
      // Translucent crimson glass-piercing collar at y = yBase
      const collar = half * 1.12;
      const outer = [
        this.project(pos.x - collar, yBase + 0.008, pos.z - collar),
        this.project(pos.x + collar, yBase + 0.008, pos.z - collar),
        this.project(pos.x + collar, yBase + 0.008, pos.z + collar),
        this.project(pos.x - collar, yBase + 0.008, pos.z + collar)
      ];
      const inner = [
        this.project(pos.x - half, yBase + 0.012, pos.z - half),
        this.project(pos.x + half, yBase + 0.012, pos.z - half),
        this.project(pos.x + half, yBase + 0.012, pos.z + half),
        this.project(pos.x - half, yBase + 0.012, pos.z + half)
      ];

      // Subtle frosted glass meniscus over the submerged bar
      this._drawQuad(ctx, outer, "rgba(244, 63, 94, 0.16)", "rgba(255, 175, 190, 0.78)", 1.5);
      this._drawQuad(ctx, inner, "rgba(255, 228, 232, 0.14)", "rgba(255, 255, 255, 0.65)", 1.0);

      // Subtle diagonal glass refraction sheen across the waterline plane
      ctx.beginPath();
      ctx.moveTo(inner[0].x, inner[0].y);
      ctx.lineTo(inner[2].x, inner[2].y);
      ctx.strokeStyle = "rgba(255, 255, 255, 0.25)";
      ctx.lineWidth = 0.9;
      ctx.stroke();
    }

    _drawPillarsOnSheet(ctx, pal, sIdx, yBase, maxAbs, alpha, precedentMap, dependentMap, pass) {
      if (this.viewMode === "flat") return;
      const modePass = pass || "all";

      const sheet = this.workbook.sheets[sIdx];
      const evalSheet = this.evaluated[sIdx];
      const sheetRgb = hexToRgb(sheet.color || "#22c55e");

      // Collect numeric bars and depth-sort strictly back-to-front (largest depth first)
      const bars = [];
      for (let r = 0; r < sheet.rows; r++) {
        for (let c = 0; c < sheet.cols; c++) {
          const res = evalSheet[r][c];
          if (res.numericValue === null) continue;
          const pos = this._cellCenterWorld(sheet, r, c);
          const h = this._getAnimatedHeight(sIdx, r, c);
          const isNeg = h < -0.02;
          if (modePass === "negative" && !isNeg) continue;
          const centerProj = this.project(pos.x, yBase + h * 0.5, pos.z);
          bars.push({ r, c, res, pos, h, isNeg, depth: centerProj.depth });
        }
      }

      bars.sort((a, b) => b.depth - a.depth);

      ctx.save();
      ctx.globalAlpha = alpha;

      for (const bar of bars) {
        const { r, c, res, pos, h, isNeg } = bar;
        const half = pos.size * 0.36;
        const y0 = isNeg ? yBase + h : yBase;
        const y1 = isNeg ? yBase : yBase + Math.max(0.05, h);

        const cellKey = `${sIdx}:${r}:${c}`;
        const isSel = this.selected.sheetIndex === sIdx && this.selected.row === r && this.selected.col === c;
        const isHov = this.hovered && this.hovered.sheetIndex === sIdx && this.hovered.row === r && this.hovered.col === c;
        const precInfo = precedentMap.get(cellKey);
        const depInfo = dependentMap.get(cellKey);

        // In "positive" pass, negative bars only render their above-glass waterline collar, gem & crisp label
        if (modePass === "positive" && isNeg) {
          this._drawNegativeWaterlineCue(ctx, pos, yBase, half);

          if (res.isFormula) {
            const topCenter = this.project(pos.x, yBase + 0.04, pos.z);
            ctx.fillStyle = "#38bdf8";
            ctx.beginPath();
            ctx.arc(topCenter.x, topCenter.y, clamp(topCenter.scale * 0.055, 2, 4), 0, Math.PI * 2);
            ctx.fill();
          }

          if (this.showLabels && (this.viewMode !== "stacked" || sIdx === this.activeSheetIndex || isSel)) {
            const labelPt = this.project(pos.x, y0 - 0.22, pos.z);
            const text = ExcelEngine.formatCompact(res, sheet.cells[r][c].fmt);
            const fontSize = clamp(Math.round(labelPt.scale * 0.19), 9, 13);
            ctx.font = `700 ${fontSize}px "SF Mono", ui-monospace, monospace`;
            const tw = ctx.measureText(text).width;

            if (isSel || isHov || labelPt.scale > 44) {
              ctx.fillStyle = isSel ? pal.selectStroke : pal.labelBg;
              const bx = labelPt.x - tw * 0.5 - 4;
              const by = labelPt.y - fontSize * 0.65;
              drawRoundRect(ctx, bx, by, tw + 8, fontSize + 5, 4);
              ctx.fill();

              ctx.fillStyle = isSel ? (pal.selectText || "#ffffff") : pal.labelText;
              ctx.textAlign = "center";
              ctx.textBaseline = "middle";
              ctx.fillText(text, labelPt.x, labelPt.y + 0.5);
            }
          }
          continue;
        }

        // Compute bar color
        const mag = clamp(Math.abs(res.numericValue) / (maxAbs || 1), 0, 1);
        let baseRgb;
        if (res.numericValue < 0) {
          baseRgb = mixRgb(pal.negLow, pal.negHigh, mag);
        } else if (this.viewMode === "stacked") {
          baseRgb = mixRgb(sheetRgb, { r: 255, g: 255, b: 255 }, mag * 0.25);
        } else {
          baseRgb = mixRgb(pal.posLow, pal.posHigh, mag);
        }

        // Cast floor shadow & base glow underneath positive pillars
        if (!isNeg) {
          this._drawPillarFloorEffects(ctx, pal, pos, yBase, half, h, baseRgb, isSel, precInfo, depInfo);
        }

        // 8 box corners
        const p000 = this.project(pos.x - half, y0, pos.z - half);
        const p100 = this.project(pos.x + half, y0, pos.z - half);
        const p101 = this.project(pos.x + half, y0, pos.z + half);
        const p001 = this.project(pos.x - half, y0, pos.z + half);

        const p010 = this.project(pos.x - half, y1, pos.z - half);
        const p110 = this.project(pos.x + half, y1, pos.z - half);
        const p111 = this.project(pos.x + half, y1, pos.z + half);
        const p011 = this.project(pos.x - half, y1, pos.z + half);

        // Outward-wound faces: front-facing iff isFrontFacing(f.pts)
        const faces = [
          { pts: [p011, p111, p101, p001], shade: 0.84, isTop: false }, // front (+z)
          { pts: [p110, p010, p000, p100], shade: 0.62, isTop: false }, // back (-z)
          { pts: [p111, p110, p100, p101], shade: 0.68, isTop: false }, // right (+x)
          { pts: [p010, p011, p001, p000], shade: 0.92, isTop: false }  // left (-x)
        ];
        if (!isNeg) {
          faces.push({ pts: [p010, p110, p111, p011], shade: 1.14, isTop: true }); // top (+y)
        }

        const visibleFaces = [];
        for (const f of faces) {
          if (!isFrontFacing(f.pts)) continue;
          f.depth = (f.pts[0].depth + f.pts[1].depth + f.pts[2].depth + f.pts[3].depth) * 0.25;
          visibleFaces.push(f);
        }
        visibleFaces.sort((a, b) => b.depth - a.depth);

        const rimColor = isSel
          ? "#ffffff"
          : precInfo
          ? precInfo.isCrossSheet
            ? pal.arcCrossColor
            : pal.arcColor
          : depInfo
          ? depInfo.isCrossSheet
            ? pal.depCrossColor
            : pal.depArcColor
          : isHov
          ? "#bae6fd"
          : res.isFormula
          ? "rgba(56, 189, 248, 0.78)"
          : shadeColor(baseRgb, 1.35, 0.5);

        const rimWidth = isSel ? 2.2 : precInfo || depInfo || isHov ? 1.8 : 0.95;
        const baseFaceAlpha = (this.viewMode === "stacked" ? 0.84 : 0.94) * (isNeg ? 0.88 : 1.0);

        for (const f of visibleFaces) {
          const fill = shadeColor(
            baseRgb,
            f.shade * (isSel ? 1.15 : isHov ? 1.08 : isNeg ? 0.92 : 1.0),
            baseFaceAlpha
          );
          this._drawQuad(
            ctx,
            f.pts,
            fill,
            f.isTop ? rimColor : shadeColor(baseRgb, 0.45, 0.35),
            f.isTop ? rimWidth : 0.8
          );

          // Glossy top-face specular bevel highlight on positive pillars
          if (f.isTop && !isNeg) {
            const sheen = ctx.createLinearGradient(p010.x, p010.y, p111.x, p111.y);
            sheen.addColorStop(0, "rgba(255, 255, 255, 0.28)");
            sheen.addColorStop(0.55, "rgba(255, 255, 255, 0.04)");
            sheen.addColorStop(1, "rgba(255, 255, 255, 0)");
            this._drawQuad(ctx, f.pts, sheen, null, 0);

            // Crisp specular highlight lines on sun-facing top edges
            ctx.beginPath();
            ctx.moveTo(p010.x, p010.y);
            ctx.lineTo(p011.x, p011.y);
            ctx.lineTo(p111.x, p111.y);
            ctx.strokeStyle = isSel ? "rgba(255, 255, 255, 0.95)" : "rgba(255, 255, 255, 0.58)";
            ctx.lineWidth = isSel ? 2.0 : 1.15;
            ctx.stroke();
          }

          // Register front-facing polygons for exact 3D clicking
          this.hitRegions.push({
            sheetIndex: sIdx,
            row: r,
            col: c,
            depth: f.depth,
            poly: f.pts
          });
        }

        // Subtle crisp vertical specular highlight along the lit front-left corner
        if (!isNeg && h > 0.25) {
          ctx.beginPath();
          ctx.moveTo(p001.x, p001.y);
          ctx.lineTo(p011.x, p011.y);
          ctx.strokeStyle = "rgba(255, 255, 255, 0.28)";
          ctx.lineWidth = 1.0;
          ctx.stroke();
        }

        // Submerged depth edge cues for negative bars
        if (isNeg) {
          ctx.save();
          ctx.setLineDash([3, 3]);
          ctx.strokeStyle = "rgba(255, 190, 200, 0.45)";
          ctx.lineWidth = 1;
          ctx.beginPath();
          ctx.moveTo(p001.x, p001.y); ctx.lineTo(p011.x, p011.y);
          ctx.moveTo(p101.x, p101.y); ctx.lineTo(p111.x, p111.y);
          ctx.stroke();
          ctx.restore();

          if (modePass === "negative") continue;
          this._drawNegativeWaterlineCue(ctx, pos, yBase, half);
        }

        // Formula indicator gem on top face
        if (res.isFormula) {
          const topCenter = this.project(pos.x, y1 + 0.04, pos.z);
          ctx.fillStyle = "#38bdf8";
          ctx.beginPath();
          ctx.arc(topCenter.x, topCenter.y, clamp(topCenter.scale * 0.055, 2, 4), 0, Math.PI * 2);
          ctx.fill();
        }

        // Value label floating neatly above pillar
        if (this.showLabels && (this.viewMode !== "stacked" || sIdx === this.activeSheetIndex || isSel)) {
          const labelPt = this.project(pos.x, (h >= 0 ? y1 : y0) + (h >= 0 ? 0.26 : -0.22), pos.z);
          const text = ExcelEngine.formatCompact(res, sheet.cells[r][c].fmt);
          const fontSize = clamp(Math.round(labelPt.scale * 0.19), 9, 13);
          ctx.font = `700 ${fontSize}px "SF Mono", ui-monospace, monospace`;
          const tw = ctx.measureText(text).width;

          if (isSel || isHov || labelPt.scale > 44) {
            ctx.fillStyle = isSel ? pal.selectStroke : pal.labelBg;
            const bx = labelPt.x - tw * 0.5 - 4;
            const by = labelPt.y - fontSize * 0.65;
            drawRoundRect(ctx, bx, by, tw + 8, fontSize + 5, 4);
            ctx.fill();

            ctx.fillStyle = isSel ? (pal.selectText || "#ffffff") : pal.labelText;
            ctx.textAlign = "center";
            ctx.textBaseline = "middle";
            ctx.fillText(text, labelPt.x, labelPt.y + 0.5);
          }
        }
      }

      ctx.restore();
    }

    _drawCubeMode(ctx, pal, maxAbsBySheet, precedentMap, dependentMap) {
      const sheets = this.workbook.sheets;
      const { maxCols, maxRows, nSheets } = this._getCubeBounds();
      const cellSize = 1.05;
      const halfW = (maxCols * cellSize) * 0.5;
      const halfD = (maxRows * cellSize) * 0.5;

      const minX = -halfW - 0.35;
      const maxX = halfW + 0.35;
      const minZ = -halfD - 0.35;
      const maxZ = halfD + 0.35;
      const yGround = this._getGroundY();
      const yBottom = this._getSheetBaseY(0) - 0.68;
      const yTop = this._getSheetBaseY(nSheets - 1) + 0.68;

      // 0. Grounded architectural base plinth & 4 corner glass support posts to stage floor
      const plinthTop = yGround + 0.14;
      const pt00 = this.project(minX - 0.15, plinthTop, minZ - 0.15);
      const pt10 = this.project(maxX + 0.15, plinthTop, minZ - 0.15);
      const pt11 = this.project(maxX + 0.15, plinthTop, maxZ + 0.15);
      const pt01 = this.project(minX - 0.15, plinthTop, maxZ + 0.15);
      const pb00 = this.project(minX - 0.15, yGround, minZ - 0.15);
      const pb10 = this.project(maxX + 0.15, yGround, minZ - 0.15);
      const pb11 = this.project(maxX + 0.15, yGround, maxZ + 0.15);
      const pb01 = this.project(minX - 0.15, yGround, maxZ + 0.15);

      const cubeSkirts = [
        { pts: [pt01, pt11, pb11, pb01], fill: pal.slabSideFront },
        { pts: [pt10, pt00, pb00, pb10], fill: pal.slabSideBack },
        { pts: [pt11, pt10, pb10, pb11], fill: pal.slabSideRight },
        { pts: [pt00, pt01, pb01, pb00], fill: pal.slabSideLeft }
      ];
      for (const sf of cubeSkirts) {
        if (isFrontFacing(sf.pts)) {
          this._drawQuad(ctx, sf.pts, sf.fill, pal.floorStroke, 1);
        }
      }
      this._drawQuad(ctx, [pt00, pt10, pt11, pt01], pal.floorFill, pal.floorStroke, 1.4);

      // 4 vertical glass support columns anchoring cube corners firmly to the plinth
      const cubeCorners = [
        [minX, minZ], [maxX, minZ], [maxX, maxZ], [minX, maxZ]
      ];
      ctx.save();
      ctx.strokeStyle = pal.pillarSupport;
      ctx.lineWidth = 2.0;
      for (const [cx, cz] of cubeCorners) {
        const pBase = this.project(cx, plinthTop, cz);
        const pCubeTop = this.project(cx, yTop, cz);
        ctx.beginPath();
        ctx.moveTo(pBase.x, pBase.y);
        ctx.lineTo(pCubeTop.x, pCubeTop.y);
        ctx.stroke();

        // Foot-pad collar on plinth
        ctx.fillStyle = pal.floorStroke;
        ctx.beginPath();
        ctx.arc(pBase.x, pBase.y, 2.6, 0, Math.PI * 2);
        ctx.fill();
      }
      ctx.restore();

      // 1. Subtle outer volumetric bounding cage
      this._drawRippleRing(ctx, pal, this._getSheetBaseY(this.activeSheetIndex));
      const cage = [
        this.project(minX, yBottom, minZ), // 0
        this.project(maxX, yBottom, minZ), // 1
        this.project(maxX, yBottom, maxZ), // 2
        this.project(minX, yBottom, maxZ), // 3
        this.project(minX, yTop, minZ),    // 4
        this.project(maxX, yTop, minZ),    // 5
        this.project(maxX, yTop, maxZ),    // 6
        this.project(minX, yTop, maxZ)     // 7
      ];
      const cageEdges = [
        [0, 1], [1, 2], [2, 3], [3, 0],
        [4, 5], [5, 6], [6, 7], [7, 4],
        [0, 4], [1, 5], [2, 6], [3, 7]
      ];
      ctx.save();
      ctx.strokeStyle = pal.isLight ? "rgba(30, 58, 100, 0.18)" : "rgba(148, 163, 184, 0.16)";
      ctx.lineWidth = 1;
      ctx.beginPath();
      for (const [a, b] of cageEdges) {
        ctx.moveTo(cage[a].x, cage[a].y);
        ctx.lineTo(cage[b].x, cage[b].y);
      }
      ctx.stroke();

      // 2. Subtle translucent layer shelf frames & sheet labels along Y
      for (let sIdx = 0; sIdx < nSheets; sIdx++) {
        const sheet = sheets[sIdx];
        const yLayer = this._getSheetBaseY(sIdx);
        const sheetRgb = hexToRgb(sheet.color || "#22c55e");
        const isCurrent = sIdx === this.activeSheetIndex;

        const shelfPts = [
          this.project(-halfW - 0.1, yLayer, -halfD - 0.1),
          this.project(halfW + 0.1, yLayer, -halfD - 0.1),
          this.project(halfW + 0.1, yLayer, halfD + 0.1),
          this.project(-halfW - 0.1, yLayer, halfD + 0.1)
        ];
        this._drawQuad(
          ctx,
          shelfPts,
          rgbStr(sheetRgb.r, sheetRgb.g, sheetRgb.b, isCurrent ? 0.06 : 0.025),
          rgbStr(sheetRgb.r, sheetRgb.g, sheetRgb.b, isCurrent ? 0.45 : 0.20),
          isCurrent ? 1.4 : 0.85
        );

        // Layer sheet tag on right side
        const tagPt = this.project(maxX + 0.55, yLayer, -halfD * 0.4);
        const fontSize = clamp(Math.round(tagPt.scale * 0.22), 10, 14);
        ctx.font = `800 ${fontSize}px -apple-system, sans-serif`;
        ctx.fillStyle = rgbStr(sheetRgb.r, sheetRgb.g, sheetRgb.b, isCurrent ? 0.96 : 0.68);
        ctx.textAlign = "left";
        ctx.textBaseline = "middle";
        ctx.fillText(`▸ ${sheet.name}`, tagPt.x, tagPt.y);
      }

      // 3. Subtle XYZ Axis Rails (Columns = X, Rows = Z, Sheets = Y)
      const origin = this.project(minX, yBottom, minZ);
      const xEnd = this.project(maxX + 0.75, yBottom, minZ);
      const zEnd = this.project(minX, yBottom, maxZ + 0.75);
      const yEnd = this.project(minX, yTop + 0.75, minZ);

      const drawAxisRail = (fromPt, toPt, color, label) => {
        ctx.save();
        ctx.strokeStyle = color;
        ctx.lineWidth = 1.8;
        ctx.beginPath();
        ctx.moveTo(fromPt.x, fromPt.y);
        ctx.lineTo(toPt.x, toPt.y);
        ctx.stroke();

        // Arrowhead dot
        ctx.fillStyle = color;
        ctx.beginPath();
        ctx.arc(toPt.x, toPt.y, 3, 0, Math.PI * 2);
        ctx.fill();

        ctx.font = `700 10px -apple-system, sans-serif`;
        ctx.textAlign = "center";
        ctx.textBaseline = "middle";
        const dx = toPt.x - fromPt.x;
        const dy = toPt.y - fromPt.y;
        const len = Math.hypot(dx, dy) || 1;
        ctx.fillText(label, toPt.x + (dx / len) * 26, toPt.y + (dy / len) * 14);
        ctx.restore();
      };

      drawAxisRail(origin, xEnd, "rgba(56, 189, 248, 0.72)", "COLS (X)");
      drawAxisRail(origin, zEnd, "rgba(34, 197, 94, 0.72)", "ROWS (Z)");
      drawAxisRail(origin, yEnd, "rgba(245, 158, 11, 0.78)", "SHEETS (Y)");

      // Column ticks along X rail & Row ticks along Z rail
      ctx.font = `700 10px -apple-system, sans-serif`;
      ctx.fillStyle = pal.axisText;
      ctx.textAlign = "center";
      ctx.textBaseline = "middle";
      for (let c = 0; c < maxCols; c++) {
        const cx = -halfW + (c + 0.5) * cellSize;
        const tp = this.project(cx, yBottom, minZ - 0.24);
        ctx.fillText(ExcelEngine.colToLetter(c), tp.x, tp.y);
      }
      for (let r = 0; r < maxRows; r++) {
        const cz = -halfD + (r + 0.5) * cellSize;
        const tp = this.project(minX - 0.24, yBottom, cz);
        ctx.fillText(String(r + 1), tp.x, tp.y);
      }

      // 4. Collect all voxels & cell tiles across ALL sheets for true global 3D depth sorting
      const items = [];
      for (let sIdx = 0; sIdx < nSheets; sIdx++) {
        const sheet = sheets[sIdx];
        const evalSheet = this.evaluated[sIdx];
        const yLayer = this._getSheetBaseY(sIdx);
        const maxAbs = maxAbsBySheet.get(sIdx) || 1;
        const sheetRgb = hexToRgb(sheet.color || "#22c55e");
        const range = this._getNormalizedRange(sIdx);

        for (let r = 0; r < sheet.rows; r++) {
          for (let c = 0; c < sheet.cols; c++) {
            const res = evalSheet[r][c];
            const pos = this._cellCenterWorld(sheet, r, c);
            const h = this._getAnimatedHeight(sIdx, r, c);
            const centerProj = this.project(pos.x, yLayer, pos.z);
            const cellKey = `${sIdx}:${r}:${c}`;
            const isSel = this.selected.sheetIndex === sIdx && this.selected.row === r && this.selected.col === c;
            const isHov = this.hovered && this.hovered.sheetIndex === sIdx && this.hovered.row === r && this.hovered.col === c;
            const isInRng = this._isInRange(range, r, c);
            const precInfo = precedentMap.get(cellKey);
            const depInfo = dependentMap.get(cellKey);

            items.push({
              sIdx,
              r,
              c,
              sheet,
              res,
              pos,
              yLayer,
              h,
              maxAbs,
              sheetRgb,
              isSel,
              isHov,
              isInRng,
              precInfo,
              depInfo,
              depth: centerProj.depth
            });
          }
        }
      }

      // Painter's sort: farthest first, closest last
      items.sort((a, b) => b.depth - a.depth);

      const labelQueue = [];

      for (const item of items) {
        const {
          sIdx, r, c, sheet, res, pos, yLayer, h, maxAbs,
          sheetRgb, isSel, isHov, isInRng, precInfo, depInfo
        } = item;
        const isCurrentSheet = sIdx === this.activeSheetIndex;

        if (res.numericValue === null) {
          // Non-numeric / header / empty cell: subtle translucent crystal pad on layer plane
          const hasText = res.value !== "";
          if (!hasText && !isCurrentSheet && !isSel && !isHov && !isInRng) continue;

          const pad = pos.size * 0.42;
          const tilePts = [
            this.project(pos.x - pad, yLayer, pos.z - pad),
            this.project(pos.x + pad, yLayer, pos.z - pad),
            this.project(pos.x + pad, yLayer, pos.z + pad),
            this.project(pos.x - pad, yLayer, pos.z + pad)
          ];

          const selRgb = pal.selectRgb || { r: 34, g: 197, b: 94 };
          const fill = isSel
            ? rgbStr(selRgb.r, selRgb.g, selRgb.b, 0.36)
            : isInRng
            ? pal.rangeFill
            : isHov
            ? "rgba(56, 189, 248, 0.24)"
            : hasText
            ? rgbStr(sheetRgb.r, sheetRgb.g, sheetRgb.b, isCurrentSheet ? 0.14 : 0.07)
            : "rgba(148, 163, 184, 0.03)";
          const stroke = isSel
            ? pal.selectStroke
            : isHov
            ? pal.hoverStroke
            : hasText
            ? rgbStr(sheetRgb.r, sheetRgb.g, sheetRgb.b, isCurrentSheet ? 0.38 : 0.18)
            : "rgba(148, 163, 184, 0.08)";

          this._drawQuad(ctx, tilePts, fill, stroke, isSel ? 2 : 0.8);

          this.hitRegions.push({
            sheetIndex: sIdx,
            row: r,
            col: c,
            depth: item.depth,
            poly: tilePts
          });

          if (hasText && this.showLabels && (isCurrentSheet || isSel || isHov)) {
            const center = this.project(pos.x, yLayer + 0.02, pos.z);
            const fontSize = clamp(Math.round(center.scale * 0.16), 8, 11);
            ctx.fillStyle = isSel ? "#ffffff" : pal.cellText;
            ctx.globalAlpha = isCurrentSheet || isSel ? 0.88 : 0.45;
            ctx.font = `700 ${fontSize}px -apple-system, sans-serif`;
            ctx.textAlign = "center";
            ctx.textBaseline = "middle";
            ctx.fillText(String(res.value).slice(0, 8), center.x, center.y);
            ctx.globalAlpha = 1;
          }
          continue;
        }

        // Numeric cell: translucent glowing 3D glass voxel sized & colored by value!
        const mag = clamp(Math.abs(res.numericValue) / (maxAbs || 1), 0, 1);
        const animMag = Math.abs(h);
        const vh = clamp(0.13 + animMag * 0.29, 0.09, 0.43);

        let baseRgb;
        if (res.numericValue < 0) {
          baseRgb = mixRgb(pal.negLow, pal.negHigh, mag);
        } else if (nSheets > 1) {
          baseRgb = mixRgb(sheetRgb, pal.posHigh, mag * 0.45);
        } else {
          baseRgb = mixRgb(pal.posLow, pal.posHigh, mag);
        }

        const y0 = yLayer - vh;
        const y1 = yLayer + vh;

        const p000 = this.project(pos.x - vh, y0, pos.z - vh);
        const p100 = this.project(pos.x + vh, y0, pos.z - vh);
        const p101 = this.project(pos.x + vh, y0, pos.z + vh);
        const p001 = this.project(pos.x - vh, y0, pos.z + vh);

        const p010 = this.project(pos.x - vh, y1, pos.z - vh);
        const p110 = this.project(pos.x + vh, y1, pos.z - vh);
        const p111 = this.project(pos.x + vh, y1, pos.z + vh);
        const p011 = this.project(pos.x - vh, y1, pos.z + vh);

        // Outward-wound 6 cube faces partitioned by exact front/back visibility
        const faces = [
          { pts: [p001, p101, p100, p000], shade: 0.52, isTop: false }, // bottom (-y)
          { pts: [p110, p010, p000, p100], shade: 0.65, isTop: false }, // back (-z)
          { pts: [p111, p110, p100, p101], shade: 0.72, isTop: false }, // right (+x)
          { pts: [p011, p111, p101, p001], shade: 0.84, isTop: false }, // front (+z)
          { pts: [p010, p011, p001, p000], shade: 0.92, isTop: false }, // left (-x)
          { pts: [p010, p110, p111, p011], shade: 1.18, isTop: true }   // top (+y)
        ];

        const backFaces = [];
        const frontFaces = [];
        for (const f of faces) {
          f.depth = (f.pts[0].depth + f.pts[1].depth + f.pts[2].depth + f.pts[3].depth) * 0.25;
          if (isFrontFacing(f.pts)) frontFaces.push(f);
          else backFaces.push(f);
        }
        backFaces.sort((a, b) => b.depth - a.depth);
        frontFaces.sort((a, b) => b.depth - a.depth);

        const isHighlighted = isSel || isHov || !!precInfo || !!depInfo || isInRng;
        const edgeColor = isSel
          ? "#ffffff"
          : precInfo
          ? precInfo.isCrossSheet
            ? pal.arcCrossColor
            : pal.arcColor
          : depInfo
          ? depInfo.isCrossSheet
            ? pal.depCrossColor
            : pal.depArcColor
          : isInRng
          ? pal.rangeStroke
          : isHov
          ? "#bae6fd"
          : res.isFormula
          ? "rgba(125, 211, 252, 0.88)"
          : shadeColor(baseRgb, 1.4, isCurrentSheet ? 0.68 : 0.42);

        const edgeW = isSel ? 2.1 : precInfo || depInfo || isHov ? 1.6 : isInRng ? 1.4 : 0.85;

        // 1. Back-facing faces (ultra-sheer interior glass)
        for (const f of backFaces) {
          const glassAlpha = isHighlighted ? 0.22 : 0.13;
          const fill = shadeColor(
            baseRgb,
            f.shade * (isSel ? 1.2 : isHov ? 1.1 : 1.0),
            glassAlpha
          );
          this._drawQuad(ctx, f.pts, fill, shadeColor(baseRgb, 0.7, 0.16), 0.6);
        }

        // 2. Inner luminous energy core
        if (mag > 0.28 || res.isFormula || isHighlighted) {
          const corePt = this.project(pos.x, yLayer, pos.z);
          const coreR = clamp(corePt.scale * vh * 0.55, 2.2, 11);
          const cg = ctx.createRadialGradient(corePt.x, corePt.y, 0.5, corePt.x, corePt.y, coreR);
          cg.addColorStop(0, "rgba(255, 255, 255, 0.78)");
          cg.addColorStop(0.45, rgbStr(baseRgb.r, baseRgb.g, baseRgb.b, 0.55));
          cg.addColorStop(1, rgbStr(baseRgb.r, baseRgb.g, baseRgb.b, 0));
          ctx.fillStyle = cg;
          ctx.beginPath();
          ctx.arc(corePt.x, corePt.y, coreR, 0, Math.PI * 2);
          ctx.fill();
        }

        // 3. Front-facing faces (luminous frosted glass + exact hit regions)
        for (const f of frontFaces) {
          const glassAlpha = isHighlighted ? 0.64 : isCurrentSheet ? 0.48 + mag * 0.22 : 0.30 + mag * 0.16;
          const fill = shadeColor(
            baseRgb,
            f.shade * (isSel ? 1.2 : isHov ? 1.1 : 1.0),
            glassAlpha
          );
          this._drawQuad(ctx, f.pts, fill, edgeColor, edgeW);

          if (f.isTop) {
            ctx.beginPath();
            ctx.moveTo(p010.x, p010.y);
            ctx.lineTo(p011.x, p011.y);
            ctx.lineTo(p111.x, p111.y);
            ctx.strokeStyle = isSel ? "rgba(255,255,255,0.95)" : "rgba(255,255,255,0.52)";
            ctx.lineWidth = isSel ? 1.8 : 1.0;
            ctx.stroke();
          }

          this.hitRegions.push({
            sheetIndex: sIdx,
            row: r,
            col: c,
            depth: f.depth,
            poly: f.pts
          });
        }

        if (this.showLabels && (isSel || isHov || (isCurrentSheet && mag > 0.52))) {
          labelQueue.push({ pos, yTop: y1 + 0.16, res, fmt: sheet.cells[r][c].fmt, isSel, isHov });
        }
      }

      // Draw multi-cell range enclosure for cube mode on the range's sheet layer
      if (this.selectedRange) {
        const rs = this.selectedRange.sheetIndex;
        if (rs >= 0 && rs < nSheets) {
          this._drawSelectedRangeBox(ctx, pal, rs, this._getSheetBaseY(rs), 0.95);
        }
      }

      // Draw floating value pills cleanly above voxels
      for (const lbl of labelQueue) {
        const pt = this.project(lbl.pos.x, lbl.yTop, lbl.pos.z);
        const text = ExcelEngine.formatCompact(lbl.res, lbl.fmt);
        const fontSize = clamp(Math.round(pt.scale * 0.18), 9, 12);
        ctx.font = `700 ${fontSize}px "SF Mono", ui-monospace, monospace`;
        const tw = ctx.measureText(text).width;

        ctx.fillStyle = lbl.isSel ? pal.selectStroke : pal.labelBg;
        drawRoundRect(ctx, pt.x - tw * 0.5 - 4, pt.y - fontSize * 0.65, tw + 8, fontSize + 5, 4);
        ctx.fill();

        ctx.fillStyle = lbl.isSel ? (pal.selectText || "#ffffff") : pal.labelText;
        ctx.textAlign = "center";
        ctx.textBaseline = "middle";
        ctx.fillText(text, pt.x, pt.y + 0.5);
      }

      ctx.restore();
    }

    _drawSurfaceMode(ctx, pal, sIdx, maxAbs, precedentMap, dependentMap) {
      const sheet = this.workbook.sheets[sIdx];
      const evalSheet = this.evaluated[sIdx];

      // Determine numeric bounding box (skip header row/col if non-numeric)
      const numericRows = [];
      const numericCols = [];
      for (let r = 0; r < sheet.rows; r++) {
        let hasNum = false;
        for (let c = 0; c < sheet.cols; c++) {
          if (evalSheet[r][c].numericValue !== null) hasNum = true;
        }
        if (hasNum) numericRows.push(r);
      }
      for (let c = 0; c < sheet.cols; c++) {
        let hasNum = false;
        for (let r = 0; r < sheet.rows; r++) {
          if (evalSheet[r][c].numericValue !== null) hasNum = true;
        }
        if (hasNum) numericCols.push(c);
      }

      if (numericRows.length < 2 || numericCols.length < 2) {
        this._drawPillarsOnSheet(ctx, pal, sIdx, 0, maxAbs, 1.0, precedentMap, dependentMap);
        return;
      }

      // Soft cast shadow mesh projected onto the glass floor
      const shadowQuads = [];
      const quads = [];
      for (let ri = 0; ri < numericRows.length - 1; ri++) {
        for (let ci = 0; ci < numericCols.length - 1; ci++) {
          const r0 = numericRows[ri], r1 = numericRows[ri + 1];
          const c0 = numericCols[ci], c1 = numericCols[ci + 1];

          const coords = [
            [r0, c0],
            [r0, c1],
            [r1, c1],
            [r1, c0]
          ];

          const pts = [];
          const shPts = [];
          let avgH = 0;
          let depth = 0;
          for (const [r, c] of coords) {
            const p = this._cellCenterWorld(sheet, r, c);
            const h = this._getAnimatedHeight(sIdx, r, c);
            const proj = this.project(p.x, h, p.z);
            pts.push(proj);
            shPts.push(this.project(p.x + 0.14, 0.006, p.z + 0.14));
            avgH += h;
            depth += proj.depth;
          }
          avgH /= 4;
          depth /= 4;
          quads.push({ pts, avgH, depth, r0, c0 });
          if (avgH > 0.05) shadowQuads.push({ pts: shPts, avgH });
        }
      }

      // Floor drop-shadow under elevated terrain
      for (const sq of shadowQuads) {
        const a = clamp(sq.avgH * 0.06, 0.02, pal.shadowAlpha * 0.55);
        this._drawQuad(ctx, sq.pts, `rgba(0, 0, 0, ${a.toFixed(3)})`, null, 0);
      }

      quads.sort((a, b) => b.depth - a.depth);

      const maxH = 3.25 * this.heightScale || 1;
      const surfLow = pal.surfaceLow || { r: 14, g: 116, b: 144 };
      const surfMid = pal.surfaceMid || { r: 16, g: 185, b: 129 };
      const surfHigh = pal.surfaceHigh || { r: 250, g: 204, b: 21 };
      for (const q of quads) {
        const t = clamp((q.avgH / maxH + 0.15) / 1.15, 0, 1);
        let col;
        if (q.avgH < 0) {
          col = mixRgb(pal.negLow, pal.negHigh, clamp(Math.abs(q.avgH) / maxH, 0, 1));
        } else if (t < 0.5) {
          col = mixRgb(surfLow, surfMid, t * 2);
        } else {
          col = mixRgb(surfMid, surfHigh, (t - 0.5) * 2);
        }

        this._drawQuad(
          ctx,
          q.pts,
          rgbStr(col.r, col.g, col.b, q.avgH < 0 ? 0.72 : 0.85),
          rgbStr(255, 255, 255, pal.isLight ? 0.58 : 0.30),
          1.15
        );

        // Specular ridge sheen on high terrain facets
        if (q.avgH > maxH * 0.35) {
          ctx.beginPath();
          ctx.moveTo(q.pts[0].x, q.pts[0].y);
          ctx.lineTo(q.pts[1].x, q.pts[1].y);
          ctx.strokeStyle = "rgba(255, 255, 255, 0.32)";
          ctx.lineWidth = 1.0;
          ctx.stroke();
        }
      }

      // Draw interactive vertex nodes + waterline rings for negative dips + labels
      const range = this._getNormalizedRange(sIdx);
      for (const r of numericRows) {
        for (const c of numericCols) {
          const res = evalSheet[r][c];
          if (res.numericValue === null) continue;
          const p = this._cellCenterWorld(sheet, r, c);
          const h = this._getAnimatedHeight(sIdx, r, c);
          const proj = this.project(p.x, h, p.z);

          if (h < -0.05) {
            const wl = this.project(p.x, 0.01, p.z);
            ctx.strokeStyle = "rgba(244, 63, 94, 0.65)";
            ctx.lineWidth = 1.2;
            ctx.beginPath();
            ctx.arc(wl.x, wl.y, 5, 0, Math.PI * 2);
            ctx.stroke();
          }

          const cellKey = `${sIdx}:${r}:${c}`;
          const isSel = this.selected.sheetIndex === sIdx && this.selected.row === r && this.selected.col === c;
          const isHov = this.hovered && this.hovered.sheetIndex === sIdx && this.hovered.row === r && this.hovered.col === c;
          const isInRng = this._isInRange(range, r, c);
          const precInfo = precedentMap.get(cellKey);
          const depInfo = dependentMap.get(cellKey);
          const radius = isSel ? 7 : isHov || precInfo || depInfo ? 6 : isInRng ? 5.2 : 4;

          ctx.fillStyle = isSel
            ? "#ffffff"
            : precInfo
            ? precInfo.isCrossSheet
              ? pal.arcCrossColor
              : pal.arcColor
            : depInfo
            ? depInfo.isCrossSheet
              ? pal.depCrossColor
              : pal.depArcColor
            : isHov
            ? "#38bdf8"
            : isInRng
            ? pal.rangeStroke
            : pal.vertexColor || "#00e68a";
          ctx.strokeStyle = isSel ? pal.selectStroke : "rgba(0,0,0,0.5)";
          ctx.lineWidth = isSel ? 2.5 : 1.2;
          ctx.beginPath();
          ctx.arc(proj.x, proj.y, radius, 0, Math.PI * 2);
          ctx.fill();
          ctx.stroke();

          // Hit diamond around vertex
          const hr = 14;
          this.hitRegions.push({
            sheetIndex: sIdx,
            row: r,
            col: c,
            depth: proj.depth - 0.2,
            poly: [
              { x: proj.x - hr, y: proj.y - hr },
              { x: proj.x + hr, y: proj.y - hr },
              { x: proj.x + hr, y: proj.y + hr },
              { x: proj.x - hr, y: proj.y + hr }
            ]
          });

          if (this.showLabels && (isSel || isHov)) {
            const text = ExcelEngine.formatCellValue(res, sheet.cells[r][c].fmt);
            ctx.font = `700 12px "SF Mono", ui-monospace, monospace`;
            const tw = ctx.measureText(text).width;
            ctx.fillStyle = pal.selectStroke;
            drawRoundRect(ctx, proj.x - tw * 0.5 - 6, proj.y - 26, tw + 12, 20, 5);
            ctx.fill();
            ctx.fillStyle = pal.selectText || "#ffffff";
            ctx.textAlign = "center";
            ctx.textBaseline = "middle";
            ctx.fillText(text, proj.x, proj.y - 16);
          }
        }
      }
    }

    _getArcAnchor(sIdx, row, col) {
      const sheet = this.workbook.sheets[sIdx];
      if (!sheet) return null;
      const pos = this._cellCenterWorld(sheet, row, col);
      const yBase = this._getSheetBaseY(sIdx);
      const h = this._getAnimatedHeight(sIdx, row, col);
      const y =
        this.viewMode === "cube"
          ? yBase
          : yBase + (h >= 0 ? Math.max(0.14, h) : 0.08);
      return { x: pos.x, y, z: pos.z };
    }

    _drawSingleArc(ctx, fromAnchor, toAnchor, strokeColor, glowRgba, liftBias, phaseOffset, thinMode) {
      const midX = (fromAnchor.x + toAnchor.x) * 0.5;
      const midZ = (fromAnchor.z + toAnchor.z) * 0.5;
      const dist = Math.hypot(toAnchor.x - fromAnchor.x, toAnchor.z - fromAnchor.z);
      const arcLift = Math.max(0.85, dist * 0.42) + liftBias;
      const midY = Math.max(fromAnchor.y, toAnchor.y) + arcLift;

      const steps = 24;
      const screenPts = [];
      for (let k = 0; k <= steps; k++) {
        const u = k / steps;
        const inv = 1 - u;
        const wx = inv * inv * fromAnchor.x + 2 * inv * u * midX + u * u * toAnchor.x;
        const wy = inv * inv * fromAnchor.y + 2 * inv * u * midY + u * u * toAnchor.y;
        const wz = inv * inv * fromAnchor.z + 2 * inv * u * midZ + u * u * toAnchor.z;
        screenPts.push(this.project(wx, wy, wz));
      }

      ctx.save();
      ctx.beginPath();
      ctx.moveTo(screenPts[0].x, screenPts[0].y);
      for (let k = 1; k < screenPts.length; k++) ctx.lineTo(screenPts[k].x, screenPts[k].y);

      // Soft outer glow
      ctx.strokeStyle = glowRgba;
      ctx.lineWidth = thinMode ? 4 : 6;
      ctx.lineCap = "round";
      ctx.stroke();

      // Crisp inner beam
      ctx.strokeStyle = strokeColor;
      ctx.lineWidth = thinMode ? 1.5 : 2.1;
      ctx.stroke();

      // Animated energy pulse + soft comet tail flowing strictly fromAnchor -> toAnchor
      const pulseU = (this.time * 0.85 + phaseOffset) % 1;
      const pFloat = pulseU * steps;
      const pIdx = Math.min(steps - 1, Math.floor(pFloat));

      for (let tail = 3; tail >= 1; tail--) {
        const tIdx = Math.max(0, pIdx - tail);
        const tp = screenPts[tIdx];
        ctx.fillStyle = strokeColor;
        ctx.globalAlpha = (4 - tail) * 0.22;
        ctx.beginPath();
        ctx.arc(tp.x, tp.y, 3.2 - tail * 0.55, 0, Math.PI * 2);
        ctx.fill();
      }

      ctx.globalAlpha = 1;
      const pulsePt = screenPts[pIdx];
      ctx.fillStyle = "#ffffff";
      ctx.shadowColor = strokeColor;
      ctx.shadowBlur = 10;
      ctx.beginPath();
      ctx.arc(pulsePt.x, pulsePt.y, 3.6, 0, Math.PI * 2);
      ctx.fill();

      // Subtle luminous target node ring
      const endPt = screenPts[steps];
      ctx.shadowBlur = 6;
      ctx.strokeStyle = strokeColor;
      ctx.lineWidth = 1.5;
      ctx.beginPath();
      ctx.arc(endPt.x, endPt.y, 4.2, 0, Math.PI * 2);
      ctx.stroke();

      ctx.restore();
    }

    _drawFormulaArcs(ctx, pal, selEval) {
      const selSIdx = this.selected.sheetIndex;
      const allowCrossSheet = this.viewMode === "stacked" || this.viewMode === "cube";
      if (!allowCrossSheet && selSIdx !== this.activeSheetIndex) return;
      const selAnchor = this._getArcAnchor(selSIdx, this.selected.row, this.selected.col);
      if (!selAnchor) return;

      const precedents = (selEval.precedents || []).slice(0, 64);
      const dependents = (selEval.dependents || []).slice(0, 64);
      const thinMode = precedents.length + dependents.length > 16;

      // 1. Precedent arcs: source -> selected (cyan same-sheet, amber cross-sheet)
      for (let i = 0; i < precedents.length; i++) {
        const p = precedents[i];
        if (!allowCrossSheet && p.sheetIndex !== this.activeSheetIndex) continue;
        if (p.sheetIndex === selSIdx && p.row === this.selected.row && p.col === this.selected.col) continue;

        const srcAnchor = this._getArcAnchor(p.sheetIndex, p.row, p.col);
        if (!srcAnchor) continue;

        const isCrossSheet = p.sheetIndex !== selSIdx;
        const strokeColor = isCrossSheet ? pal.arcCrossColor : pal.arcColor;
        const glowRgba = isCrossSheet ? "rgba(245, 158, 11, 0.26)" : "rgba(56, 189, 248, 0.26)";
        const liftBias = isCrossSheet ? -0.15 : 0.15;

        this._drawSingleArc(ctx, srcAnchor, selAnchor, strokeColor, glowRgba, liftBias, i * 0.23, thinMode);
      }

      // 2. Dependent arcs: selected -> downstream target (emerald same-sheet, violet cross-sheet)
      for (let i = 0; i < dependents.length; i++) {
        const d = dependents[i];
        if (!allowCrossSheet && d.sheetIndex !== this.activeSheetIndex) continue;
        if (d.sheetIndex === selSIdx && d.row === this.selected.row && d.col === this.selected.col) continue;

        const dstAnchor = this._getArcAnchor(d.sheetIndex, d.row, d.col);
        if (!dstAnchor) continue;

        const isCrossSheet = d.sheetIndex !== selSIdx;
        const strokeColor = isCrossSheet ? pal.depCrossColor : pal.depArcColor;
        const glowRgba = isCrossSheet ? "rgba(168, 85, 247, 0.26)" : "rgba(16, 185, 129, 0.26)";
        // Slightly higher arc lift so outgoing arcs clearly separate from incoming arcs
        const liftBias = isCrossSheet ? 0.25 : 0.45;

        this._drawSingleArc(ctx, selAnchor, dstAnchor, strokeColor, glowRgba, liftBias, i * 0.29 + 0.5, thinMode);
      }
    }
  }

  global.Excel3DRenderer = Excel3DRenderer;
})(typeof window !== "undefined" ? window : globalThis);
