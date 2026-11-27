/**
 * Excel 3D Formula Engine
 * Zero-dependency recursive-descent Excel formula parser & evaluator.
 * Supports arithmetic, comparisons, string concatenation, absolute refs ($A$1),
 * ranges (A1:D4), cross-sheet refs (Sheet!A1, 'Sheet Name'!A1:C3),
 * financial/statistical/lookup/logical functions, precedent & reverse-dependent
 * tracking for bidirectional 3D glowing dependency arcs, and rich formatting.
 */
(function (global) {
  class FormulaError extends Error {
    constructor(code) {
      super(code);
      this.name = "FormulaError";
      this.code = code;
    }
  }

  function colToLetter(col) {
    let s = "";
    let n = col + 1;
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function letterToCol(letters) {
    let col = 0;
    const upper = letters.toUpperCase();
    for (let i = 0; i < upper.length; i++) {
      col = col * 26 + (upper.charCodeAt(i) - 64);
    }
    return col - 1;
  }

  function cellAddress(row, col) {
    return colToLetter(col) + (row + 1);
  }

  function parseSingleRef(refStr) {
    const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(refStr.trim());
    if (!m) return null;
    return {
      col: letterToCol(m[1]),
      row: parseInt(m[2], 10) - 1
    };
  }

  function findSheetIndex(workbook, sheetName) {
    const target = sheetName.replace(/^'|'$/g, "").replace(/''/g, "'").trim().toLowerCase();
    return workbook.sheets.findIndex((s) => s.name.toLowerCase() === target);
  }

  // --- Tokenizer & Recursive-Descent Parser ---

  function tokenize(expr) {
    const tokens = [];
    let i = 0;
    const len = expr.length;

    while (i < len) {
      const ch = expr[i];

      // Skip whitespace
      if (/\s/.test(ch)) {
        i++;
        continue;
      }

      // Double-quoted string literal (supports "" escape)
      if (ch === '"') {
        let str = "";
        i++;
        let closed = false;
        while (i < len) {
          if (expr[i] === '"') {
            if (expr[i + 1] === '"') {
              str += '"';
              i += 2;
            } else {
              i++;
              closed = true;
              break;
            }
          } else {
            str += expr[i++];
          }
        }
        if (!closed) throw new FormulaError("#ERROR!");
        tokens.push({ type: "STRING", value: str });
        continue;
      }

      // Quoted sheet reference: 'Sheet Name'!$A$1 or 'Sheet Name'!$A$1:$C$3
      if (ch === "'") {
        let sheetName = "";
        i++;
        let closed = false;
        while (i < len) {
          if (expr[i] === "'") {
            if (expr[i + 1] === "'") {
              sheetName += "'";
              i += 2;
            } else {
              i++;
              closed = true;
              break;
            }
          } else {
            sheetName += expr[i++];
          }
        }
        if (!closed || expr[i] !== "!") throw new FormulaError("#REF!");
        i++; // consume '!'
        const rest = expr.slice(i);
        const refMatch = /^(\$?[A-Za-z]{1,3}\$?\d+)(?::(\$?[A-Za-z]{1,3}\$?\d+))?/.exec(rest);
        if (!refMatch) throw new FormulaError("#REF!");
        i += refMatch[0].length;
        if (refMatch[2]) {
          tokens.push({ type: "RANGE", sheetName, start: refMatch[1], end: refMatch[2] });
        } else {
          tokens.push({ type: "REF", sheetName, ref: refMatch[1] });
        }
        continue;
      }

      // Number literal (including decimals and scientific notation)
      const rest = expr.slice(i);
      const numMatch = /^(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?/.exec(rest);
      if (numMatch && (ch === "." || (ch >= "0" && ch <= "9"))) {
        tokens.push({ type: "NUMBER", value: parseFloat(numMatch[0]) });
        i += numMatch[0].length;
        continue;
      }

      // Two-character comparison operators
      const two = expr.slice(i, i + 2);
      if (two === ">=" || two === "<=" || two === "<>" || two === "!=") {
        tokens.push({ type: "OP", value: two });
        i += 2;
        continue;
      }

      // Single-character operators and punctuation
      if ("+-*/^&=<>%".includes(ch)) {
        tokens.push({ type: "OP", value: ch });
        i++;
        continue;
      }
      if (ch === "(") {
        tokens.push({ type: "LPAREN" });
        i++;
        continue;
      }
      if (ch === ")") {
        tokens.push({ type: "RPAREN" });
        i++;
        continue;
      }
      if (ch === ",") {
        tokens.push({ type: "COMMA" });
        i++;
        continue;
      }

      // Unquoted sheet reference: Sheet1!A1 or Sheet1!$A$1:$C$3
      const sheetRefMatch = /^([A-Za-z_][A-Za-z0-9_.]*)!(\$?[A-Za-z]{1,3}\$?\d+)(?::(\$?[A-Za-z]{1,3}\$?\d+))?/.exec(rest);
      if (sheetRefMatch) {
        i += sheetRefMatch[0].length;
        if (sheetRefMatch[3]) {
          tokens.push({ type: "RANGE", sheetName: sheetRefMatch[1], start: sheetRefMatch[2], end: sheetRefMatch[3] });
        } else {
          tokens.push({ type: "REF", sheetName: sheetRefMatch[1], ref: sheetRefMatch[2] });
        }
        continue;
      }

      // Local range: $A$1:$D$4
      const localRangeMatch = /^(\$?[A-Za-z]{1,3}\$?\d+):(\$?[A-Za-z]{1,3}\$?\d+)(?![A-Za-z0-9_!(])/.exec(rest);
      if (localRangeMatch) {
        i += localRangeMatch[0].length;
        tokens.push({ type: "RANGE", sheetName: null, start: localRangeMatch[1], end: localRangeMatch[2] });
        continue;
      }

      // Local cell ref: $A$1 or B2 (not followed by '(' so function names like LOG10( aren't captured)
      const localRefMatch = /^(\$?[A-Za-z]{1,3}\$?\d+)(?![A-Za-z0-9_!(])/.exec(rest);
      if (localRefMatch) {
        i += localRefMatch[0].length;
        tokens.push({ type: "REF", sheetName: null, ref: localRefMatch[1] });
        continue;
      }

      // Identifier / function name / boolean literal
      const identMatch = /^[A-Za-z_][A-Za-z0-9_.]*/.exec(rest);
      if (identMatch) {
        const word = identMatch[0];
        const upper = word.toUpperCase();
        i += word.length;
        // Look ahead past optional spaces to see if this is a function call
        let k = i;
        while (k < len && /\s/.test(expr[k])) k++;
        if (expr[k] !== "(" && (upper === "TRUE" || upper === "FALSE")) {
          tokens.push({ type: "BOOL", value: upper === "TRUE" });
        } else {
          tokens.push({ type: "IDENT", value: upper });
        }
        continue;
      }

      throw new FormulaError("#VALUE!");
    }

    return tokens;
  }

  function parseTokens(tokens) {
    let pos = 0;

    function peek() {
      return tokens[pos] || null;
    }

    function consume() {
      return tokens[pos++];
    }

    function parseComparison() {
      let left = parseConcat();
      while (peek() && peek().type === "OP" && ["=", "<>", "!=", "<", ">", "<=", ">="].includes(peek().value)) {
        const op = consume().value;
        const right = parseConcat();
        left = { type: "Binary", op, left, right };
      }
      return left;
    }

    function parseConcat() {
      let left = parseAdditive();
      while (peek() && peek().type === "OP" && peek().value === "&") {
        const op = consume().value;
        const right = parseAdditive();
        left = { type: "Binary", op, left, right };
      }
      return left;
    }

    function parseAdditive() {
      let left = parseMultiplicative();
      while (peek() && peek().type === "OP" && (peek().value === "+" || peek().value === "-")) {
        const op = consume().value;
        const right = parseMultiplicative();
        left = { type: "Binary", op, left, right };
      }
      return left;
    }

    function parseMultiplicative() {
      let left = parseUnary();
      while (peek() && peek().type === "OP" && (peek().value === "*" || peek().value === "/")) {
        const op = consume().value;
        const right = parseUnary();
        left = { type: "Binary", op, left, right };
      }
      return left;
    }

    function parseUnary() {
      if (peek() && peek().type === "OP" && (peek().value === "+" || peek().value === "-")) {
        const op = consume().value;
        const expr = parseUnary();
        return { type: "Unary", op, expr };
      }
      return parsePower();
    }

    function parsePower() {
      let left = parsePostfix();
      while (peek() && peek().type === "OP" && peek().value === "^") {
        consume();
        const right = parseUnary();
        left = { type: "Binary", op: "^", left, right };
      }
      return left;
    }

    function parsePostfix() {
      let node = parsePrimary();
      while (peek() && peek().type === "OP" && peek().value === "%") {
        consume();
        node = { type: "PostfixPercent", expr: node };
      }
      return node;
    }

    function parsePrimary() {
      const tok = peek();
      if (!tok) throw new FormulaError("#ERROR!");

      if (tok.type === "NUMBER") {
        consume();
        return { type: "Number", value: tok.value };
      }

      if (tok.type === "STRING") {
        consume();
        return { type: "String", value: tok.value };
      }

      if (tok.type === "BOOL") {
        consume();
        return { type: "Bool", value: tok.value };
      }

      if (tok.type === "REF") {
        consume();
        const coord = parseSingleRef(tok.ref);
        if (!coord) throw new FormulaError("#REF!");
        return { type: "Ref", sheetName: tok.sheetName, row: coord.row, col: coord.col };
      }

      if (tok.type === "RANGE") {
        consume();
        const s = parseSingleRef(tok.start);
        const e = parseSingleRef(tok.end);
        if (!s || !e) throw new FormulaError("#REF!");
        return {
          type: "Range",
          sheetName: tok.sheetName,
          r1: Math.min(s.row, e.row),
          c1: Math.min(s.col, e.col),
          r2: Math.max(s.row, e.row),
          c2: Math.max(s.col, e.col)
        };
      }

      if (tok.type === "IDENT") {
        consume();
        if (peek() && peek().type === "LPAREN") {
          consume(); // '('
          const args = [];
          if (peek() && peek().type !== "RPAREN") {
            while (true) {
              if (peek() && (peek().type === "COMMA" || peek().type === "RPAREN")) {
                args.push({ type: "Empty" });
              } else {
                args.push(parseComparison());
              }
              if (peek() && peek().type === "COMMA") {
                consume();
                continue;
              }
              break;
            }
          }
          if (!peek() || peek().type !== "RPAREN") throw new FormulaError("#ERROR!");
          consume(); // ')'
          return { type: "Call", name: tok.value, args };
        }
        throw new FormulaError("#NAME?");
      }

      if (tok.type === "LPAREN") {
        consume();
        const inner = parseComparison();
        if (!peek() || peek().type !== "RPAREN") throw new FormulaError("#ERROR!");
        consume();
        return inner;
      }

      throw new FormulaError("#ERROR!");
    }

    const ast = parseComparison();
    if (pos < tokens.length) throw new FormulaError("#ERROR!");
    return ast;
  }

  // --- Value Coercion & Matching Helpers ---

  function toNumber(v) {
    if (typeof v === "number") {
      if (!Number.isFinite(v)) throw new FormulaError("#NUM!");
      return v;
    }
    if (typeof v === "boolean") return v ? 1 : 0;
    if (v === "" || v === null || v === undefined) return 0;
    if (typeof v === "string") {
      const trimmed = v.trim();
      if (trimmed === "") return 0;
      const n = Number(trimmed);
      if (Number.isFinite(n)) return n;
      throw new FormulaError("#VALUE!");
    }
    throw new FormulaError("#VALUE!");
  }

  function toBool(v) {
    if (typeof v === "boolean") return v;
    if (typeof v === "number") return v !== 0;
    if (typeof v === "string") {
      const u = v.trim().toUpperCase();
      if (u === "TRUE") return true;
      if (u === "FALSE" || u === "") return false;
      const n = Number(u);
      if (Number.isFinite(n)) return n !== 0;
      return true;
    }
    return Boolean(v);
  }

  function compareTwo(a, b, op) {
    let la = a;
    let lb = b;
    if (la === "" && typeof lb === "number") la = 0;
    if (lb === "" && typeof la === "number") lb = 0;

    let cmp;
    if (typeof la === "number" && typeof lb === "number") {
      cmp = la === lb ? 0 : la < lb ? -1 : 1;
    } else if (typeof la === "boolean" && typeof lb === "boolean") {
      cmp = la === lb ? 0 : la ? 1 : -1;
    } else {
      const sa = String(la ?? "").toLowerCase();
      const sb = String(lb ?? "").toLowerCase();
      cmp = sa === sb ? 0 : sa < sb ? -1 : 1;
    }

    if (op === "=") return cmp === 0;
    if (op === "<>" || op === "!=") return cmp !== 0;
    if (op === "<") return cmp < 0;
    if (op === ">") return cmp > 0;
    if (op === "<=") return cmp <= 0;
    if (op === ">=") return cmp >= 0;
    return false;
  }

  function wildcardToRegex(pattern) {
    const escaped = pattern.replace(/[.+^${}()|[\]\\]/g, "\\$&");
    const regexStr = "^" + escaped.replace(/\*/g, ".*").replace(/\?/g, ".") + "$";
    return new RegExp(regexStr, "i");
  }

  function valuesExactMatch(cellVal, lookupVal) {
    if (typeof lookupVal === "string" && typeof cellVal === "string") {
      if (lookupVal.includes("*") || lookupVal.includes("?")) {
        return wildcardToRegex(lookupVal).test(cellVal);
      }
      return cellVal.toLowerCase() === lookupVal.toLowerCase();
    }
    if (typeof lookupVal === "number" && typeof cellVal === "number") {
      return Math.abs(cellVal - lookupVal) < 1e-12;
    }
    if (typeof lookupVal === "boolean" && typeof cellVal === "boolean") {
      return cellVal === lookupVal;
    }
    return String(cellVal).toLowerCase() === String(lookupVal).toLowerCase();
  }

  function matchesCriteria(cellVal, criteria) {
    if (typeof criteria === "number") {
      return typeof cellVal === "number" && Math.abs(cellVal - criteria) < 1e-12;
    }
    if (typeof criteria === "boolean") {
      return typeof cellVal === "boolean" && cellVal === criteria;
    }
    const critStr = String(criteria ?? "").trim();
    const opMatch = /^(>=|<=|<>|!=|=|>|<)(.*)$/.exec(critStr);
    if (opMatch) {
      const op = opMatch[1];
      const rhsRaw = opMatch[2].trim();
      const rhsNum = rhsRaw !== "" && !isNaN(Number(rhsRaw)) ? Number(rhsRaw) : null;
      if (rhsNum !== null) {
        if (typeof cellVal === "number") {
          return compareTwo(cellVal, rhsNum, op);
        }
        return op === "<>" || op === "!=";
      }
      if (op === "=") {
        if (rhsRaw === "") return cellVal === "" || cellVal === null || cellVal === undefined;
        return wildcardToRegex(rhsRaw).test(String(cellVal ?? ""));
      }
      if (op === "<>" || op === "!=") {
        if (rhsRaw === "") return cellVal !== "" && cellVal !== null && cellVal !== undefined;
        return !wildcardToRegex(rhsRaw).test(String(cellVal ?? ""));
      }
      return compareTwo(String(cellVal ?? ""), rhsRaw, op);
    }

    // Plain criteria (number string or wildcard text)
    if (critStr !== "" && !isNaN(Number(critStr))) {
      const num = Number(critStr);
      if (typeof cellVal === "number") return Math.abs(cellVal - num) < 1e-12;
    }
    return wildcardToRegex(critStr).test(String(cellVal ?? ""));
  }

  // --- Financial Math Helpers ---

  function computeIRR(flows, guess) {
    let hasPos = false;
    let hasNeg = false;
    for (let i = 0; i < flows.length; i++) {
      if (flows[i] > 0) hasPos = true;
      if (flows[i] < 0) hasNeg = true;
    }
    if (!hasPos || !hasNeg) throw new FormulaError("#NUM!");

    function npvAt(r) {
      let sum = 0;
      const base = 1 + r;
      for (let t = 0; t < flows.length; t++) {
        sum += flows[t] / Math.pow(base, t);
      }
      return sum;
    }

    function dNpvAt(r) {
      let sum = 0;
      const base = 1 + r;
      for (let t = 1; t < flows.length; t++) {
        sum -= (t * flows[t]) / Math.pow(base, t + 1);
      }
      return sum;
    }

    // Newton-Raphson from guess
    let rate = typeof guess === "number" && Number.isFinite(guess) ? guess : 0.1;
    for (let iter = 0; iter < 100; iter++) {
      const f = npvAt(rate);
      if (Math.abs(f) < 1e-10) return rate;
      const df = dNpvAt(rate);
      if (!Number.isFinite(df) || Math.abs(df) < 1e-14) break;
      const next = rate - f / df;
      if (!Number.isFinite(next) || next <= -0.999999) break;
      if (Math.abs(next - rate) < 1e-10 && Math.abs(npvAt(next)) < 1e-6) return next;
      rate = next;
    }

    // Bracketed bisection fallback across wide range [-0.95, 10.0]
    const grid = [];
    for (let r = -0.95; r <= 2.0; r += 0.05) grid.push(r);
    for (let r = 2.5; r <= 10.0; r += 0.5) grid.push(r);

    for (let i = 0; i < grid.length - 1; i++) {
      let lo = grid[i];
      let hi = grid[i + 1];
      let fLo = npvAt(lo);
      let fHi = npvAt(hi);
      if (Math.abs(fLo) < 1e-9) return lo;
      if (Math.abs(fHi) < 1e-9) return hi;
      if (fLo * fHi < 0) {
        for (let iter = 0; iter < 100; iter++) {
          const mid = (lo + hi) / 2;
          const fMid = npvAt(mid);
          if (Math.abs(fMid) < 1e-10 || Math.abs(hi - lo) < 1e-11) return mid;
          if (fLo * fMid <= 0) {
            hi = mid;
            fHi = fMid;
          } else {
            lo = mid;
            fLo = fMid;
          }
        }
        return (lo + hi) / 2;
      }
    }

    throw new FormulaError("#NUM!");
  }

  // --- Workbook Evaluator ---

  function evaluateWorkbook(workbook) {
    const results = workbook.sheets.map((sheet) =>
      Array.from({ length: sheet.rows }, () =>
        Array.from({ length: sheet.cols }, () => ({
          value: "",
          numericValue: null,
          isFormula: false,
          error: null,
          precedents: [],
          dependents: []
        }))
      )
    );

    const computed = new Set();
    const visiting = new Set();

    function keyOf(sIdx, r, c) {
      return `${sIdx}:${r}:${c}`;
    }

    function dedupeRefs(list) {
      const seen = new Set();
      return list.filter((p) => {
        const k = `${p.sheetIndex}:${p.row}:${p.col}`;
        if (seen.has(k)) return false;
        seen.add(k);
        return true;
      });
    }

    function evalCell(sIdx, r, c) {
      const sheet = workbook.sheets[sIdx];
      if (!sheet || r < 0 || c < 0 || r >= sheet.rows || c >= sheet.cols) {
        return { value: "#REF!", numericValue: null, isFormula: false, error: "#REF!", precedents: [], dependents: [] };
      }

      const k = keyOf(sIdx, r, c);
      if (computed.has(k)) return results[sIdx][r][c];
      if (visiting.has(k)) {
        return { value: "#CYCLE!", numericValue: null, isFormula: true, error: "#CYCLE!", precedents: [], dependents: [] };
      }

      visiting.add(k);
      const cell = sheet.cells[r][c];
      const raw = cell && cell.raw !== undefined && cell.raw !== null ? String(cell.raw).trim() : "";

      let out;
      if (raw === "") {
        out = { value: "", numericValue: null, isFormula: false, error: null, precedents: [], dependents: [] };
      } else if (raw.startsWith("=")) {
        const precedents = [];
        try {
          const tokens = tokenize(raw.slice(1));
          const ast = parseTokens(tokens);
          const val = evalNode(ast, sIdx, precedents);
          const isNum = typeof val === "number" && Number.isFinite(val);
          const errStr = typeof val === "string" && val.startsWith("#") ? val : null;
          out = {
            value: val,
            numericValue: isNum ? val : null,
            isFormula: true,
            error: errStr,
            precedents: dedupeRefs(precedents),
            dependents: []
          };
        } catch (err) {
          const code = err instanceof FormulaError ? err.code : "#ERROR!";
          out = {
            value: code,
            numericValue: null,
            isFormula: true,
            error: code,
            precedents: dedupeRefs(precedents),
            dependents: []
          };
        }
      } else {
        const cleaned = raw.replace(/[$,%\s]/g, "");
        const isPct = raw.endsWith("%") && cleaned !== "" && !isNaN(Number(cleaned));
        if (cleaned !== "" && !isNaN(Number(cleaned))) {
          const num = isPct ? Number(cleaned) / 100 : Number(cleaned);
          out = { value: num, numericValue: num, isFormula: false, error: null, precedents: [], dependents: [] };
        } else {
          out = { value: raw, numericValue: null, isFormula: false, error: null, precedents: [], dependents: [] };
        }
      }

      visiting.delete(k);
      computed.add(k);
      results[sIdx][r][c] = out;
      return out;
    }

    function resolveSheetIdx(sheetName, currentSheetIdx) {
      if (sheetName === null || sheetName === undefined) return currentSheetIdx;
      const idx = findSheetIndex(workbook, sheetName);
      if (idx === -1) throw new FormulaError("#REF!");
      return idx;
    }

    function getCellMatrix(node, currentSheetIdx, precedents) {
      if (node.type === "Range") {
        const sIdx = resolveSheetIdx(node.sheetName, currentSheetIdx);
        const matrix = [];
        for (let r = node.r1; r <= node.r2; r++) {
          const rowArr = [];
          for (let c = node.c1; c <= node.c2; c++) {
            precedents.push({ sheetIndex: sIdx, row: r, col: c });
            rowArr.push(evalCell(sIdx, r, c));
          }
          matrix.push(rowArr);
        }
        return matrix;
      }
      if (node.type === "Ref") {
        const sIdx = resolveSheetIdx(node.sheetName, currentSheetIdx);
        precedents.push({ sheetIndex: sIdx, row: node.row, col: node.col });
        return [[evalCell(sIdx, node.row, node.col)]];
      }
      const val = evalNode(node, currentSheetIdx, precedents);
      const isNum = typeof val === "number" && Number.isFinite(val);
      return [[{ value: val, numericValue: isNum ? val : null, error: null }]];
    }

    function collectNumericValues(argNodes, currentSheetIdx, precedents) {
      const nums = [];
      for (const arg of argNodes) {
        if (arg.type === "Empty") continue;
        if (arg.type === "Range") {
          const matrix = getCellMatrix(arg, currentSheetIdx, precedents);
          for (const row of matrix) {
            for (const cell of row) {
              if (cell.error) throw new FormulaError(cell.error);
              if (cell.numericValue !== null) nums.push(cell.numericValue);
            }
          }
        } else {
          const v = evalNode(arg, currentSheetIdx, precedents);
          if (typeof v === "number" && Number.isFinite(v)) {
            nums.push(v);
          } else if (typeof v === "boolean") {
            nums.push(v ? 1 : 0);
          } else if (typeof v === "string" && v.trim() !== "" && !isNaN(Number(v.trim()))) {
            nums.push(Number(v.trim()));
          }
        }
      }
      return nums;
    }

    function evalFunction(name, args, currentSheetIdx, precedents) {
      // Lazy / control-flow functions first
      if (name === "IF") {
        const cond = args[0] ? toBool(evalNode(args[0], currentSheetIdx, precedents)) : false;
        if (cond) {
          return args[1] && args[1].type !== "Empty" ? evalNode(args[1], currentSheetIdx, precedents) : true;
        }
        return args[2] && args[2].type !== "Empty" ? evalNode(args[2], currentSheetIdx, precedents) : false;
      }

      if (name === "IFERROR") {
        if (!args[0] || args[0].type === "Empty") return "";
        try {
          const val = evalNode(args[0], currentSheetIdx, precedents);
          if (typeof val === "string" && val.startsWith("#")) {
            return args[1] && args[1].type !== "Empty" ? evalNode(args[1], currentSheetIdx, precedents) : "";
          }
          return val;
        } catch (err) {
          if (err instanceof FormulaError) {
            return args[1] && args[1].type !== "Empty" ? evalNode(args[1], currentSheetIdx, precedents) : "";
          }
          throw err;
        }
      }

      if (name === "AND") {
        if (!args.length) throw new FormulaError("#VALUE!");
        let sawAny = false;
        for (const arg of args) {
          if (arg.type === "Empty") continue;
          if (arg.type === "Range") {
            const matrix = getCellMatrix(arg, currentSheetIdx, precedents);
            for (const row of matrix) {
              for (const cell of row) {
                if (cell.error) throw new FormulaError(cell.error);
                if (cell.value === "" || cell.value === null) continue;
                sawAny = true;
                if (!toBool(cell.value)) return false;
              }
            }
          } else {
            sawAny = true;
            if (!toBool(evalNode(arg, currentSheetIdx, precedents))) return false;
          }
        }
        return sawAny ? true : false;
      }

      if (name === "OR") {
        if (!args.length) throw new FormulaError("#VALUE!");
        for (const arg of args) {
          if (arg.type === "Empty") continue;
          if (arg.type === "Range") {
            const matrix = getCellMatrix(arg, currentSheetIdx, precedents);
            for (const row of matrix) {
              for (const cell of row) {
                if (cell.error) throw new FormulaError(cell.error);
                if (cell.value === "" || cell.value === null) continue;
                if (toBool(cell.value)) return true;
              }
            }
          } else {
            if (toBool(evalNode(arg, currentSheetIdx, precedents))) return true;
          }
        }
        return false;
      }

      // Aggregation & Statistical functions
      if (name === "SUM") {
        return collectNumericValues(args, currentSheetIdx, precedents).reduce((a, b) => a + b, 0);
      }

      if (name === "AVERAGE" || name === "AVG") {
        const nums = collectNumericValues(args, currentSheetIdx, precedents);
        return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0;
      }

      if (name === "MIN") {
        const nums = collectNumericValues(args, currentSheetIdx, precedents);
        return nums.length ? Math.min(...nums) : 0;
      }

      if (name === "MAX") {
        const nums = collectNumericValues(args, currentSheetIdx, precedents);
        return nums.length ? Math.max(...nums) : 0;
      }

      if (name === "COUNT") {
        return collectNumericValues(args, currentSheetIdx, precedents).length;
      }

      if (name === "COUNTA") {
        let count = 0;
        for (const arg of args) {
          if (arg.type === "Empty") continue;
          if (arg.type === "Range") {
            const matrix = getCellMatrix(arg, currentSheetIdx, precedents);
            for (const row of matrix) {
              for (const cell of row) {
                if (cell.value !== "" && cell.value !== null && cell.value !== undefined) count++;
              }
            }
          } else {
            const v = evalNode(arg, currentSheetIdx, precedents);
            if (v !== "" && v !== null && v !== undefined) count++;
          }
        }
        return count;
      }

      if (name === "MEDIAN") {
        const nums = collectNumericValues(args, currentSheetIdx, precedents).sort((a, b) => a - b);
        if (!nums.length) return 0;
        const mid = Math.floor(nums.length / 2);
        return nums.length % 2 === 1 ? nums[mid] : (nums[mid - 1] + nums[mid]) / 2;
      }

      if (name === "STDEV" || name === "STDEV.S") {
        const nums = collectNumericValues(args, currentSheetIdx, precedents);
        if (nums.length < 2) throw new FormulaError("#DIV/0!");
        const mean = nums.reduce((a, b) => a + b, 0) / nums.length;
        const sumSq = nums.reduce((acc, x) => acc + Math.pow(x - mean, 2), 0);
        return Math.sqrt(sumSq / (nums.length - 1));
      }

      // Math functions
      if (name === "ABS") {
        return Math.abs(toNumber(args[0] ? evalNode(args[0], currentSheetIdx, precedents) : 0));
      }

      if (name === "SQRT") {
        const n = toNumber(args[0] ? evalNode(args[0], currentSheetIdx, precedents) : 0);
        if (n < 0) throw new FormulaError("#NUM!");
        return Math.sqrt(n);
      }

      if (name === "ROUND") {
        const num = toNumber(args[0] ? evalNode(args[0], currentSheetIdx, precedents) : 0);
        const digits = args[1] && args[1].type !== "Empty" ? Math.trunc(toNumber(evalNode(args[1], currentSheetIdx, precedents))) : 0;
        if (digits >= 0) {
          const f = Math.pow(10, digits);
          return Math.round((num + Number.EPSILON * Math.sign(num)) * f) / f;
        }
        const f = Math.pow(10, -digits);
        return Math.round(num / f) * f;
      }

      if (name === "POWER") {
        const base = toNumber(args[0] ? evalNode(args[0], currentSheetIdx, precedents) : 0);
        const exp = toNumber(args[1] ? evalNode(args[1], currentSheetIdx, precedents) : 1);
        const res = Math.pow(base, exp);
        if (!Number.isFinite(res)) throw new FormulaError("#NUM!");
        return res;
      }

      // Financial functions
      if (name === "NPV") {
        if (args.length < 2) throw new FormulaError("#VALUE!");
        const rate = toNumber(evalNode(args[0], currentSheetIdx, precedents));
        const flows = collectNumericValues(args.slice(1), currentSheetIdx, precedents);
        return flows.reduce((acc, cf, idx) => acc + cf / Math.pow(1 + rate, idx + 1), 0);
      }

      if (name === "IRR") {
        if (args.length < 1) throw new FormulaError("#VALUE!");
        let flows;
        let guess = 0.1;
        if (args.length === 1) {
          flows = collectNumericValues([args[0]], currentSheetIdx, precedents);
        } else if (args.length === 2 && args[0].type === "Range") {
          flows = collectNumericValues([args[0]], currentSheetIdx, precedents);
          if (args[1].type !== "Empty") guess = toNumber(evalNode(args[1], currentSheetIdx, precedents));
        } else {
          flows = collectNumericValues(args, currentSheetIdx, precedents);
        }
        return computeIRR(flows, guess);
      }

      if (name === "PMT") {
        if (args.length < 3) throw new FormulaError("#VALUE!");
        const rate = toNumber(evalNode(args[0], currentSheetIdx, precedents));
        const nper = toNumber(evalNode(args[1], currentSheetIdx, precedents));
        const pv = toNumber(evalNode(args[2], currentSheetIdx, precedents));
        const fv = args[3] && args[3].type !== "Empty" ? toNumber(evalNode(args[3], currentSheetIdx, precedents)) : 0;
        const type = args[4] && args[4].type !== "Empty" ? toNumber(evalNode(args[4], currentSheetIdx, precedents)) : 0;
        if (nper === 0) throw new FormulaError("#DIV/0!");
        if (rate === 0) return -(pv + fv) / nper;
        const pvif = Math.pow(1 + rate, nper);
        let pmt = (rate / (pvif - 1)) * -(pv * pvif + fv);
        if (type === 1) pmt /= 1 + rate;
        return pmt;
      }

      if (name === "FV") {
        if (args.length < 3) throw new FormulaError("#VALUE!");
        const rate = toNumber(evalNode(args[0], currentSheetIdx, precedents));
        const nper = toNumber(evalNode(args[1], currentSheetIdx, precedents));
        const pmt = toNumber(evalNode(args[2], currentSheetIdx, precedents));
        const pv = args[3] && args[3].type !== "Empty" ? toNumber(evalNode(args[3], currentSheetIdx, precedents)) : 0;
        const type = args[4] && args[4].type !== "Empty" ? toNumber(evalNode(args[4], currentSheetIdx, precedents)) : 0;
        if (rate === 0) return -(pv + pmt * nper);
        const pvif = Math.pow(1 + rate, nper);
        return -(pv * pvif + (pmt * (1 + rate * type) * (pvif - 1)) / rate);
      }

      if (name === "PV") {
        if (args.length < 3) throw new FormulaError("#VALUE!");
        const rate = toNumber(evalNode(args[0], currentSheetIdx, precedents));
        const nper = toNumber(evalNode(args[1], currentSheetIdx, precedents));
        const pmt = toNumber(evalNode(args[2], currentSheetIdx, precedents));
        const fv = args[3] && args[3].type !== "Empty" ? toNumber(evalNode(args[3], currentSheetIdx, precedents)) : 0;
        const type = args[4] && args[4].type !== "Empty" ? toNumber(evalNode(args[4], currentSheetIdx, precedents)) : 0;
        if (rate === 0) return -(fv + pmt * nper);
        const pvif = Math.pow(1 + rate, nper);
        return -(fv + (pmt * (1 + rate * type) * (pvif - 1)) / rate) / pvif;
      }

      // Conditional & Lookup functions
      if (name === "SUMIF") {
        if (args.length < 2) throw new FormulaError("#VALUE!");
        const critMatrix = getCellMatrix(args[0], currentSheetIdx, precedents);
        const criteria = evalNode(args[1], currentSheetIdx, precedents);
        const sumMatrix = args[2] && args[2].type !== "Empty" ? getCellMatrix(args[2], currentSheetIdx, precedents) : critMatrix;
        let total = 0;
        for (let r = 0; r < critMatrix.length; r++) {
          for (let c = 0; c < critMatrix[r].length; c++) {
            const cell = critMatrix[r][c];
            if (cell.error) continue;
            if (matchesCriteria(cell.value, criteria)) {
              const target = sumMatrix[r] && sumMatrix[r][c];
              if (target && target.numericValue !== null) total += target.numericValue;
            }
          }
        }
        return total;
      }

      if (name === "COUNTIF") {
        if (args.length < 2) throw new FormulaError("#VALUE!");
        const critMatrix = getCellMatrix(args[0], currentSheetIdx, precedents);
        const criteria = evalNode(args[1], currentSheetIdx, precedents);
        let count = 0;
        for (let r = 0; r < critMatrix.length; r++) {
          for (let c = 0; c < critMatrix[r].length; c++) {
            const cell = critMatrix[r][c];
            if (cell.error) continue;
            if (matchesCriteria(cell.value, criteria)) count++;
          }
        }
        return count;
      }

      if (name === "VLOOKUP") {
        if (args.length < 3) throw new FormulaError("#VALUE!");
        const lookup = evalNode(args[0], currentSheetIdx, precedents);
        const table = getCellMatrix(args[1], currentSheetIdx, precedents);
        const colIdx = Math.trunc(toNumber(evalNode(args[2], currentSheetIdx, precedents)));
        const approx = args[3] && args[3].type !== "Empty" ? toBool(evalNode(args[3], currentSheetIdx, precedents)) : true;
        if (colIdx < 1) throw new FormulaError("#VALUE!");
        if (!table.length || colIdx > table[0].length) throw new FormulaError("#REF!");

        if (!approx) {
          for (let r = 0; r < table.length; r++) {
            const keyCell = table[r][0];
            if (keyCell.error) continue;
            if (valuesExactMatch(keyCell.value, lookup)) {
              const res = table[r][colIdx - 1];
              if (res.error) throw new FormulaError(res.error);
              return res.value === "" ? 0 : res.value;
            }
          }
          throw new FormulaError("#N/A");
        } else {
          let bestRow = -1;
          for (let r = 0; r < table.length; r++) {
            const keyCell = table[r][0];
            if (keyCell.error || keyCell.value === "") continue;
            if (typeof keyCell.value === typeof lookup) {
              if (compareTwo(keyCell.value, lookup, "<=")) {
                bestRow = r;
              } else {
                break;
              }
            }
          }
          if (bestRow === -1) throw new FormulaError("#N/A");
          const res = table[bestRow][colIdx - 1];
          if (res.error) throw new FormulaError(res.error);
          return res.value === "" ? 0 : res.value;
        }
      }

      if (name === "INDEX") {
        if (args.length < 2) throw new FormulaError("#VALUE!");
        const matrix = getCellMatrix(args[0], currentSheetIdx, precedents);
        const rowNum = Math.trunc(toNumber(evalNode(args[1], currentSheetIdx, precedents)));
        const hasCol = args[2] && args[2].type !== "Empty";
        const colNum = hasCol ? Math.trunc(toNumber(evalNode(args[2], currentSheetIdx, precedents))) : null;

        let rIdx;
        let cIdx;
        if (colNum === null) {
          if (matrix.length === 1) {
            rIdx = 0;
            cIdx = rowNum - 1;
          } else {
            rIdx = rowNum - 1;
            cIdx = 0;
          }
        } else {
          rIdx = rowNum - 1;
          cIdx = colNum - 1;
        }

        if (rIdx < 0 || rIdx >= matrix.length || cIdx < 0 || cIdx >= matrix[0].length) {
          throw new FormulaError("#REF!");
        }
        const target = matrix[rIdx][cIdx];
        if (target.error) throw new FormulaError(target.error);
        return target.value;
      }

      if (name === "MATCH") {
        if (args.length < 2) throw new FormulaError("#VALUE!");
        const lookup = evalNode(args[0], currentSheetIdx, precedents);
        const matrix = getCellMatrix(args[1], currentSheetIdx, precedents);
        const matchType = args[2] && args[2].type !== "Empty" ? Math.trunc(toNumber(evalNode(args[2], currentSheetIdx, precedents))) : 1;

        let arr;
        if (matrix.length === 1) {
          arr = matrix[0];
        } else if (matrix.length > 0 && matrix[0].length === 1) {
          arr = matrix.map((row) => row[0]);
        } else {
          throw new FormulaError("#N/A");
        }

        if (matchType === 0) {
          for (let i = 0; i < arr.length; i++) {
            if (arr[i].error) continue;
            if (valuesExactMatch(arr[i].value, lookup)) return i + 1;
          }
          throw new FormulaError("#N/A");
        } else if (matchType > 0) {
          let best = -1;
          for (let i = 0; i < arr.length; i++) {
            if (arr[i].error || arr[i].value === "") continue;
            if (typeof arr[i].value === typeof lookup && compareTwo(arr[i].value, lookup, "<=")) {
              best = i;
            }
          }
          if (best === -1) throw new FormulaError("#N/A");
          return best + 1;
        } else {
          let best = -1;
          for (let i = 0; i < arr.length; i++) {
            if (arr[i].error || arr[i].value === "") continue;
            if (typeof arr[i].value === typeof lookup && compareTwo(arr[i].value, lookup, ">=")) {
              best = i;
            }
          }
          if (best === -1) throw new FormulaError("#N/A");
          return best + 1;
        }
      }

      throw new FormulaError("#NAME?");
    }

    function evalNode(node, currentSheetIdx, precedents) {
      if (!node || node.type === "Empty") return 0;

      switch (node.type) {
        case "Number":
          return node.value;
        case "String":
          return node.value;
        case "Bool":
          return node.value;
        case "Ref": {
          const sIdx = resolveSheetIdx(node.sheetName, currentSheetIdx);
          precedents.push({ sheetIndex: sIdx, row: node.row, col: node.col });
          const cellRes = evalCell(sIdx, node.row, node.col);
          if (cellRes.error) throw new FormulaError(cellRes.error);
          return cellRes.numericValue !== null ? cellRes.numericValue : cellRes.value;
        }
        case "Range":
          // A bare range outside a function is invalid in scalar context
          throw new FormulaError("#VALUE!");
        case "Unary": {
          const v = toNumber(evalNode(node.expr, currentSheetIdx, precedents));
          return node.op === "-" ? -v : v;
        }
        case "PostfixPercent": {
          const v = toNumber(evalNode(node.expr, currentSheetIdx, precedents));
          return v / 100;
        }
        case "Binary": {
          const leftVal = evalNode(node.left, currentSheetIdx, precedents);
          const rightVal = evalNode(node.right, currentSheetIdx, precedents);
          const op = node.op;
          if (op === "&") return String(leftVal ?? "") + String(rightVal ?? "");
          if (["=", "<>", "!=", "<", ">", "<=", ">="].includes(op)) {
            return compareTwo(leftVal, rightVal, op);
          }
          const l = toNumber(leftVal);
          const r = toNumber(rightVal);
          if (op === "+") return l + r;
          if (op === "-") return l - r;
          if (op === "*") return l * r;
          if (op === "/") {
            if (r === 0) throw new FormulaError("#DIV/0!");
            return l / r;
          }
          if (op === "^") {
            const p = Math.pow(l, r);
            if (!Number.isFinite(p)) throw new FormulaError("#NUM!");
            return p;
          }
          throw new FormulaError("#ERROR!");
        }
        case "Call":
          return evalFunction(node.name, node.args, currentSheetIdx, precedents);
        default:
          throw new FormulaError("#ERROR!");
      }
    }

    // Pass 1: Evaluate all cells in all sheets
    for (let s = 0; s < workbook.sheets.length; s++) {
      const sheet = workbook.sheets[s];
      for (let r = 0; r < sheet.rows; r++) {
        for (let c = 0; c < sheet.cols; c++) {
          evalCell(s, r, c);
        }
      }
    }

    // Pass 2: Compute reverse dependencies (dependents = inverse of precedents)
    for (let s = 0; s < workbook.sheets.length; s++) {
      const sheet = workbook.sheets[s];
      for (let r = 0; r < sheet.rows; r++) {
        for (let c = 0; c < sheet.cols; c++) {
          const cellRes = results[s][r][c];
          if (!cellRes || !cellRes.precedents || !cellRes.precedents.length) continue;
          for (const p of cellRes.precedents) {
            const targetSheet = results[p.sheetIndex];
            if (targetSheet && targetSheet[p.row] && targetSheet[p.row][p.col]) {
              targetSheet[p.row][p.col].dependents.push({ sheetIndex: s, row: r, col: c });
            }
          }
        }
      }
    }

    return results;
  }

  // --- Formatting ---

  function formatCellValue(evalResult, fmt, decimals) {
    if (!evalResult) return "";
    if (evalResult.error) return evalResult.error;
    if (typeof evalResult.value === "boolean") return evalResult.value ? "TRUE" : "FALSE";
    if (evalResult.numericValue === null) return String(evalResult.value ?? "");

    const n = evalResult.numericValue;
    const rawFmt = String(fmt || "auto");
    const parts = rawFmt.split(":");
    const format = parts[0] || "auto";
    let dec = typeof decimals === "number" && Number.isInteger(decimals) && decimals >= 0 ? decimals : null;
    if (dec === null && parts[1] !== undefined && /^\d+$/.test(parts[1])) {
      dec = parseInt(parts[1], 10);
    }
    const hasDec = dec !== null;

    if (format === "currency") {
      const abs = Math.abs(n);
      const sign = n < 0 ? "-" : "";
      if (abs >= 1000000) return `${sign}$${(abs / 1000000).toFixed(hasDec ? dec : 2)}M`;
      if (hasDec) {
        return `${sign}$${abs.toLocaleString("en-US", { minimumFractionDigits: dec, maximumFractionDigits: dec })}`;
      }
      return `${sign}$${abs.toLocaleString("en-US", { maximumFractionDigits: abs < 100 ? 2 : 0 })}`;
    }

    if (format === "percent") {
      return `${(n * 100).toFixed(hasDec ? dec : 1)}%`;
    }

    if (format === "multiple") {
      return `${n.toFixed(hasDec ? dec : 1)}x`;
    }

    if (format === "number") {
      if (hasDec) {
        return n.toLocaleString("en-US", { minimumFractionDigits: dec, maximumFractionDigits: dec });
      }
      return n.toLocaleString("en-US", { maximumFractionDigits: 2 });
    }

    // Auto formatting
    if (hasDec) {
      return n.toLocaleString("en-US", { minimumFractionDigits: dec, maximumFractionDigits: dec });
    }
    if (Math.abs(n) >= 1000) {
      return n.toLocaleString("en-US", { maximumFractionDigits: 1 });
    }
    return Number.isInteger(n) ? String(n) : n.toFixed(2);
  }

  function formatCompact(evalResult, fmt) {
    if (!evalResult || evalResult.numericValue === null) return "";
    const n = evalResult.numericValue;
    const abs = Math.abs(n);
    const sign = n < 0 ? "-" : "";
    const baseFmt = String(fmt || "auto").split(":")[0];

    if (baseFmt === "percent") return `${(n * 100).toFixed(0)}%`;
    if (baseFmt === "multiple") return `${n.toFixed(1)}x`;

    const prefix = baseFmt === "currency" ? "$" : "";
    if (abs >= 1000000) return `${sign}${prefix}${(abs / 1000000).toFixed(1)}M`;
    if (abs >= 1000) return `${sign}${prefix}${(abs / 1000).toFixed(0)}k`;
    return `${sign}${prefix}${Number.isInteger(abs) ? abs : abs.toFixed(1)}`;
  }

  // --- Formula Catalog for UI Autocomplete ---

  const FORMULA_CATALOG = [
    { name: "SUM", syntax: "SUM(number1, [number2], ...)", desc: "Adds all numbers in a range or list of arguments." },
    { name: "AVERAGE", syntax: "AVERAGE(number1, [number2], ...)", desc: "Returns the arithmetic mean of numeric values." },
    { name: "AVG", syntax: "AVG(number1, [number2], ...)", desc: "Alias for AVERAGE; returns the mean of numeric values." },
    { name: "MIN", syntax: "MIN(number1, [number2], ...)", desc: "Returns the smallest numeric value in a range." },
    { name: "MAX", syntax: "MAX(number1, [number2], ...)", desc: "Returns the largest numeric value in a range." },
    { name: "COUNT", syntax: "COUNT(value1, [value2], ...)", desc: "Counts cells containing numeric values." },
    { name: "COUNTA", syntax: "COUNTA(value1, [value2], ...)", desc: "Counts all non-empty cells in a range." },
    { name: "MEDIAN", syntax: "MEDIAN(number1, [number2], ...)", desc: "Returns the median (middle) value of numbers." },
    { name: "STDEV", syntax: "STDEV(number1, [number2], ...)", desc: "Estimates sample standard deviation of a range." },
    { name: "IF", syntax: "IF(logical_test, value_if_true, [value_if_false])", desc: "Returns one value if condition is true, another if false." },
    { name: "AND", syntax: "AND(logical1, [logical2], ...)", desc: "Returns TRUE if all conditions evaluate to true." },
    { name: "OR", syntax: "OR(logical1, [logical2], ...)", desc: "Returns TRUE if any condition evaluates to true." },
    { name: "IFERROR", syntax: "IFERROR(value, value_if_error)", desc: "Returns fallback value if formula evaluates to an error." },
    { name: "ABS", syntax: "ABS(number)", desc: "Returns the absolute value of a number." },
    { name: "ROUND", syntax: "ROUND(number, num_digits)", desc: "Rounds a number to a specified number of digits." },
    { name: "SQRT", syntax: "SQRT(number)", desc: "Returns the positive square root of a number." },
    { name: "POWER", syntax: "POWER(number, power)", desc: "Returns a number raised to a power." },
    { name: "NPV", syntax: "NPV(rate, value1, [value2], ...)", desc: "Calculates Net Present Value using a discount rate and cash flows." },
    { name: "IRR", syntax: "IRR(values, [guess])", desc: "Calculates Internal Rate of Return for a series of cash flows." },
    { name: "PMT", syntax: "PMT(rate, nper, pv, [fv], [type])", desc: "Calculates periodic loan or annuity payment." },
    { name: "FV", syntax: "FV(rate, nper, pmt, [pv], [type])", desc: "Calculates future value of an investment." },
    { name: "PV", syntax: "PV(rate, nper, pmt, [fv], [type])", desc: "Calculates present value of a loan or investment." },
    { name: "SUMIF", syntax: "SUMIF(range, criteria, [sum_range])", desc: "Sums cells that meet a given condition." },
    { name: "COUNTIF", syntax: "COUNTIF(range, criteria)", desc: "Counts cells within a range that meet a condition." },
    { name: "VLOOKUP", syntax: "VLOOKUP(lookup_value, table_array, col_index, [range_lookup])", desc: "Looks up a value in the first column and returns a column match." },
    { name: "INDEX", syntax: "INDEX(array, row_num, [col_num])", desc: "Returns the value at a given row and column in a range." },
    { name: "MATCH", syntax: "MATCH(lookup_value, lookup_array, [match_type])", desc: "Returns the 1-based position of a value in a range." }
  ];

  // --- Formula Reference Shifting & F4 Lock Cycling Utilities ---

  function findFormulaRefTokens(formulaStr) {
    const tokens = [];
    const len = formulaStr.length;
    let i = 0;

    while (i < len) {
      const ch = formulaStr[i];

      // Skip double-quoted string literals ("..." with "" escape)
      if (ch === '"') {
        i++;
        while (i < len) {
          if (formulaStr[i] === '"') {
            if (formulaStr[i + 1] === '"') {
              i += 2;
            } else {
              i++;
              break;
            }
          } else {
            i++;
          }
        }
        continue;
      }

      // Skip single-quoted sheet names ('Sheet Name'! with '' escape)
      if (ch === "'") {
        i++;
        while (i < len) {
          if (formulaStr[i] === "'") {
            if (formulaStr[i + 1] === "'") {
              i += 2;
            } else {
              i++;
              break;
            }
          } else {
            i++;
          }
        }
        if (formulaStr[i] === "!") i++;
        continue;
      }

      const prevCh = i > 0 ? formulaStr[i - 1] : "";
      const hasLeftWordBoundary = i === 0 || !/[A-Za-z0-9_.]/.test(prevCh);

      if (hasLeftWordBoundary) {
        const rest = formulaStr.slice(i);

        // Skip unquoted sheet prefix (e.g. Revenue!, Q1!, Sheet_2!)
        if (/[A-Za-z_]/.test(ch)) {
          const sheetPrefix = /^[A-Za-z_][A-Za-z0-9_.]*!/.exec(rest);
          if (sheetPrefix) {
            i += sheetPrefix[0].length;
            continue;
          }
        }

        // Match cell ref ($?[A-Za-z]{1,3}$?\d+)
        if (ch === "$" || /[A-Za-z]/.test(ch)) {
          const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_!(])/.exec(rest);
          if (m) {
            const colLocked = m[1] === "$";
            const colLetters = m[2];
            const rowLocked = m[3] === "$";
            const rowNum = parseInt(m[4], 10);

            // Guard against function names with whitespace before '(' (e.g. LOG10 (x))
            let k = i + m[0].length;
            while (k < len && /\s/.test(formulaStr[k])) k++;
            const isFunctionCall = !colLocked && !rowLocked && formulaStr[k] === "(";

            if (!isFunctionCall && rowNum >= 1) {
              tokens.push({
                start: i,
                end: i + m[0].length,
                colLocked,
                col: letterToCol(colLetters),
                rowLocked,
                row: rowNum - 1
              });
              i += m[0].length;
              continue;
            }
          }
        }
      }

      i++;
    }

    return tokens;
  }

  function shiftFormulaRefs(raw, dRow, dCol) {
    if (typeof raw !== "string" || !raw.startsWith("=")) return raw;
    const dr = Number(dRow) || 0;
    const dc = Number(dCol) || 0;
    const tokens = findFormulaRefTokens(raw);
    if (!tokens.length) return raw;

    let out = "";
    let lastIdx = 0;
    for (const tok of tokens) {
      out += raw.slice(lastIdx, tok.start);
      const newCol = tok.colLocked ? tok.col : Math.max(0, tok.col + dc);
      const newRow = tok.rowLocked ? tok.row : Math.max(0, tok.row + dr);
      out += (tok.colLocked ? "$" : "") + colToLetter(newCol) + (tok.rowLocked ? "$" : "") + (newRow + 1);
      lastIdx = tok.end;
    }
    out += raw.slice(lastIdx);
    return out;
  }

  function cycleRefLock(formulaStr, cursorPos) {
    if (typeof formulaStr !== "string" || !formulaStr.trimStart().startsWith("=")) return null;
    if (typeof cursorPos !== "number" || cursorPos < 0 || cursorPos > formulaStr.length) return null;

    const tokens = findFormulaRefTokens(formulaStr);
    let target = null;
    for (const tok of tokens) {
      if (cursorPos >= tok.start && cursorPos <= tok.end) {
        target = tok;
        break;
      }
    }
    if (!target) return null;

    // Exact Microsoft Excel F4 cycle: B2 -> $B$2 -> B$2 -> $B2 -> B2
    let nextColLocked;
    let nextRowLocked;
    if (!target.colLocked && !target.rowLocked) {
      nextColLocked = true;
      nextRowLocked = true;
    } else if (target.colLocked && target.rowLocked) {
      nextColLocked = false;
      nextRowLocked = true;
    } else if (!target.colLocked && target.rowLocked) {
      nextColLocked = true;
      nextRowLocked = false;
    } else {
      nextColLocked = false;
      nextRowLocked = false;
    }

    const replacement =
      (nextColLocked ? "$" : "") +
      colToLetter(target.col) +
      (nextRowLocked ? "$" : "") +
      (target.row + 1);

    const text = formulaStr.slice(0, target.start) + replacement + formulaStr.slice(target.end);
    return {
      text,
      start: target.start,
      end: target.start + replacement.length
    };
  }

  function getFormulaCatalog() {
    return FORMULA_CATALOG.map((item) => ({ ...item }));
  }

  global.ExcelEngine = {
    colToLetter,
    letterToCol,
    cellAddress,
    evaluateWorkbook,
    formatCellValue,
    formatCompact,
    getFormulaCatalog,
    shiftFormulaRefs,
    cycleRefLock
  };
})(typeof window !== "undefined" ? window : globalThis);
