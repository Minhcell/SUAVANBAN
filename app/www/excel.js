/* Excel: mở/sửa/lưu .xlsx (ExcelJS), đọc .xls/.csv (SheetJS). Lưới hiển thị ảo hóa cho bảng lớn. */
(function () {
  "use strict";
  const F = window.Formula;
  let wb = null, ws = null, host = null, wrap = null;
  let cur = { r: 1, c: 1 }, rng = null, selectMode = false;
  let zoom = 0.9;
  let merges = { byMaster: new Map(), cover: new Map() };
  let rowOff = null, nRows = 0, nCols = 0, colPx = [];
  let lastWin = null, clip = null;
  const undo = [], redo = [];
  let onChange = () => {}, onSelect = () => {}, onFilter = () => {};
  const PX_PT = 96 / 72;

  // ------------------------------------------------------------------ đọc
  async function load(bytes, name) {
    const ext = (name.split(".").pop() || "").toLowerCase();
    wb = new ExcelJS.Workbook();
    let note = "";
    if (ext === "xlsx" || ext === "xlsm") {
      try { await wb.xlsx.load(bytes); }
      catch (e) { console.warn(e); wb = fromSheetJS(bytes, ext); note = "File có phần ExcelJS không đọc được – đã mở dạng giản lược (một số định dạng có thể mất)."; }
    } else {
      wb = fromSheetJS(bytes, ext);
      if (ext === "xls") note = "Đã mở file .xls (Excel 97-2003) kèm định dạng. Khi lưu sẽ thành file .xlsx.";
    }
    if (!wb.worksheets.length) wb.addWorksheet("Trang1");
    wb.calcProperties = Object.assign({}, wb.calcProperties, { fullCalcOnLoad: true });
    undo.length = 0; redo.length = 0;
    recalc(true);
    return { note };
  }
  function newBook() {
    wb = new ExcelJS.Workbook();
    wb.creator = "Sửa Văn Bản";
    const s = wb.addWorksheet("Trang1");
    s.properties.defaultRowHeight = 15;
    undo.length = 0; redo.length = 0;
  }
  function fromSheetJS(bytes, ext) {
    const opts = { type: "array", cellDates: true, cellStyles: true, cellNF: true };
    if (ext === "csv" || ext === "txt") { opts.raw = true; opts.codepage = 65001; }
    const x = XLSX.read(bytes, opts);
    const b = new ExcelJS.Workbook();
    for (const nm of x.SheetNames) {
      const s = x.Sheets[nm];
      const w = b.addWorksheet(safeName(nm, b));
      if (!s["!ref"]) continue;
      const R = XLSX.utils.decode_range(s["!ref"]);
      for (let r = R.s.r; r <= R.e.r; r++) for (let c = R.s.c; c <= R.e.c; c++) {
        const cell = s[XLSX.utils.encode_cell({ r, c })];
        if (!cell) continue;
        let v = cell.v;
        if (v instanceof Date) v = new Date(Date.UTC(v.getFullYear(), v.getMonth(), v.getDate(), v.getHours(), v.getMinutes(), v.getSeconds()));
        if (opts.raw && typeof v === "string") {
          const t = v.trim();
          if (/^-?\d+(\.\d+)?$/.test(t) && !/^-?0\d/.test(t) && t.length < 16) v = Number(t);
        }
        const tc = w.getCell(r + 1, c + 1);
        if (cell.f) tc.value = { formula: cell.f, result: v };
        else if (cell.t === "e") tc.value = { error: cell.w || "#N/A" };
        else tc.value = v === undefined ? null : v;
        if (cell.z && cell.z !== "General") tc.numFmt = cell.z;
        if (cell.s && cell.s.fgColor && cell.s.fgColor.rgb && cell.s.patternType === "solid") tc.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF" + cell.s.fgColor.rgb } };
      }
      (s["!merges"] || []).forEach(m => { try { w.mergeCells(m.s.r + 1, m.s.c + 1, m.e.r + 1, m.e.c + 1); } catch (e) { } });
      (s["!cols"] || []).forEach((c, i) => { if (c && (c.wch || c.width)) w.getColumn(i + 1).width = c.wch || c.width; if (c && c.hidden) w.getColumn(i + 1).hidden = true; });
      (s["!rows"] || []).forEach((r, i) => { if (r && r.hpt) w.getRow(i + 1).height = r.hpt; });
    }
    if (ext === "xls" && window.Xls97) Xls97.apply(bytes, b);
    return b;
  }
  function safeName(n, b) { n = String(n).replace(/[\\/?*\[\]:]/g, " ").slice(0, 31) || "Trang"; let k = n, i = 2; while (b.getWorksheet(k)) k = n.slice(0, 28) + " " + i++; return k; }

  // ------------------------------------------------------------------ ghi
  async function save() { recalc(false); return new Uint8Array(await wb.xlsx.writeBuffer()); }
  function csv() {
    const lines = [];
    const R = ws.rowCount, C = ws.columnCount;
    for (let r = 1; r <= R; r++) {
      const row = [];
      for (let c = 1; c <= C; c++) {
        const t = textOf(ws.findCell(r, c));
        row.push(/[",\n;]/.test(t) ? '"' + t.replace(/"/g, '""') + '"' : t);
      }
      lines.push(row.join(","));
    }
    return "﻿" + lines.join("\r\n");
  }
  function plainText() {
    const lines = [];
    for (let r = 1; r <= ws.rowCount; r++) {
      const row = []; for (let c = 1; c <= ws.columnCount; c++) row.push(textOf(ws.findCell(r, c)));
      lines.push(row.join("\t").replace(/\t+$/, ""));
    }
    return lines.join("\n");
  }

  // ------------------------------------------------------------------ giá trị & định dạng số
  function rawValue(cell) {
    if (!cell) return null;
    const v = cell.value;
    if (v === null || v === undefined) return null;
    if (typeof v !== "object" || v instanceof Date) return v;
    if (v.richText) return v.richText.map(t => t.text).join("");
    if (v.formula !== undefined || v.sharedFormula !== undefined) {
      const r = v.result;
      if (r && typeof r === "object" && r.error) return new F.XErr(r.error);
      return r === undefined ? null : r;
    }
    if (v.error) return new F.XErr(v.error);
    if (v.text !== undefined) return typeof v.text === "object" && v.text.richText ? v.text.richText.map(t => t.text).join("") : v.text;
    return null;
  }
  const isFormula = cell => !!cell && cell.value && typeof cell.value === "object" && (cell.value.formula !== undefined || cell.value.sharedFormula !== undefined);
  function formulaOf(cell) { try { return cell.formula || (cell.value && cell.value.formula) || ""; } catch (e) { return ""; } }

  const BUILTIN_DATE = /^(mm-dd-yy|m\/d\/yy|m\/d\/yyyy|d-mmm-yy|d-mmm|mmm-yy|mm\/dd\/yyyy)$/i;
  function fmtDate(d, f) {
    const pad = n => String(n).padStart(2, "0");
    const Y = d.getUTCFullYear(), M = d.getUTCMonth() + 1, D = d.getUTCDate(), h = d.getUTCHours(), mi = d.getUTCMinutes(), s = d.getUTCSeconds();
    if (!f || f === "General" || BUILTIN_DATE.test(f)) return pad(D) + "/" + pad(M) + "/" + Y + (h || mi ? " " + pad(h) + ":" + pad(mi) : "");
    let out = f.replace(/\[[^\]]*\]/g, "").replace(/\\(.)/g, "$1").replace(/"([^"]*)"/g, "$1");
    const hasH = /h/i.test(out);
    out = out.replace(/yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|AM\/PM/gi, (t, off) => {
      const l = t.toLowerCase();
      if (l === "yyyy") return Y; if (l === "yy") return String(Y).slice(-2);
      if (l === "mmmm" || l === "mmm") return "Th" + M;
      if (l === "mm" || l === "m") { const before = out.slice(0, off); if (hasH && /h[^dmy]*$/i.test(before)) return l === "mm" ? pad(mi) : mi; return l === "mm" ? pad(M) : M; }
      if (l === "dddd" || l === "ddd") return ["CN", "T2", "T3", "T4", "T5", "T6", "T7"][d.getUTCDay()];
      if (l === "dd") return pad(D); if (l === "d") return D;
      if (l === "hh") return pad(h); if (l === "h") return h;
      if (l === "ss") return pad(s); if (l === "s") return s;
      return t;
    });
    return out;
  }
  function groupVN(intStr) { return intStr.replace(/\B(?=(\d{3})+(?!\d))/g, "."); }
  function fmtNumber(v, f) {
    if (typeof v !== "number") return v;
    if (!f || f === "General" || f === "@") {
      if (Number.isInteger(v) && Math.abs(v) < 1e15) return String(v);
      let s = String(+v.toPrecision(11));
      if (/e/.test(s)) return s;
      return s.replace(".", ",");
    }
    const secs = f.split(";");
    let sec = secs[0], neg = v < 0;
    if (neg && secs[1]) { sec = secs[1]; }
    else if (v === 0 && secs[2]) sec = secs[2];
    let lit = sec.replace(/\[[^\]]*\]/g, "");
    if (/[dmyhs]/i.test(lit.replace(/"[^"]*"/g, "")) && !/[#0]/.test(lit)) return fmtDate(new Date(Date.UTC(1899, 11, 30) + v * 86400000), lit);
    const pct = /%/.test(lit.replace(/"[^"]*"/g, ""));
    let x = Math.abs(v) * (pct ? 100 : 1);
    const numPart = (lit.replace(/"[^"]*"/g, "").match(/[#0,.]+/) || ["0"])[0];
    const dec = numPart.includes(".") ? (numPart.split(".")[1].match(/0/g) || []).length : 0;
    const optDec = numPart.includes(".") ? (numPart.split(".")[1].match(/#/g) || []).length : 0;
    const thou = numPart.includes(",") && /[#0],[#0]/.test(numPart);
    let s = x.toFixed(dec + optDec);
    if (optDec) s = s.replace(/0+$/, "").replace(/\.$/, "");
    let [ip, fp] = s.split(".");
    if (thou) ip = groupVN(ip);
    let body = ip + (fp ? "," + fp : "");
    // chữ kèm theo ("đ", VNĐ…)
    let res = sec.replace(/\[[^\]]*\]/g, "").replace(/_.|\*./g, "").replace(/"([^"]*)"/g, "\u0001$1\u0001").replace(/\\(.)/g, "$1");
    res = res.replace(/[#0,.]+(\u0001|%|$|\s|\))?/, m => body + m.replace(/[#0,.]+/, ""));
    res = res.replace(/\u0001/g, "").replace(/%/, pct ? "%" : "");
    if (neg && !secs[1]) res = "-" + res;
    return res.trim();
  }
  F.fmt = (v, f) => v instanceof Date ? fmtDate(v, f) : typeof v === "number" ? fmtNumber(v, f) : String(v ?? "");
  function textOf(cell) {
    const v = rawValue(cell);
    if (v === null) return "";
    if (v instanceof F.XErr) return v.code;
    const nf = cell && cell.numFmt;
    if (v instanceof Date) return fmtDate(v, nf);
    if (typeof v === "number") return fmtNumber(v, nf);
    if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
    return String(v);
  }
  // giá trị đưa lên ô nhập để sửa
  function editText(cell) {
    if (!cell) return "";
    if (isFormula(cell)) return "=" + formulaOf(cell);
    const v = rawValue(cell);
    if (v === null) return "";
    if (v instanceof Date) return fmtDate(v, "dd/mm/yyyy" + (v.getUTCHours() || v.getUTCMinutes() ? " hh:mm" : ""));
    if (typeof v === "number") return /%/.test(cell.numFmt || "") ? String(+(v * 100).toPrecision(12)).replace(".", ",") + "%" : String(+v.toPrecision(15)).replace(".", ",");
    if (v instanceof F.XErr) return v.code;
    return String(v);
  }
  // chuyển chữ người dùng gõ → giá trị ô
  function parseInput(s, cell) {
    if (s === "") return { v: null };
    if (s[0] === "=" && s.length > 1) return { f: s.slice(1) };
    if (cell && cell.numFmt === "@") return { v: s };
    const t = s.trim();
    if (/^0\d+$/.test(t)) return { v: s }; // số điện thoại, mã… giữ số 0 đầu
    let m;
    if ((m = t.match(/^(-?)(\d{1,3}(?:\.\d{3})+|\d+)(?:,(\d+))?(%?)$/))) {
      let n = parseFloat(m[1] + m[2].replace(/\./g, "") + (m[3] ? "." + m[3] : ""));
      if (m[4]) return { v: n / 100, nf: "0%" };
      return { v: n };
    }
    if ((m = t.match(/^(-?)(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d+))?(%?)$/))) {
      let n = parseFloat(m[1] + m[2].replace(/,/g, "") + (m[3] ? "." + m[3] : ""));
      if (m[4]) return { v: n / 100, nf: "0%" };
      return { v: n };
    }
    if ((m = t.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4}|\d{2})(?:\s+(\d{1,2}):(\d{2}))?$/))) {
      let y = +m[3]; if (y < 100) y += 2000;
      const d = new Date(Date.UTC(y, +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0)));
      if (d.getUTCMonth() === +m[2] - 1) return { v: d, nf: m[4] ? "dd/mm/yyyy hh:mm" : "dd/mm/yyyy" };
    }
    if (/^(true|false)$/i.test(t)) return { v: /^true$/i.test(t) };
    return { v: s };
  }

  // ------------------------------------------------------------------ tính công thức
  function sheetBy(name) {
    if (!name) return null;
    const n = name.toLowerCase();
    return wb.worksheets.find(w => w.name.toLowerCase() === n) || null;
  }
  function recalc(onlyMissing) {
    if (!wb) return;
    const memo = new Map(), busy = new Set();
    const list = [];
    for (const s of wb.worksheets) s.eachRow({ includeEmpty: false }, row => row.eachCell({ includeEmpty: false }, cell => { if (isFormula(cell)) list.push([s, cell]); }));
    if (!list.length) return;
    const compute = (s, cell) => {
      const k = s.id + "!" + cell.address;
      if (memo.has(k)) return memo.get(k);
      if (busy.has(k)) return 0;
      busy.add(k);
      const env = {
        get(sh, r, c) {
          const t = sh ? sheetBy(sh) : s;
          if (!t) return new F.XErr("#REF!");
          const x = t.findCell(r, c);
          if (!x) return null;
          if (isFormula(x)) { const res = compute(t, x); return res; }
          return rawValue(x);
        },
        maxRow(sh) { const t = sh ? sheetBy(sh) : s; return t ? Math.max(1, t.rowCount) : 1; }
      };
      const r = F.evaluate(formulaOf(cell), env);
      busy.delete(k);
      let val;
      if (r.unknown) val = rawValue(cell);
      else {
        val = r.v;
        const v = cell.value;
        const result = val instanceof F.XErr ? { error: val.code } : val;
        if (v.sharedFormula !== undefined) cell.value = { sharedFormula: v.sharedFormula, result };
        else cell.value = Object.assign({}, v, { result });
      }
      memo.set(k, val);
      return val;
    };
    for (const [s, cell] of list) {
      if (onlyMissing && cell.value.result !== undefined) { memo.set(s.id + "!" + cell.address, rawValue(cell)); }
    }
    for (const [s, cell] of list) compute(s, cell);
  }

  // ------------------------------------------------------------------ màu, kiểu
  const THEME = ["FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"];
  function tint(hex, t) {
    if (!t) return hex;
    const c = [0, 2, 4].map(i => parseInt(hex.substr(i, 2), 16));
    const r = c.map(x => Math.round(t < 0 ? x * (1 + t) : x + (255 - x) * t));
    return r.map(x => Math.max(0, Math.min(255, x)).toString(16).padStart(2, "0")).join("");
  }
  function color(c) {
    if (!c) return null;
    if (c.argb) { const a = c.argb.length === 8 ? c.argb.slice(2) : c.argb; return "#" + a; }
    if (c.theme !== undefined) return "#" + tint(THEME[c.theme] || "000000", c.tint || 0);
    if (c.indexed !== undefined) { const IDX = { 8: "000000", 9: "FFFFFF", 10: "FF0000", 11: "00FF00", 12: "0000FF", 13: "FFFF00", 14: "FF00FF", 15: "00FFFF", 64: null }; const v = IDX[c.indexed]; return v ? "#" + v : null; }
    return null;
  }
  function cssOf(cell, td) {
    let st = "";
    const f = cell.font;
    if (f) {
      if (f.bold) st += "font-weight:bold;";
      if (f.italic) st += "font-style:italic;";
      const d = (f.underline ? "underline " : "") + (f.strike ? "line-through" : "");
      if (d) st += "text-decoration:" + d + (f.underline === "double" ? " double" : "") + ";";
      if (f.name && !/^(Calibri|Arial)$/.test(f.name)) st += 'font-family:"' + f.name.replace(/"/g, "") + '",Calibri,Arial,sans-serif;';
      if (f.vertAlign === "superscript" || f.vertAlign === "subscript") st += "vertical-align:" + (f.vertAlign === "superscript" ? "super" : "sub") + ";";
      if (f.size && f.size !== 11) st += "font-size:" + (f.size * PX_PT * zoom).toFixed(1) + "px;";
      const col = color(f.color); if (col && col.toUpperCase() !== "#000000") st += "color:" + col + ";";
    }
    const fi = cell.fill;
    if (fi && fi.type === "pattern" && fi.pattern && fi.pattern !== "none") { const bg = color(fi.fgColor) || color(fi.bgColor); if (bg) st += "background-color:" + bg + ";"; }
    const al = cell.alignment;
    if (al) {
      if (al.horizontal) st += "text-align:" + ({ centerContinuous: "center", distributed: "center", fill: "left" }[al.horizontal] || al.horizontal) + ";";
      if (al.vertical) st += "vertical-align:" + ({ middle: "middle", center: "middle", top: "top", bottom: "bottom" }[al.vertical] || "bottom") + ";";
      if (al.wrapText) td.classList.add("wr");
      if (al.indent) st += "padding-left:" + (3 + al.indent * 9 * zoom) + "px;";
      const rot = al.textRotation;
      if (rot === "vertical") st += "writing-mode:vertical-rl;text-orientation:upright;";
      else if (rot === 90) st += "writing-mode:vertical-rl;transform:rotate(180deg);";
      else if (rot === -90) st += "writing-mode:vertical-rl;";
    }
    const b = cell.border;
    if (b && (b.top || b.left || b.bottom || b.right)) {
      const one = (s, x) => {
        if (!x || !x.style) return "";
        const w = x.style === "thick" ? "3px" : x.style === "double" ? "3px" : /^medium/.test(x.style) ? "2px" : "1px";
        const ty = x.style === "double" ? "double" : /dash/i.test(x.style) ? "dashed" : /dot|hair/i.test(x.style) ? "dotted" : "solid";
        return "border-" + s + ":" + w + " " + ty + " " + (color(x.color) || "#333") + ";";
      };
      st += one("top", b.top) + one("left", b.left) + one("bottom", b.bottom) + one("right", b.right);
    }
    return st;
  }
  function setStyle(cell, key, val) {
    const s = Object.assign({}, cell.style || {});
    if (val === undefined) delete s[key]; else s[key] = val;
    cell.style = s;
  }

  // ------------------------------------------------------------------ lưới
  function mount(hostEl, wrapEl, cbChange, cbSelect, cbFilter) {
    if (host) { onChange = cbChange; onSelect = cbSelect; if (cbFilter) onFilter = cbFilter; return; }
    host = hostEl; wrap = wrapEl; onChange = cbChange; onSelect = cbSelect; onFilter = cbFilter || onFilter;
    wrap.addEventListener("scroll", () => { if (!pending) { pending = true; requestAnimationFrame(() => { pending = false; render(false); }); } }, { passive: true });
    host.addEventListener("click", onClick);
    host.addEventListener("dblclick", e => { const td = e.target.closest("td"); if (td) onSelect("edit"); });
  }
  let pending = false;
  function showSheet(s) {
    ws = s || wb.worksheets[0];
    cur = { r: 1, c: 1 }; rng = null; filt = null;
    if (ws.autoFilter) { const A = parseRef(typeof ws.autoFilter === "string" ? ws.autoFilter : (ws.autoFilter.from && ws.autoFilter.to ? F.colName(ws.autoFilter.from.column) + ws.autoFilter.from.row + ":" + F.colName(ws.autoFilter.to.column) + ws.autoFilter.to.row : ""))[0]; if (A) filt = { r: A.r1, c1: A.c1, c2: A.c2, r2: A.r2, sel: new Map() }; }
    buildMerges(); layout(); wrap.scrollTop = 0; wrap.scrollLeft = 0; render(true); onSelect();
  }
  function buildMerges() {
    merges = { byMaster: new Map(), cover: new Map() };
    const ms = ws._merges || {};
    for (const k in ms) {
      const m = ms[k].model || ms[k];
      if (!m || !m.top) continue;
      const M = { r1: m.top, c1: m.left, r2: m.bottom, c2: m.right };
      merges.byMaster.set(M.r1 + "," + M.c1, M);
      for (let r = M.r1; r <= M.r2; r++) for (let c = M.c1; c <= M.c2; c++) merges.cover.set(r + "," + c, M);
    }
  }
  function rowPx(r) {
    const row = ws.findRow ? ws.findRow(r) : null;
    if (row && row.hidden) return 0;
    const h = row && row.height ? row.height : (ws.properties.defaultRowHeight || 15);
    return Math.max(14, Math.round(h * PX_PT * zoom));
  }
  function colWidthPx(c) {
    const col = ws.getColumn(c);
    if (col.hidden) return 0;
    const w = col.width || ws.properties.defaultColWidth || 8.43;
    return Math.max(24, Math.round((w * 7 + 5) * zoom));
  }
  function frozen() {
    const v = ws.views && ws.views[0];
    return v && v.state === "frozen" ? { r: v.ySplit || 0, c: v.xSplit || 0 } : { r: 0, c: 0 };
  }
  let colLeft = [];
  function layout() {
    nRows = Math.max(ws.rowCount, cur.r) + 60;
    nCols = Math.max(ws.columnCount, cur.c, 1) + 6;
    nCols = Math.max(nCols, 12);
    rowOff = new Float64Array(nRows + 2);
    for (let r = 1; r <= nRows; r++) rowOff[r + 1] = rowOff[r] + rowPx(r);
    colPx = [0]; colLeft = [0, 44];
    for (let c = 1; c <= nCols; c++) { colPx[c] = colWidthPx(c); colLeft[c + 1] = colLeft[c] + colPx[c]; }
    lastWin = null; cfCache = null;
  }
  function rowAtY(y) {
    let lo = 1, hi = nRows;
    while (lo < hi) { const mid = (lo + hi + 1) >> 1; if (rowOff[mid] <= y) lo = mid; else hi = mid - 1; }
    return lo;
  }
  // ---------- định dạng có điều kiện ----------
  let cfCache = null;
  function parseRef(ref) {
    return String(ref).split(/\s+/).filter(Boolean).map(x => {
      const [a, b] = x.replace(/\$/g, "").split(":"); const A = F.parseRef(a), B = F.parseRef(b || a);
      return A && B ? { r1: Math.min(A.r, B.r), c1: Math.min(A.c, B.c), r2: Math.max(A.r, B.r), c2: Math.max(A.c, B.c) } : null;
    }).filter(Boolean);
  }
  function cfStyle(st) {
    if (!st) return "";
    let x = "";
    const fi = st.fill; if (fi) { const c = color(fi.bgColor) || color(fi.fgColor); if (c) x += "background-color:" + c + ";"; }
    const f = st.font; if (f) { const c = color(f.color); if (c) x += "color:" + c + ";"; if (f.bold) x += "font-weight:bold;"; if (f.italic) x += "font-style:italic;"; }
    return x;
  }
  function buildCF() {
    const list = [];
    const cfs = ws.conditionalFormattings || [];
    const envFor = () => ({ get: (sh, r, c) => { const t = sh ? sheetBy(sh) : ws; const x = t && t.findCell(r, c); return x ? rawValue(x) : null; }, maxRow: () => Math.max(1, ws.rowCount) });
    for (const cf of cfs) {
      const areas = parseRef(cf.ref);
      for (const rule of cf.rules || []) {
        const css = cfStyle(rule.style);
        const vals = () => { const out = []; for (const A of areas) for (let r = A.r1; r <= Math.min(A.r2, ws.rowCount); r++) for (let c = A.c1; c <= A.c2; c++) { const v = rawValue(ws.findCell(r, c)); if (typeof v === "number") out.push(v); } return out; };
        let test = null, colorFn = null;
        const num = f => { const r = F.evaluate("=" + f, envFor()); return r.v; };
        switch (rule.type) {
          case "cellIs": {
            const a = num((rule.formulae || [])[0] || "0"), b = num((rule.formulae || [])[1] || "0");
            const op = rule.operator;
            test = v => { if (v === null || v === "") return false; const x = typeof v === "number" ? v : v; const ca = typeof a === "number" && typeof x === "number" ? x - a : String(x).localeCompare(String(a)); const cb = typeof b === "number" && typeof x === "number" ? x - b : String(x).localeCompare(String(b));
              switch (op) { case "greaterThan": return ca > 0; case "lessThan": return ca < 0; case "greaterThanOrEqual": return ca >= 0; case "lessThanOrEqual": return ca <= 0; case "equal": return ca === 0; case "notEqual": return ca !== 0; case "between": return ca >= 0 && cb <= 0; case "notBetween": return ca < 0 || cb > 0; } return false; };
            break;
          }
          case "containsText": {
            const t = String(rule.text || "").toLowerCase(), op = rule.operator || "containsText";
            test = v => { const s = v === null ? "" : String(v).toLowerCase(); return op === "notContains" ? !s.includes(t) : op === "beginsWith" ? s.startsWith(t) : op === "endsWith" ? s.endsWith(t) : s.includes(t); };
            break;
          }
          case "expression": {
            const f = (rule.formulae || [])[0]; if (!f) break;
            const A = areas[0];
            test = (v, r, c) => { const sf = F.shift(f, r - A.r1, c - A.c1); const res = F.evaluate("=" + sf, envFor()); return !res.unknown && res.v === true || (typeof res.v === "number" && res.v !== 0); };
            break;
          }
          case "duplicateValues": case "uniqueValues": {
            let counts = null;
            test = v => { if (!counts) { counts = new Map(); for (const A of areas) for (let r = A.r1; r <= Math.min(A.r2, ws.rowCount); r++) for (let c = A.c1; c <= A.c2; c++) { const x = rawValue(ws.findCell(r, c)); if (x !== null && x !== "") { const k = String(x).toLowerCase(); counts.set(k, (counts.get(k) || 0) + 1); } } } if (v === null || v === "") return false; const n = counts.get(String(v).toLowerCase()) || 0; return rule.type === "duplicateValues" ? n > 1 : n === 1; };
            break;
          }
          case "top10": {
            let th = null;
            test = v => { if (typeof v !== "number") return false; if (th === null) { const n = vals().sort((x, y) => rule.bottom ? x - y : y - x); const k = rule.percent ? Math.max(1, Math.floor(n.length * (rule.rank || 10) / 100)) : (rule.rank || 10); th = n[Math.min(n.length, k) - 1]; } return rule.bottom ? v <= th : v >= th; };
            break;
          }
          case "aboveAverage": {
            let avg = null;
            test = v => { if (typeof v !== "number") return false; if (avg === null) { const n = vals(); avg = n.reduce((a, b) => a + b, 0) / (n.length || 1); } return rule.aboveAverage === false ? v < avg : v > avg; };
            break;
          }
          case "colorScale": {
            let mm = null; const cols = (rule.color || []).map(c => color(c) || "#ffffff");
            const hx = h => [1, 3, 5].map(i => parseInt(h.substr(i, 2), 16));
            colorFn = v => { if (typeof v !== "number" || cols.length < 2) return ""; if (!mm) { const n = vals(); mm = [Math.min(...n), Math.max(...n)]; } const t = mm[1] > mm[0] ? (v - mm[0]) / (mm[1] - mm[0]) : 0; let a, b, u; if (cols.length === 3) { if (t < 0.5) { a = cols[0]; b = cols[1]; u = t * 2; } else { a = cols[1]; b = cols[2]; u = (t - 0.5) * 2; } } else { a = cols[0]; b = cols[1]; u = t; } const A = hx(a), B = hx(b); return "background-color:rgb(" + A.map((x, i) => Math.round(x + (B[i] - x) * u)).join(",") + ");"; };
            break;
          }
        }
        if (test || colorFn) list.push({ areas, test, css, colorFn });
      }
    }
    return list;
  }
  function cfFor(r, c, v) {
    if (!cfCache) cfCache = buildCF();
    let st = "";
    for (const R of cfCache) {
      if (!R.areas.some(A => r >= A.r1 && r <= A.r2 && c >= A.c1 && c <= A.c2)) continue;
      try { if (R.colorFn) st += R.colorFn(v); else if (R.test(v, r, c)) st += R.css; } catch (e) { }
    }
    return st;
  }
  // ---------- ảnh / biểu đồ trong trang tính ----------
  const imgUrl = new Map();
  function overlayImages() {
    let list = [];
    try { list = ws.getImages ? ws.getImages() : []; } catch (e) { list = []; }
    for (const im of list) {
      const m = wb.getImage(Number(im.imageId)); if (!m || !m.buffer) continue;
      let url = imgUrl.get(m); if (!url) { url = URL.createObjectURL(new Blob([m.buffer], { type: "image/" + (m.extension === "jpg" ? "jpeg" : m.extension || "png") })); imgUrl.set(m, url); }
      const tl = im.range.tl, br = im.range.br, ext = im.range.ext;
      const col0 = Math.floor(tl.nativeCol ?? tl.col ?? 0), row0 = Math.floor(tl.nativeRow ?? tl.row ?? 0);
      const x = (colLeft[col0 + 1] || 44) + (tl.nativeColOff || 0) / 9525 * zoom, y = 24 + (rowOff[row0 + 1] || 0) + (tl.nativeRowOff || 0) / 9525 * zoom;
      let w, h;
      if (ext && ext.width) { w = ext.width * zoom; h = ext.height * zoom; }
      else if (br) { const c1 = Math.floor(br.nativeCol ?? br.col ?? col0 + 3), r1 = Math.floor(br.nativeRow ?? br.row ?? row0 + 8); w = (colLeft[c1 + 1] || x + 200) - x + (br.nativeColOff || 0) / 9525 * zoom; h = 24 + (rowOff[r1 + 1] || 0) - y + (br.nativeRowOff || 0) / 9525 * zoom; }
      else { w = 300; h = 200; }
      const e = document.createElement("img"); e.src = url; e.className = "ximg";
      e.style.cssText = `position:absolute;left:${x}px;top:${y}px;width:${w}px;height:${h}px;z-index:1;pointer-events:none`;
      host.appendChild(e);
    }
  }
  let filt = null; // { r, c1, c2, r2, sel: Map(col → Set) }
  function render(force) {
    if (!ws) return;
    const fr = frozen();
    const frH = rowOff[fr.r + 1] - rowOff[1];
    const headH = 24 + frH;
    const yTop = Math.max(0, wrap.scrollTop - headH) + rowOff[fr.r + 1], h = wrap.clientHeight || 600;
    let r0 = Math.max(fr.r + 1, rowAtY(yTop) - 15), r1 = Math.min(nRows, rowAtY(yTop + h) + 25);
    if (!force && lastWin && r0 >= lastWin[0] && r1 <= lastWin[1]) return;
    r0 = Math.max(fr.r + 1, r0 - 20); r1 = Math.min(nRows, r1 + 20);
    lastWin = [r0, r1];
    const fs = (11 * PX_PT * zoom).toFixed(1) + "px";
    const visCols = []; for (let c = 1; c <= nCols; c++) if (colPx[c] > 0) visCols.push(c);
    const t = document.createElement("table");
    t.className = "xg"; t.style.setProperty("--fs", fs);
    const cg = document.createElement("colgroup");
    const c0 = document.createElement("col"); c0.style.width = "44px"; cg.appendChild(c0);
    let totalW = 44;
    for (const c of visCols) { const col = document.createElement("col"); col.style.width = colPx[c] + "px"; totalW += colPx[c]; cg.appendChild(col); }
    t.appendChild(cg); t.style.width = totalW + "px";
    const [sr1, sc1, sr2, sc2] = selBox();
    const stickL = c => c <= fr.c ? "position:sticky;left:" + colLeft[c] + "px;z-index:2;" : "";
    const th = document.createElement("thead"), hr = document.createElement("tr");
    const corner = document.createElement("th"); corner.className = "corner"; corner.textContent = "◢"; corner.dataset.all = "1"; hr.appendChild(corner);
    for (const c of visCols) { const x = document.createElement("th"); x.textContent = F.colName(c); x.dataset.col = c; if (c >= sc1 && c <= sc2) x.className = "hs"; if (c <= fr.c) x.style.cssText = "left:" + colLeft[c] + "px;z-index:4"; hr.appendChild(x); }
    th.appendChild(hr);
    const rowEl = (r, rTop, rBot, isFrozen) => {
      const tr = document.createElement("tr");
      tr.style.height = (rowOff[r + 1] - rowOff[r]) + "px";
      const rh = document.createElement("th"); rh.textContent = r; rh.dataset.row = r; if (r >= sr1 && r <= sr2) rh.className = "hs";
      if (isFrozen) rh.style.cssText = "position:sticky;top:" + (24 + rowOff[r] - rowOff[1]) + "px;z-index:4";
      tr.appendChild(rh);
      const row = ws.findRow(r);
      for (const c of visCols) {
        const M = merges.cover.get(r + "," + c);
        let rs = 1, cs = 1, cr = r, cc = c;
        if (M) {
          if (c !== M.c1 || (r !== M.r1 && r !== rTop)) continue;
          cs = 0; for (let k = M.c1; k <= M.c2; k++) if (colPx[k] > 0) cs++;
          rs = Math.min(M.r2, rBot) - r + 1; cr = M.r1; cc = M.c1;
        }
        const td = document.createElement("td");
        td.dataset.r = cr; td.dataset.c = cc;
        if (cs > 1) td.colSpan = cs;
        if (rs > 1) td.rowSpan = rs;
        const cell = (cr === r && row) ? row.findCell(cc) : (cr !== r ? ws.findCell(cr, cc) : null);
        let css = "";
        if (cell && (cr === r || r === rTop)) {
          const v = rawValue(cell);
          if (cr === r) td.textContent = textOf(cell);
          if (typeof v === "number" || v instanceof Date) td.classList.add("n");
          if (isFormula(cell)) td.classList.add("fx");
          css = cssOf(cell, td) + cfFor(cr, cc, v);
        } else if (ws.conditionalFormattings && ws.conditionalFormattings.length) css = cfFor(cr, cc, null);
        const sticky = isFrozen ? "position:sticky;top:" + (24 + rowOff[r] - rowOff[1]) + "px;z-index:3;background-color:#fff;" + (c <= fr.c ? "left:" + colLeft[c] + "px;z-index:4;" : "") : stickL(c) + (c <= fr.c ? "background-color:#fff;" : "");
        if (css || sticky) td.setAttribute("style", sticky + css);
        if (filt && r === filt.r && cc >= filt.c1 && cc <= filt.c2) { const b = document.createElement("span"); b.className = "fbtn" + (filt.sel.has(cc) ? " on" : ""); b.textContent = "▾"; b.dataset.fcol = cc; td.appendChild(b); }
        if (inSel(cr, cc)) td.classList.add("rs");
        if (cr === cur.r && cc === cur.c) td.classList.add("cur");
        if (c === fr.c) td.classList.add("fzr");
        tr.appendChild(td);
      }
      return tr;
    };
    for (let r = 1; r <= fr.r; r++) { if (rowPx(r) === 0) continue; const tr = rowEl(r, 1, fr.r, true); tr.classList.add("fzb"); th.appendChild(tr); }
    t.appendChild(th);
    const tb = document.createElement("tbody");
    const spacer = hgt => { const sp = document.createElement("tr"); sp.style.height = hgt + "px"; const td = document.createElement("td"); td.colSpan = visCols.length + 1; td.style.border = "0"; td.style.padding = "0"; sp.appendChild(td); return sp; };
    if (r0 > fr.r + 1) tb.appendChild(spacer(rowOff[r0] - rowOff[fr.r + 1]));
    for (let r = r0; r <= r1; r++) { if (rowOff[r + 1] === rowOff[r]) continue; tb.appendChild(rowEl(r, r0, r1, false)); }
    if (r1 < nRows) tb.appendChild(spacer(rowOff[nRows + 1] - rowOff[r1 + 1]));
    t.appendChild(tb);
    host.replaceChildren(t);
    overlayImages();
  }
  function selBox() {
    if (rng) return [Math.min(rng.r1, rng.r2), Math.min(rng.c1, rng.c2), Math.max(rng.r1, rng.r2), Math.max(rng.c1, rng.c2)];
    const M = merges.cover.get(cur.r + "," + cur.c);
    if (M) return [M.r1, M.c1, M.r2, M.c2];
    return [cur.r, cur.c, cur.r, cur.c];
  }
  function inSel(r, c) { if (!rng) return false; const [a, b, d, e] = selBox(); return r >= a && r <= d && c >= b && c <= e; }
  function onClick(e) {
    const fb = e.target.closest(".fbtn"); if (fb) { onFilter(+fb.dataset.fcol); return; }
    const th = e.target.closest("th");
    if (th) {
      if (th.dataset.all) { rng = { r1: 1, c1: 1, r2: Math.max(1, ws.rowCount), c2: Math.max(1, ws.columnCount) }; cur = { r: 1, c: 1 }; }
      else if (th.dataset.col) { const c = +th.dataset.col; rng = { r1: 1, c1: c, r2: Math.max(1, ws.rowCount), c2: c }; cur = { r: 1, c }; }
      else if (th.dataset.row) { const r = +th.dataset.row; rng = { r1: r, c1: 1, r2: r, c2: Math.max(1, ws.columnCount) }; cur = { r, c: 1 }; }
      render(true); onSelect(); return;
    }
    const td = e.target.closest("td"); if (!td || !td.dataset.r) return;
    const r = +td.dataset.r, c = +td.dataset.c;
    if (selectMode) { rng = { r1: cur.r, c1: cur.c, r2: r, c2: c }; selectMode = false; }
    else { cur = { r, c }; rng = null; }
    render(true); onSelect();
  }
  function select(r, c, keepRange) {
    cur = { r: Math.max(1, r), c: Math.max(1, c) };
    if (!keepRange) rng = null;
    if (cur.r > nRows - 20 || cur.c > nCols - 2) layout();
    render(true); scrollTo(cur.r, cur.c); onSelect();
  }
  function scrollTo(r, c) {
    const fr = frozen();
    const y = rowOff[r] - (r > fr.r ? rowOff[fr.r + 1] - rowOff[1] : 0), x = colLeft[c] - (c > fr.c ? colLeft[fr.c + 1] - 44 : 0);
    const H = wrap.clientHeight, Wd = wrap.clientWidth;
    if (y < wrap.scrollTop + 24) wrap.scrollTop = Math.max(0, y - 30);
    else if (y + 40 > wrap.scrollTop + H) wrap.scrollTop = y - H + 60;
    if (x < wrap.scrollLeft + 44) wrap.scrollLeft = Math.max(0, x - 50);
    else if (x + colPx[c] > wrap.scrollLeft + Wd) wrap.scrollLeft = x + colPx[c] - Wd + 10;
    render(false);
  }

  // ------------------------------------------------------------------ hoàn tác
  function snap() {
    undo.push({ id: ws.id, model: ws.model });
    if (undo.length > 25) undo.shift();
    redo.length = 0;
  }
  function restore(from, to) {
    const s = from.pop(); if (!s) return false;
    const t = wb.getWorksheet(s.id); if (!t) return false;
    to.push({ id: t.id, model: t.model });
    t.model = s.model;
    if (t !== ws) ws = t;
    buildMerges(); layout(); recalc(false); render(true); onSelect(); onChange();
    return true;
  }

  // ------------------------------------------------------------------ chỉnh sửa
  function eachSel(fn) {
    const [a, b, d, e] = selBox();
    for (let r = a; r <= d; r++) for (let c = b; c <= e; c++) fn(ws.getCell(r, c), r, c);
  }
  function commit(text) {
    snap();
    const cell = ws.getCell(cur.r, cur.c);
    const p = parseInput(text, cell);
    if (p.f !== undefined) cell.value = { formula: p.f.replace(/;/g, ","), result: undefined };
    else cell.value = p.v;
    if (p.nf && (!cell.numFmt || cell.numFmt === "General")) setStyle(cell, "numFmt", p.nf);
    recalc(false);
    if (cur.r > ws.rowCount - 1 || cur.c > nCols - 3) layout();
    render(true); onChange();
  }
  function curCell() { return ws.findCell(cur.r, cur.c); }
  function toggleFont(prop) {
    const c0 = ws.getCell(cur.r, cur.c), on = !(c0.font && c0.font[prop]);
    snap(); eachSel(cell => setStyle(cell, "font", Object.assign({}, cell.font || {}, { [prop]: on })));
    render(true); onChange();
  }
  function fontSize(pt) { snap(); eachSel(cell => setStyle(cell, "font", Object.assign({}, cell.font || {}, { size: pt }))); layout(); render(true); onChange(); }
  function fontColor(hex) { snap(); eachSel(cell => setStyle(cell, "font", Object.assign({}, cell.font || {}, { color: { argb: "FF" + hex.replace("#", "").toUpperCase() } }))); render(true); onChange(); }
  function fill(hex) { snap(); eachSel(cell => setStyle(cell, "fill", hex ? { type: "pattern", pattern: "solid", fgColor: { argb: "FF" + hex.replace("#", "").toUpperCase() } } : undefined)); render(true); onChange(); }
  function align(h) {
    const c0 = ws.getCell(cur.r, cur.c), same = c0.alignment && c0.alignment.horizontal === h;
    snap(); eachSel(cell => setStyle(cell, "alignment", Object.assign({}, cell.alignment || {}, { horizontal: same ? undefined : h })));
    render(true); onChange();
  }
  function wrapText() {
    const c0 = ws.getCell(cur.r, cur.c), on = !(c0.alignment && c0.alignment.wrapText);
    snap(); eachSel(cell => setStyle(cell, "alignment", Object.assign({}, cell.alignment || {}, { wrapText: on, vertical: on ? "top" : (cell.alignment || {}).vertical })));
    render(true); onChange();
  }
  function border() {
    const c0 = ws.getCell(cur.r, cur.c), on = !(c0.border && c0.border.top);
    const t = { style: "thin", color: { argb: "FF000000" } };
    snap(); eachSel(cell => setStyle(cell, "border", on ? { top: t, left: t, bottom: t, right: t } : undefined));
    render(true); onChange();
  }
  function numFmt(f) { snap(); eachSel(cell => { setStyle(cell, "numFmt", f === "General" ? undefined : f); if (f === "@" && typeof cell.value === "number") cell.value = String(cell.value); }); render(true); onChange(); }
  function clearSel() { snap(); eachSel(cell => { cell.value = null; }); recalc(false); render(true); onChange(); onSelect(); }
  function mergeToggle() {
    const M = merges.cover.get(cur.r + "," + cur.c);
    snap();
    if (M) { ws.unMergeCells(M.r1, M.c1, M.r2, M.c2); }
    else {
      const [a, b, d, e] = selBox();
      if (a === d && b === e) { undo.pop(); return "Chọn vùng nhiều ô để gộp (Dữ liệu → Chọn vùng)"; }
      try { ws.mergeCells(a, b, d, e); } catch (er) { undo.pop(); return "Không gộp được: vùng chồng lên ô đã gộp"; }
      const m = ws.getCell(a, b); setStyle(m, "alignment", Object.assign({}, m.alignment || {}, { horizontal: "center", vertical: "middle", wrapText: true }));
      cur = { r: a, c: b }; rng = null;
    }
    buildMerges(); render(true); onChange();
    return null;
  }
  function autoSum() {
    const r = cur.r, c = cur.c;
    let a = r - 1;
    const isNum = (rr, cc) => { const v = rawValue(ws.findCell(rr, cc)); return typeof v === "number"; };
    while (a >= 1 && isNum(a, c)) a--;
    let f;
    if (a < r - 1) f = "SUM(" + F.colName(c) + (a + 1) + ":" + F.colName(c) + (r - 1) + ")";
    else {
      let b = c - 1; while (b >= 1 && isNum(r, b)) b--;
      if (b < c - 1) f = "SUM(" + F.colName(b + 1) + r + ":" + F.colName(c - 1) + r + ")";
    }
    if (!f) return "Không thấy cột/hàng số liền kề để cộng";
    snap();
    ws.getCell(r, c).value = { formula: f, result: undefined };
    recalc(false); render(true); onChange(); onSelect();
    return null;
  }

  // chỉnh tham chiếu khi chèn/xóa hàng, cột
  function adjustFormulas(sheet, axis, at, delta) {
    const re = /("[^"]*")|((?:'((?:[^']|'')+)'|([A-Za-z_À-ỹ][\w.À-ỹ]*))!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![\w(])/g;
    for (const s of wb.worksheets) {
      s.eachRow({ includeEmpty: false }, row => row.eachCell({ includeEmpty: false }, cell => {
        if (!isFormula(cell)) return;
        const src = formulaOf(cell);
        const out = src.replace(re, (m, str, pre, q, plainName, d1, col, d2, row) => {
          if (str) return str;
          const target = pre ? sheetBy((q || plainName || "").replace(/''/g, "'")) : s;
          if (target !== sheet) return m;
          let r = +row, c = F.colNum(col);
          if (axis === "r" && r >= at) { r += delta; if (delta < 0 && r < at) r = at; }
          if (axis === "c" && c >= at) { c += delta; if (delta < 0 && c < at) c = at; }
          if (r < 1 || c < 1) return "#REF!";
          return (pre || "") + d1 + F.colName(c) + d2 + r;
        });
        if (out !== src || cell.value.sharedFormula !== undefined) cell.value = { formula: out, result: cell.value.result };
      }));
    }
  }
  function moveMerges(axis, at, delta) {
    const list = [];
    for (const M of merges.byMaster.values()) list.push(M);
    for (const M of list) ws.unMergeCells(M.r1, M.c1, M.r2, M.c2);
    return () => {
      for (const M of list) {
        const N = Object.assign({}, M);
        if (axis === "r") { if (N.r1 >= at) N.r1 += delta; if (N.r2 >= at) N.r2 += delta; }
        else { if (N.c1 >= at) N.c1 += delta; if (N.c2 >= at) N.c2 += delta; }
        if (delta < 0) { const lo = at, hi = at - delta - 1; void lo; void hi; }
        if (N.r2 >= N.r1 && N.c2 >= N.c1 && (N.r2 > N.r1 || N.c2 > N.c1)) { try { ws.mergeCells(N.r1, N.c1, N.r2, N.c2); } catch (e) { } }
      }
      buildMerges();
    };
  }
  function rowCol(op) {
    snap();
    const [a, b, d, e] = selBox();
    let fin;
    switch (op) {
      case "rowAbove": fin = moveMerges("r", a, 1); ws.spliceRows(a, 0, []); adjustFormulas(ws, "r", a, 1); break;
      case "rowBelow": fin = moveMerges("r", d + 1, 1); ws.spliceRows(d + 1, 0, []); adjustFormulas(ws, "r", d + 1, 1); break;
      case "delRow": { const n = d - a + 1; fin = moveMerges("r", d + 1, -n); ws.spliceRows(a, n); adjustFormulas(ws, "r", d + 1, -n); break; }
      case "colLeft": fin = moveMerges("c", b, 1); ws.spliceColumns(b, 0, []); adjustFormulas(ws, "c", b, 1); break;
      case "colRight": fin = moveMerges("c", e + 1, 1); ws.spliceColumns(e + 1, 0, []); adjustFormulas(ws, "c", e + 1, 1); break;
      case "delCol": { const n = e - b + 1; fin = moveMerges("c", e + 1, -n); ws.spliceColumns(b, n); adjustFormulas(ws, "c", e + 1, -n); break; }
      case "wider": case "narrower": for (let c = b; c <= e; c++) { const col = ws.getColumn(c); col.width = Math.max(2, (col.width || 8.43) + (op === "wider" ? 3 : -3)); } break;
      case "taller": case "shorter": for (let r = a; r <= d; r++) { const row = ws.getRow(r); row.height = Math.max(8, (row.height || 15) + (op === "taller" ? 8 : -8)); } break;
    }
    if (fin) fin();
    rng = null;
    recalc(false); layout(); render(true); onChange(); onSelect();
  }
  function sort(desc) {
    if (!rng) return "Hãy chọn vùng cần sắp xếp trước (Dữ liệu → Chọn vùng, chạm ô đầu rồi ô cuối)";
    const [a, b, d, e] = selBox();
    if (d <= a) return "Vùng chọn cần từ 2 hàng trở lên";
    snap();
    const rows = [];
    for (let r = a; r <= d; r++) {
      const cells = [];
      for (let c = b; c <= e; c++) { const x = ws.getCell(r, c); cells.push({ v: isFormula(x) ? { formula: formulaOf(x), result: x.value.result } : x.value, s: x.style, f: isFormula(x) }); }
      rows.push({ r, cells, key: rawValue(ws.findCell(r, cur.c)) });
    }
    const cmp = (x, y) => {
      if (x === null || x === "") return 1; if (y === null || y === "") return -1;
      let res;
      if (typeof x === "number" && typeof y === "number") res = x - y;
      else if (x instanceof Date && y instanceof Date) res = x - y;
      else res = String(x).localeCompare(String(y), "vi", { numeric: true, sensitivity: "base" });
      return desc ? -res : res;
    };
    rows.sort((x, y) => cmp(x.key, y.key));
    rows.forEach((row, i) => {
      const r = a + i;
      row.cells.forEach((x, k) => {
        const cell = ws.getCell(r, b + k);
        cell.value = x.f ? { formula: F.shift(x.v.formula, r - row.r, 0), result: x.v.result } : x.v;
        cell.style = Object.assign({}, x.s);
      });
    });
    recalc(false); render(true); onChange();
    return null;
  }
  function copySel() {
    const [a, b, d, e] = selBox();
    const data = [], lines = [];
    for (let r = a; r <= d; r++) {
      const row = [], txt = [];
      for (let c = b; c <= e; c++) { const x = ws.getCell(r, c); row.push({ v: isFormula(x) ? { formula: formulaOf(x) } : x.value, s: x.style, f: isFormula(x) }); txt.push(textOf(x)); }
      data.push(row); lines.push(txt.join("\t"));
    }
    clip = { data, r: a, c: b, text: lines.join("\n") };
    return clip.text;
  }
  function pasteAt(sysText) {
    snap();
    if (clip && (!sysText || sysText.replace(/\r/g, "") === clip.text)) {
      clip.data.forEach((row, i) => row.forEach((x, k) => {
        const cell = ws.getCell(cur.r + i, cur.c + k);
        cell.value = x.f ? { formula: F.shift(x.v.formula, cur.r - clip.r, cur.c - clip.c) } : x.v;
        cell.style = Object.assign({}, x.s);
      }));
    } else if (sysText) {
      sysText.replace(/\r/g, "").replace(/\n$/, "").split("\n").forEach((line, i) => line.split("\t").forEach((t, k) => {
        const cell = ws.getCell(cur.r + i, cur.c + k), p = parseInput(t, cell);
        cell.value = p.f !== undefined ? { formula: p.f } : p.v;
      }));
    } else { undo.pop(); return "Chưa có gì để dán"; }
    recalc(false); layout(); render(true); onChange();
    return null;
  }
  // xử lý nhanh chữ trong vùng chọn (hoặc cả trang)
  function textOp(op) {
    snap();
    let n = 0;
    const apply = cell => {
      if (isFormula(cell)) return;
      const v = cell.value;
      if (typeof v === "string") { const t = TextOps.plain(op === "all" ? "all" : op, v); if (t !== v) { cell.value = op === "blank" ? v : t; n++; } }
      else if (v && v.richText) { const s = v.richText.map(x => x.text).join(""); const t = TextOps.plain(op, s); if (t !== s) { cell.value = t; n++; } }
    };
    if (rng) eachSel(apply);
    else ws.eachRow({ includeEmpty: false }, row => row.eachCell({ includeEmpty: false }, apply));
    render(true); onChange();
    return n;
  }
  // tìm kiếm
  function findAll(re) {
    const out = [];
    ws.eachRow({ includeEmpty: false }, row => row.eachCell({ includeEmpty: false }, cell => { re.lastIndex = 0; if (re.test(textOf(cell))) out.push({ r: cell.row, c: cell.col }); }));
    return out;
  }
  function replaceIn(hit, re, text) {
    const cell = ws.getCell(hit.r, hit.c);
    if (isFormula(cell) || typeof cell.value !== "string") return false;
    re.lastIndex = 0; cell.value = cell.value.replace(re, () => text); return true;
  }
  function replaceAll(re, text) {
    snap(); let n = 0;
    ws.eachRow({ includeEmpty: false }, row => row.eachCell({ includeEmpty: false }, cell => {
      if (isFormula(cell) || typeof cell.value !== "string") return;
      re.lastIndex = 0; const t = cell.value.replace(re, () => { n++; return text; }); if (t !== cell.value) cell.value = t;
    }));
    recalc(false); render(true); onChange(); return n;
  }
  // trang tính
  function addSheet() { snapNone(); const s = wb.addWorksheet(safeName("Trang" + (wb.worksheets.length + 1), wb)); showSheet(s); onChange(); }
  function renameSheet(n) { if (!n) return; ws.name = safeName(n, { getWorksheet: k => wb.worksheets.find(w => w !== ws && w.name === k) }); onChange(); }
  function delSheet() { if (wb.worksheets.length < 2) return "Phải còn ít nhất 1 trang tính"; wb.removeWorksheet(ws.id); undo.length = 0; showSheet(wb.worksheets[0]); onChange(); return null; }
  function snapNone() { }

  function setZoom(z) { zoom = Math.max(0.4, Math.min(2.2, z)); layout(); render(true); }
  function info() {
    let n = 0, f = 0;
    ws.eachRow({ includeEmpty: false }, row => row.eachCell({ includeEmpty: false }, cell => { n++; if (isFormula(cell)) f++; }));
    let sum = 0, cnt = 0;
    if (rng) eachSel(cell => { const v = rawValue(cell); if (typeof v === "number") { sum += v; cnt++; } });
    return { cells: n, formulas: f, rows: ws.rowCount, cols: ws.columnCount, selSum: sum, selCount: cnt, sheets: wb.worksheets.length };
  }


  // ------------------------------------------------------------------ nâng cao
  function freeze(mode) {
    snap();
    if (mode === "none") ws.views = [{ state: "normal" }];
    else if (mode === "row1") ws.views = [{ state: "frozen", xSplit: 0, ySplit: 1 }];
    else if (mode === "col1") ws.views = [{ state: "frozen", xSplit: 1, ySplit: 0 }];
    else ws.views = [{ state: "frozen", xSplit: Math.max(0, cur.c - 1), ySplit: Math.max(0, cur.r - 1) }];
    layout(); render(true); onChange();
  }
  function hide(what) {
    snap();
    const [a, b, d, e] = selBox();
    if (what === "rows") for (let r = a; r <= d; r++) ws.getRow(r).hidden = true;
    else if (what === "cols") for (let c = b; c <= e; c++) ws.getColumn(c).hidden = true;
    else { for (let r = 1; r <= ws.rowCount; r++) { const R = ws.findRow(r); if (R && R.hidden) R.hidden = false; } for (let c = 1; c <= Math.max(ws.columnCount, 1) + 6; c++) { const C = ws.getColumn(c); if (C.hidden) C.hidden = false; } if (filt) filt.sel.clear(); }
    rng = null; layout(); render(true); onChange(); onSelect();
  }
  // điền xuống / sang phải / dãy số
  function fillSeries(dir, series) {
    const [a, b, d, e] = selBox();
    if ((dir === "down" && d <= a) || (dir === "right" && e <= b)) return "Hãy chọn vùng (ô đầu có dữ liệu → các ô cần điền)";
    snap();
    const down = dir === "down";
    const lines = down ? e - b + 1 : d - a + 1, len = down ? d - a + 1 : e - b + 1;
    for (let k = 0; k < lines; k++) {
      const at = i => down ? ws.getCell(a + i, b + k) : ws.getCell(a + k, b + i);
      const c0 = at(0), c1 = at(1);
      const v0 = rawValue(c0), v1 = len > 1 ? rawValue(c1) : null;
      let step = null, mode = "copy";
      if (series) {
        if (typeof v0 === "number") { mode = "num"; step = typeof v1 === "number" && !isFormula(c1) ? v1 - v0 : 1; }
        else if (v0 instanceof Date) { mode = "date"; step = v1 instanceof Date ? (v1 - v0) / 86400000 : 1; }
        else if (typeof v0 === "string" && /\d+$/.test(v0)) mode = "txt";
      }
      const startIdx = series && (mode === "num" || mode === "date") && typeof v1 === (mode === "num" ? "number" : "object") && v1 !== null && !isFormula(c1) ? 2 : 1;
      for (let i = startIdx; i < len; i++) {
        const t = at(i);
        if (isFormula(c0)) t.value = { formula: F.shift(formulaOf(c0), down ? i : 0, down ? 0 : i) };
        else if (mode === "num") t.value = +(v0 + step * i).toPrecision(15);
        else if (mode === "date") t.value = new Date(v0.getTime() + step * i * 86400000);
        else if (mode === "txt") { const m = v0.match(/^(.*?)(\d+)$/); t.value = m[1] + String(+m[2] + i).padStart(m[2].length, "0"); }
        else t.value = c0.value;
        t.style = Object.assign({}, c0.style);
      }
    }
    recalc(false); render(true); onChange();
    return null;
  }
  // định dạng ô đầy đủ
  function getFmt() {
    const c = ws.getCell(cur.r, cur.c);
    return { font: Object.assign({}, c.font || {}), alignment: Object.assign({}, c.alignment || {}), border: Object.assign({}, c.border || {}), fill: c.fill, numFmt: c.numFmt || "General" };
  }
  function applyFmt(f) {
    snap();
    const [a, b, d, e] = selBox();
    for (let r = a; r <= d; r++) for (let c = b; c <= e; c++) {
      const cell = ws.getCell(r, c), st = Object.assign({}, cell.style || {});
      if (f.font) st.font = Object.assign({}, st.font || {}, f.font);
      if (f.alignment) st.alignment = Object.assign({}, st.alignment || {}, f.alignment);
      if (f.fill !== undefined) { if (f.fill) st.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF" + f.fill.replace("#", "").toUpperCase() } }; else delete st.fill; }
      if (f.numFmt !== undefined) { if (f.numFmt === "General") delete st.numFmt; else st.numFmt = f.numFmt; }
      if (f.border) {
        const bd = Object.assign({}, st.border || {}), side = f.border.style === "none" ? undefined : { style: f.border.style, color: { argb: "FF" + (f.border.color || "#000000").replace("#", "").toUpperCase() } };
        const set = (k, on) => { if (on) { if (side) bd[k] = side; else delete bd[k]; } };
        const p = f.border.preset;
        set("top", p === "all" || p === "top" || (p === "outer" && r === a) || (p === "inner" && r > a));
        set("bottom", p === "all" || p === "bottom" || (p === "outer" && r === d) || (p === "inner" && r < d));
        set("left", p === "all" || p === "left" || (p === "outer" && c === b) || (p === "inner" && c > b));
        set("right", p === "all" || p === "right" || (p === "outer" && c === e) || (p === "inner" && c < e));
        if (p === "none") { delete bd.top; delete bd.bottom; delete bd.left; delete bd.right; }
        st.border = bd;
      }
      cell.style = st;
    }
    layout(); render(true); onChange();
  }
  // định dạng có điều kiện
  function selRef() { const [a, b, d, e] = selBox(); return F.colName(b) + a + ":" + F.colName(e) + d; }
  function addCF(rule) {
    snap();
    const st = { fill: rule.fill ? { type: "pattern", pattern: "solid", bgColor: { argb: "FF" + rule.fill.replace("#", "").toUpperCase() } } : undefined, font: rule.font ? { color: { argb: "FF" + rule.font.replace("#", "").toUpperCase() }, bold: !!rule.bold } : (rule.bold ? { bold: true } : undefined) };
    let r;
    const [a, b] = selBox();
    const q = v => isNaN(Number(String(v).replace(",", "."))) ? '"' + String(v).replace(/"/g, '""') + '"' : String(Number(String(v).replace(",", ".")));
    switch (rule.kind) {
      case "gt": r = { type: "cellIs", operator: "greaterThan", formulae: [q(rule.a)] }; break;
      case "lt": r = { type: "cellIs", operator: "lessThan", formulae: [q(rule.a)] }; break;
      case "eq": r = { type: "cellIs", operator: "equal", formulae: [q(rule.a)] }; break;
      case "between": r = { type: "cellIs", operator: "between", formulae: [q(rule.a), q(rule.b)] }; break;
      case "text": r = { type: "containsText", operator: "containsText", text: String(rule.a) }; break;
      case "dup": { const ref = selRef().replace(/([A-Z]+)(\d+)/g, "$$$1$$$2"); r = { type: "expression", formulae: [`COUNTIF(${ref},${F.colName(b)}${a})>1`] }; break; }
      case "top": r = { type: "top10", rank: +rule.a || 10 }; break;
      case "bottom": r = { type: "top10", rank: +rule.a || 10, bottom: true }; break;
      case "above": r = { type: "aboveAverage", aboveAverage: true }; break;
      case "scale": r = { type: "colorScale", cfvo: [{ type: "min" }, { type: "percentile", value: 50 }, { type: "max" }], color: [{ argb: "FFF8696B" }, { argb: "FFFFEB84" }, { argb: "FF63BE7B" }] }; break;
    }
    if (!r) return;
    if (r.type !== "colorScale") r.style = st;
    r.priority = (ws.conditionalFormattings || []).length + 1;
    ws.addConditionalFormatting({ ref: selRef(), rules: [r] });
    cfCache = null; render(true); onChange();
  }
  function clearCF(all) {
    snap();
    if (all) ws.conditionalFormattings = [];
    else { const [a, b, d, e] = selBox(); ws.conditionalFormattings = (ws.conditionalFormattings || []).filter(cf => !parseRef(cf.ref).some(A => !(A.r2 < a || A.r1 > d || A.c2 < b || A.c1 > e))); }
    cfCache = null; render(true); onChange();
  }
  // lọc dữ liệu
  function dataRegion() {
    let [a, b, d, e] = selBox();
    if (a === d && b === e) { // tự tìm vùng dữ liệu quanh ô hiện tại
      const has = (r, c) => { const x = ws.findCell(r, c); return x && rawValue(x) !== null && rawValue(x) !== ""; };
      while (a > 1 && has(a - 1, b)) a--;
      while (b > 1 && has(a, b - 1)) b--;
      e = b; while (has(a, e + 1)) e++;
      // bỏ dòng tên bảng (ô gộp ngang) phía trên dòng tiêu đề cột
      while (a < ws.rowCount) { const M = merges.cover.get(a + "," + b); let n = 0; for (let c = b; c <= e; c++) if (has(a, c)) n++; if ((M && M.c2 > M.c1) || (n === 1 && e > b)) { a++; while (b > 1 && has(a, b - 1)) b--; e = b; while (has(a, e + 1)) e++; } else break; }
      d = a; for (let r = a + 1; r <= ws.rowCount; r++) { let any = false; for (let c = b; c <= e; c++) if (has(r, c)) { any = true; break; } if (!any) break; d = r; }
    }
    return [a, b, d, e];
  }
  function startFilter() {
    if (filt) { clearFilter(); return "off"; }
    const [a, b, d, e] = dataRegion();
    if (d <= a) return "Cần vùng có dòng tiêu đề và dữ liệu bên dưới";
    snap();
    filt = { r: a, c1: b, c2: e, r2: d, sel: new Map() };
    ws.autoFilter = F.colName(b) + a + ":" + F.colName(e) + d;
    render(true); onChange();
    return null;
  }
  function clearFilter() {
    if (!filt) return;
    snap();
    for (let r = filt.r + 1; r <= filt.r2; r++) { const R = ws.findRow(r); if (R && R.hidden) R.hidden = false; }
    filt = null; ws.autoFilter = undefined;
    layout(); render(true); onChange();
  }
  function filterValues(col) {
    const m = new Map();
    for (let r = filt.r + 1; r <= filt.r2; r++) { const t = textOf(ws.findCell(r, col)); m.set(t, (m.get(t) || 0) + 1); }
    return Array.from(m.entries()).sort((x, y) => x[0].localeCompare(y[0], "vi", { numeric: true }));
  }
  function setFilter(col, allowed) {
    if (!filt) return;
    if (allowed) filt.sel.set(col, allowed); else filt.sel.delete(col);
    let shown = 0;
    for (let r = filt.r + 1; r <= filt.r2; r++) {
      let ok = true;
      for (const [c, set] of filt.sel) if (!set.has(textOf(ws.findCell(r, c)))) { ok = false; break; }
      const R = ws.getRow(r); R.hidden = !ok; if (ok) shown++;
    }
    layout(); render(true); onChange();
    return shown;
  }
  function sortRange(col, desc) {
    const keep = rng; rng = { r1: filt ? filt.r + 1 : selBox()[0], c1: filt ? filt.c1 : selBox()[1], r2: filt ? filt.r2 : selBox()[2], c2: filt ? filt.c2 : selBox()[3] };
    const oc = cur.c; cur = { r: cur.r, c: col };
    const m = sort(desc); cur.c = oc; rng = keep; return m;
  }
  // dữ liệu cho biểu đồ
  function chartData() {
    const [a, b, d, e] = selBox();
    if (d === a && e === b) return null;
    const val = (r, c) => rawValue(ws.findCell(r, c));
    const firstRowText = (() => { for (let c = b + 1; c <= e; c++) { const v = val(a, c); if (v !== null && typeof v !== "number") return true; } return false; })();
    const firstColText = (() => { for (let r = a + (firstRowText ? 1 : 0); r <= d; r++) { const v = val(r, b); if (v !== null && typeof v !== "number") return true; } return false; })();
    const r0 = firstRowText ? a + 1 : a, c0 = firstColText ? b + 1 : b;
    const cats = []; for (let r = r0; r <= d; r++) cats.push(firstColText ? textOf(ws.findCell(r, b)) : String(r - r0 + 1));
    const series = [];
    for (let c = c0; c <= e; c++) { const vs = []; for (let r = r0; r <= d; r++) { const v = val(r, c); vs.push(typeof v === "number" ? v : 0); } series.push({ name: firstRowText ? textOf(ws.findCell(a, c)) : "Cột " + F.colName(c), values: vs }); }
    return { cats, series };
  }
  function addImage(pngBytes, w, h) {
    snap();
    const id = wb.addImage({ buffer: pngBytes, extension: "png" });
    const [, , d, e] = selBox();
    ws.addImage(id, { tl: { col: e, row: Math.max(0, selBox()[0] - 1) }, ext: { width: w, height: h } });
    render(true); onChange();
  }
  // trang in
  function getPage() { const p = ws.pageSetup || {}; return { orientation: p.orientation || "portrait", paperSize: p.paperSize || 9, fitToWidth: !!p.fitToPage, margins: p.margins || { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75 }, printArea: p.printArea || "", titles: p.printTitlesRow || "", grid: !!p.showGridLines }; }
  function setPage(o) {
    snap();
    const p = ws.pageSetup;
    p.orientation = o.orientation; p.paperSize = o.paperSize;
    if (o.fitToWidth) { p.fitToPage = true; p.fitToWidth = 1; p.fitToHeight = 0; } else { p.fitToPage = false; }
    p.margins = Object.assign({ header: 0.3, footer: 0.3 }, o.margins);
    if (o.printArea) p.printArea = o.printArea; else delete p.printArea;
    if (o.titles) p.printTitlesRow = o.titles; else delete p.printTitlesRow;
    p.showGridLines = !!o.grid;
    onChange();
  }
  function printHtml() {
    const P = getPage();
    let A = { r1: 1, c1: 1, r2: Math.max(1, ws.rowCount), c2: Math.max(1, ws.columnCount) };
    if (P.printArea) { const x = parseRef(P.printArea)[0]; if (x) A = x; }
    const esc_ = t => t.replace(/&/g, "&amp;").replace(/</g, "&lt;");
    const oz = zoom; zoom = 1;
    let h = '<table class="xp" style="border-collapse:collapse;table-layout:fixed;font-family:Calibri,Arial,sans-serif;font-size:11pt">';
    h += "<colgroup>"; for (let c = A.c1; c <= A.c2; c++) { const w = colWidthPx(c); if (w) h += `<col style="width:${w}px">`; } h += "</colgroup>";
    const titles = P.titles ? P.titles.replace(/\$/g, "").split(":").map(Number) : null;
    const rowHtml = r => {
      const R = ws.findRow(r); if (R && R.hidden) return "";
      let x = `<tr style="height:${rowPx(r)}px">`;
      for (let c = A.c1; c <= A.c2; c++) {
        if (colWidthPx(c) === 0) continue;
        const M = merges.cover.get(r + "," + c); let span = "";
        if (M) { if (M.r1 !== r || M.c1 !== c) continue; span = ` colspan="${M.c2 - M.c1 + 1}" rowspan="${M.r2 - M.r1 + 1}"`; }
        const cell = ws.findCell(r, c);
        const td = document.createElement("td");
        let css = cell ? cssOf(cell, td) + cfFor(r, c, rawValue(cell)) : "";
        if (P.grid && !/border/.test(css)) css += "border:1px solid #bbb;";
        const v = cell ? rawValue(cell) : null;
        if (typeof v === "number" && !/text-align/.test(css)) css += "text-align:right;";
        x += `<td${span} style="padding:1px 4px;vertical-align:bottom;${td.classList.contains("wr") ? "white-space:normal;" : "white-space:nowrap;overflow:hidden;"}${css}">${cell ? esc_(textOf(cell)) : ""}</td>`;
      }
      return x + "</tr>";
    };
    if (titles) { h += "<thead>"; for (let r = titles[0]; r <= (titles[1] || titles[0]); r++) h += rowHtml(r); h += "</thead>"; }
    h += "<tbody>"; for (let r = A.r1; r <= A.r2; r++) { if (titles && r >= titles[0] && r <= (titles[1] || titles[0])) continue; h += rowHtml(r); } h += "</tbody></table>";
    zoom = oz;
    const paper = { 9: "A4", 8: "A3", 1: "letter", 5: "legal", 11: "A5" }[P.paperSize] || "A4";
    const m = P.margins;
    return { html: h, page: `@page{size:${paper} ${P.orientation};margin:${m.top}in ${m.right}in ${m.bottom}in ${m.left}in}`, fit: P.fitToWidth };
  }
  function formulaErrors() {
    const out = [];
    for (const s of wb.worksheets) s.eachRow({ includeEmpty: false }, row => row.eachCell({ includeEmpty: false }, cell => {
      if (!isFormula(cell)) return;
      const v = rawValue(cell), f = formulaOf(cell);
      const unknown = (f.match(/[A-Z][A-Z0-9.]*(?=\()/gi) || []).map(x => x.toUpperCase().replace(/^_XLFN\./, "")).filter(n => !F.names.includes(n));
      if (v instanceof F.XErr || unknown.length) out.push({ sheet: s.name, addr: cell.address, r: cell.row, c: cell.col, f, err: v instanceof F.XErr ? v.code : "", unknown });
    }));
    return out;
  }
  function insertRef(addr) { return addr; }
  function addrOf(r, c) { return F.colName(c) + r; }
  window.Excel = {
    load, newBook, save, csv, plainText, mount, showSheet, render: () => render(true), select,
    get wb() { return wb; }, get ws() { return ws; }, get cur() { return cur; }, get rng() { return rng; },
    selBox, curCell, editText, textOf, commit, toggleFont, fontSize, fontColor, fill, align, wrapText, border, numFmt, clearSel,
    mergeToggle, autoSum, rowCol, sort, copySel, pasteAt, textOp, findAll, replaceIn, replaceAll,
    addSheet, renameSheet, delSheet, setZoom, get zoom() { return zoom; }, info, isFormula,
    undo: () => restore(undo, redo), redo: () => restore(redo, undo),
    startSelect() { selectMode = true; }, selectAll() { rng = { r1: 1, c1: 1, r2: Math.max(1, ws.rowCount), c2: Math.max(1, ws.columnCount) }; render(true); onSelect(); },
    get selectMode() { return selectMode; }, rawValue, parseInput, fmtNumber,
    freeze, frozen: () => frozen(), hide, fillSeries, getFmt, applyFmt, addCF, clearCF, startFilter, clearFilter, filterValues, setFilter, sortRange,
    get filt() { return filt; }, chartData, addImage, getPage, setPage, printHtml, formulaErrors, addrOf, selRef
  };
})();
