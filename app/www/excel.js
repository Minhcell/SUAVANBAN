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
  let onChange = () => {}, onSelect = () => {};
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
      if (ext === "xls") note = "File .xls cũ: định dạng màu/viền có thể không giữ được. Khi lưu sẽ thành .xlsx.";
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
      if (d) st += "text-decoration:" + d + ";";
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
    }
    const b = cell.border;
    if (b && (b.top || b.left || b.bottom || b.right)) {
      const one = (s, x) => x && x.style ? "border-" + s + ":" + (x.style === "thick" || x.style === "medium" ? "2px" : "1px") + " solid " + (color(x.color) || "#333") + ";" : "";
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
  function mount(hostEl, wrapEl, cbChange, cbSelect) {
    host = hostEl; wrap = wrapEl; onChange = cbChange; onSelect = cbSelect;
    wrap.addEventListener("scroll", () => { if (!pending) { pending = true; requestAnimationFrame(() => { pending = false; render(false); }); } }, { passive: true });
    host.addEventListener("click", onClick);
    host.addEventListener("dblclick", e => { const td = e.target.closest("td"); if (td) onSelect("edit"); });
  }
  let pending = false;
  function showSheet(s) {
    ws = s || wb.worksheets[0];
    cur = { r: 1, c: 1 }; rng = null;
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
    if (row && row.hidden) return 2;
    const h = row && row.height ? row.height : (ws.properties.defaultRowHeight || 15);
    return Math.max(14, Math.round(h * PX_PT * zoom));
  }
  function colWidthPx(c) {
    const col = ws.getColumn(c);
    if (col.hidden) return 3;
    const w = col.width || ws.properties.defaultColWidth || 8.43;
    return Math.max(24, Math.round((w * 7 + 5) * zoom));
  }
  function layout() {
    nRows = Math.max(ws.rowCount, cur.r) + 60;
    nCols = Math.max(ws.columnCount, cur.c, 1) + 6;
    nCols = Math.max(nCols, 12);
    rowOff = new Float64Array(nRows + 2);
    for (let r = 1; r <= nRows; r++) rowOff[r + 1] = rowOff[r] + rowPx(r);
    colPx = [0]; for (let c = 1; c <= nCols; c++) colPx[c] = colWidthPx(c);
    lastWin = null;
  }
  function rowAtY(y) { // tìm hàng tại vị trí y
    let lo = 1, hi = nRows;
    while (lo < hi) { const mid = (lo + hi + 1) >> 1; if (rowOff[mid] <= y) lo = mid; else hi = mid - 1; }
    return lo;
  }
  function render(force) {
    if (!ws) return;
    const headH = 24;
    const top = Math.max(0, wrap.scrollTop - headH), h = wrap.clientHeight || 600;
    let r0 = Math.max(1, rowAtY(top) - 15), r1 = Math.min(nRows, rowAtY(top + h) + 25);
    if (!force && lastWin && r0 >= lastWin[0] && r1 <= lastWin[1]) return;
    r0 = Math.max(1, r0 - 20); r1 = Math.min(nRows, r1 + 20);
    lastWin = [r0, r1];
    const fs = (11 * PX_PT * zoom).toFixed(1) + "px";
    const t = document.createElement("table");
    t.className = "xg";
    t.style.setProperty("--fs", fs);
    const cg = document.createElement("colgroup");
    const c0 = document.createElement("col"); c0.style.width = "44px"; cg.appendChild(c0);
    let totalW = 44;
    for (let c = 1; c <= nCols; c++) { const col = document.createElement("col"); col.style.width = colPx[c] + "px"; totalW += colPx[c]; cg.appendChild(col); }
    t.appendChild(cg);
    t.style.width = totalW + "px";
    const th = document.createElement("thead"), hr = document.createElement("tr");
    const corner = document.createElement("th"); corner.className = "corner"; corner.textContent = "◢"; corner.dataset.all = "1"; hr.appendChild(corner);
    const [sr1, sc1, sr2, sc2] = selBox();
    for (let c = 1; c <= nCols; c++) { const x = document.createElement("th"); x.textContent = F.colName(c); x.dataset.col = c; if (c >= sc1 && c <= sc2) x.className = "hs"; hr.appendChild(x); }
    th.appendChild(hr); t.appendChild(th);
    const tb = document.createElement("tbody");
    if (r0 > 1) { const sp = document.createElement("tr"); sp.style.height = rowOff[r0] + "px"; const td = document.createElement("td"); td.colSpan = nCols + 1; td.style.border = "0"; td.style.padding = "0"; sp.appendChild(td); tb.appendChild(sp); }
    for (let r = r0; r <= r1; r++) {
      const tr = document.createElement("tr");
      const hpx = rowOff[r + 1] - rowOff[r];
      tr.style.height = hpx + "px";
      const rh = document.createElement("th"); rh.textContent = r; rh.dataset.row = r; if (r >= sr1 && r <= sr2) rh.className = "hs"; tr.appendChild(rh);
      const row = ws.findRow(r);
      for (let c = 1; c <= nCols; c++) {
        const M = merges.cover.get(r + "," + c);
        let rs = 1, cs = 1, cr = r, cc = c;
        if (M) {
          if (c !== M.c1 || (r !== M.r1 && r !== r0)) continue;
          cs = M.c2 - M.c1 + 1; rs = Math.min(M.r2, r1) - r + 1; cr = M.r1; cc = M.c1;
        }
        const td = document.createElement("td");
        td.dataset.r = cr; td.dataset.c = cc;
        if (cs > 1) td.colSpan = cs;
        if (rs > 1) td.rowSpan = rs;
        const cell = (cr === r && row) ? row.findCell(cc) : (cr !== r ? ws.findCell(cr, cc) : null);
        if (cell && (cr === r || r === r0)) {
          const v = rawValue(cell);
          if (cr === r) td.textContent = textOf(cell);
          if (typeof v === "number" || v instanceof Date) td.classList.add("n");
          if (isFormula(cell)) td.classList.add("fx");
          const css = cssOf(cell, td); if (css) td.setAttribute("style", css);
        }
        if (inSel(cr, cc)) td.classList.add("rs");
        if (cr === cur.r && cc === cur.c) td.classList.add("cur");
        tr.appendChild(td);
      }
      tb.appendChild(tr);
    }
    if (r1 < nRows) { const sp = document.createElement("tr"); sp.style.height = (rowOff[nRows + 1] - rowOff[r1 + 1]) + "px"; const td = document.createElement("td"); td.colSpan = nCols + 1; td.style.border = "0"; sp.appendChild(td); tb.appendChild(sp); }
    t.appendChild(tb);
    host.replaceChildren(t);
  }
  function selBox() {
    if (rng) return [Math.min(rng.r1, rng.r2), Math.min(rng.c1, rng.c2), Math.max(rng.r1, rng.r2), Math.max(rng.c1, rng.c2)];
    const M = merges.cover.get(cur.r + "," + cur.c);
    if (M) return [M.r1, M.c1, M.r2, M.c2];
    return [cur.r, cur.c, cur.r, cur.c];
  }
  function inSel(r, c) { if (!rng) return false; const [a, b, d, e] = selBox(); return r >= a && r <= d && c >= b && c <= e; }
  function onClick(e) {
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
    const y = rowOff[r], x = colPx.slice(1, c).reduce((a, b) => a + b, 44);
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

  window.Excel = {
    load, newBook, save, csv, plainText, mount, showSheet, render: () => render(true), select,
    get wb() { return wb; }, get ws() { return ws; }, get cur() { return cur; }, get rng() { return rng; },
    selBox, curCell, editText, textOf, commit, toggleFont, fontSize, fontColor, fill, align, wrapText, border, numFmt, clearSel,
    mergeToggle, autoSum, rowCol, sort, copySel, pasteAt, textOp, findAll, replaceIn, replaceAll,
    addSheet, renameSheet, delSheet, setZoom, get zoom() { return zoom; }, info, isFormula,
    undo: () => restore(undo, redo), redo: () => restore(redo, undo),
    startSelect() { selectMode = true; }, selectAll() { rng = { r1: 1, c1: 1, r2: Math.max(1, ws.rowCount), c2: Math.max(1, ws.columnCount) }; render(true); onSelect(); },
    get selectMode() { return selectMode; }, rawValue, parseInput, fmtNumber
  };
})();
