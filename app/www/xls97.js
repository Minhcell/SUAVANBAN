/* Đọc định dạng ô của file Excel 97-2003 (.xls – BIFF8): phông, màu chữ, màu nền, viền, căn lề, xuống dòng,
   xoay chữ, độ rộng cột, chiều cao hàng, ẩn hàng/cột, cố định dòng/cột. Giá trị ô do SheetJS đọc. */
(function () {
  "use strict";
  const PAL = ["000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
    "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF", "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080",
    "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF", "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF",
    "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99", "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696",
    "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333"];
  const BRD = [null, "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"];
  const HAL = [null, "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"];
  const VAL = ["top", "middle", "bottom", "justify", "distributed"];

  function shortStr(u8, dv, p) {
    const cch = u8[p], hi = u8[p + 1] & 1; let s = "";
    for (let i = 0; i < cch; i++) s += String.fromCharCode(hi ? dv.getUint16(p + 2 + i * 2, true) : u8[p + 2 + i]);
    return s;
  }

  function parse(bytes) {
    const cfb = XLSX.CFB.read(bytes, { type: "array" });
    const e = XLSX.CFB.find(cfb, "Workbook") || XLSX.CFB.find(cfb, "Book");
    if (!e) return null;
    const u8 = e.content instanceof Uint8Array ? e.content : new Uint8Array(e.content);
    const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    const pal = PAL.slice();
    const fonts = [], xfs = [], sheets = [];
    const color = i => i === 64 || i === 0x7FFF ? null : i === 65 ? "FFFFFF" : pal[i] || null;
    let p = 0, inGlobals = true, cur = null, bofDepth = 0;
    const offsets = new Map();
    while (p + 4 <= u8.length) {
      const type = dv.getUint16(p, true), len = dv.getUint16(p + 2, true), d = p + 4;
      if (d + len > u8.length) break;
      switch (type) {
        case 0x0809: // BOF
          bofDepth++;
          if (!inGlobals || offsets.size) { const sh = offsets.get(p); if (sh) { cur = sh; } }
          break;
        case 0x000A: // EOF
          bofDepth--;
          if (inGlobals && bofDepth === 0) inGlobals = false;
          if (bofDepth === 0) cur = null;
          break;
        case 0x002F: return null; // file có mật khẩu
        case 0x0031: if (inGlobals) {
          const fl = dv.getUint16(d + 2, true);
          fonts.push({ size: dv.getUint16(d, true) / 20, italic: !!(fl & 2), strike: !!(fl & 8), icv: dv.getUint16(d + 4, true), bold: dv.getUint16(d + 6, true) >= 700, sss: dv.getUint16(d + 8, true), uls: u8[d + 10], name: shortStr(u8, dv, d + 14) });
        } break;
        case 0x00E0: if (inGlobals) {
          const al = u8[d + 6], b1 = dv.getUint32(d + 10, true), b2 = dv.getUint32(d + 14, true), c3 = dv.getUint16(d + 18, true);
          xfs.push({
            font: dv.getUint16(d, true), fmt: dv.getUint16(d + 2, true), style: !!(dv.getUint16(d + 4, true) & 4),
            hal: al & 7, wrap: !!(al & 8), val: (al >> 4) & 7, rot: u8[d + 7], indent: u8[d + 8] & 15,
            bl: b1 & 15, br: (b1 >> 4) & 15, bt: (b1 >> 8) & 15, bb: (b1 >> 12) & 15, cl: (b1 >> 16) & 0x7F, cr: (b1 >> 23) & 0x7F,
            ct: b2 & 0x7F, cb: (b2 >> 7) & 0x7F, fls: (b2 >>> 26) & 0x3F, fore: c3 & 0x7F, back: (c3 >> 7) & 0x7F
          });
        } break;
        case 0x0092: if (inGlobals) { const n = dv.getUint16(d, true); for (let i = 0; i < n; i++) pal[8 + i] = [u8[d + 2 + i * 4], u8[d + 3 + i * 4], u8[d + 4 + i * 4]].map(x => x.toString(16).padStart(2, "0")).join("").toUpperCase(); } break;
        case 0x0085: if (inGlobals) { const sh = { name: shortStr(u8, dv, d + 6), type: u8[d + 5], cells: new Map(), cols: [], rows: new Map(), freeze: null, frozen: false }; sheets.push(sh); offsets.set(dv.getUint32(d, true), sh); } break;
        default:
          if (cur) switch (type) {
            case 0x00FD: case 0x0203: case 0x027E: case 0x0201: case 0x0205: case 0x0006: case 0x0204: case 0x00D6:
              cur.cells.set(dv.getUint16(d, true) + "," + dv.getUint16(d + 2, true), dv.getUint16(d + 4, true)); break;
            case 0x00BD: { const r = dv.getUint16(d, true), c0 = dv.getUint16(d + 2, true), n = (len - 6) / 6; for (let i = 0; i < n; i++) cur.cells.set(r + "," + (c0 + i), dv.getUint16(d + 4 + i * 6, true)); break; }
            case 0x00BE: { const r = dv.getUint16(d, true), c0 = dv.getUint16(d + 2, true), n = (len - 6) / 2; for (let i = 0; i < n; i++) cur.cells.set(r + "," + (c0 + i), dv.getUint16(d + 4 + i * 2, true)); break; }
            case 0x0208: { const r = dv.getUint16(d, true), h = dv.getUint16(d + 6, true), g = dv.getUint16(d + 12, true); cur.rows.set(r, { h: (h & 0x8000) ? null : h / 20, hidden: !!(g & 0x20), custom: !!(g & 0x40), xf: (g & 0x80) ? dv.getUint16(d + 14, true) & 0xFFF : null }); break; }
            case 0x007D: cur.cols.push({ first: dv.getUint16(d, true), last: dv.getUint16(d + 2, true), width: dv.getUint16(d + 4, true) / 256, xf: dv.getUint16(d + 6, true), hidden: !!(dv.getUint16(d + 8, true) & 1) }); break;
            case 0x023E: cur.frozen = !!(dv.getUint16(d, true) & 8); break; // WINDOW2
            case 0x0041: cur.freeze = { x: dv.getUint16(d, true), y: dv.getUint16(d + 2, true) }; break; // PANE
          }
      }
      p = d + len;
    }
    // XF → kiểu ExcelJS
    const styleOf = idx => {
      const x = xfs[idx]; if (!x) return null;
      const st = {};
      const f = fonts[x.font < 4 ? x.font : x.font - 1];
      if (f) {
        st.font = { name: f.name, size: f.size };
        if (f.bold) st.font.bold = true; if (f.italic) st.font.italic = true; if (f.strike) st.font.strike = true;
        if (f.uls) st.font.underline = f.uls === 2 ? "double" : true;
        if (f.sss === 1) st.font.vertAlign = "superscript"; else if (f.sss === 2) st.font.vertAlign = "subscript";
        const c = color(f.icv); if (c && c !== "000000") st.font.color = { argb: "FF" + c };
      }
      const al = {};
      if (HAL[x.hal]) al.horizontal = HAL[x.hal];
      if (x.val !== 2 && VAL[x.val]) al.vertical = VAL[x.val];
      if (x.wrap) al.wrapText = true;
      if (x.rot) al.textRotation = x.rot === 255 ? "vertical" : x.rot > 90 ? -(x.rot - 90) : x.rot;
      if (x.indent) al.indent = x.indent;
      if (Object.keys(al).length) st.alignment = al;
      const bd = {}, side = (dg, ci) => BRD[dg] ? { style: BRD[dg], color: { argb: "FF" + (color(ci) || "000000") } } : null;
      const L = side(x.bl, x.cl), R = side(x.br, x.cr), T = side(x.bt, x.ct), B = side(x.bb, x.cb);
      if (L) bd.left = L; if (R) bd.right = R; if (T) bd.top = T; if (B) bd.bottom = B;
      if (Object.keys(bd).length) st.border = bd;
      if (x.fls >= 1) { const c = color(x.fls === 1 ? x.fore : (x.fore === 64 ? x.back : x.fore)); if (c && !(c === "FFFFFF" && x.fls === 1 && x.fore === 65)) st.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF" + c } }; }
      return st;
    };
    return { sheets: sheets.filter(s => s.type === 0), styleOf, defaultFont: fonts[0] };
  }

  // áp kiểu vào sổ ExcelJS đã có giá trị
  function apply(bytes, wb) {
    let info;
    try { info = parse(bytes); } catch (e) { console.warn("xls styles", e); return false; }
    if (!info) return false;
    const cache = new Map();
    const st = i => { if (!cache.has(i)) cache.set(i, info.styleOf(i)); return cache.get(i); };
    info.sheets.forEach((sh, k) => {
      const ws = wb.worksheets[k]; if (!ws) return;
      for (const [key, xf] of sh.cells) {
        const s = st(xf); if (!s) continue;
        const [r, c] = key.split(",").map(Number);
        const cell = ws.getCell(r + 1, c + 1);
        const keep = cell.numFmt;
        cell.style = Object.assign({}, s, keep ? { numFmt: keep } : {});
      }
      for (const col of sh.cols) for (let c = col.first; c <= Math.min(col.last, 300); c++) { const C = ws.getColumn(c + 1); C.width = col.width; if (col.hidden) C.hidden = true; }
      for (const [r, ro] of sh.rows) { const R = ws.getRow(r + 1); if (ro.h && ro.custom) R.height = ro.h; if (ro.hidden) R.hidden = true; }
      if (sh.frozen && sh.freeze && (sh.freeze.x || sh.freeze.y)) ws.views = [{ state: "frozen", xSplit: sh.freeze.x, ySplit: sh.freeze.y }];
    });
    return true;
  }
  window.Xls97 = { parse, apply };
})();
