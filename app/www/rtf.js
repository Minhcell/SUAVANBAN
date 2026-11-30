/* Đọc RTF (nhiều file ".doc" thực chất là RTF) → mô hình giống Doc97 để word.js vẽ ra:
   phông, cỡ, đậm/nghiêng/gạch, màu, tô nền, căn lề, thụt lề, giãn dòng, bảng (gộp ô, màu ô), ảnh PNG/JPG,
   khổ giấy – lề, tiêu đề / chân trang. */
(function () {
  "use strict";
  const SKIP = new Set(["info", "themedata", "colorschememapping", "latentstyles", "datastore", "xmlnstbl", "listtable", "listoverridetable", "rsidtbl", "generator", "mmathPr", "pgdsctbl", "ftnsep", "ftnsepc", "aftnsep", "aftnsepc", "footnote", "annotation", "atnid", "atnauthor", "objdata", "pn", "nonshppict", "fldinst", "bkmkstart", "bkmkend", "revtbl", "filetbl", "protusertbl", "userprops", "docvar", "template", "falt", "panose", "shpinst", "sp", "sn", "sv", "do", "comment", "operator", "author", "title", "subject", "keywords", "company", "category", "fchars", "lchars", "wgrffmtfilter", "passwordhash", "pgptbl", "listpicture", "background", "xe", "tc", "headerf", "footerf", "headerl", "footerl", "mhtmltag", "htmltag", "blipuid"]);
  const CP = { 0: "windows-1252", 1: "windows-1252", 2: "windows-1252", 77: "macintosh", 128: "shift_jis", 129: "euc-kr", 134: "gbk", 136: "big5", 161: "windows-1253", 162: "windows-1254", 163: "windows-1258", 177: "windows-1255", 178: "windows-1256", 186: "windows-1257", 204: "windows-1251", 222: "windows-874", 238: "windows-1250" };
  const decCache = {};
  const dec = cp => { try { return decCache[cp] || (decCache[cp] = new TextDecoder(cp)); } catch (e) { return decCache["windows-1252"] || (decCache["windows-1252"] = new TextDecoder("windows-1252")); } };
  const hx = n => n.toString(16).padStart(2, "0").toUpperCase();

  function parse(bytes) {
    const src = typeof bytes === "string" ? bytes : new TextDecoder("latin1").decode(bytes);
    const fonts = {}, colors = [], styles = {};
    let deff = 0, ansicpg = "windows-1252";
    const sect = { w: 11906, h: 16838, top: 1134, bottom: 1134, left: 1701, right: 1134, orient: "portrait" };
    const defChp = () => ({ b: false, i: false, u: false, s: false, sz: 12, f: deff, color: null, bg: null, va: null, caps: false, hide: false });
    const defPap = () => ({ jc: "left", indL: 0, indR: 0, first: 0, before: 0, after: 0, line: 0, lineRule: "auto", intbl: false, style: null, pbb: false });
    let st = { chp: defChp(), uc: 1, dest: null, skipDepth: 0 };
    const stack = [];
    let pap = defPap();
    // đích ghi: thân / tiêu đề / chân trang
    const targets = { body: { blocks: [], para: [], table: null }, header: { blocks: [], para: [], table: null }, footer: { blocks: [], para: [], table: null } };
    let tgt = targets.body;
    // định nghĩa hàng bảng
    let rowDef = null, cellDef = null;
    const newRowDef = () => ({ left: 0, cells: [], h: 0, borders: false });
    const newCellDef = () => ({ x: 0, hm: null, vm: null, bg: null, va: 0, borders: false });
    let cellBlocks = [], rowCells = [];
    // ảnh
    let pict = null;
    // font/màu/kiểu đang đọc
    let fontCur = null, colorCur = null, styleCur = null;
    let bytesBuf = [];
    let ucSkip = 0;

    const fontOf = n => fonts[n] || fonts[deff] || { name: "Times New Roman", cp: ansicpg };
    function flushBytes() {
      if (!bytesBuf.length) return;
      const f = fontOf(st.chp.f);
      let t;
      if (/symbol|wingdings/i.test(f.name)) t = bytesBuf.map(b => b === 0xB7 || b === 0xA7 ? "•" : b === 0xD8 ? "➢" : b === 0xFC ? "✓" : b === 0x71 ? "❖" : String.fromCharCode(b)).join("");
      else t = dec(f.cp || ansicpg).decode(new Uint8Array(bytesBuf));
      bytesBuf = [];
      out(t, true);
    }
    function out(t, decoded) {
      if (!decoded && bytesBuf.length) flushBytes();
      if (!t) return;
      const d = st.dest;
      if (st.skipDepth) return;
      if (d === "fonttbl") { if (fontCur) fontCur.name += t; return; }
      if (d === "colortbl") return;
      if (d === "stylesheet") { if (styleCur) styleCur.name += t; return; }
      if (d === "pict") { pict.hex += t; return; }
      if (d && d !== "body" && d !== "fldrslt" && d !== "listtext" && d !== "header" && d !== "footer" && d !== "shppict" && d !== "field") return;
      if (st.chp.hide) return;
      // ký tự Symbol/Wingdings (vùng riêng F0xx) → ký tự thường
      t = t.replace(/[\uF000-\uF0FF]/g, ch => ({ 0xF0B7: "•", 0xF0A7: "▪", 0xF0D8: "➢", 0xF0FC: "✓", 0xF076: "❖", 0xF0A8: "□", 0xF06E: "■", 0xF02D: "-", 0xF0E0: "➢" })[ch.charCodeAt(0)] || "•");
      const c = st.chp, f = fontOf(c.f);
      const chp = { b: c.b, i: c.i, u: c.u, s: c.s, sz: c.sz, font: f.name.replace(/;$/, "").trim() || "Times New Roman", color: c.color, bg: c.bg, va: c.va, caps: c.caps };
      const k = JSON.stringify(chp);
      const last = tgt.para[tgt.para.length - 1];
      if (last && last.k === k && last.text !== undefined) last.text += t;
      else tgt.para.push({ text: t, chp, k });
    }
    function endPara(isCellEnd) {
      flushBytes();
      const runs = tgt.para.map(r => r.img ? { img: r.img } : r.pagebreak ? { pagebreak: true } : r.br ? { br: true } : { text: r.text.replace(/\r|\n/g, ""), chp: r.chp }).filter(r => r.img || r.pagebreak || r.br || r.text);
      tgt.para = [];
      const P = { t: "p", runs, jc: pap.jc, indL: pap.indL, indR: pap.indR, first: pap.first, before: pap.before, after: pap.after, line: pap.line, lineRule: pap.lineRule, pbb: pap.pbb, styleName: pap.style !== null && styles[pap.style] ? styles[pap.style].name : null, base: { font: fontOf(deff).name, sz: 12 } };
      if (pap.intbl || isCellEnd) { cellBlocks.push(P); }
      else { closeTable(); tgt.blocks.push(P); }
    }
    function endCell() {
      if (tgt.para.length || !cellBlocks.length) endPara(true);
      rowCells.push(cellBlocks); cellBlocks = [];
    }
    function endRow() {
      if (cellBlocks.length || tgt.para.length) endCell();
      if (!tgt.table) tgt.table = { rows: [] };
      tgt.table.rows.push({ cells: rowCells, def: rowDef || newRowDef() });
      rowCells = [];
    }
    function closeTable() {
      if (cellBlocks.length) { rowCells.push(cellBlocks); cellBlocks = []; }
      if (rowCells.length) endRow();
      if (!tgt.table) return;
      tgt.blocks.push(buildTable(tgt.table.rows));
      tgt.table = null;
    }
    function buildTable(rows) {
      const bounds = [];
      const addB = x => { if (!bounds.some(b => Math.abs(b - x) < 30)) bounds.push(x); };
      for (const r of rows) { addB(r.def.left || 0); for (const c of r.def.cells) addB(c.x); }
      bounds.sort((a, b) => a - b);
      const gi = x => { let best = 0; for (let k = 0; k < bounds.length; k++) if (Math.abs(bounds[k] - x) < Math.abs(bounds[best] - x)) best = k; return best; };
      const T = { t: "table", rows: [], bordered: false, widths: bounds.length > 1 ? bounds.slice(1).map((b, k) => Math.max(60, b - bounds[k])) : null };
      for (const r of rows) {
        const row = { cells: [], h: r.def.h || 0 };
        if (r.def.borders) T.bordered = true;
        let prevX = r.def.left || 0;
        r.cells.forEach((blocks, k) => {
          const cd = r.def.cells[k] || { x: prevX + 1500 };
          if (cd.borders) T.bordered = true;
          const span = bounds.length > 1 ? Math.max(1, gi(cd.x) - gi(prevX)) : 1;
          prevX = cd.x;
          if (cd.hm === "merged" && row.cells.length) { const p = row.cells[row.cells.length - 1]; p.span += span; for (const b of blocks) if (b.runs && b.runs.length) p.blocks.push(b); return; }
          row.cells.push({ blocks, span, vMerge: cd.vm, va: cd.va, bg: cd.bg });
        });
        T.rows.push(row);
      }
      return T;
    }

    const len = src.length;
    let i = 0;
    while (i < len) {
      const ch = src[i];
      if (ch === "{") {
        flushBytes();
        stack.push({ chp: Object.assign({}, st.chp), uc: st.uc, dest: st.dest, skipDepth: st.skipDepth, tgt });
        i++;
        continue;
      }
      if (ch === "}") {
        flushBytes();
        const d = st.dest;
        if (d === "fonttbl" && fontCur && stack.length && stack[stack.length - 1].dest === "fonttbl") { fontCur = null; }
        if (d === "pict" && pict && (!stack.length || stack[stack.length - 1].dest !== "pict")) {
          if (pict.type && pict.hex) {
            const h = pict.hex.replace(/[^0-9a-fA-F]/g, ""), u = new Uint8Array(h.length >> 1);
            for (let k = 0; k < u.length; k++) u[k] = parseInt(h.substr(k * 2, 2), 16);
            const w = Math.round((pict.wg || pict.w || 2000) * (pict.sx || 100) / 100 / 15), hh = Math.round((pict.hg || pict.h || 1500) * (pict.sy || 100) / 100 / 15);
            const saved = stack[stack.length - 1];
            const tg = saved ? saved.tgt : tgt;
            if (!saved || !saved.skipDepth) tg.para.push({ img: { bytes: u, mime: pict.type, w, h: hh } });
          }
          pict = null;
        }
        const prev = stack.pop();
        if (prev) {
          if ((d === "header" || d === "footer") && prev.dest !== d) { if (tgt.para.length) endPara(); closeTable(); }
          st = { chp: prev.chp, uc: prev.uc, dest: prev.dest, skipDepth: prev.skipDepth };
          tgt = prev.tgt;
        }
        i++;
        continue;
      }
      if (ch === "\\") {
        const n = src[i + 1];
        if (n === "'") { const b = parseInt(src.substr(i + 2, 2), 16); i += 4; if (ucSkip > 0) { ucSkip--; continue; } if (!isNaN(b)) bytesBuf.push(b); continue; }
        if (n === "\\" || n === "{" || n === "}") { if (ucSkip > 0) { ucSkip--; i += 2; continue; } out(n); i += 2; continue; }
        if (n === "~") { out(" "); i += 2; continue; }
        if (n === "_") { out("‑"); i += 2; continue; }
        if (n === "-") { i += 2; continue; }
        if (n === "*") { i += 2; pendingStar = true; continue; }
        if (n === "\n" || n === "\r") { if (!st.skipDepth && isText()) endPara(); i += 2; continue; }
        const m = /^([a-zA-Z]+)(-?\d+)? ?/.exec(src.slice(i + 1, i + 40));
        if (!m) { i += 2; continue; }
        i += 1 + m[0].length;
        const w = m[1], p = m[2] !== undefined ? parseInt(m[2], 10) : null;
        control(w, p);
        continue;
      }
      if (ch === "\r" || ch === "\n") { i++; continue; }
      // chữ thường
      let j = i;
      while (j < len && src[j] !== "\\" && src[j] !== "{" && src[j] !== "}" && src[j] !== "\r" && src[j] !== "\n") j++;
      let t = src.slice(i, j);
      if (ucSkip > 0) { const k = Math.min(ucSkip, t.length); t = t.slice(k); ucSkip -= k; }
      if (t) {
        if (st.dest === "pict") { if (pict) pict.hex += t; }
        else if (st.dest === "colortbl") { for (const c of t) if (c === ";") { colors.push(colorCur && colorCur.set ? hx(colorCur.r) + hx(colorCur.g) + hx(colorCur.b) : null); colorCur = { r: 0, g: 0, b: 0, set: false }; } }
        else if (st.dest === "fonttbl" || st.dest === "stylesheet") out(t);
        else { for (const c of t) bytesBuf.push(c.charCodeAt(0) & 0xFF); }
      }
      i = j;
    }
    flushBytes();
    if (targets.body.para.length) endPara();
    tgt = targets.body; closeTable();

    function isText() { const d = st.dest; return !d || d === "body" || d === "fldrslt" || d === "header" || d === "footer" || d === "field" || d === "shppict"; }
    var pendingStar = false;
    function setDest(name) {
      if (pendingStar) { pendingStar = false; if (!["shppict", "header", "footer", "fldrslt"].includes(name)) { st.dest = name; st.skipDepth = 1; return; } }
      st.dest = name;
    }
    function control(w, p) {
      if (pendingStar) {
        // \*\xxx → nhóm bỏ qua (trừ ảnh)
        pendingStar = false;
        if (w === "shppict") { st.dest = "shppict"; return; }
        st.dest = w; st.skipDepth = 1; return;
      }
      if (st.skipDepth) return;
      if (ucSkip > 0 && w !== "u") ucSkip = 0;
      switch (w) {
        // ---- đích
        case "fonttbl": flushBytes(); st.dest = "fonttbl"; return;
        case "colortbl": st.dest = "colortbl"; colorCur = { r: 0, g: 0, b: 0, set: false }; return;
        case "stylesheet": st.dest = "stylesheet"; return;
        case "pict": st.dest = "pict"; pict = { hex: "", type: null }; return;
        case "shppict": st.dest = "shppict"; return;
        case "header": case "headerr": flushBytes(); st.dest = "header"; tgt = targets.header; tgt.blocks = []; tgt.para = []; return;
        case "footer": case "footerr": flushBytes(); st.dest = "footer"; tgt = targets.footer; tgt.blocks = []; tgt.para = []; return;
        case "fldrslt": st.dest = "fldrslt"; return;
        case "field": st.dest = st.dest === "header" || st.dest === "footer" ? st.dest : "field"; return;
        case "listtext": case "pntext": st.dest = "listtext"; return;
        default:
          if (SKIP.has(w)) { st.dest = w; st.skipDepth = 1; return; }
      }
      const d = st.dest;
      if (d === "fonttbl") {
        if (w === "f") { fontCur = fonts[p] = { name: "", cp: ansicpg }; return; }
        if (w === "fcharset" && fontCur) { fontCur.cp = CP[p] || ansicpg; return; }
        if (w === "cpg" && fontCur) { fontCur.cp = "windows-" + p; return; }
        return;
      }
      if (d === "colortbl") {
        if (w === "red") { colorCur.r = p; colorCur.set = true; } else if (w === "green") { colorCur.g = p; colorCur.set = true; } else if (w === "blue") { colorCur.b = p; colorCur.set = true; }
        return;
      }
      if (d === "stylesheet") { if (w === "s") { styleCur = styles[p] = { name: "" }; } return; }
      if (d === "pict") {
        switch (w) { case "pngblip": pict.type = "image/png"; break; case "jpegblip": pict.type = "image/jpeg"; break; case "picw": pict.w = p * 15 / 1; break; case "pich": pict.h = p * 15; break; case "picwgoal": pict.wg = p; break; case "pichgoal": pict.hg = p; break; case "picscalex": pict.sx = p; break; case "picscaley": pict.sy = p; break; case "emfblip": case "wmetafile": case "macpict": case "dibitmap": case "wbitmap": pict.type = null; break; }
        return;
      }
      switch (w) {
        case "ansicpg": ansicpg = "windows-" + p; return;
        case "deff": deff = p; st.chp.f = p; return;
        case "uc": st.uc = p; return;
        case "u": { flushBytes(); let c = p < 0 ? p + 65536 : p; out(String.fromCharCode(c)); ucSkip = st.uc; return; }
        // ---- trang
        case "paperw": sect.w = p; return; case "paperh": sect.h = p; return;
        case "margl": sect.left = p; return; case "margr": sect.right = p; return;
        case "margt": sect.top = Math.abs(p); return; case "margb": sect.bottom = Math.abs(p); return;
        case "landscape": sect.orient = "landscape"; return;
        // ---- ký tự
        case "plain": flushBytes(); st.chp = defChp(); return;
        case "b": flushBytes(); st.chp.b = p !== 0; return;
        case "i": flushBytes(); st.chp.i = p !== 0; return;
        case "ul": case "uld": case "uldb": case "ulth": case "ulw": case "uldash": flushBytes(); st.chp.u = p !== 0; return;
        case "ulnone": flushBytes(); st.chp.u = false; return;
        case "strike": case "striked": flushBytes(); st.chp.s = p !== 0; return;
        case "caps": flushBytes(); st.chp.caps = p !== 0; return;
        case "v": flushBytes(); st.chp.hide = p !== 0; return;
        case "fs": flushBytes(); st.chp.sz = (p || 24) / 2; return;
        case "f": flushBytes(); st.chp.f = p; return;
        case "cf": flushBytes(); { const c = colors[p]; st.chp.color = c && c !== "000000" ? c : null; } return;
        case "highlight": case "cb": case "chcbpat": flushBytes(); { const c = colors[p]; st.chp.bg = c && p ? c : null; } return;
        case "super": flushBytes(); st.chp.va = "super"; return;
        case "sub": flushBytes(); st.chp.va = "sub"; return;
        case "nosupersub": flushBytes(); st.chp.va = null; return;
        // ---- ký tự đặc biệt
        case "tab": out("\t"); return;
        case "line": flushBytes(); tgt.para.push({ br: true }); return;
        case "page": flushBytes(); tgt.para.push({ pagebreak: true }); return;
        case "emdash": out("—"); return; case "endash": out("–"); return; case "bullet": out("•"); return;
        case "lquote": out("‘"); return; case "rquote": out("’"); return; case "ldblquote": out("“"); return; case "rdblquote": out("”"); return;
        case "emspace": case "enspace": case "qmspace": out(" "); return;
        // ---- đoạn
        case "par": if (isText()) endPara(); return;
        case "pard": flushBytes(); pap = defPap(); return;
        case "s": pap.style = p; return;
        case "ql": pap.jc = "left"; return; case "qc": pap.jc = "center"; return; case "qr": pap.jc = "right"; return; case "qj": case "qd": pap.jc = "justify"; return;
        case "li": case "lin": pap.indL = p; return;
        case "ri": case "rin": pap.indR = p; return;
        case "fi": pap.first = p; return;
        case "sb": pap.before = Math.max(0, p); return;
        case "sa": pap.after = Math.max(0, p); return;
        case "sl": if (p) { pap.line = Math.abs(p); pap.lineRule = p < 0 ? "exact" : "atLeast"; } else { pap.line = 0; } return;
        case "slmult": if (p === 1 && pap.line) pap.lineRule = "auto"; return;
        case "pagebb": pap.pbb = true; return;
        case "intbl": pap.intbl = true; return;
        // ---- bảng
        case "trowd": rowDef = newRowDef(); cellDef = newCellDef(); return;
        case "trleft": if (rowDef) rowDef.left = p; return;
        case "trrh": if (rowDef) rowDef.h = p; return;
        case "trbrdrt": case "trbrdrb": case "trbrdrl": case "trbrdrr": case "trbrdrh": case "trbrdrv": if (rowDef) rowDef.pendingB = true; return;
        case "clbrdrt": case "clbrdrb": case "clbrdrl": case "clbrdrr": if (cellDef) cellDef.pendingB = true; return;
        case "brdrs": case "brdrth": case "brdrdb": case "brdrsh": case "brdrdot": case "brdrdash": case "brdrhair": case "brdrw":
          if (cellDef && cellDef.pendingB) cellDef.borders = true; else if (rowDef && rowDef.pendingB) rowDef.borders = true; return;
        case "brdrnone": case "brdrnil": if (cellDef) cellDef.pendingB = false; if (rowDef) rowDef.pendingB = false; return;
        case "clmgf": if (cellDef) cellDef.hm = "first"; return;
        case "clmrg": if (cellDef) cellDef.hm = "merged"; return;
        case "clvmgf": if (cellDef) cellDef.vm = "restart"; return;
        case "clvmrg": if (cellDef) cellDef.vm = "continue"; return;
        case "clcbpat": case "clcbpatraw": if (cellDef) { const c = colors[p]; cellDef.bg = c && c !== "FFFFFF" ? c : null; } return;
        case "clvertalc": if (cellDef) cellDef.va = 1; return;
        case "clvertalb": if (cellDef) cellDef.va = 2; return;
        case "clvertalt": if (cellDef) cellDef.va = 0; return;
        case "cellx": if (rowDef) { cellDef.x = p; cellDef.pendingB = false; rowDef.cells.push(cellDef); cellDef = newCellDef(); } return;
        case "cell": case "nestcell": if (isText()) endCell(); return;
        case "row": if (isText()) endRow(); return;
        case "nestrow": return;
        case "sect": case "sectd": return;
      }
    }
    // bảng màu (sau khi đọc xong: phải xử lý trong vòng lặp; dùng mẹo: ";" kết thúc mỗi màu)
    return { blocks: targets.body.blocks, header: targets.header.blocks.length ? targets.header.blocks : null, footer: targets.footer.blocks.length ? targets.footer.blocks : null, sect, defFont: fontOf(deff).name.replace(/;$/, "").trim() || "Times New Roman", defSize: 12 };
  }

  // tiền xử lý bảng màu & tên phông/kiểu (dấu ";") – chèn vào trước khi phân tích
  function prepare(src) {
    return src;
  }
  window.Rtf = { parse: b => parse(b), prepare };
})();
