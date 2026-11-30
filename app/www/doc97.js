/* Đọc file Word 97-2003 (.doc) giữ định dạng: phông, cỡ, đậm/nghiêng/gạch, màu, căn lề, thụt lề, giãn dòng,
   bảng (gộp ô, viền, tô màu), danh sách, ảnh nội dòng, khổ giấy – lề, tiêu đề/chân trang.
   Trả về mô hình { blocks, sect, header, footer, lists, defFont, defSize } để word.js vẽ ra. */
(function () {
  "use strict";
  const ICO = [null, "000000", "0000FF", "00FFFF", "00FF00", "FF00FF", "FF0000", "FFFF00", "FFFFFF", "000080", "008080", "008000", "800080", "800000", "808000", "808080", "C0C0C0"];

  function parse(u8) {
    const cfb = XLSX.CFB.read(u8, { type: "array" });
    const get = n => { const e = XLSX.CFB.find(cfb, n); return e ? (e.content instanceof Uint8Array ? e.content : new Uint8Array(e.content)) : null; };
    const wd = get("WordDocument");
    if (!wd) throw new Error("Không phải file Word .doc");
    const W = new DataView(wd.buffer, wd.byteOffset, wd.byteLength);
    if (W.getUint16(0, true) !== 0xA5EC) throw new Error("File .doc không hợp lệ (có thể là Word 6/95 quá cũ)");
    const flags = W.getUint16(0x0A, true);
    if (flags & 0x0100) throw new Error("File .doc có đặt mật khẩu – hãy gỡ mật khẩu bằng Word trước");
    const tb = get((flags & 0x0200) ? "1Table" : "0Table");
    if (!tb) throw new Error("File .doc thiếu bảng dữ liệu");
    const T = new DataView(tb.buffer, tb.byteOffset, tb.byteLength);
    const data = get("Data");
    const fcl = i => [W.getUint32(154 + i * 8, true), W.getUint32(158 + i * 8, true)];
    const ccpText = W.getInt32(76, true), ccpFtn = W.getInt32(80, true), ccpHdd = W.getInt32(84, true);

    // ---------- bảng phông ----------
    const fonts = [];
    {
      const [fc, lcb] = fcl(15);
      if (lcb > 4) {
        let p = fc; let n = T.getUint16(p, true); p += 2; const ext = n === 0xFFFF; if (ext) { n = T.getUint16(p, true); p += 2; } p += 2;
        for (let i = 0; i < n && p < fc + lcb; i++) {
          const cb = tb[p] + 1; let s = "", q = p + 40;
          while (q + 1 < p + cb) { const c = T.getUint16(q, true); if (!c) break; s += String.fromCharCode(c); q += 2; }
          fonts.push(s || "Times New Roman"); p += cb;
        }
      }
    }
    const fontName = i => fonts[i] || "Times New Roman";

    // ---------- đọc chuỗi sprm ----------
    function sprms(buf, off, len, fn) {
      const dv = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
      let p = off; const end = off + len;
      while (p + 2 <= end) {
        const s = dv.getUint16(p, true); p += 2;
        const spra = s >> 13;
        let sz;
        if (s === 0xD608 || s === 0xD606) { const cb = dv.getUint16(p, true); fn(s, p + 2, cb - 1, dv); p += 2 + cb - 1; continue; }
        if (s === 0xC615) { let cb = buf[p]; if (cb === 255) cb = 0; fn(s, p + 1, cb, dv); p += 1 + cb; continue; }
        switch (spra) { case 0: case 1: sz = 1; break; case 2: case 4: case 5: sz = 2; break; case 3: sz = 4; break; case 7: sz = 3; break; case 6: sz = buf[p] + 1; break; default: sz = 1; }
        if (p + sz > end + 1) break;
        fn(s, spra === 6 ? p + 1 : p, spra === 6 ? sz - 1 : sz, dv);
        p += sz;
      }
    }
    const tog = (v, cur) => v === 0 ? false : v === 1 ? true : v === 0x80 ? cur : v === 0x81 ? !cur : cur;
    function applyChp(chp, buf, off, len, styleChp) {
      sprms(buf, off, len, (s, p, n, dv) => {
        const b = buf[p];
        switch (s) {
          case 0x0835: chp.b = tog(b, styleChp ? !!styleChp.b : chp.b); break;
          case 0x0836: chp.i = tog(b, styleChp ? !!styleChp.i : chp.i); break;
          case 0x0837: case 0x2A53: chp.s = tog(b, styleChp ? !!styleChp.s : chp.s); break;
          case 0x083B: chp.caps = tog(b, chp.caps); break;
          case 0x083C: chp.hide = tog(b, chp.hide); break;
          case 0x4A43: chp.sz = dv.getUint16(p, true) / 2; break;
          case 0x2A3E: chp.u = b !== 0; break;
          case 0x2A42: if (ICO[b]) chp.color = ICO[b]; else delete chp.color; break;
          case 0x6870: { if (buf[p + 3] === 0xFF) delete chp.color; else chp.color = [buf[p], buf[p + 1], buf[p + 2]].map(x => x.toString(16).padStart(2, "0")).join("").toUpperCase(); break; }
          case 0x4A4F: case 0x4A3D: chp.font = fontName(dv.getUint16(p, true)); break;
          case 0x2A0C: if (b && ICO[b]) chp.bg = ICO[b]; else delete chp.bg; break;
          case 0x2A48: chp.va = b === 1 ? "super" : b === 2 ? "sub" : null; break;
          case 0x0855: chp.spec = b === 1; break;
          case 0x6A03: chp.pic = dv.getUint32(p, true); break;
          case 0x0806: chp.data = b === 1; break;
          case 0x4A30: chp.cistd = dv.getUint16(p, true); break;
        }
      });
      return chp;
    }
    function applyPap(pap, buf, off, len) {
      sprms(buf, off, len, (s, p, n, dv) => {
        const b = buf[p];
        switch (s) {
          case 0x2403: case 0x2461: pap.jc = ["left", "center", "right", "justify", "justify", "justify"][b] || "left"; break;
          case 0x840F: case 0x845E: pap.indL = dv.getInt16(p, true); break;
          case 0x840E: case 0x845D: pap.indR = dv.getInt16(p, true); break;
          case 0x8411: case 0x8460: pap.first = dv.getInt16(p, true); break;
          case 0xA413: pap.before = dv.getUint16(p, true); break;
          case 0xA414: pap.after = dv.getUint16(p, true); break;
          case 0x6412: { const d = dv.getInt16(p, true), m = dv.getInt16(p + 2, true); if (m) { pap.line = d; pap.lineRule = "auto"; } else { pap.line = Math.abs(d); pap.lineRule = d < 0 ? "exact" : "atLeast"; } break; }
          case 0x2416: pap.inTable = b !== 0; break;
          case 0x2417: pap.ttp = b !== 0; break;
          case 0x6649: pap.itap = dv.getInt32(p, true); break;
          case 0x244B: pap.innerCell = b !== 0; break;
          case 0x244C: pap.innerTtp = b !== 0; break;
          case 0x460B: pap.ilfo = dv.getInt16(p, true); break;
          case 0x260A: pap.ilvl = b; break;
          case 0x2407: pap.pbb = b !== 0; break;
          case 0x4600: pap.istd = dv.getUint16(p, true); break;
          case 0xD608: pap.tdef = { buf, p, n }; break;
          case 0xD605: case 0xD613: pap.tborders = { buf, p, n, s }; break;
          case 0xD612: pap.tshd80 = (pap.tshd80 || []).concat([{ buf, p, n }]); break;
          case 0xD670: case 0xD671: case 0xD672: pap.tshd = (pap.tshd || []).concat([{ buf, p, n, s }]); break;
          case 0x9407: pap.rowH = dv.getInt16(p, true); break;
          case 0x5400: pap.tjc = dv.getUint16(p, true); break;
          case 0x548A: pap.tjc = dv.getUint16(p, true); break;
          case 0x6629: case 0x6424: break;
          case 0xC64E: case 0x6424: break;
        }
      });
      return pap;
    }

    // ---------- kiểu (STSH) ----------
    const styles = [];
    let defFont = "Times New Roman";
    {
      const [fc, lcb] = fcl(1);
      if (lcb > 2) {
        let p = fc;
        const cbStshi = T.getUint16(p, true); p += 2;
        const cstd = T.getUint16(p, true), cbBase = T.getUint16(p + 2, true);
        if (cbStshi >= 16) defFont = fontName(T.getUint16(p + 12, true));
        p = fc + 2 + cbStshi;
        for (let i = 0; i < cstd && p < fc + lcb; i++) {
          const cb = T.getUint16(p, true); p += 2;
          if (!cb) { styles.push(null); continue; }
          const s0 = p;
          const w1 = T.getUint16(s0 + 2, true), w2 = T.getUint16(s0 + 4, true);
          const stk = w1 & 0xF, base = w1 >> 4, cupx = w2 & 0xF;
          let q = s0 + cbBase;
          const cch = T.getUint16(q, true); let name = ""; for (let k = 0; k < cch; k++) name += String.fromCharCode(T.getUint16(q + 2 + k * 2, true));
          q += 2 + cch * 2 + 2;
          const upx = [];
          for (let k = 0; k < cupx && q < s0 + cb; k++) { const n = T.getUint16(q, true); upx.push([q + 2, n]); q += 2 + n + (n & 1); }
          styles.push({ stk, base: base === 0xFFF ? -1 : base, name, upx });
          p = s0 + cb;
        }
      }
    }
    const resolved = new Map();
    function styleProps(istd, depth) {
      if (resolved.has(istd)) return resolved.get(istd);
      const st = styles[istd];
      let res = { pap: {}, chp: { font: defFont, sz: 10 }, name: st && st.name };
      if (st && depth < 12) {
        if (st.base >= 0 && st.base !== istd) { const b = styleProps(st.base, depth + 1); res = { pap: Object.assign({}, b.pap), chp: Object.assign({}, b.chp), name: st.name }; }
        if (st.stk === 1) {
          if (st.upx[0] && st.upx[0][1] >= 2) applyPap(res.pap, tb, st.upx[0][0] + 2, st.upx[0][1] - 2);
          if (st.upx[1]) applyChp(res.chp, tb, st.upx[1][0], st.upx[1][1], null);
        } else if (st.stk === 2 && st.upx[0]) applyChp(res.chp, tb, st.upx[0][0], st.upx[0][1], null);
      }
      resolved.set(istd, res);
      return res;
    }

    // ---------- bảng mảnh (piece table) ----------
    const pieces = [];
    {
      const [fc, lcb] = fcl(33);
      let p = fc;
      while (p < fc + lcb && tb[p] === 0x01) p += 3 + T.getInt16(p + 1, true);
      if (tb[p] !== 0x02) throw new Error("Không đọc được cấu trúc .doc");
      const l = T.getUint32(p + 1, true); p += 5;
      const n = Math.floor((l - 4) / 12);
      for (let i = 0; i < n; i++) {
        const cp0 = T.getUint32(p + i * 4, true), cp1 = T.getUint32(p + (i + 1) * 4, true);
        let f = T.getUint32(p + (n + 1) * 4 + i * 8 + 2, true);
        const comp = (f & 0x40000000) !== 0;
        if (comp) f = (f & ~0x40000000) >>> 1;
        pieces.push({ cp0, cp1, fc: f, comp });
      }
    }
    // ---------- FKP định dạng ký tự / đoạn ----------
    function fkpRuns(idx, isPap) {
      const [fc, lcb] = fcl(idx);
      const out = [];
      if (lcb < 8) return out;
      const n = (lcb - 4) / 8;
      for (let i = 0; i < n; i++) {
        const pn = T.getUint32(fc + (n + 1) * 4 + i * 4, true) & 0x3FFFFF;
        const base = pn * 512; if (base + 512 > wd.length) continue;
        const crun = wd[base + 511];
        for (let k = 0; k < crun; k++) {
          const f0 = W.getUint32(base + k * 4, true), f1 = W.getUint32(base + (k + 1) * 4, true);
          if (!isPap) {
            const off = wd[base + (crun + 1) * 4 + k] * 2;
            out.push({ f0, f1, off: off ? base + off + 1 : 0, len: off ? wd[base + off] : 0 });
          } else {
            const off = wd[base + (crun + 1) * 4 + k * 13] * 2;
            if (!off) { out.push({ f0, f1, istd: 0, off: 0, len: 0 }); continue; }
            let cb = wd[base + off], st = base + off + 1, len;
            if (cb) len = 2 * cb - 1; else { cb = wd[st]; st++; len = 2 * cb; }
            out.push({ f0, f1, istd: W.getUint16(st, true), off: st + 2, len: Math.max(0, len - 2) });
          }
        }
      }
      out.sort((a, b) => a.f0 - b.f0);
      return out;
    }
    const chpx = fkpRuns(12, false), papx = fkpRuns(13, true);
    const find = (arr, pos) => { let lo = 0, hi = arr.length - 1; while (lo <= hi) { const m = (lo + hi) >> 1; if (arr[m].f1 <= pos) lo = m + 1; else if (arr[m].f0 > pos) hi = m - 1; else return arr[m]; } return null; };

    // ---------- lấy chữ theo CP ----------
    const dec1252 = new TextDecoder("windows-1252");
    function charsOf(cpA, cpB) {
      const out = [];
      for (const pc of pieces) {
        const a = Math.max(cpA, pc.cp0), b = Math.min(cpB, pc.cp1);
        if (a >= b) continue;
        for (let cp = a; cp < b; cp++) {
          const k = cp - pc.cp0;
          let ch, pos;
          if (pc.comp) { pos = pc.fc + k; ch = dec1252.decode(wd.subarray(pos, pos + 1)); }
          else { pos = pc.fc + k * 2; ch = String.fromCharCode(W.getUint16(pos, true)); }
          out.push({ ch, pos });
        }
      }
      return out;
    }

    // ---------- danh sách ----------
    const lists = { lst: new Map(), lfo: [] };
    try {
      const [fl, ll] = fcl(73), [fo, lo] = fcl(74);
      if (ll > 2) {
        let p = fl; const c = T.getInt16(p, true); p += 2;
        const lstf = [];
        for (let i = 0; i < c; i++) { lstf.push({ lsid: T.getInt32(p, true), simple: (tb[p + 26] & 1) !== 0 }); p += 28; }
        for (const L of lstf) {
          const lv = [];
          for (let k = 0; k < (L.simple ? 1 : 9); k++) {
            const start = T.getInt32(p, true), nfc = tb[p + 4], nums = Array.from(tb.subarray(p + 6, p + 15)), follow = tb[p + 15];
            const cbC = tb[p + 24], cbP = tb[p + 25];
            p += 28;
            const pap = applyPap({}, tb, p, cbP); p += cbP;
            const chp = applyChp({}, tb, p, cbC, null); p += cbC;
            const cch = T.getUint16(p, true); let xst = ""; for (let j = 0; j < cch; j++) xst += String.fromCharCode(T.getUint16(p + 2 + j * 2, true)); p += 2 + cch * 2;
            lv.push({ start, nfc, nums, follow, pap, chp, xst });
          }
          lists.lst.set(L.lsid, lv);
        }
      }
      if (lo > 4) {
        const n = T.getInt32(fo, true);
        for (let i = 0; i < n; i++) lists.lfo.push(T.getInt32(fo + 4 + i * 16, true));
      }
    } catch (e) { console.warn("list", e); }

    // ---------- ảnh nội dòng ----------
    function picture(fc) {
      if (!data || fc + 0x44 > data.length) return null;
      const D = new DataView(data.buffer, data.byteOffset, data.byteLength);
      const lcb = D.getInt32(fc, true), cbH = D.getUint16(fc + 4, true);
      const dxa = D.getInt16(fc + 28, true), dya = D.getInt16(fc + 30, true), mx = D.getUint16(fc + 32, true) || 1000, my = D.getUint16(fc + 34, true) || 1000;
      const end = Math.min(data.length, fc + lcb);
      for (let q = fc + cbH; q < end - 8; q++) {
        if (data[q] === 0x89 && data[q + 1] === 0x50 && data[q + 2] === 0x4E && data[q + 3] === 0x47) {
          let e = q + 8; while (e + 8 <= end) { const len = D.getUint32(e); const type = String.fromCharCode(data[e + 4], data[e + 5], data[e + 6], data[e + 7]); e += 12 + len; if (type === "IEND") break; }
          return { bytes: data.slice(q, Math.min(e, end)), mime: "image/png", w: Math.round(dxa * mx / 1000 / 15), h: Math.round(dya * my / 1000 / 15) };
        }
        if (data[q] === 0xFF && data[q + 1] === 0xD8 && data[q + 2] === 0xFF) {
          let e = end; for (let k = end - 2; k > q; k--) if (data[k] === 0xFF && data[k + 1] === 0xD9) { e = k + 2; break; }
          return { bytes: data.slice(q, e), mime: "image/jpeg", w: Math.round(dxa * mx / 1000 / 15), h: Math.round(dya * my / 1000 / 15) };
        }
      }
      return null;
    }

    // ---------- dựng đoạn & bảng cho một khoảng CP ----------
    function story(cpA, cpB) {
      const chars = charsOf(cpA, cpB);
      const paras = [];
      let cur = [];
      let fld = [];   // ngăn xếp trường: true = đang ở phần mã
      for (const c of chars) {
        const ch = c.ch;
        if (ch === "\x13") { fld.push(true); continue; }
        if (ch === "\x14") { if (fld.length) fld[fld.length - 1] = false; continue; }
        if (ch === "\x15") { fld.pop(); continue; }
        if (fld.length && fld[fld.length - 1] && ch !== "\r" && ch !== "\x07") continue;
        if (ch === "\r" || ch === "\x07") {
          const P = find(papx, c.pos);
          const st = styleProps(P ? P.istd : 0, 0);
          const pap = Object.assign({ istd: P ? P.istd : 0 }, st.pap);
          if (P && P.len) applyPap(pap, wd, P.off, P.len);
          paras.push({ chars: cur, pap, mark: ch, markPos: c.pos, style: st });
          cur = [];
          continue;
        }
        cur.push(c);
      }
      if (cur.length) paras.push({ chars: cur, pap: Object.assign({}, styleProps(0, 0).pap), mark: "\r", style: styleProps(0, 0) });
      // chữ của từng đoạn → các run
      const runsOf = para => {
        const runs = []; let last = null;
        const sChp = para.style.chp;
        for (const c of para.chars) {
          const R = find(chpx, c.pos);
          let chp = Object.assign({}, sChp);
          if (R && R.len) {
            // kiểu ký tự
            const tmp = applyChp({}, wd, R.off, R.len, sChp);
            if (tmp.cistd && styles[tmp.cistd]) chp = Object.assign(chp, styleProps(tmp.cistd, 0).chp);
            applyChp(chp, wd, R.off, R.len, sChp);
          }
          const ch = c.ch;
          if (chp.spec && (ch === "\x01" || ch === "\x08")) {
            if (ch === "\x01" && chp.pic !== undefined && !chp.data) { const im = picture(chp.pic); if (im) { runs.push({ img: im }); last = null; } }
            continue;
          }
          if (ch === "\x0C") { runs.push({ pagebreak: true }); last = null; continue; }
          if (ch === "\x0B") { runs.push({ br: true }); last = null; continue; }
          if (ch === "\x0E") { runs.push({ br: true }); last = null; continue; }
          if (ch === "\x1E") { push("-", chp); continue; }
          if (ch === "\x1F" || ch < "\x09" || (ch > "\x0D" && ch < "\x20")) continue;
          push(ch, chp);
        }
        function push(t, chp) {
          if (chp.hide) return;
          const k = JSON.stringify([chp.b, chp.i, chp.u, chp.s, chp.sz, chp.color, chp.font, chp.bg, chp.va, chp.caps]);
          if (last && last.k === k) last.text += t;
          else { last = { text: t, chp: { b: !!chp.b, i: !!chp.i, u: !!chp.u, s: !!chp.s, sz: chp.sz, color: chp.color, font: chp.font, bg: chp.bg, va: chp.va, caps: !!chp.caps }, k }; runs.push(last); }
        }
        return runs;
      };
      // gom đoạn thành bảng
      const blocks = [];
      let i = 0;
      while (i < paras.length) {
        const p = paras[i];
        if (!p.pap.inTable) { blocks.push(mkPara(p, runsOf(p))); i++; continue; }
        const rows = []; let cells = [], cellBlocks = [];
        while (i < paras.length && paras[i].pap.inTable) {
          const q = paras[i];
          const deep = (q.pap.itap || 1) > 1;
          if (q.pap.ttp && !deep) {
            rows.push({ cells, tdef: q.pap.tdef, tb: q.pap.tborders, shd: q.pap.tshd, shd80: q.pap.tshd80, h: q.pap.rowH, tjc: q.pap.tjc });
            cells = []; cellBlocks = []; i++; continue;
          }
          if (q.pap.innerTtp) { i++; continue; }
          cellBlocks.push(mkPara(q, runsOf(q)));
          if (q.mark === "\x07" && !deep) { cells.push(cellBlocks); cellBlocks = []; }
          i++;
        }
        if (cellBlocks.length) cells.push(cellBlocks);
        if (cells.length) rows.push({ cells });
        blocks.push(mkTable(rows));
      }
      return blocks;
    }
    function mkPara(p, runs) {
      const pap = p.pap;
      const o = { t: "p", runs, jc: pap.jc, indL: pap.indL, indR: pap.indR, first: pap.first, before: pap.before, after: pap.after, line: pap.line, lineRule: pap.lineRule, pbb: pap.pbb, styleName: p.style.name, base: p.style.chp };
      if (pap.ilfo > 0 && pap.ilfo <= lists.lfo.length) { o.list = { lsid: lists.lfo[pap.ilfo - 1], ilvl: pap.ilvl || 0 }; }
      return o;
    }
    function brc80Vis(buf, p) { const t = buf[p + 1]; return t !== 0 && t !== 0xFF; }
    function mkTable(rows) {
      const out = { t: "table", rows: [], bordered: false, widths: null };
      // lưới cột chung: hợp các ranh giới ô của mọi hàng
      const bounds = [];
      for (const r of rows) if (r.tdef) {
        const dv = new DataView(r.tdef.buf.buffer, r.tdef.buf.byteOffset, r.tdef.buf.byteLength), itc = r.tdef.buf[r.tdef.p];
        for (let k = 0; k <= itc; k++) { const x = dv.getInt16(r.tdef.p + 1 + k * 2, true); if (!bounds.some(b => Math.abs(b - x) < 30)) bounds.push(x); }
      }
      bounds.sort((a, b) => a - b);
      const gridIdx = x => { let best = 0; for (let k = 0; k < bounds.length; k++) if (Math.abs(bounds[k] - x) < Math.abs(bounds[best] - x)) best = k; return best; };
      if (bounds.length > 1) out.widths = bounds.slice(1).map((b, k) => Math.max(60, b - bounds[k]));
      let anyB = false, decided = false;
      for (const r of rows) {
        const row = { cells: [], h: r.h };
        let centers = null, tcs = [];
        if (r.tdef) {
          const { buf, p, n } = r.tdef;
          const dv = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
          const itc = buf[p];
          centers = []; for (let k = 0; k <= itc; k++) centers.push(dv.getInt16(p + 1 + k * 2, true));
          const tcBase = p + 1 + (itc + 1) * 2;
          for (let k = 0; k < itc; k++) {
            const q = tcBase + k * 20;
            if (q + 20 > p + n) { tcs.push({}); continue; }
            const g = dv.getUint16(q, true);
            const vis = [0, 1, 2, 3].map(j => brc80Vis(buf, q + 4 + j * 4));
            tcs.push({ firstMerged: !!(g & 1), merged: !!(g & 2), vMerge: !!(g & 0x20), vRestart: !!(g & 0x40), va: (g >> 7) & 3, borders: vis });
          }

        }
        if (r.tb && !decided) {
          const { buf, p, s } = r.tb; const step = s === 0xD605 ? 4 : 8;
          for (let k = 0; k < 6; k++) { const t = step === 4 ? buf[p + k * 4 + 1] : buf[p + k * 8 + 5]; if (t && t !== 0xFF) anyB = true; }
          decided = true;
        }
        // tô màu ô
        const shd = [];
        if (r.shd) for (const x of r.shd) { const dv = new DataView(x.buf.buffer, x.buf.byteOffset, x.buf.byteLength); for (let k = 0; k * 10 + 10 <= x.n; k++) { const q = x.p + k * 10; if (x.buf[q + 7] === 0xFF) { shd.push(null); continue; } const c = [x.buf[q + 4], x.buf[q + 5], x.buf[q + 6]]; shd.push(c.join() === "255,255,255" ? null : c.map(v => v.toString(16).padStart(2, "0")).join("").toUpperCase()); } void dv; }
        else if (r.shd80) for (const x of r.shd80) { const dv = new DataView(x.buf.buffer, x.buf.byteOffset, x.buf.byteLength); for (let k = 0; k * 2 + 2 <= x.n; k++) { const v = dv.getUint16(x.p + k * 2, true); const back = (v >> 5) & 0x1F; shd.push(back && ICO[back] && ICO[back] !== "FFFFFF" ? ICO[back] : null); } }
        r.cells.forEach((blocks, k) => {
          const tc = tcs[k] || {};
          if (tc.merged) { const prev = row.cells[row.cells.length - 1]; if (prev) { prev.span++; for (const b of blocks) if (b.runs && b.runs.length) prev.blocks.push(b); } return; }
          if (tc.borders && tc.borders.some(v => v)) anyB = true;
          const span = centers && bounds.length > 1 && centers[k + 1] !== undefined ? Math.max(1, gridIdx(centers[k + 1]) - gridIdx(centers[k])) : 1;
          row.cells.push({ blocks, span, w: centers ? centers[k + 1] - centers[k] : null, vMerge: tc.vMerge ? (tc.vRestart ? "restart" : "continue") : null, va: tc.va, bg: shd[k] || null });
        });
        out.rows.push(row);
      }
      out.bordered = anyB;
      return out;
    }

    // ---------- khổ giấy, lề ----------
    const sect = { w: 11906, h: 16838, top: 1134, bottom: 1134, left: 1701, right: 1134, orient: "portrait" };
    try {
      const [fc, lcb] = fcl(6);
      if (lcb >= 16) {
        const fcSepx = T.getInt32(fc + 8 + 2, true);
        if (fcSepx > 0 && fcSepx < wd.length) {
          const cb = W.getInt16(fcSepx, true);
          sprms(wd, fcSepx + 2, cb, (s, p, n, dv) => {
            switch (s) {
              case 0xB01F: sect.w = dv.getUint16(p, true); break;
              case 0xB020: sect.h = dv.getUint16(p, true); break;
              case 0xB021: sect.left = dv.getUint16(p, true); break;
              case 0xB022: sect.right = dv.getUint16(p, true); break;
              case 0x9023: sect.top = Math.abs(dv.getInt16(p, true)); break;
              case 0x9024: sect.bottom = Math.abs(dv.getInt16(p, true)); break;
              case 0x301D: sect.orient = wd[p] === 2 ? "landscape" : "portrait"; break;
            }
          });
        }
      }
    } catch (e) { console.warn("sect", e); }

    // ---------- tiêu đề / chân trang (phần lẻ của mục 1) ----------
    let header = null, footer = null;
    try {
      const [fc, lcb] = fcl(11);
      if (ccpHdd > 0 && lcb >= 8) {
        const n = lcb / 4 - 1, cps = []; for (let k = 0; k <= n; k++) cps.push(T.getInt32(fc + k * 4, true));
        const base = ccpText + ccpFtn;
        const pick = idx => { if (idx + 1 >= cps.length) return null; const a = cps[idx], b = cps[idx + 1]; if (b - a <= 1) return null; const bl = story(base + a, base + b - 1); return bl.some(x => x.t === "table" || (x.runs && x.runs.some(r => r.text && r.text.trim() || r.img))) ? bl : null; };
        header = pick(7) || pick(6) || pick(10);
        footer = pick(9) || pick(8) || pick(11);
      }
    } catch (e) { console.warn("hdd", e); }

    const blocks = story(0, ccpText);
    const ps0 = styleProps(0, 0).chp;
    return { blocks, sect, header, footer, lists, defFont: ps0.font || defFont, defSize: ps0.sz || 10 };
  }

  window.Doc97 = { parse };
})();
