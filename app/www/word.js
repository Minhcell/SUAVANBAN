/* Word: đọc .docx → HTML soạn thảo được, ghi HTML → .docx (giữ nguyên header/footer, kiểu, phần không sửa được).
   Đọc .doc cũ (chỉ lấy chữ). */
(function () {
  "use strict";
  const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

  // ------------------------------------------------------------------ tiện ích XML
  const wa = (el, n) => {
    if (!el) return null;
    let v = el.getAttributeNS(W_NS, n);
    if (v === null || v === "") v = el.getAttribute("w:" + n);
    return v === "" ? null : v;
  };
  const kid = (el, name) => { if (!el) return null; for (const c of el.children) if (c.localName === name) return c; return null; };
  const kids = (el, name) => el ? Array.from(el.children).filter(c => c.localName === name) : [];
  const onoff = el => { if (!el) return undefined; const v = wa(el, "val"); return !(v === "0" || v === "false" || v === "off" || v === "none"); };
  const num = (v, d) => { const n = parseFloat(v); return isNaN(n) ? d : n; };
  const esc = s => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const parseXml = s => new DOMParser().parseFromString(s, "application/xml");
  const ser = el => new XMLSerializer().serializeToString(el);
  const merge = (...o) => Object.assign({}, ...o);

  const HL = { yellow: "#ffff00", green: "#00ff00", cyan: "#00ffff", magenta: "#ff00ff", blue: "#0000ff", red: "#ff0000", darkBlue: "#000080", darkCyan: "#008080", darkGreen: "#008000", darkMagenta: "#800080", darkRed: "#800000", darkYellow: "#808000", darkGray: "#808080", lightGray: "#c0c0c0", black: "#000000", white: "#ffffff" };

  // ------------------------------------------------------------------ trạng thái file đang mở
  let ctx = null;
  function newCtx() {
    return {
      zip: null, docXml: null, relsXml: null, ctXml: null, numXml: null,
      rels: {}, styles: {}, defP: {}, defR: {}, defParaStyle: null, theme: {}, nums: {}, abs: {},
      bodySect: null, contentW: 9355, raws: new Map(), rawSeq: 0, imgs: new Map(), lostNote: []
    };
  }
  function addRaw(xml) { const id = "r" + (++ctx.rawSeq); ctx.raws.set(id, xml); return id; }
  function regImg(bytes, mime, rid) {
    const url = URL.createObjectURL(new Blob([bytes], { type: mime }));
    ctx.imgs.set(url, { bytes, mime, rid: rid || null });
    return url;
  }

  // ------------------------------------------------------------------ kiểu chữ, đoạn
  function themeFont(name) {
    if (!name) return null;
    return /^major/.test(name) ? ctx.theme.major : ctx.theme.minor;
  }
  function parseRPr(rPr, base) {
    const p = merge(base);
    if (!rPr) return p;
    for (const c of rPr.children) {
      switch (c.localName) {
        case "rFonts": {
          const f = wa(c, "ascii") || wa(c, "hAnsi") || themeFont(wa(c, "asciiTheme") || wa(c, "hAnsiTheme")) || wa(c, "cs") || wa(c, "eastAsia");
          if (f) p.font = f; break;
        }
        case "b": p.b = onoff(c); break;
        case "i": p.i = onoff(c); break;
        case "strike": case "dstrike": p.s = onoff(c); break;
        case "caps": p.caps = onoff(c); break;
        case "vanish": p.hide = onoff(c); break;
        case "u": { const v = wa(c, "val"); p.u = !!v && v !== "none"; if (!v) p.u = true; break; }
        case "sz": { const v = num(wa(c, "val")); if (v) p.sz = v / 2; break; }
        case "color": { const v = wa(c, "val"); if (v && v !== "auto" && /^[0-9a-f]{6}$/i.test(v)) p.color = "#" + v.toLowerCase(); else if (v === "auto") delete p.color; break; }
        case "highlight": { const v = wa(c, "val"); if (v && HL[v]) p.bg = HL[v]; else if (v === "none") delete p.bg; break; }
        case "shd": { const f = wa(c, "fill"); if (f && f !== "auto" && /^[0-9a-f]{6}$/i.test(f) && !p.bgHl) p.bg = "#" + f.toLowerCase(); break; }
        case "vertAlign": { const v = wa(c, "val"); p.va = v === "superscript" ? "super" : v === "subscript" ? "sub" : null; break; }
      }
    }
    return p;
  }
  function parsePPr(pPr, base) {
    const p = merge(base);
    if (!pPr) return p;
    for (const c of pPr.children) {
      switch (c.localName) {
        case "jc": { const v = wa(c, "val"); p.jc = { both: "justify", distribute: "justify", center: "center", right: "right", end: "right", left: "left", start: "left" }[v] || p.jc; break; }
        case "ind": {
          const l = wa(c, "left") ?? wa(c, "start"), r = wa(c, "right") ?? wa(c, "end"), f = wa(c, "firstLine"), h = wa(c, "hanging");
          if (l !== null) p.indL = num(l, 0);
          if (r !== null) p.indR = num(r, 0);
          if (f !== null) { p.first = num(f, 0); p.hang = 0; }
          if (h !== null) { p.hang = num(h, 0); p.first = 0; }
          break;
        }
        case "spacing": {
          const b = wa(c, "before"), a = wa(c, "after"), l = wa(c, "line"), lr = wa(c, "lineRule");
          if (b !== null) p.before = num(b, 0);
          if (a !== null) p.after = num(a, 0);
          if (l !== null) { p.line = num(l, 240); p.lineRule = lr || "auto"; }
          break;
        }
        case "numPr": {
          const id = wa(kid(c, "numId"), "val"), lv = wa(kid(c, "ilvl"), "val");
          if (id !== null) p.numId = id;
          if (lv !== null) p.ilvl = +lv; else if (id !== null && p.ilvl == null) p.ilvl = 0;
          break;
        }
        case "pBdr": { const b = kid(c, "bottom"); if (b && wa(b, "val") && wa(b, "val") !== "none" && wa(b, "val") !== "nil") p.bdrB = true; break; }
        case "shd": { const f = wa(c, "fill"); if (f && f !== "auto" && /^[0-9a-f]{6}$/i.test(f)) p.bg = "#" + f; break; }
        case "pageBreakBefore": p.pbb = onoff(c); break;
      }
    }
    return p;
  }
  function styleOf(id) {
    if (!id || !ctx.styles[id]) return { p: {}, r: {} };
    const s = ctx.styles[id];
    if (s.res) return s.res;
    s.res = { p: {}, r: {} }; // chống vòng lặp
    const base = s.basedOn ? styleOf(s.basedOn) : { p: {}, r: {} };
    s.res = { p: parsePPr(s.pPr, base.p), r: parseRPr(s.rPr, base.r), name: s.name, type: s.type };
    return s.res;
  }
  function tableBordered(tblPr, tblStyleId) {
    const vis = b => {
      if (!b) return null;
      let any = null;
      for (const c of b.children) {
        const v = wa(c, "val");
        if (v && v !== "none" && v !== "nil") return true;
        if (v) any = false;
      }
      return any;
    };
    const d = vis(kid(tblPr, "tblBorders"));
    if (d !== null) return d;
    let id = tblStyleId, guard = 0;
    while (id && ctx.styles[id] && guard++ < 10) {
      const st = ctx.styles[id];
      const v = vis(kid(st.tblPr, "tblBorders"));
      if (v !== null) return v;
      id = st.basedOn;
    }
    return false;
  }

  // ------------------------------------------------------------------ đọc .docx
  async function readZipText(zip, path) { const f = zip.file(path); return f ? await f.async("string") : null; }

  async function load(bytes, root) {
    ctx = newCtx();
    const zip = await JSZip.loadAsync(bytes);
    ctx.zip = zip;
    // tìm phần tài liệu chính
    let mainPath = "word/document.xml";
    const rootRels = await readZipText(zip, "_rels/.rels");
    if (rootRels) {
      const m = rootRels.match(/Target="\/?([^"]*document[^"]*\.xml)"/);
      if (m && zip.file(m[1])) mainPath = m[1];
    }
    ctx.mainPath = mainPath;
    const dir = mainPath.replace(/[^/]*$/, "");
    ctx.relsPath = dir + "_rels/" + mainPath.slice(dir.length) + ".rels";
    ctx.docXml = await readZipText(zip, mainPath);
    if (!ctx.docXml) throw new Error("Không tìm thấy nội dung văn bản trong file");
    ctx.relsXml = await readZipText(zip, ctx.relsPath) || '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    ctx.ctXml = await readZipText(zip, "[Content_Types].xml");

    // quan hệ
    const relsDoc = parseXml(ctx.relsXml);
    for (const r of relsDoc.getElementsByTagName("Relationship")) {
      ctx.rels[r.getAttribute("Id")] = { type: r.getAttribute("Type") || "", target: r.getAttribute("Target") || "", mode: r.getAttribute("TargetMode") };
    }
    const relTarget = t => { for (const id in ctx.rels) if (ctx.rels[id].type.endsWith("/" + t)) return resolve(dir, ctx.rels[id].target); return null; };

    // theme
    const themeXml = await readZipText(zip, relTarget("theme") || "word/theme/theme1.xml");
    if (themeXml) {
      const t = parseXml(themeXml);
      const get = n => { const e = t.getElementsByTagNameNS("*", n)[0]; const l = e && Array.from(e.children).find(c => c.localName === "latin"); return l && l.getAttribute("typeface"); };
      ctx.theme.major = get("majorFont"); ctx.theme.minor = get("minorFont");
    }
    // styles
    const stylesXml = await readZipText(zip, relTarget("styles") || "word/styles.xml");
    ctx.defR = { font: "Times New Roman", sz: 10 };
    if (stylesXml) {
      const sd = parseXml(stylesXml).documentElement;
      const dd = kid(sd, "docDefaults");
      if (dd) {
        ctx.defR = parseRPr(kid(kid(dd, "rPrDefault"), "rPr"), ctx.defR);
        ctx.defP = parsePPr(kid(kid(dd, "pPrDefault"), "pPr"), {});
      }
      for (const s of kids(sd, "style")) {
        const id = wa(s, "styleId"); if (!id) continue;
        ctx.styles[id] = { type: wa(s, "type"), basedOn: wa(kid(s, "basedOn"), "val"), name: wa(kid(s, "name"), "val") || id, pPr: kid(s, "pPr"), rPr: kid(s, "rPr"), tblPr: kid(s, "tblPr") };
        if (wa(s, "type") === "paragraph" && onoff_attr(s, "default")) ctx.defParaStyle = id;
      }
    }
    // numbering
    ctx.numPath = relTarget("numbering");
    ctx.numXml = ctx.numPath ? await readZipText(zip, ctx.numPath) : null;
    if (ctx.numXml) parseNumbering(parseXml(ctx.numXml).documentElement);

    // tài liệu
    const doc = parseXml(ctx.docXml);
    if (doc.getElementsByTagName("parsererror").length) throw new Error("File Word bị lỗi cấu trúc");
    const body = kid(doc.documentElement, "body");
    if (!body) throw new Error("File Word không có phần nội dung");
    const sect = kid(body, "sectPr");
    if (sect) {
      ctx.bodySect = ser(sect);
      const sz = kid(sect, "pgSz"), mar = kid(sect, "pgMar");
      const w = num(wa(sz, "w"), 11906), l = num(wa(mar, "left"), 1440), r = num(wa(mar, "right"), 1440);
      ctx.contentW = Math.max(2000, w - l - r);
      ctx.pageW = w;
    }
    // vẽ ra màn hình
    const ps = styleOf(ctx.defParaStyle);
    const baseR = merge(ctx.defR, ps.r);
    root.innerHTML = "";
    root.style.fontFamily = cssFont(baseR.font || "Times New Roman");
    root.style.fontSize = (baseR.sz || 10) + "pt";
    root.style.textAlign = "";
    ctx.baseR = baseR;
    const frag = document.createDocumentFragment();
    renderBlocks(body, frag, "body");
    if (!frag.childNodes.length) frag.appendChild(emptyP());
    root.appendChild(frag);
    renumber(root);
    return { fonts: usedVnFont(root) };
  }
  function onoff_attr(el, n) { const v = wa(el, n); return v === "1" || v === "true" || v === "on"; }
  function resolve(dir, target) {
    if (target.startsWith("/")) return target.slice(1);
    const parts = (dir + target).split("/"), out = [];
    for (const p of parts) { if (p === "..") out.pop(); else if (p !== ".") out.push(p); }
    return out.join("/");
  }
  function cssFont(f) { return '"' + String(f).replace(/"/g, "") + '"'; }
  function usedVnFont(root) {
    if (TextOps.isVnFont(root.style.fontFamily)) return true;
    return !!Array.from(root.querySelectorAll("[style]")).find(e => TextOps.isVnFont(e.style.fontFamily));
  }

  function parseNumbering(nd) {
    for (const a of kids(nd, "abstractNum")) {
      const id = wa(a, "abstractNumId"), lv = [];
      for (const l of kids(a, "lvl")) {
        const i = +wa(l, "ilvl");
        const ind = kid(kid(l, "pPr"), "ind");
        lv[i] = {
          fmt: wa(kid(l, "numFmt"), "val") || "decimal",
          text: wa(kid(l, "lvlText"), "val") ?? "",
          start: num(wa(kid(l, "start"), "val"), 1),
          left: ind ? num(wa(ind, "left") ?? wa(ind, "start"), null) : null,
          hang: ind ? num(wa(ind, "hanging"), 0) : 0,
          font: wa(kid(kid(l, "rPr"), "rFonts"), "ascii")
        };
      }
      ctx.abs[id] = { lv, link: wa(kid(a, "numStyleLink"), "val") };
    }
    for (const n of kids(nd, "num")) {
      const id = wa(n, "numId"), over = {};
      for (const o of kids(n, "lvlOverride")) {
        const s = kid(o, "startOverride");
        if (s) over[+wa(o, "ilvl")] = num(wa(s, "val"), 1);
      }
      ctx.nums[id] = { abs: wa(kid(n, "abstractNumId"), "val"), over };
    }
  }
  function lvlOf(numId, ilvl) {
    if (numId === "svb-b") return { fmt: "bullet", text: ["•", "◦", "▪"][ilvl % 3], start: 1, left: 720 * (ilvl + 1), hang: 360 };
    if (numId === "svb-n") return { fmt: ["decimal", "lowerLetter", "lowerRoman"][ilvl % 3], text: "%" + (ilvl + 1) + (ilvl % 3 === 1 ? ")" : "."), start: 1, left: 720 * (ilvl + 1), hang: 360 };
    const n = ctx && ctx.nums[numId]; if (!n) return null;
    const a = ctx.abs[n.abs]; if (!a) return null;
    const l = a.lv[ilvl] || a.lv[0]; if (!l) return null;
    return n.over[ilvl] != null ? merge(l, { start: n.over[ilvl] }) : l;
  }

  // ---------- vẽ các khối ----------
  function renderBlocks(container, out, where) {
    for (const c of container.children) {
      switch (c.localName) {
        case "p": out.appendChild(renderP(c)); break;
        case "tbl": out.appendChild(renderTbl(c)); break;
        case "sdt": renderBlocks(kid(c, "sdtContent") || c, out, where); break;
        case "customXml": renderBlocks(c, out, where); break;
        case "sectPr": case "bookmarkStart": case "bookmarkEnd": case "proofErr": case "permStart": case "permEnd": case "tblPr": case "tcPr": break;
        default: {
          const d = document.createElement("div");
          d.className = "rawb"; d.contentEditable = "false"; d.dataset.raw = addRaw(ser(c));
          d.textContent = "▣ Đối tượng đặc biệt (giữ nguyên khi lưu)";
          out.appendChild(d);
        }
      }
    }
  }
  function emptyP() { const p = document.createElement("p"); p.appendChild(document.createElement("br")); return p; }

  const TW = v => (v / 20) + "pt"; // twips → pt
  function renderP(pEl) {
    const pPr = kid(pEl, "pPr");
    const psId = wa(kid(pPr, "pStyle"), "val") || ctx.defParaStyle;
    const st = styleOf(psId);
    const pp = parsePPr(pPr, merge(ctx.defP, st.p));
    const rbase = merge(ctx.defR, st.r);
    const el = document.createElement("p");
    const explicitPs = wa(kid(pPr, "pStyle"), "val");
    if (explicitPs) el.dataset.ps = explicitPs;
    if (pp.jc && pp.jc !== "left") el.style.textAlign = pp.jc;
    // danh sách
    let lv = null;
    if (pp.numId && pp.numId !== "0") {
      lv = lvlOf(pp.numId, pp.ilvl || 0);
      if (lv) { el.classList.add("li"); el.dataset.num = pp.numId; el.dataset.ilvl = pp.ilvl || 0; }
    }
    const directInd = !!kid(pPr, "ind");
    let indL = pp.indL, hang = pp.hang, first = pp.first;
    if (lv && !directInd) { if (lv.left != null) indL = lv.left; if (lv.hang) { hang = lv.hang; first = 0; } }
    if (indL) el.style.marginLeft = TW(indL);
    if (pp.indR) el.style.marginRight = TW(pp.indR);
    if (hang) { el.style.textIndent = TW(-hang); el.style.setProperty("--hang", TW(hang)); }
    else if (first) el.style.textIndent = TW(first);
    if (pp.before) el.style.marginTop = TW(pp.before);
    if (pp.after) el.style.marginBottom = TW(pp.after);
    if (pp.line) {
      el.dataset.line = pp.line + ":" + pp.lineRule;
      el.style.lineHeight = pp.lineRule === "auto" ? (pp.line / 240 * 1.15).toFixed(3) : TW(pp.line);
    }
    if (pp.bdrB) el.style.borderBottom = "1px solid #000";
    if (pp.bg) el.style.background = pp.bg;
    const sectEl = kid(pPr, "sectPr");
    if (sectEl) el.dataset.sect = addRaw(ser(sectEl));
    // kiểu chữ chung của đoạn = kiểu của đoạn (+ dấu đoạn nếu trống)
    let pbase = rbase;
    const hasText = !!pEl.getElementsByTagNameNS(W_NS, "t").length;
    if (!hasText) pbase = parseRPr(kid(pPr, "rPr"), rbase);
    applyParaRunCss(el, pbase);
    if (pp.pbb) { const pb = pageBreakSpan(); el.appendChild(pb); }
    walkInline(pEl, el, rbase, pbase);
    if (!el.childNodes.length || (el.lastChild && el.lastChild.nodeType === 1 && el.lastChild.classList && el.lastChild.classList.contains("pbr"))) el.appendChild(document.createElement("br"));
    return el;
  }
  function applyParaRunCss(el, p) {
    const b = ctx.baseR;
    if (p.font && p.font !== b.font) el.style.fontFamily = cssFont(p.font);
    if (p.sz && p.sz !== b.sz) el.style.fontSize = p.sz + "pt";
    if (p.b) el.style.fontWeight = "bold";
    if (p.i) el.style.fontStyle = "italic";
    if (p.color) el.style.color = p.color;
    if (p.caps) el.style.textTransform = "uppercase";
  }
  function runCss(p, base) {
    let s = "";
    if (p.font && p.font !== base.font) s += "font-family:" + cssFont(p.font) + ";";
    if (p.sz && p.sz !== base.sz) s += "font-size:" + p.sz + "pt;";
    if (!!p.b !== !!base.b) s += "font-weight:" + (p.b ? "bold" : "normal") + ";";
    if (!!p.i !== !!base.i) s += "font-style:" + (p.i ? "italic" : "normal") + ";";
    const dec = (p.u ? "underline " : "") + (p.s ? "line-through" : "");
    if (dec) s += "text-decoration:" + dec.trim() + ";";
    if ((p.color || "") !== (base.color || "")) s += "color:" + (p.color || "#000000") + ";";
    if (p.bg) s += "background-color:" + p.bg + ";";
    if (p.va) s += "vertical-align:" + p.va + ";font-size:" + ((p.sz || base.sz || 12) * 0.7).toFixed(1) + "pt;";
    if (!!p.caps !== !!base.caps) s += "text-transform:" + (p.caps ? "uppercase" : "none") + ";";
    return s;
  }
  function pageBreakSpan() { const s = document.createElement("span"); s.className = "pbr"; s.contentEditable = "false"; return s; }
  function rawSpan(xml, label, hidden) {
    const s = document.createElement("span");
    s.className = "raw" + (hidden ? " rh" : ""); s.contentEditable = "false"; s.dataset.raw = addRaw(xml);
    if (label && typeof label === "string") s.textContent = label; else if (label) s.appendChild(label);
    return s;
  }

  function walkInline(parent, out, rbase, pbase) {
    for (const c of parent.children) {
      switch (c.localName) {
        case "r": renderRun(c, out, rbase, pbase); break;
        case "hyperlink": case "ins": case "smartTag": case "customXml": case "fldSimple": case "dir": case "bdo": case "moveTo":
          walkInline(c, out, rbase, pbase); break;
        case "sdt": walkInline(kid(c, "sdtContent") || c, out, rbase, pbase); break;
        case "pPr": case "bookmarkStart": case "bookmarkEnd": case "proofErr": case "del": case "moveFrom": case "permStart": case "permEnd":
        case "commentRangeStart": case "commentRangeEnd": case "moveFromRangeStart": case "moveFromRangeEnd": case "moveToRangeStart": case "moveToRangeEnd":
          break;
        case "oMath": case "oMathPara": out.appendChild(rawSpan(ser(c), "∑ công thức")); break;
        default: out.appendChild(rawSpan(ser(c), "▣"));
      }
    }
  }

  const SIMPLE = new Set(["rPr", "t", "tab", "br", "cr", "noBreakHyphen", "softHyphen", "lastRenderedPageBreak", "drawing"]);
  function renderRun(r, out, rbase, pbase) {
    const rPr = kid(r, "rPr");
    const rs = styleOf(wa(kid(rPr, "rStyle"), "val"));
    const p = parseRPr(rPr, merge(rbase, rs.r));
    if (p.hide) { out.appendChild(rawSpan(ser(r), "", true)); return; }
    // run đặc biệt → giữ nguyên
    let special = null;
    for (const c of r.children) {
      if (!SIMPLE.has(c.localName)) { special = c; break; }
      if (c.localName === "drawing" && !kid(c, "inline")) { special = c; break; }
    }
    if (special) {
      const n = special.localName;
      if (n === "fldChar" || n === "instrText" || n === "delText" || n === "commentReference" || n === "annotationRef") { out.appendChild(rawSpan(ser(r), "", true)); return; }
      if (n === "footnoteReference" || n === "endnoteReference") { out.appendChild(rawSpan(ser(r), "[chú thích]")); return; }
      if (n === "sym") { out.appendChild(rawSpan(ser(r), "✱")); return; }
      // hình nổi / khung chữ: hiện ảnh nếu có
      const img = blipImage(r);
      out.appendChild(rawSpan(ser(r), img || "▣"));
      return;
    }
    const css = runCss(p, pbase);
    let buf = "";
    const flush = () => {
      if (!buf) return;
      if (css) { const s = document.createElement("span"); s.setAttribute("style", css); s.textContent = buf; out.appendChild(s); }
      else out.appendChild(document.createTextNode(buf));
      buf = "";
    };
    for (const c of r.children) {
      switch (c.localName) {
        case "t": buf += c.textContent; break;
        case "tab": buf += "\t"; break;
        case "noBreakHyphen": buf += "‑"; break;
        case "softHyphen": break;
        case "br": case "cr": {
          const t = wa(c, "type");
          flush();
          if (t === "page") out.appendChild(pageBreakSpan());
          else out.appendChild(document.createElement("br"));
          break;
        }
        case "drawing": {
          flush();
          const im = inlineImage(c);
          if (im) out.appendChild(im); else out.appendChild(rawSpan(ser(r), "▣"));
          break;
        }
      }
    }
    flush();
  }
  function findBlip(el) {
    const b = el.getElementsByTagNameNS("*", "blip")[0];
    if (!b) return null;
    return b.getAttributeNS(R_NS, "embed") || b.getAttribute("r:embed");
  }
  function relPath(rid) { const r = ctx.rels[rid]; if (!r || r.mode === "External") return null; return resolve(ctx.mainPath.replace(/[^/]*$/, ""), r.target); }
  function mimeOf(path) {
    const e = (path.split(".").pop() || "").toLowerCase();
    return { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", webp: "image/webp", svg: "image/svg+xml", tif: "image/tiff", tiff: "image/tiff", emf: "image/emf", wmf: "image/wmf" }[e] || "application/octet-stream";
  }
  // ảnh nội dòng → <img> (byte được nạp sau, đồng bộ qua hàng đợi)
  function inlineImage(drawing) {
    const inl = kid(drawing, "inline");
    const rid = findBlip(drawing);
    if (!inl || !rid) return null;
    const path = relPath(rid); if (!path || !ctx.zip.file(path)) return null;
    const mime = mimeOf(path);
    if (/emf|wmf|tiff/.test(mime)) return null; // trình duyệt không vẽ được → giữ nguyên dạng gốc
    const ext = kid(inl, "extent");
    const img = document.createElement("img");
    const w = Math.round(num(wa(ext, "cx") ?? ext.getAttribute("cx"), 0) / 9525), h = Math.round(num(ext.getAttribute("cy"), 0) / 9525);
    if (w) img.setAttribute("width", w);
    if (h) img.setAttribute("height", h);
    img.dataset.rid = rid;
    img.alt = "ảnh";
    pendingImgs.push({ img, path, mime, rid });
    return img;
  }
  function blipImage(el) {
    const rid = findBlip(el); if (!rid) return null;
    const path = relPath(rid); if (!path || !ctx.zip.file(path)) return null;
    const mime = mimeOf(path); if (/emf|wmf|tiff/.test(mime)) return null;
    const img = document.createElement("img");
    const ext = el.getElementsByTagNameNS("*", "extent")[0];
    if (ext) { const w = Math.round(num(ext.getAttribute("cx"), 0) / 9525); if (w) img.style.width = Math.min(w, 600) + "px"; }
    img.style.maxWidth = "100%";
    pendingImgs.push({ img, path, mime, rid, plain: true });
    return img;
  }
  let pendingImgs = [];
  async function flushImages() {
    const list = pendingImgs; pendingImgs = [];
    for (const it of list) {
      const bytes = await ctx.zip.file(it.path).async("uint8array");
      it.img.src = regImg(bytes, it.mime, it.plain ? null : it.rid);
    }
  }

  function renderTbl(tbl) {
    const tblPr = kid(tbl, "tblPr");
    const tblStyle = wa(kid(tblPr, "tblStyle"), "val");
    const t = document.createElement("table");
    t.dataset.b = tableBordered(tblPr, tblStyle) ? "1" : "0";
    if (tblStyle) t.dataset.ts = tblStyle;
    const grid = kids(kid(tbl, "tblGrid"), "gridCol").map(g => num(wa(g, "w"), 0));
    const total = grid.reduce((a, b) => a + b, 0);
    if (total > 0) {
      t.dataset.w = total;
      t.style.width = Math.min(100, total / ctx.contentW * 100).toFixed(2) + "%";
      const jc = wa(kid(tblPr, "jc"), "val");
      if (jc === "center") { t.style.marginLeft = "auto"; t.style.marginRight = "auto"; }
      const cg = document.createElement("colgroup");
      for (const g of grid) { const col = document.createElement("col"); col.style.width = (g / total * 100).toFixed(3) + "%"; cg.appendChild(col); }
      t.appendChild(cg);
    }
    const tb = document.createElement("tbody"); t.appendChild(tb);
    const master = [];
    for (const tr of kids(tbl, "tr")) {
      const row = document.createElement("tr");
      const trh = kid(kid(tr, "trPr"), "trHeight");
      if (trh && wa(trh, "val")) { row.dataset.h = wa(trh, "val") + ":" + (wa(trh, "hRule") || "atLeast"); row.style.height = TW(num(wa(trh, "val"), 0)); }
      let gc = num(wa(kid(kid(tr, "trPr"), "gridBefore"), "val"), 0);
      const cells = [];
      for (const c of tr.children) {
        if (c.localName === "tc") cells.push(c);
        else if (c.localName === "sdt") for (const x of kids(kid(c, "sdtContent"), "tc")) cells.push(x);
      }
      for (const tc of cells) {
        const tcPr = kid(tc, "tcPr");
        const span = num(wa(kid(tcPr, "gridSpan"), "val"), 1);
        const vm = kid(tcPr, "vMerge");
        const vmv = vm ? (wa(vm, "val") || "continue") : null;
        if (vmv === "continue" && master[gc]) {
          master[gc].rowSpan = (master[gc].rowSpan || 1) + 1;
          gc += span; continue;
        }
        const td = document.createElement("td");
        if (span > 1) td.colSpan = span;
        const shd = kid(tcPr, "shd"), fill = shd && wa(shd, "fill");
        if (fill && fill !== "auto" && /^[0-9a-f]{6}$/i.test(fill)) td.style.backgroundColor = "#" + fill;
        const va = wa(kid(tcPr, "vAlign"), "val");
        if (va === "center") td.style.verticalAlign = "middle"; else if (va === "bottom") td.style.verticalAlign = "bottom";
        const cb = kid(tcPr, "tcBorders");
        if (cb) {
          const sides = ["top", "left", "bottom", "right"].map(s => kid(cb, s) || kid(cb, s === "left" ? "start" : s === "right" ? "end" : s));
          if (sides.every(s => s)) {
            const vis = sides.map(s => { const v = wa(s, "val"); return v && v !== "none" && v !== "nil"; });
            if (vis.every(v => v)) td.dataset.cb = "1"; else if (vis.every(v => !v)) td.dataset.cb = "0";
          }
        }
        renderBlocks(tc, td, "cell");
        if (!td.childNodes.length) td.appendChild(emptyP());
        row.appendChild(td);
        for (let k = 0; k < span; k++) master[gc + k] = vmv === "restart" ? td : null;
        if (vmv === "restart") master[gc] = td;
        gc += span;
      }
      tb.appendChild(row);
    }
    return t;
  }

  // ------------------------------------------------------------------ đánh số danh sách
  const ROMAN = [[1000, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]];
  function roman(n) { let s = ""; for (const [v, r] of ROMAN) while (n >= v) { s += r; n -= v; } return s; }
  function letter(n) { let s = ""; while (n > 0) { n--; s = String.fromCharCode(97 + n % 26) + s; n = Math.floor(n / 26); } return s; }
  function fmtNum(n, f) {
    switch (f) {
      case "lowerLetter": return letter(n);
      case "upperLetter": return letter(n).toUpperCase();
      case "lowerRoman": return roman(n);
      case "upperRoman": return roman(n).toUpperCase();
      case "decimalZero": return (n < 10 ? "0" : "") + n;
      case "none": return "";
      default: return String(n);
    }
  }
  function bulletChar(t, font) {
    const c = t.charCodeAt(0);
    const map = { 0xF0B7: "•", 0xF0A7: "▪", 0xF0D8: "➢", 0xF0FC: "✓", 0xF076: "❖", 0xF0A8: "□", 0xF06E: "■", 0xF0E0: "➢", 0xF02D: "-", 0xF0D7: "➢", 0xF075: "◆" };
    if (map[c]) return map[c];
    if (c >= 0xF000 && c <= 0xF0FF) return "•";
    if (t === "o" && /courier/i.test(font || "")) return "◦";
    if (t === "§" && /wingdings/i.test(font || "")) return "▪";
    if (t === "Ø" && /wingdings/i.test(font || "")) return "➢";
    if (t === "ü" && /wingdings/i.test(font || "")) return "✓";
    if (t === "·" && /symbol/i.test(font || "")) return "•";
    return t || "•";
  }
  function renumber(root) {
    const cnt = {};
    for (const el of root.querySelectorAll("p.li,div.li,h1.li,h2.li,h3.li")) {
      const id = el.dataset.num, il = +el.dataset.ilvl || 0;
      const lv = lvlOf(id, il);
      if (!lv) { el.dataset.mk = "•"; continue; }
      if (lv.fmt === "bullet") { el.dataset.mk = bulletChar(lv.text, lv.font) + " "; continue; }
      const c = cnt[id] || (cnt[id] = []);
      for (let k = il + 1; k < 9; k++) c[k] = undefined;
      for (let k = 0; k < il; k++) if (c[k] === undefined) { const l2 = lvlOf(id, k); c[k] = l2 ? l2.start : 1; }
      c[il] = c[il] === undefined ? lv.start : c[il] + 1;
      const txt = (lv.text || "").replace(/%(\d)/g, (m, d) => { const k = +d - 1; const l2 = lvlOf(id, k) || lv; return fmtNum(c[k] === undefined ? l2.start : c[k], k === il ? lv.fmt : l2.fmt); });
      el.dataset.mk = txt + " ";
    }
  }

  // ------------------------------------------------------------------ GHI .docx
  let W; // trạng thái một lần ghi
  function fontName(ff) {
    const f = (ff || "").split(",")[0].trim().replace(/^["']|["']$/g, "");
    if (!f || f === "serif" || f === "Times") return "Times New Roman";
    if (f === "sans-serif" || f === "system-ui" || f === "-apple-system") return "Arial";
    if (f === "monospace") return "Courier New";
    return f;
  }
  function hex(c) {
    const m = (c || "").match(/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?/);
    if (!m) return null;
    if (m[4] !== undefined && +m[4] === 0) return null;
    return [m[1], m[2], m[3]].map(x => (+x).toString(16).padStart(2, "0")).join("").toUpperCase();
  }
  function cs(el) { let c = W.cs.get(el); if (!c) { c = getComputedStyle(el); W.cs.set(el, c); } return c; }
  function runProps(el, block) {
    const c = cs(el);
    const p = {
      font: fontName(c.fontFamily),
      sz: Math.round(parseFloat(c.fontSize) * 0.75 * 2) / 2,
      b: (parseInt(c.fontWeight, 10) || 400) >= 600,
      i: c.fontStyle === "italic" || c.fontStyle === "oblique",
      color: hex(c.color), u: false, s: false, bg: null, va: null, caps: c.textTransform === "uppercase"
    };
    for (let e = el; e && e !== W.root; e = e.parentElement) {
      const ec = cs(e);
      const d = ec.textDecorationLine || ec.textDecoration || "";
      if (d.includes("underline")) p.u = true;
      if (d.includes("line-through")) p.s = true;
      if (e === block) break;
      if (!p.bg) { const b = hex(ec.backgroundColor); if (b) p.bg = b; }
      if (!p.va && (ec.verticalAlign === "super" || ec.verticalAlign === "sub")) p.va = ec.verticalAlign;
    }
    if (p.va) { // chữ nhỏ do chỉ số trên/dưới → trả về cỡ của chữ thường
      const par = el.closest("sup,sub,[style*='vertical-align']");
      if (par && par.parentElement) p.sz = Math.round(parseFloat(cs(par.parentElement).fontSize) * 0.75 * 2) / 2;
    }
    if (p.color === "000000") p.color = null;
    return p;
  }
  function rPrXml(p) {
    let x = "<w:rPr>";
    const f = esc(p.font);
    x += `<w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}" w:eastAsia="${f}"/>`;
    x += p.b ? "<w:b/><w:bCs/>" : '<w:b w:val="0"/><w:bCs w:val="0"/>';
    x += p.i ? "<w:i/><w:iCs/>" : '<w:i w:val="0"/><w:iCs w:val="0"/>';
    if (p.caps) x += "<w:caps/>";
    if (p.s) x += "<w:strike/>";
    x += `<w:color w:val="${p.color || "000000"}"/>`;
    const sz = Math.max(2, Math.round(p.sz * 2));
    x += `<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>`;
    x += p.u ? '<w:u w:val="single"/>' : '<w:u w:val="none"/>';
    if (p.bg) x += `<w:shd w:val="clear" w:color="auto" w:fill="${p.bg}"/>`;
    if (p.va) x += `<w:vertAlign w:val="${p.va === "super" ? "superscript" : "subscript"}"/>`;
    return x + "</w:rPr>";
  }
  function textRuns(text, p) {
    text = text.replace(/\u00A0/g, " ").replace(/[\u200B\uFEFF\uFFFC\uFFFE\uFFFF]/g, "").replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "").replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(^|[^\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "$1");
    if (!text) return "";
    let x = "<w:r>" + rPrXml(p);
    const parts = text.split(/(\t|\n)/);
    for (const s of parts) {
      if (s === "\t") x += "<w:tab/>";
      else if (s === "\n") x += "<w:br/>";
      else if (s) x += `<w:t xml:space="preserve">${esc(s)}</w:t>`;
    }
    return x + "</w:r>";
  }
  const key = p => JSON.stringify(p);

  // gom phần nội dòng của một đoạn thành các run
  function inlineXml(nodes, block) {
    let out = "", curKey = null, curP = null, buf = "";
    const flush = () => { if (buf) out += textRuns(buf, curP); buf = ""; curKey = null; };
    const visit = node => {
      if (node.nodeType === 3) {
        if (!node.data) return;
        const el = node.parentElement;
        if (el && el.classList.contains("raw")) return;
        const p = runProps(el, block), k = key(p);
        if (k !== curKey) { flush(); curKey = k; curP = p; }
        buf += node.data;
        return;
      }
      if (node.nodeType !== 1) return;
      const tag = node.tagName;
      if (node.dataset && node.dataset.raw) { flush(); const x = ctx.raws.get(node.dataset.raw); if (x) out += x; return; }
      if (node.classList.contains("pbr")) { flush(); out += '<w:r><w:br w:type="page"/></w:r>'; return; }
      if (tag === "BR") {
        // <br> cuối đoạn chỉ để giữ chiều cao
        if (isTrailingBr(node, block)) return;
        flush(); out += "<w:r>" + rPrXml(runProps(node.parentElement, block)) + "<w:br/></w:r>"; return;
      }
      if (tag === "IMG") { flush(); out += imgXml(node); return; }
      if (cs(node).display === "none") return;
      for (const c of node.childNodes) visit(c);
    };
    for (const n of nodes) visit(n);
    flush();
    return out;
  }
  function isTrailingBr(br, block) {
    let n = br;
    while (n && n !== block) { if (n.nextSibling && !(n.nextSibling.nodeType === 3 && !n.nextSibling.data)) return false; n = n.parentNode; }
    return true;
  }

  // ảnh
  async function imgBytes(img) {
    const src = img.getAttribute("src") || "";
    const reg = ctx.imgs.get(src);
    if (reg) return reg;
    if (src.startsWith("data:")) {
      const m = src.match(/^data:([^;,]+)(;base64)?,(.*)$/);
      if (!m) return null;
      const bin = m[2] ? atob(m[3]) : decodeURIComponent(m[3]);
      const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
      return { bytes: u, mime: m[1] };
    }
    if (src.startsWith("blob:")) { try { const b = await (await fetch(src)).arrayBuffer(); return { bytes: new Uint8Array(b), mime: "image/png" }; } catch (e) { return null; } }
    return null;
  }
  function imgXml(img) {
    const info = W.imgInfo.get(img); if (!info) return "";
    let w = parseFloat(img.getAttribute("width")) || img.naturalWidth || 300;
    let h = parseFloat(img.getAttribute("height")) || (img.naturalHeight ? img.naturalHeight * w / (img.naturalWidth || w) : w * 0.75);
    const maxW = W.contentW / 15; // twips → px
    if (w > maxW) { h = h * maxW / w; w = maxW; }
    const cx = Math.round(w * 9525), cy = Math.round(h * 9525), id = ++W.docPr;
    return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="Ảnh ${id}"/>` +
      `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
      `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="anh${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
      `<pic:blipFill><a:blip r:embed="${info.rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
      `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  }

  const BLOCKS = /^(P|DIV|H[1-6]|LI|BLOCKQUOTE|PRE|UL|OL|TABLE|HR|SECTION|ARTICLE|HEADER|FOOTER|FIGURE)$/;
  function hasBlockKid(el) { for (const c of el.children) if (BLOCKS.test(c.tagName) && !c.classList.contains("raw")) return true; return false; }

  // các khối trong một vùng chứa → XML
  function blocksXml(container, listCtx) {
    let out = "", inl = [];
    const flushInl = () => {
      if (inl.some(n => n.nodeType === 1 || (n.data && n.data.trim()))) out += paraXml(container, inl, null, true);
      inl = [];
    };
    for (const c of container.childNodes) {
      if (c.nodeType === 1 && c.classList.contains("rawb")) { flushInl(); out += ctx.raws.get(c.dataset.raw) || ""; continue; }
      if (c.nodeType === 1 && BLOCKS.test(c.tagName)) {
        flushInl();
        const t = c.tagName;
        if (t === "TABLE") out += tableXml(c);
        else if (t === "UL" || t === "OL") out += listXml(c, listCtx ? listCtx.level + 1 : 0);
        else if (t === "HR") out += '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="000000"/></w:pBdr></w:pPr></w:p>';
        else if (t === "LI") out += paraXml(c, null, { type: "svb-b", level: 0 });
        else if (hasBlockKid(c)) out += blocksXml(c, listCtx);
        else out += paraXml(c, null, null);
      } else inl.push(c);
    }
    flushInl();
    return out;
  }
  function listXml(list, level) {
    let out = "";
    const type = list.tagName === "OL" ? "svb-n" : "svb-b";
    for (const li of list.children) {
      if (li.tagName === "UL" || li.tagName === "OL") { out += listXml(li, level + 1); continue; }
      if (li.tagName !== "LI") { out += blocksXml(li); continue; }
      const own = [], sub = [];
      for (const c of li.childNodes) (c.nodeType === 1 && (c.tagName === "UL" || c.tagName === "OL" || c.tagName === "TABLE") ? sub : own).push(c);
      if (own.length && own.every(n => n.nodeType === 1 && BLOCKS.test(n.tagName))) {
        let first = true;
        for (const b of own) { out += first ? paraXml(b, null, { type, level }) : blocksXml(b); first = false; }
      } else out += paraXml(li, own, { type, level });
      for (const s of sub) out += s.tagName === "TABLE" ? tableXml(s) : listXml(s, level + 1);
    }
    return out;
  }
  const HEAD = { H1: "Heading1", H2: "Heading2", H3: "Heading3", H4: "Heading4", H5: "Heading5", H6: "Heading6" };
  function paraXml(block, nodes, list, isContainerInline) {
    const c = cs(block);
    let ppr = "";
    const ps = block.dataset && block.dataset.ps || (!isContainerInline && HEAD[block.tagName]);
    if (ps && (ctx.styles[ps] || HEAD[block.tagName])) ppr += `<w:pStyle w:val="${esc(ps)}"/>`;
    // đánh số
    let numId = null, ilvl = 0;
    if (!isContainerInline && block.classList && block.classList.contains("li") && block.dataset.num) { numId = block.dataset.num; ilvl = +block.dataset.ilvl || 0; }
    else if (list) { numId = list.type; ilvl = Math.min(8, list.level); }
    if (numId) {
      if (numId === "svb-b") { W.usedB = true; numId = "9101"; } else if (numId === "svb-n") { W.usedN = true; numId = "9102"; }
      ppr += `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${esc(numId)}"/></w:numPr>`;
    }
    if (!isContainerInline) {
      const bb = c.borderBottomStyle;
      if (bb && bb !== "none" && parseFloat(c.borderBottomWidth) > 0) ppr += '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="' + (hex(c.borderBottomColor) || "000000") + '"/></w:pBdr>';
      const bg = hex(c.backgroundColor);
      if (bg && block.tagName !== "TD") ppr += `<w:shd w:val="clear" w:color="auto" w:fill="${bg}"/>`;
    }
    // giãn dòng, cách đoạn
    const tw = px => Math.round(parseFloat(px) * 15) || 0;
    let sp = "";
    if (!isContainerInline) sp += ` w:before="${tw(c.marginTop)}" w:after="${tw(c.marginBottom)}"`;
    const dl = block.dataset && block.dataset.line;
    if (dl && !isContainerInline) { const [v, r] = dl.split(":"); sp += ` w:line="${v}" w:lineRule="${r || "auto"}"`; }
    else if (!isContainerInline && block.style && block.style.lineHeight) {
      const lh = block.style.lineHeight;
      if (/^[\d.]+$/.test(lh)) sp += ` w:line="${Math.round(parseFloat(lh) / 1.15 * 240)}" w:lineRule="auto"`;
      else if (/pt|px/.test(lh)) sp += ` w:line="${Math.round(parseFloat(c.lineHeight) * 15)}" w:lineRule="atLeast"`;
    } else sp += ' w:line="240" w:lineRule="auto"';
    ppr += "<w:spacing" + sp + "/>";
    if (!isContainerInline) {
      let L = tw(c.marginLeft), R = tw(c.marginRight), ti = tw(c.textIndent);
      if (list && !block.classList.contains("li")) { L = 720 * (ilvl + 1); ti = -360; }
      let ind = ` w:left="${L}" w:right="${R}"`;
      ind += ti < 0 ? ` w:hanging="${-ti}"` : ` w:firstLine="${ti}"`;
      ppr += "<w:ind" + ind + "/>";
      const ta = c.textAlign;
      const jc = ta === "center" ? "center" : ta === "right" || ta === "end" ? "right" : ta === "justify" ? "both" : "left";
      ppr += `<w:jc w:val="${jc}"/>`;
    }
    // dấu đoạn mang cỡ chữ của đoạn (giữ chiều cao dòng trống)
    ppr += rPrXml(runProps(block, block));
    if (block.dataset && block.dataset.sect) ppr += ctx.raws.get(block.dataset.sect) || "";
    const body = inlineXml(nodes || Array.from(block.childNodes), block);
    return "<w:p><w:pPr>" + ppr + "</w:pPr>" + body + "</w:p>";
  }

  function tableXml(t) {
    const rows = Array.from(t.rows);
    if (!rows.length) return "";
    // lưới chiếm chỗ
    const occ = [];
    let nCols = 0;
    rows.forEach((tr, r) => {
      occ[r] = occ[r] || [];
      let c = 0;
      for (const td of tr.cells) {
        while (occ[r][c]) c++;
        const cs_ = Math.max(1, td.colSpan || 1), rs = Math.max(1, td.rowSpan || 1);
        for (let i = 0; i < rs && r + i < rows.length; i++) {
          occ[r + i] = occ[r + i] || [];
          for (let j = 0; j < cs_; j++) occ[r + i][c + j] = { td, r0: r, c0: c, cs: cs_, rs };
        }
        c += cs_;
        nCols = Math.max(nCols, c);
      }
      nCols = Math.max(nCols, occ[r].length);
    });
    // độ rộng cột
    const cols = Array.from(t.querySelectorAll(":scope > colgroup > col"));
    const pct = parseFloat(t.style.width) || 100;
    let tblW = t.dataset.w && cols.length === nCols ? +t.dataset.w : Math.round(W.contentW * Math.min(100, pct) / 100);
    let widths;
    if (cols.length === nCols) {
      widths = cols.map(c => Math.round(tblW * (parseFloat(c.style.width) || (100 / nCols)) / 100));
    } else {
      // đo từ hàng đầu tiên hiển thị
      const total = t.getBoundingClientRect().width || 1;
      widths = new Array(nCols).fill(Math.round(tblW / nCols));
      const r0 = occ[0] || [];
      let ok = true;
      for (let c = 0; c < nCols; c++) { const o = r0[c]; if (!o || o.cs !== 1) { ok = false; break; } }
      if (ok) widths = r0.map(o => Math.max(300, Math.round(o.td.getBoundingClientRect().width / total * tblW)));
    }
    tblW = widths.reduce((a, b) => a + b, 0);
    let bordered = t.dataset.b === "1";
    if (t.dataset.b === undefined) { const td0 = t.querySelector("td,th"); bordered = !!td0 && cs(td0).borderTopStyle !== "none" && parseFloat(cs(td0).borderTopWidth) > 0; }
    const bv = bordered ? 'w:val="single" w:sz="4" w:space="0" w:color="000000"' : 'w:val="none" w:sz="0" w:space="0" w:color="auto"';
    let x = "<w:tbl><w:tblPr>";
    x += `<w:tblW w:w="${tblW}" w:type="dxa"/>`;
    if (t.style.marginLeft === "auto") x += '<w:jc w:val="center"/>';
    x += `<w:tblBorders><w:top ${bv}/><w:left ${bv}/><w:bottom ${bv}/><w:right ${bv}/><w:insideH ${bv}/><w:insideV ${bv}/></w:tblBorders>`;
    x += '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="85" w:type="dxa"/><w:right w:w="85" w:type="dxa"/></w:tblCellMar>';
    x += '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>';
    for (const w of widths) x += `<w:gridCol w:w="${w}"/>`;
    x += "</w:tblGrid>";
    rows.forEach((tr, r) => {
      x += "<w:tr>";
      if (tr.dataset.h) { const [v, rule] = tr.dataset.h.split(":"); x += `<w:trPr><w:trHeight w:val="${v}" w:hRule="${rule || "atLeast"}"/></w:trPr>`; }
      for (let c = 0; c < nCols;) {
        const o = occ[r][c];
        if (!o) { x += `<w:tc><w:tcPr><w:tcW w:w="${widths[c]}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`; c++; continue; }
        const w = widths.slice(c, c + o.cs).reduce((a, b) => a + b, 0);
        let pr = `<w:tcW w:w="${w}" w:type="dxa"/>`;
        if (o.cs > 1) pr += `<w:gridSpan w:val="${o.cs}"/>`;
        const start = o.r0 === r;
        if (o.rs > 1) pr += start ? '<w:vMerge w:val="restart"/>' : "<w:vMerge/>";
        if (o.td.dataset.cb) {
          const v = o.td.dataset.cb === "1" ? 'w:val="single" w:sz="4" w:space="0" w:color="000000"' : 'w:val="nil"';
          pr += `<w:tcBorders><w:top ${v}/><w:left ${v}/><w:bottom ${v}/><w:right ${v}/></w:tcBorders>`;
        }
        const bg = hex(cs(o.td).backgroundColor);
        if (bg) pr += `<w:shd w:val="clear" w:color="auto" w:fill="${bg}"/>`;
        const va = cs(o.td).verticalAlign;
        if (va === "middle") pr += '<w:vAlign w:val="center"/>'; else if (va === "bottom") pr += '<w:vAlign w:val="bottom"/>';
        let inner = start ? blocksXml(o.td) : "";
        if (!inner || !/<\/w:p>$|<w:p\/>$/.test(inner)) inner += "<w:p/>";
        x += `<w:tc><w:tcPr>${pr}</w:tcPr>${inner}</w:tc>`;
        c += o.cs;
      }
      x += "</w:tr>";
    });
    return x + "</w:tbl>";
  }

  const NUMBERING_DEFS =
    '<w:abstractNum w:abstractNumId="9101"><w:multiLevelType w:val="hybridMultilevel"/>' +
    [0, 1, 2, 3, 4, 5, 6, 7, 8].map(i => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${["•", "◦", "▪"][i % 3]}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:hint="default"/></w:rPr></w:lvl>`).join("") +
    '</w:abstractNum><w:abstractNum w:abstractNumId="9102"><w:multiLevelType w:val="hybridMultilevel"/>' +
    [0, 1, 2, 3, 4, 5, 6, 7, 8].map(i => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${["decimal", "lowerLetter", "lowerRoman"][i % 3]}"/><w:lvlText w:val="%${i + 1}${i % 3 === 1 ? ")" : "."}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>`).join("") +
    "</w:abstractNum>";
  const NUMS = '<w:num w:numId="9101"><w:abstractNumId w:val="9101"/></w:num><w:num w:numId="9102"><w:abstractNumId w:val="9102"/></w:num>';

  async function save(root) {
    if (!ctx || !ctx.zip) await createBlank();
    cleanMarks(root);
    W = { cs: new Map(), root, docPr: 9000, usedB: false, usedN: false, imgInfo: new Map(), contentW: ctx.contentW };
    const zip = ctx.zip;
    // xóa ảnh mới của lần lưu trước
    zip.forEach(p => { if (/\/media\/svb_img\d+\./.test(p)) zip.remove(p); });
    // ảnh: tái sử dụng rid cũ, ảnh mới thêm vào media/
    let relsAdd = "", imgN = 0;
    const exts = new Set();
    for (const img of root.querySelectorAll("img")) {
      if (img.closest(".raw")) continue;
      const info = await imgBytes(img);
      if (!info) continue;
      if (info.rid && ctx.rels[info.rid]) { W.imgInfo.set(img, { rid: info.rid }); continue; }
      let ext = ({ "image/png": "png", "image/jpeg": "jpeg", "image/jpg": "jpeg", "image/gif": "gif", "image/bmp": "bmp" })[info.mime];
      let bytes = info.bytes;
      if (!ext) { const png = await toPng(img); if (!png) continue; bytes = png; ext = "png"; } // webp, svg, heic… → png
      imgN++;
      const rid = "rIdSvbImg" + imgN, dir = ctx.mainPath.replace(/[^/]*$/, "");
      zip.file(dir + "media/svb_img" + imgN + "." + ext, bytes);
      relsAdd += `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/svb_img${imgN}.${ext}"/>`;
      exts.add(ext);
      W.imgInfo.set(img, { rid });
    }
    // thân văn bản
    let body = blocksXml(root, null);
    if (!body || /<\/w:tbl>$/.test(body)) body += "<w:p/>";
    body += ctx.bodySect || '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
    let docXml = ctx.docXml;
    const m = docXml.match(/<w:body(\s[^>]*)?>/);
    const end = docXml.lastIndexOf("</w:body>");
    if (!m || end < 0) throw new Error("Không ghi được nội dung");
    docXml = docXml.slice(0, m.index + m[0].length) + body + docXml.slice(end);
    // bảo đảm khai báo namespace cần dùng
    docXml = docXml.replace(/<w:document\b([^>]*)>/, (all, attrs) => {
      let a = attrs;
      if (!/xmlns:r=/.test(a)) a += ' xmlns:r="' + R_NS + '"';
      if (!/xmlns:wp=/.test(a)) a += ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';
      return "<w:document" + a + ">";
    });
    zip.file(ctx.mainPath, docXml);
    // đánh số
    let rels = ctx.relsXml;
    let ct = ctx.ctXml;
    if (W.usedB || W.usedN) {
      if (ctx.numXml) {
        let nx = ctx.numXml;
        if (!/w:abstractNumId="9101"/.test(nx)) {
          const firstNum = nx.search(/<w:num[\s>]/);
          if (firstNum >= 0) nx = nx.slice(0, firstNum) + NUMBERING_DEFS + nx.slice(firstNum);
          else nx = nx.replace("</w:numbering>", NUMBERING_DEFS + "</w:numbering>");
          nx = nx.replace("</w:numbering>", NUMS + "</w:numbering>");
        }
        zip.file(ctx.numPath, nx);
      } else {
        const dir = ctx.mainPath.replace(/[^/]*$/, "");
        zip.file(dir + "numbering.xml", XML_HEAD + `<w:numbering xmlns:w="${W_NS}">` + NUMBERING_DEFS + NUMS + "</w:numbering>");
        relsAdd += '<Relationship Id="rIdSvbNum" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>';
        if (!/numbering\.xml/.test(ct)) ct = ct.replace("</Types>", `<Override PartName="/${dir}numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>`);
      }
    }
    if (relsAdd) rels = rels.replace("</Relationships>", relsAdd + "</Relationships>");
    zip.file(ctx.relsPath, rels);
    const MIME = { png: "image/png", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp" };
    for (const e of exts) if (!new RegExp('Extension="' + e + '"', "i").test(ct)) ct = ct.replace("</Types>", `<Default Extension="${e}" ContentType="${MIME[e]}"/></Types>`);
    zip.file("[Content_Types].xml", ct);
    return await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 }, mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
  }
  async function toPng(img) {
    try {
      const c = document.createElement("canvas"); c.width = img.naturalWidth; c.height = img.naturalHeight;
      c.getContext("2d").drawImage(img, 0, 0);
      const b = await new Promise(r => c.toBlob(r, "image/png"));
      return new Uint8Array(await b.arrayBuffer());
    } catch (e) { return null; }
  }
  function cleanMarks(root) {
    root.querySelectorAll("mark.fh").forEach(m => { m.replaceWith(...m.childNodes); });
    root.normalize();
  }

  // ------------------------------------------------------------------ tài liệu trống
  const BLANK = {
    "[Content_Types].xml": XML_HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>',
    "_rels/.rels": XML_HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
    "word/_rels/document.xml.rels": XML_HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>',
    "word/settings.xml": XML_HEAD + `<w:settings xmlns:w="${W_NS}"><w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`,
    "word/styles.xml": XML_HEAD + `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman" w:eastAsia="Times New Roman"/><w:sz w:val="28"/><w:szCs w:val="28"/><w:lang w:val="vi-VN" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>` +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
      '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>' +
      '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="200" w:after="100"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="30"/></w:rPr></w:style>' +
      '<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="160" w:after="80"/><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/><w:i/></w:rPr></w:style>' +
      '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>' +
      "</w:styles>",
    "word/document.xml": XML_HEAD + `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><w:body><w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:space="720"/><w:docGrid w:linePitch="360"/></w:sectPr></w:body></w:document>`
  };
  async function blankBytes() {
    const z = new JSZip();
    for (const k in BLANK) z.file(k, BLANK[k]);
    return await z.generateAsync({ type: "uint8array" });
  }
  async function createBlank(root) {
    const bytes = await blankBytes();
    if (root) return await load(bytes, root);
    // chỉ tạo khung để lưu (giữ nội dung hiện có trên màn hình)
    const keepRaws = ctx ? ctx.raws : null, keepImgs = ctx ? ctx.imgs : null;
    const tmp = document.createElement("div");
    await load(bytes, tmp);
    if (keepRaws) ctx.raws = keepRaws;
    if (keepImgs) for (const [k, v] of keepImgs) ctx.imgs.set(k, { bytes: v.bytes, mime: v.mime, rid: null });
  }

  // ------------------------------------------------------------------ mở chữ thường / .doc
  function loadPlainText(text, root) {
    return createBlank(root).then(() => {
      root.innerHTML = "";
      const frag = document.createDocumentFragment();
      const lines = text.replace(/\r\n?/g, "\n").split("\n");
      for (const l of lines) {
        const p = document.createElement("p");
        if (l) p.textContent = l; else p.appendChild(document.createElement("br"));
        frag.appendChild(p);
      }
      root.appendChild(frag);
    });
  }

  // đọc chữ từ file Word 97-2003 (.doc)
  function docText(u8) {
    const cfb = XLSX.CFB.read(u8, { type: "array" });
    const wdE = XLSX.CFB.find(cfb, "WordDocument");
    if (!wdE) throw new Error("Không phải file Word .doc");
    const wd = toU8(wdE.content);
    const dv = new DataView(wd.buffer, wd.byteOffset, wd.byteLength);
    if (dv.getUint16(0, true) !== 0xA5EC) throw new Error("File .doc không hợp lệ");
    const flags = dv.getUint16(0x0A, true);
    if (flags & 0x0100) throw new Error("File .doc có đặt mật khẩu");
    const tblName = (flags & 0x0200) ? "1Table" : "0Table";
    const tE = XLSX.CFB.find(cfb, tblName);
    if (!tE) throw new Error("File .doc thiếu bảng dữ liệu");
    const tb = toU8(tE.content);
    const tdv = new DataView(tb.buffer, tb.byteOffset, tb.byteLength);
    const ccpText = dv.getInt32(0x4C, true);
    const fcClx = dv.getUint32(0x1A2, true), lcbClx = dv.getUint32(0x1A6, true);
    let pos = fcClx;
    const endClx = fcClx + lcbClx;
    while (pos < endClx && tb[pos] === 0x01) { pos += 3 + tdv.getInt16(pos + 1, true); }
    if (tb[pos] !== 0x02) throw new Error("Không đọc được cấu trúc .doc");
    const lcb = tdv.getUint32(pos + 1, true); pos += 5;
    const n = Math.floor((lcb - 4) / 12);
    const cps = []; for (let i = 0; i <= n; i++) cps.push(tdv.getUint32(pos + i * 4, true));
    const pcdBase = pos + (n + 1) * 4;
    const dec1252 = new TextDecoder("windows-1252"), dec16 = new TextDecoder("utf-16le");
    let text = "";
    for (let i = 0; i < n; i++) {
      const cpS = cps[i], cpE = Math.min(cps[i + 1], ccpText);
      if (cpS >= ccpText) break;
      const len = cpE - cpS;
      let fc = tdv.getUint32(pcdBase + i * 8 + 2, true);
      const comp = (fc & 0x40000000) !== 0;
      if (comp) { fc = (fc & ~0x40000000) >>> 1; text += dec1252.decode(wd.subarray(fc, fc + len)); }
      else text += dec16.decode(wd.subarray(fc, fc + len * 2));
    }
    // ký tự điều khiển: trường, ô bảng, ngắt…
    text = text.replace(/\x07\x07/g, "\x07\r");
    let out = "", depth = 0, inCode = [];
    for (const ch of text) {
      if (ch === "\x13") { depth++; inCode.push(true); continue; }
      if (ch === "\x14") { if (inCode.length) inCode[inCode.length - 1] = false; continue; }
      if (ch === "\x15") { depth = Math.max(0, depth - 1); inCode.pop(); continue; }
      if (inCode.length && inCode[inCode.length - 1]) continue;
      if (ch === "\r") out += "\n";
      else if (ch === "\x07") out += "\t";
      else if (ch === "\x0B") out += "\n";
      else if (ch === "\x0C") out += "\n";
      else if (ch === "\x1E") out += "-";
      else if (ch === "\x1F" || ch === "\x01" || ch === "\x08" || ch === "\x02" || ch === "\x05") continue;
      else out += ch;
    }
    return out.replace(/\t\t\n/g, "\n").replace(/\t\n/g, "\n");
  }
  function toU8(c) { return c instanceof Uint8Array ? c : new Uint8Array(c); }

  // ------------------------------------------------------------------ xuất chữ thường / html
  function plainText(root) {
    const out = [];
    (function walk(el) {
      for (const c of el.childNodes) {
        if (c.nodeType === 3) { out.push(c.data); continue; }
        if (c.nodeType !== 1 || c.classList.contains("raw") || c.classList.contains("rawb")) continue;
        if (c.tagName === "BR") { out.push("\n"); continue; }
        if (c.tagName === "TD" || c.tagName === "TH") { walk(c); out.push("\t"); continue; }
        const blk = /^(P|DIV|H\d|LI|TR|TABLE|UL|OL)$/.test(c.tagName);
        if (blk && c.classList.contains("li") && c.dataset.mk) out.push(c.dataset.mk.trim() + " ");
        walk(c);
        if (blk) out.push("\n");
      }
    })(root);
    return out.join("").replace(/\t\n/g, "\n").replace(/\n{3,}/g, "\n\n").replace(/\n+$/, "") + "\n";
  }
  async function htmlExport(root, title) {
    const clone = root.cloneNode(true);
    for (const img of clone.querySelectorAll("img")) {
      const info = ctx && ctx.imgs.get(img.getAttribute("src"));
      if (info) { let b = ""; const u = info.bytes; for (let i = 0; i < u.length; i += 0x8000) b += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); img.src = "data:" + info.mime + ";base64," + btoa(b); }
    }
    clone.querySelectorAll(".raw,.rawb").forEach(e => e.remove());
    return `<!DOCTYPE html><html lang="vi"><head><meta charset="utf-8"><title>${esc(title)}</title><style>body{max-width:800px;margin:20px auto;padding:0 16px;font-family:${root.style.fontFamily || "Times New Roman"};font-size:${root.style.fontSize || "14pt"};white-space:pre-wrap}p{margin:0}table{border-collapse:collapse;width:100%}td{border:1px solid #000;padding:2px 5px;vertical-align:top}table[data-b="0"] td{border:0}.li::before{content:attr(data-mk)}</style></head><body>${clone.innerHTML}</body></html>`;
  }

  window.Word = {
    load: async (bytes, root) => { pendingImgs = []; const r = await load(bytes, root); await flushImages(); return r; },
    save, createBlank: root => createBlank(root).then(flushImages), loadPlainText, docText, plainText, htmlExport,
    renumber, lvlOf, regImg: (b, m) => { if (!ctx) ctx = newCtx(); return regImg(b, m); },
    ctx: () => ctx
  };
})();
