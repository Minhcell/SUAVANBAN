/* Sửa Văn Bản – điều khiển giao diện, mở/lưu file trên Android / iOS / trình duyệt. */
(function () {
  "use strict";
  const $ = id => document.getElementById(id);
  const doc = $("doc");
  const AND = window.Android || null;
  const IOS = !!(window.webkit && window.webkit.messageHandlers && window.webkit.messageHandlers.svb);
  const MIME = {
    docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    csv: "text/csv", txt: "text/plain", html: "text/html"
  };
  let cur = null;          // file đang mở {kind, name, fmt, uri, needSaveAs}
  let dirty = false;
  let wZoom = 1;

  // ================================================================ tiện ích
  function toast(msg, ms) {
    const t = $("toast"); t.textContent = msg; t.classList.add("show");
    clearTimeout(toast.t); toast.t = setTimeout(() => t.classList.remove("show"), ms || 2200);
  }
  function busy(on, text) { $("loading").classList.toggle("hidden", !on); if (text) $("loadingText").textContent = text; }
  const tick = () => new Promise(r => setTimeout(r, 30));
  function u8ToB64(u8) { let s = ""; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(s); }
  function b64ToU8(b) { const s = atob(b); const u = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i); return u; }
  const enc = s => new TextEncoder().encode(s);
  const extOf = n => ((n || "").match(/\.([a-z0-9]+)$/i) || [, ""])[1].toLowerCase();
  const baseName = n => (n || "taiLieu").replace(/\.[a-z0-9]+$/i, "");

  // hộp thoại
  function dialog(title, body, buttons, input) {
    return new Promise(res => {
      $("dlgTitle").textContent = title;
      const b = $("dlgBody"); b.innerHTML = "";
      if (body) { const d = document.createElement("div"); d.textContent = body; b.appendChild(d); }
      let inp = null;
      if (input) {
        inp = document.createElement(input.multi ? "textarea" : "input");
        if (!input.multi) inp.type = input.type || "text";
        inp.value = input.value || ""; inp.placeholder = input.placeholder || "";
        b.appendChild(inp);
        if (input.extra) for (const x of input.extra) b.appendChild(x);
      }
      const bt = $("dlgBtns"); bt.innerHTML = "";
      buttons.forEach((x, i) => {
        const e = document.createElement("button"); e.textContent = x.t; if (x.primary) e.className = "primary";
        e.onclick = () => { $("dlg").classList.remove("show"); res(inp ? (x.v ? inp.value : null) : x.v); };
        bt.appendChild(e);
      });
      $("dlg").classList.add("show");
      if (inp) setTimeout(() => { inp.focus(); inp.select && inp.select(); }, 60);
    });
  }
  const confirmDlg = (t, b, yes) => dialog(t, b, [{ t: "Hủy", v: false }, { t: yes || "Đồng ý", v: true, primary: true }]);
  const promptDlg = (t, b, val, ph) => dialog(t, b, [{ t: "Hủy", v: false }, { t: "OK", v: true, primary: true }], { value: val, placeholder: ph });

  function setDirty(d) { dirty = d; $("dirty").classList.toggle("hidden", !d); }
  function banner(html, actions) {
    const b = $("banner");
    if (!html) { b.classList.add("hidden"); return; }
    b.innerHTML = ""; const s = document.createElement("span"); s.style.flex = "1"; s.textContent = html; b.appendChild(s);
    (actions || []).forEach(a => { const x = document.createElement("button"); x.textContent = a.t; x.onclick = () => { a.f(); }; b.appendChild(x); });
    const c = document.createElement("button"); c.className = "x"; c.textContent = "✕"; c.onclick = () => b.classList.add("hidden"); b.appendChild(c);
    b.classList.remove("hidden");
  }

  // ================================================================ màn hình
  function show(id) { document.querySelectorAll(".screen").forEach(s => s.classList.toggle("show", s.id === id)); }
  function setMode(kind) {
    const w = kind === "word";
    $("wTools").classList.toggle("show", w);
    $("wRib").classList.toggle("show", w);
    $("xRib").classList.toggle("show", !w);
    $("wWrap").classList.toggle("show", w);
    $("xTools").classList.toggle("show", !w);
    $("xBar").classList.toggle("show", !w);
    $("xWrap").classList.toggle("show", !w);
    $("xSheets").classList.toggle("show", !w);
    document.querySelector(".topbar").classList.toggle("xl", !w);
    $("fname").textContent = cur.name;
    banner(null);
    show("editor");
  }
  function goHome() {
    show("home"); cur = null; setDirty(false); loadRecent();
    doc.innerHTML = ""; hist.stack = []; hist.idx = -1;
    ["hdrBox", "ftrBox"].forEach(id => { $(id).classList.add("hidden"); $(id).querySelectorAll("[contenteditable]").forEach(x => x.remove()); });
    track = false;
    document.querySelectorAll("#printArea,#printCss").forEach(x => x.remove());
  }

  // ================================================================ MỞ FILE
  function pickFile() {
    if (AND) { AND.openFile(); return; }
    $("filePick").value = ""; $("filePick").click();
  }
  $("filePick").addEventListener("change", async e => {
    const f = e.target.files[0]; if (!f) return;
    busy(true, "Đang đọc file…"); await tick();
    try { await openBytes(f.name, new Uint8Array(await f.arrayBuffer()), null); }
    catch (er) { busy(false); dialog("Không mở được file", String(er && er.message || er), [{ t: "OK" }]); }
  });
  // Android gọi khi đã đọc xong file
  window.onNativeOpened = async function () {
    if (!AND || !AND.hasPending()) return;
    busy(true, "Đang mở…"); await tick();
    try {
      const name = AND.takeName(), uri = AND.takeUri(), b64 = AND.takeB64();
      await openBytes(name, b64ToU8(b64), uri || null);
    } catch (er) { busy(false); dialog("Không mở được file", String(er && er.message || er), [{ t: "OK" }]); }
  };
  window.onNativeLoading = t => busy(true, t);
  window.onNativeError = m => { busy(false); if (m !== "Đã hủy") dialog("Thông báo", m, [{ t: "OK" }]); };
  // iOS gọi khi mở file từ ứng dụng khác
  window.svbOpen = async function (name, b64) {
    busy(true, "Đang mở…"); await tick();
    try { await openBytes(name, b64ToU8(b64), null); } catch (er) { busy(false); dialog("Không mở được file", String(er.message || er), [{ t: "OK" }]); }
  };

  function sniff(bytes, ext) {
    const isZip = bytes[0] === 0x50 && bytes[1] === 0x4B;
    const isCfb = bytes[0] === 0xD0 && bytes[1] === 0xCF;
    if (isZip) {
      const head = new TextDecoder("latin1").decode(bytes.subarray(0, Math.min(bytes.length, 400000)));
      if (/word\/document/.test(head) || ext === "docx") return "docx";
      if (/xl\/workbook/.test(head) || ext === "xlsx" || ext === "xlsm") return "xlsx";
      return ext === "docx" ? "docx" : "xlsx";
    }
    if (isCfb) {
      if (ext === "doc") return "doc";
      if (ext === "xls") return "xls";
      try { const c = XLSX.CFB.read(bytes, { type: "array" }); if (XLSX.CFB.find(c, "WordDocument")) return "doc"; } catch (e) { }
      return "xls";
    }
    const head = new TextDecoder("latin1").decode(bytes.subarray(0, Math.min(bytes.length, 4000))).replace(/^\uFEFF|^\xEF\xBB\xBF/, "");
    if (/^\s*\{\\rtf/.test(head)) return "rtf";
    if (/^(MIME-Version|Content-Type:\s*multipart\/related|From:.*\r?\n.*MIME)/im.test(head.slice(0, 600)) && /multipart\/related/i.test(head)) return ext === "xls" ? "xls" : "mht";
    if (/<html|<!doctype html|urn:schemas-microsoft-com:office:word|<body/i.test(head)) return /^(xls|xlsx)$/.test(ext) || /office:excel/i.test(head) ? "xls" : "html";
    if (ext === "rtf") return "rtf";
    if (ext === "csv") return "csv";
    if (ext === "xls" || ext === "xlsx") return "xls"; // xls dạng html
    return "txt";
  }
  function charsetOf(s) { const m = s.match(/charset\s*=\s*["']?([\w-]+)/i); return m ? m[1].toLowerCase() : null; }
  function decodeWith(bytes, cs) { try { return new TextDecoder(cs || "utf-8").decode(bytes); } catch (e) { return new TextDecoder("utf-8").decode(bytes); } }
  function decodeHtml(bytes) {
    const head = new TextDecoder("latin1").decode(bytes.subarray(0, 3000));
    let cs = charsetOf(head);
    if (bytes[0] === 0xFF && bytes[1] === 0xFE) cs = "utf-16le";
    if (!cs) { const t = decodeWith(bytes, "utf-8"); return t.includes("\uFFFD") ? decodeWith(bytes, "windows-1258") : t; }
    return decodeWith(bytes, cs);
  }
  function parseMht(bytes) {
    const raw = new TextDecoder("latin1").decode(bytes);
    const bm = raw.match(/boundary\s*=\s*"?([^"\r\n;]+)"?/i);
    const parts = {}; let html = null;
    if (!bm) return { html: decodeHtml(bytes), parts: null };
    for (const chunk of raw.split("--" + bm[1])) {
      const sep = chunk.search(/\r?\n\r?\n/); if (sep < 0) continue;
      const hdr = chunk.slice(0, sep), body = chunk.slice(sep).replace(/^\r?\n\r?\n/, "");
      const type = (hdr.match(/Content-Type:\s*([^;\r\n]+)/i) || [, ""])[1].trim().toLowerCase();
      const enc = (hdr.match(/Content-Transfer-Encoding:\s*([^\r\n]+)/i) || [, ""])[1].trim().toLowerCase();
      const loc = (hdr.match(/Content-Location:\s*([^\r\n]+)/i) || [, ""])[1].trim();
      let data;
      if (enc === "base64") { const b = atob(body.replace(/[^A-Za-z0-9+/=]/g, "")); data = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) data[i] = b.charCodeAt(i); }
      else if (enc === "quoted-printable") { const t = body.replace(/=\r?\n/g, ""); const out = []; for (let i = 0; i < t.length; i++) { if (t[i] === "=" && /^[0-9A-Fa-f]{2}$/.test(t.substr(i + 1, 2))) { out.push(parseInt(t.substr(i + 1, 2), 16)); i += 2; } else out.push(t.charCodeAt(i) & 0xFF); } data = new Uint8Array(out); }
      else { data = new Uint8Array(body.length); for (let i = 0; i < body.length; i++) data[i] = body.charCodeAt(i) & 0xFF; }
      if (type === "text/html" && html === null) html = decodeWith(data, charsetOf(hdr) || charsetOf(new TextDecoder("latin1").decode(data.subarray(0, 2000))) || "utf-8");
      else if (/^image\//.test(type) && loc) parts[loc] = "data:" + type + ";base64," + u8ToB64(data);
    }
    return { html: html || decodeHtml(bytes), parts };
  }
  async function openBytes(name, bytes, uri) {
    if (dirty && cur && !(await confirmDlg("Chưa lưu", "File đang mở có thay đổi chưa lưu. Bỏ thay đổi và mở file mới?", "Bỏ, mở file mới"))) { busy(false); return; }
    const ext = extOf(name), kind = sniff(bytes, ext);
    hist.stack = []; hist.idx = -1;
    if (kind === "docx" || kind === "doc" || kind === "txt" || kind === "rtf" || kind === "html" || kind === "mht") {
      cur = { kind: "word", name, fmt: "docx", uri };
      let note = null;
      if (kind === "docx") {
        const r = await Word.load(bytes, doc);
        if (r.fonts) note = "tcvn3";
      } else if (kind === "rtf") {
        cur.name = baseName(name) + ".docx"; cur.needSaveAs = true;
        const r = await Word.loadRtf(bytes, doc);
        note = r.fonts || TextOps.looksTcvn3(doc.textContent) ? "tcvn3doc2" : "rtf";
      } else if (kind === "html" || kind === "mht") {
        cur.name = baseName(name) + ".docx"; cur.needSaveAs = true;
        const m = kind === "mht" ? parseMht(bytes) : { html: decodeHtml(bytes), parts: null };
        const r = await Word.loadHtml(m.html, doc, m.parts);
        note = r.fonts || TextOps.looksTcvn3(doc.textContent) ? "tcvn3doc2" : "html";
      } else if (kind === "doc") {
        cur.name = baseName(name) + ".docx"; cur.needSaveAs = true;
        try {
          const r = await Word.loadDoc(bytes, doc);
          note = r.fonts || TextOps.looksTcvn3(doc.textContent) ? "tcvn3doc2" : "doc2";
        } catch (er) {
          console.warn(er);
          const text = Word.docText(bytes);
          await Word.loadPlainText(text, doc);
          note = TextOps.looksTcvn3(text) ? "tcvn3doc" : "doc";
        }
      } else {
        let text = new TextDecoder("utf-8").decode(bytes);
        if (text.includes("�")) text = new TextDecoder("windows-1258").decode(bytes);
        await Word.loadPlainText(text.replace(/^﻿/, ""), doc);
        cur.fmt = "txt";
        if (TextOps.looksTcvn3(text)) note = "tcvn3";
      }
      setMode("word"); setWZoom(wZoom);
      wordAfterLoad();
      if (note === "rtf" || note === "html") banner("File này thực chất là " + (note === "rtf" ? "RTF" : "trang web (HTML)") + " mang đuôi Word – đã mở kèm định dạng. Khi lưu sẽ thành file .docx chuẩn.");
      if (note === "doc2" || note === "tcvn3doc2") banner("Đã mở file .doc (Word 97-2003) kèm định dạng. Khi lưu sẽ thành file .docx.");
      if (note === "doc" || note === "tcvn3doc") banner("File .doc cũ: đã lấy phần chữ (định dạng không giữ được). Khi lưu sẽ thành file .docx mới.");
      if (note === "tcvn3" || note === "tcvn3doc" || note === "tcvn3doc2") setTimeout(() => banner("Văn bản dùng font TCVN3 (.VnTime) – chữ có thể bị lỗi. Chuyển sang Unicode?", [{ t: "Chuyển ngay", f: () => { runQuick("tcvn3"); banner(null); } }]), 50);
    } else {
      const r = await Excel.load(bytes, name);
      cur = { kind: "excel", name, fmt: kind === "csv" ? "csv" : "xlsx", uri };
      if (kind === "xls") { cur.name = baseName(name) + ".xlsx"; cur.needSaveAs = true; }
      setMode("excel");
      Excel.showSheet();
      drawSheetTabs();
      if (r.note) banner(r.note);
    }
    setDirty(false);
    busy(false);
    if (uri && AND) loadRecent();
  }

  async function newWord() {
    if (dirty && !(await confirmDlg("Chưa lưu", "Bỏ thay đổi của file đang mở?", "Bỏ"))) return;
    await Word.createBlank(doc);
    cur = { kind: "word", name: "VanBanMoi.docx", fmt: "docx", uri: null, needSaveAs: true };
    hist.stack = []; hist.idx = -1;
    setMode("word"); setWZoom(wZoom); wordAfterLoad(); setDirty(false);
    setTimeout(() => { placeCaret(doc.firstElementChild || doc); }, 100);
  }
  async function newExcel() {
    if (dirty && !(await confirmDlg("Chưa lưu", "Bỏ thay đổi của file đang mở?", "Bỏ"))) return;
    Excel.newBook();
    cur = { kind: "excel", name: "BangTinhMoi.xlsx", fmt: "xlsx", uri: null, needSaveAs: true };
    setMode("excel"); Excel.showSheet(); drawSheetTabs(); setDirty(false);
  }
  async function quickText() {
    let t = "";
    try { if (AND) t = AND.paste(); else if (navigator.clipboard && navigator.clipboard.readText) t = await navigator.clipboard.readText(); } catch (e) { }
    await newWord();
    if (t) { await Word.loadPlainText(t, doc); wordAfterLoad(); }
    cur.name = "VanBanNhanh.docx";
    $("fname").textContent = cur.name;
    if (!t) toast("Dán chữ cần xử lý vào trang rồi bấm ⋮ → Xử lý nhanh");
    else openQuick();
  }

  // ================================================================ LƯU FILE
  async function buildBytes(fmt) {
    if (cur.kind === "word") {
      if (fmt === "docx") { const sc = $("wScale"), z = sc.style.zoom; sc.style.zoom = ""; try { return await Word.save(doc); } finally { sc.style.zoom = z; } }
      if (fmt === "txt") return enc("﻿" + Word.plainText(doc).replace(/\n/g, "\r\n"));
      if (fmt === "html") return enc(await Word.htmlExport(doc, baseName(cur.name)));
    } else {
      if (fmt === "xlsx") return await Excel.save();
      if (fmt === "csv") return enc(Excel.csv());
      if (fmt === "txt") return enc("﻿" + Excel.plainText());
    }
    throw new Error("Không hỗ trợ định dạng này");
  }
  let savingAs = null;
  async function save(asNew, fmt) {
    if (!cur) return;
    fmt = fmt || cur.fmt;
    let name = cur.name;
    if (fmt !== cur.fmt || extOf(name) !== fmt) name = baseName(name) + "." + fmt;
    const overwrite = !asNew && !cur.needSaveAs && fmt === cur.fmt;
    if (!overwrite && !AND) {
      const n = await promptDlg(asNew ? "Lưu thành file mới" : "Lưu file", "Tên file:", name);
      if (n === null) return;
      name = n.trim() || name; if (extOf(name) !== fmt) name = baseName(name) + "." + fmt;
    }
    busy(true, "Đang lưu…"); await tick();
    let bytes;
    try { bytes = await buildBytes(fmt); }
    catch (e) { busy(false); dialog("Lỗi khi lưu", String(e && e.message || e), [{ t: "OK" }]); return; }
    const b64 = u8ToB64(bytes), mime = MIME[fmt] || "application/octet-stream";
    if (AND) {
      savingAs = { fmt, name };
      if (overwrite && cur.uri) AND.saveToUri(cur.uri, b64);
      else AND.saveAs(name, mime, b64);
      return; // chờ onNativeSaved
    }
    busy(false);
    if (IOS) {
      window.webkit.messageHandlers.svb.postMessage({ act: "save", name, mime, b64 });
      afterSaved(name, null, fmt);
      return;
    }
    await webDeliver(name, bytes, mime, false);
    afterSaved(name, null, fmt);
  }
  window.onNativeSaved = function (name, uri) {
    busy(false);
    const s = savingAs || { fmt: cur.fmt }; savingAs = null;
    if (s.fmt === "__extra") { toast("Đã lưu: " + name); return; }
    afterSaved(name || cur.name, uri, s.fmt);
    toast("Đã lưu: " + (name || cur.name));
  };
  function afterSaved(name, uri, fmt) {
    if (!cur) return;
    // chỉ coi là "file hiện tại" khi lưu đúng định dạng chính
    const mainFmt = cur.kind === "word" ? (cur.fmt === "txt" ? "txt" : "docx") : (cur.fmt === "csv" ? "csv" : "xlsx");
    if (fmt === mainFmt || cur.needSaveAs) {
      cur.name = name; cur.fmt = fmt; cur.needSaveAs = false;
      if (uri) cur.uri = uri;
      $("fname").textContent = name;
      setDirty(false);
    }
    if (!AND) toast(IOS ? "Chọn \"Lưu vào Tệp\" để lưu file" : "Đã tạo file " + name);
  }
  async function webDeliver(name, bytes, mime, preferShare) {
    const file = new File([bytes], name, { type: mime });
    const mobile = /Android|iPhone|iPad|iPod/i.test(navigator.userAgent);
    if ((preferShare || mobile) && navigator.canShare && navigator.canShare({ files: [file] })) {
      try { await navigator.share({ files: [file], title: name }); return; } catch (e) { if (e.name === "AbortError") return; }
    }
    const a = document.createElement("a");
    a.href = URL.createObjectURL(file); a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 30000);
  }
  async function share() {
    busy(true, "Đang chuẩn bị…"); await tick();
    const fmt = cur.fmt, name = extOf(cur.name) === fmt ? cur.name : baseName(cur.name) + "." + fmt;
    let bytes;
    try { bytes = await buildBytes(fmt); } catch (e) { busy(false); dialog("Lỗi", String(e.message || e), [{ t: "OK" }]); return; }
    busy(false);
    const b64 = u8ToB64(bytes), mime = MIME[fmt];
    if (AND) AND.share(name, mime, b64);
    else if (IOS) window.webkit.messageHandlers.svb.postMessage({ act: "save", name, mime, b64 });
    else webDeliver(name, bytes, mime, true);
  }

  // ================================================================ WORD
  const hist = { stack: [], idx: -1, timer: null };
  function hSnap() {
    clearTimeout(hist.timer); hist.timer = null;
    const h = doc.innerHTML;
    if (hist.stack[hist.idx] === h) return;
    hist.stack.splice(hist.idx + 1); hist.stack.push(h);
    if (hist.stack.length > 30) hist.stack.shift();
    hist.idx = hist.stack.length - 1;
  }
  function hRestore(i) {
    hist.idx = i; doc.innerHTML = hist.stack[i]; Word.renumber(doc); setDirty(true); updateStatus();
  }
  function wordAfterLoad() { hSnap(); updateStatus(); clearFind(); fillStyles(); showHF(); Word.renumberNotes(doc); setWZoom(wZoom); }
  function edited() {
    setDirty(true);
    clearTimeout(hist.timer); hist.timer = setTimeout(hSnap, 700);
    clearTimeout(edited.t); edited.t = setTimeout(() => { normalizeFonts(); Word.renumber(doc); updateStatus(); }, 500);
  }
  // trước/sau một thao tác lớn
  function op(fn) { if (hist.timer) hSnap(); const r = fn(); normalizeFonts(); Word.renumber(doc); hSnap(); setDirty(true); updateStatus(); return r; }

  doc.addEventListener("input", () => {
    if (!doc.firstElementChild) { const p = document.createElement("p"); while (doc.firstChild) p.appendChild(doc.firstChild); if (!p.childNodes.length) p.appendChild(document.createElement("br")); doc.appendChild(p); placeCaret(p, true); }
    edited();
  });
  doc.addEventListener("paste", e => {
    // dán: giữ định dạng cơ bản, bỏ phông/kiểu rác của trang web
    const html = e.clipboardData && e.clipboardData.getData("text/html");
    if (!html) return;
    e.preventDefault();
    const t = document.createElement("template"); t.innerHTML = html;
    t.content.querySelectorAll("script,style,meta,link,title,o\\:p,xml").forEach(x => x.remove());
    t.content.querySelectorAll("*").forEach(el => {
      for (const a of Array.from(el.attributes)) if (!/^(style|colspan|rowspan|src|width|height|href)$/.test(a.name)) el.removeAttribute(a.name);
      const s = el.style;
      if (s) { const keep = ["font-weight", "font-style", "text-decoration", "color", "background-color", "text-align", "font-size", "font-family", "vertical-align"]; const v = {}; keep.forEach(k => { if (s.getPropertyValue(k)) v[k] = s.getPropertyValue(k); }); el.removeAttribute("style"); for (const k in v) if (!(k === "background-color" && /transparent|rgba\(0, 0, 0, 0\)/.test(v[k]))) el.style.setProperty(k, v[k]); }
    });
    const div = document.createElement("div"); div.appendChild(t.content);
    document.execCommand("insertHTML", false, div.innerHTML);
  });

  let savedRange = null;
  document.addEventListener("selectionchange", () => {
    const s = getSelection();
    if (s.rangeCount && doc.contains(s.anchorNode)) { savedRange = s.getRangeAt(0).cloneRange(); syncToolbar(); }
  });
  function restoreSel() {
    const cs = getSelection();
    if (cs.rangeCount && doc.contains(cs.anchorNode)) { savedRange = cs.getRangeAt(0).cloneRange(); if (document.activeElement !== doc) doc.focus({ preventScroll: true }); return; }
    if (document.activeElement !== doc) doc.focus({ preventScroll: true });
    if (savedRange && doc.contains(savedRange.startContainer)) { const s = getSelection(); s.removeAllRanges(); s.addRange(savedRange); }
  }
  function curRange() { const s = getSelection(); if (s.rangeCount && doc.contains(s.anchorNode)) return s.getRangeAt(0); return savedRange && doc.contains(savedRange.startContainer) ? savedRange : null; }
  function placeCaret(el, end) {
    try { const r = document.createRange(); r.selectNodeContents(el); r.collapse(!end); const s = getSelection(); s.removeAllRanges(); s.addRange(r); doc.focus({ preventScroll: true }); } catch (e) { }
  }
  function selBlocks() {
    const r = curRange(); if (!r) return [];
    const all = TextOps.leafBlocks(doc).filter(b => r.intersectsNode(b));
    if (all.length) return all;
    let n = r.startContainer; if (n.nodeType === 3) n = n.parentNode;
    const b = n.closest && n.closest("p,div,h1,h2,h3,h4,h5,h6,li,td");
    return b && doc.contains(b) && b !== doc ? [b] : [];
  }
  // <font> do execCommand tạo → <span style>
  let pendingSize = null;
  function normalizeFonts() {
    doc.querySelectorAll("font").forEach(f => {
      const s = document.createElement("span");
      if (f.getAttribute("size") === "7" && pendingSize) { s.style.fontSize = pendingSize; }
      else if (f.getAttribute("size")) s.style.fontSize = ({ 1: "8pt", 2: "10pt", 3: "12pt", 4: "14pt", 5: "18pt", 6: "24pt", 7: "36pt" })[f.getAttribute("size")] || "";
      if (f.getAttribute("face")) s.style.fontFamily = '"' + f.getAttribute("face") + '"';
      if (f.getAttribute("color")) s.style.color = f.getAttribute("color");
      if (f.getAttribute("style")) s.style.cssText += ";" + f.getAttribute("style");
      while (f.firstChild) s.appendChild(f.firstChild);
      f.replaceWith(s);
      if (s.style.fontSize) s.querySelectorAll("[style]").forEach(x => { x.style.fontSize = ""; });
      if (s.style.fontFamily) s.querySelectorAll("[style]").forEach(x => { x.style.fontFamily = ""; });
    });
  }
  function exec(cmd, val) { restoreSel(); document.execCommand(cmd, false, val); edited(); syncToolbar(); }
  function setSize(pt) {
    restoreSel(); pendingSize = pt + "pt";
    document.execCommand("styleWithCSS", false, false);
    document.execCommand("fontSize", false, "7");
    normalizeFonts(); edited();
  }
  function setFont(name) { restoreSel(); document.execCommand("styleWithCSS", false, false); document.execCommand("fontName", false, name); normalizeFonts(); edited(); }
  function syncToolbar() {
    if (!cur || cur.kind !== "word") return;
    ["bold", "italic", "underline", "strikeThrough", "justifyLeft", "justifyCenter", "justifyRight", "justifyFull"].forEach(c => {
      const b = document.querySelector(`#wTools [data-cmd="${c}"]`); if (!b) return;
      let on = false; try { on = document.queryCommandState(c); } catch (e) { }
      b.classList.toggle("on", on);
    });
    const r = curRange(); if (!r) return;
    let n = r.startContainer; if (n.nodeType === 3) n = n.parentNode;
    if (!n || !doc.contains(n)) return;
    const c = getComputedStyle(n);
    const pt = Math.round(parseFloat(c.fontSize) * 0.75 * 2) / 2;
    const sz = $("wSize"); if (![...sz.options].some(o => +o.value === pt)) { const o = document.createElement("option"); o.textContent = pt; sz.appendChild(o); [...sz.options].sort((a, b) => a.value - b.value).forEach(o => sz.appendChild(o)); }
    sz.value = String(pt);
    const ff = c.fontFamily.split(",")[0].replace(/["']/g, "").trim();
    const fs = $("wFont"); if (![...fs.options].some(o => o.value === ff)) { const o = document.createElement("option"); o.textContent = ff; fs.appendChild(o); }
    fs.value = ff;
  }
  // thẻ theo mục: chạm thẻ → hiện nhóm nút tương ứng
  document.querySelectorAll(".ribbon").forEach(rib => {
    const tools = $(rib.dataset.for), key = "svbTab_" + rib.id;
    const pick = tab => {
      if (!rib.querySelector(`[data-tab="${tab}"]`)) return;
      rib.querySelectorAll("[data-tab]").forEach(b => b.classList.toggle("on", b.dataset.tab === tab));
      tools.querySelectorAll(".panel").forEach(p => p.classList.toggle("on", p.dataset.panel === tab));
      tools.scrollLeft = 0;
      const on = rib.querySelector(".on"); if (on && on.scrollIntoView) on.scrollIntoView({ inline: "nearest", block: "nearest" });
      try { localStorage.setItem(key, tab); } catch (e) { }
    };
    rib.addEventListener("mousedown", e => e.preventDefault());
    rib.addEventListener("click", e => { const b = e.target.closest("[data-tab]"); if (b) pick(b.dataset.tab); });
    try { const t = localStorage.getItem(key); if (t) pick(t); } catch (e) { }
  });
  // nút trong thẻ gọi đúng chức năng sẵn có trong menu
  document.querySelectorAll("[data-proxy]").forEach(b => b.addEventListener("click", () => {
    const t = document.querySelector(b.dataset.proxy); if (!t) return;
    t.click();
    if (b.dataset.sync) setTimeout(() => { b.textContent = t.textContent; }, 0);
  }));
  // nút không lấy mất con trỏ soạn thảo
  document.querySelectorAll(".toolbar button, .toolbar label, .menu button").forEach(b => b.addEventListener("mousedown", e => e.preventDefault()));
  document.querySelectorAll("#wTools [data-cmd]").forEach(b => b.addEventListener("click", () => exec(b.dataset.cmd)));
  $("wSize").addEventListener("change", e => setSize(e.target.value));
  $("wFont").addEventListener("change", e => setFont(e.target.value));
  $("wColor").addEventListener("input", e => { restoreSel(); document.execCommand("styleWithCSS", false, true); document.execCommand("foreColor", false, e.target.value); edited(); });
  $("wHl").addEventListener("input", e => { restoreSel(); document.execCommand("styleWithCSS", false, true); if (!document.execCommand("hiliteColor", false, e.target.value)) document.execCommand("backColor", false, e.target.value); edited(); });
  $("wClear").addEventListener("click", () => {
    restoreSel(); document.execCommand("removeFormat");
    const r = curRange();
    if (r && !r.collapsed) doc.querySelectorAll("span[style]").forEach(s => { if (r.intersectsNode(s)) { s.style.fontWeight = ""; s.style.fontStyle = ""; s.style.textDecoration = ""; s.style.color = ""; s.style.backgroundColor = ""; } });
    edited();
  });
  $("wBullet").addEventListener("click", () => toggleList("svb-b"));
  $("wNumber").addEventListener("click", () => toggleList("svb-n"));
  $("wIndent").addEventListener("click", () => indent(1));
  $("wOutdent").addEventListener("click", () => indent(-1));
  function listMargins(b) {
    const lv = Word.lvlOf(b.dataset.num, +b.dataset.ilvl || 0) || { left: 720, hang: 360 };
    const il = +b.dataset.ilvl || 0;
    const left = b.dataset.num.startsWith("svb") || lv.left == null ? 720 * (il + 1) : lv.left + (il && lv.left < 720 * il ? 720 * il : 0);
    b.style.marginLeft = left / 20 + "pt"; b.style.textIndent = -(lv.hang || 360) / 20 + "pt"; b.style.setProperty("--hang", (lv.hang || 360) / 20 + "pt");
  }
  function toggleList(type) {
    op(() => {
      const bl = selBlocks().filter(b => b.tagName !== "TD");
      if (!bl.length) return;
      const kindOf = b => b.dataset.num.startsWith("svb") ? b.dataset.num : ((Word.lvlOf(b.dataset.num, +b.dataset.ilvl || 0) || {}).fmt === "bullet" ? "svb-b" : "svb-n");
      const allOn = bl.every(b => b.classList.contains("li") && kindOf(b) === type);
      for (const b of bl) {
        if (allOn) { b.classList.remove("li"); delete b.dataset.num; delete b.dataset.ilvl; delete b.dataset.mk; b.style.marginLeft = ""; b.style.textIndent = ""; b.style.removeProperty("--hang"); }
        else { b.classList.add("li"); b.dataset.num = type; b.dataset.ilvl = b.dataset.ilvl || 0; listMargins(b); }
      }
    });
  }
  function indent(d) {
    op(() => {
      for (const b of selBlocks()) {
        if (b.tagName === "TD") continue;
        if (b.classList.contains("li")) { b.dataset.ilvl = Math.max(0, Math.min(8, (+b.dataset.ilvl || 0) + d)); listMargins(b); }
        else { const m = parseFloat(getComputedStyle(b).marginLeft) * 0.75 || 0; b.style.marginLeft = Math.max(0, m + d * 36) + "pt"; }
      }
    });
  }
  function changeTag(b, tag) {
    if (b.tagName === tag.toUpperCase() || b.tagName === "TD") return b;
    const n = document.createElement(tag);
    for (const a of b.attributes) n.setAttribute(a.name, a.value);
    if (tag !== "p") { delete n.dataset.ps; n.style.fontSize = ""; }
    while (b.firstChild) n.appendChild(b.firstChild);
    b.replaceWith(n); return n;
  }
  // menu Đoạn
  $("mFormat").addEventListener("click", e => {
    const b = e.target.closest("button"); if (!b) return; closeMenus();
    if (b.dataset.w) op(() => selBlocks().forEach(x => { const n = changeTag(x, b.dataset.w); if (b.dataset.w === "p") delete n.dataset.ps; }));
    else if (b.dataset.lsdlg) lineSpacingDlg();
    else if (b.dataset.ls) op(() => selBlocks().forEach(x => { const v = +b.dataset.ls; x.style.lineHeight = (v * 1.15).toFixed(3); x.dataset.line = Math.round(v * 240) + ":auto"; }));
    else if (b.dataset.sp) op(() => selBlocks().forEach(x => { x.style.marginTop = x.style.marginBottom = b.dataset.sp + "pt"; }));
    else if (b.dataset.fi) op(() => selBlocks().forEach(x => { x.style.textIndent = b.dataset.fi === "1" ? "1.27cm" : "0"; }));
    else if (b.dataset.cmd2) exec(b.dataset.cmd2);
    else if (b.dataset.case) { restoreSel(); const r = curRange(); if (!r || r.collapsed) { toast("Hãy bôi đen chữ cần đổi"); return; } op(() => TextOps.onDom(b.dataset.case, doc, r)); }
  });
  // menu Chèn
  const SYMS = ["–", "—", "•", "✓", "✗", "№", "§", "©", "®", "°", "±", "×", "÷", "≤", "≥", "≠", "→", "←", "↑", "↓", "…", "“", "”", "‰", "½", "¼", "€", "₫", "☐", "☑", "★", "♦"];
  $("mInsert").addEventListener("click", async e => {
    const b = e.target.closest("button"); if (!b) return; closeMenus();
    const d = new Date(), pad = n => String(n).padStart(2, "0");
    switch (b.dataset.ins) {
      case "image": $("imgPick").value = ""; $("imgPick").click(); break;
      case "pagebreak": exec("insertHTML", '<span class="pbr" contenteditable="false"></span>'); break;
      case "date": exec("insertText", pad(d.getDate()) + "/" + pad(d.getMonth() + 1) + "/" + d.getFullYear()); break;
      case "datevn": exec("insertText", "……, ngày " + pad(d.getDate()) + " tháng " + pad(d.getMonth() + 1) + " năm " + d.getFullYear()); break;
      case "hr": op(() => { const bl = selBlocks(); const p = document.createElement("p"); p.style.borderBottom = "1px solid #000"; p.appendChild(document.createElement("br")); const at = bl[bl.length - 1]; if (at && at.parentNode) at.after(p); else doc.appendChild(p); }); break;
      case "symbol": {
        const wrap = document.createElement("div"); wrap.style.cssText = "display:flex;flex-wrap:wrap;gap:6px;margin-top:8px";
        let chosen = null;
        const pr = dialog("Chèn ký tự", "", [{ t: "Đóng", v: false }], { value: "", placeholder: "hoặc gõ ký tự…", extra: [wrap] });
        SYMS.forEach(s => { const x = document.createElement("button"); x.textContent = s; x.style.cssText = "width:42px;height:42px;font-size:20px;border:1px solid #ccd;border-radius:8px;background:#fff"; x.onclick = () => { chosen = s; $("dlg").classList.remove("show"); exec("insertText", s); }; wrap.appendChild(x); });
        await pr; void chosen;
        break;
      }
    }
  });
  $("imgPick").addEventListener("change", async e => {
    const f = e.target.files[0]; if (!f) return;
    const bytes = new Uint8Array(await f.arrayBuffer());
    const url = Word.regImg(bytes, f.type || "image/png");
    const im = new Image(); im.src = url; await im.decode().catch(() => { });
    let w = im.naturalWidth || 400, hh = im.naturalHeight || 300;
    if (replaceTarget) { const t = replaceTarget; replaceTarget = null; const W0 = +t.getAttribute("width") || w; op(() => { t.src = url; delete t.dataset.rid; t.setAttribute("width", W0); t.setAttribute("height", Math.round(hh * W0 / w)); }); return; }
    const max = 600; if (w > max) { hh = Math.round(hh * max / w); w = max; }
    exec("insertHTML", `<img src="${url}" width="${w}" height="${hh}">`);
  });
  // ------------------------------------------------------------------ hộp thoại biểu mẫu
  function h(tag, props, ...kids) {
    const e = document.createElement(tag);
    if (props) for (const k in props) { if (k === "on") for (const ev in props.on) e.addEventListener(ev, props.on[ev]); else if (k === "style") e.style.cssText = props.style; else if (k in e) e[k] = props[k]; else e.setAttribute(k, props[k]); }
    for (const c of kids) if (c != null) e.append(c);
    return e;
  }
  function formDlg(title, build, okText, extraBtns) {
    return new Promise(res => {
      $("dlgTitle").textContent = title;
      const body = $("dlgBody"); body.innerHTML = "";
      const get = build(body);
      const bt = $("dlgBtns"); bt.innerHTML = "";
      const close = v => { $("dlg").classList.remove("show"); res(v); };
      (extraBtns || []).forEach(x => bt.appendChild(h("button", { textContent: x.t, on: { click: () => close({ _btn: x.v }) } })));
      bt.appendChild(h("button", { textContent: "Hủy", on: { click: () => close(null) } }));
      if (okText !== false) bt.appendChild(h("button", { textContent: okText || "Áp dụng", className: "primary", on: { click: () => close(get ? get() : true) } }));
      $("dlg").classList.add("show");
    });
  }
  function chips(opts, val, multi) {
    const box = h("div", { className: "chips" }); let cur = val;
    opts.forEach(([v, t]) => { const b = h("button", { textContent: t, className: v === val ? "on" : "", on: { click: () => { box.querySelectorAll("button").forEach(x => x.classList.remove("on")); b.classList.add("on"); cur = v; } } }); box.appendChild(b); });
    box.value = () => cur; return box;
  }
  const COLORS = [["", "Không màu"], ["#FFFF00", "Vàng"], ["#FFD966", "Vàng nhạt"], ["#C6E0B4", "Xanh lá nhạt"], ["#BDD7EE", "Xanh dương nhạt"], ["#F8CBAD", "Cam nhạt"], ["#D9D9D9", "Xám"], ["#FF0000", "Đỏ"], ["#00B050", "Xanh lá"], ["#0070C0", "Xanh dương"]];

  // ------------------------------------------------------------------ chạm vào đối tượng trong văn bản
  doc.addEventListener("click", async e => {
    if (cellPick) { const td = e.target.closest("td,th"); if (td) { td.classList.toggle("csel"); e.preventDefault(); return; } }
    const cm = e.target.closest(".cmt"); if (cm) return commentDlg(cm.dataset.cid);
    const fn = e.target.closest(".raw.fn"); if (fn) return noteDlg(fn);
    const toc = e.target.closest(".toc"); if (toc) { if (await confirmDlg("Mục lục", "Cập nhật mục lục theo các tiêu đề hiện có?", "Cập nhật")) op(() => toc.replaceWith(Word.buildToc(doc))); return; }
    const img = e.target.closest("img"); if (!img || img.closest(".raw")) return;
    imageDlg(img);
  });
  async function imageDlg(img) {
    doc.querySelectorAll("img.sel").forEach(x => x.classList.remove("sel")); img.classList.add("sel");
    const pagePx = (Word.ctx() ? Word.ctx().contentW : 9355) / 15;
    const w0 = +img.getAttribute("width") || img.naturalWidth || 300, h0 = +img.getAttribute("height") || img.naturalHeight || 200;
    const blk = img.closest("p,div,td") || doc;
    const r = await formDlg("Định dạng ảnh", body => {
      const cm = h("input", { type: "number", step: "0.1", value: (w0 / 96 * 2.54).toFixed(1) });
      const pct = chips([["25", "25%"], ["33", "1/3"], ["50", "50%"], ["75", "75%"], ["100", "Cả bề ngang"]], null);
      pct.addEventListener("click", () => { const v = +pct.value(); if (v) cm.value = (pagePx * v / 100 / 96 * 2.54).toFixed(1); });
      const wrap = chips([["inline", "Trong dòng chữ"], ["sqL", "Bao quanh – ảnh trái"], ["sqR", "Bao quanh – ảnh phải"], ["tb", "Trên & dưới chữ"], ["behind", "Sau chữ"], ["front", "Trước chữ"]], img.dataset.wrap || "inline");
      const curAl = img.dataset.wrap ? (img.dataset.al || "left") : (getComputedStyle(blk).textAlign === "center" ? "center" : getComputedStyle(blk).textAlign === "right" ? "right" : "left");
      const al = chips([["left", "Trái"], ["center", "Giữa"], ["right", "Phải"]], curAl);
      const bd = chips([["0", "Không viền"], ["1", "Viền mảnh"]], img.dataset.bd === "1" ? "1" : "0");
      body.append(h("label", null, "Bề ngang (cm) – chiều cao tự giữ tỉ lệ"), cm, pct, h("label", null, "Bố trí ảnh với chữ"), wrap, h("label", null, "Căn ảnh"), al, h("label", null, "Viền ảnh"), bd);
      return () => ({ cm: +cm.value, wrap: wrap.value(), al: al.value(), bd: bd.value() });
    }, "Áp dụng", [{ t: "🔁 Thay ảnh", v: "replace" }, { t: "🗑 Xóa", v: "del" }]);
    img.classList.remove("sel");
    if (!r) return;
    if (r._btn === "del") return op(() => img.remove());
    if (r._btn === "replace") { replaceTarget = img; $("imgPick").value = ""; $("imgPick").click(); return; }
    op(() => {
      if (r.cm > 0) { const W = Math.min(pagePx, r.cm / 2.54 * 96); img.setAttribute("width", Math.round(W)); img.setAttribute("height", Math.round(h0 * W / w0)); }
      if (r.wrap === "inline") { delete img.dataset.wrap; delete img.dataset.al; if (blk !== doc && blk.tagName !== "TD") blk.style.textAlign = r.al === "left" ? "" : r.al; }
      else { img.dataset.wrap = r.wrap; if (/^sq/.test(r.wrap)) delete img.dataset.al; else if (r.al !== "left") img.dataset.al = r.al; else delete img.dataset.al; }
      if (r.bd === "1") img.dataset.bd = "1"; else delete img.dataset.bd;
    });
  }
  let replaceTarget = null;

  // ------------------------------------------------------------------ khoảng cách dòng & đoạn
  // đọc khoảng cách dòng của một đoạn: {rule: auto|atLeast|exact, v: bội số hoặc pt}
  function lsOf(b) {
    const d = b && b.dataset.line;
    if (d) { const [v, r] = d.split(":"); return r === "auto" || !r ? { rule: "auto", v: +v / 240 } : { rule: r, v: +v / 20 }; }
    const lh = b && b.style.lineHeight;
    if (lh && /^[\d.]+$/.test(lh)) return { rule: "auto", v: +lh / 1.15 };
    return { rule: "auto", v: 1 };
  }
  function setLs(b, rule, v) {
    if (rule === "auto") { v = Math.max(0.5, Math.min(5, Math.round(v * 100) / 100)); b.dataset.line = Math.round(v * 240) + ":auto"; b.style.lineHeight = (v * 1.15).toFixed(3); }
    else { v = Math.max(1, Math.min(200, v)); b.dataset.line = Math.round(v * 20) + ":" + rule; b.style.lineHeight = v + "pt"; }
  }
  const lsLabel = (rule, v) => rule === "auto" ? (Math.abs(v - 1) < 0.001 ? "1 (chuẩn)" : String(+v.toFixed(2)).replace(".", ",")) : (rule === "exact" ? "chính xác " : "tối thiểu ") + String(+v.toFixed(1)).replace(".", ",") + " pt";
  function lsTargets(all) { return (all ? TextOps.leafBlocks(doc) : selBlocks()).filter(b => b !== doc && b.tagName !== "TD" && b.tagName !== "TH"); }
  function stepLs(d) {
    const bl = lsTargets(false); if (!bl.length) return toast("Đặt con trỏ vào đoạn cần chỉnh");
    let shown = null;
    op(() => bl.forEach(b => { const c = lsOf(b); if (c.rule === "auto") { setLs(b, "auto", c.v + d); shown = lsOf(b); } else { setLs(b, c.rule, c.v + d * 10); shown = lsOf(b); } }));
    if (shown) toast("Khoảng cách dòng: " + lsLabel(shown.rule, shown.v));
  }
  $("wLsDown").addEventListener("click", () => stepLs(-0.1));
  $("wLsUp").addEventListener("click", () => stepLs(0.1));
  async function lineSpacingDlg() {
    restoreSel();
    const first = lsTargets(false)[0];
    const c = lsOf(first);
    const cs = first ? getComputedStyle(first) : null;
    const ptOf = px => Math.round(parseFloat(px || 0) * 0.75 * 10) / 10;
    const presetOf = c.rule === "auto" && [1, 1.15, 1.5, 2].find(x => Math.abs(x - c.v) < 0.01);
    const r = await formDlg("Khoảng cách dòng & đoạn", body => {
      const kind = chips([["1", "1 (chuẩn)"], ["1.15", "1,15"], ["1.5", "1,5"], ["2", "2 (gấp đôi)"], ["mult", "Bội số…"], ["atLeast", "Tối thiểu…"], ["exact", "Chính xác…"]], presetOf ? String(presetOf) : c.rule === "auto" ? "mult" : c.rule);
      const val = h("input", { type: "number", step: "0.05", min: "0.5", value: c.rule === "auto" ? +c.v.toFixed(2) : c.v });
      const unit = h("span", { style: "font-size:13px;color:#667" });
      const slider = h("input", { type: "range", min: "0.5", max: "3", step: "0.05", value: c.rule === "auto" ? c.v : 1, style: "width:100%;margin-top:6px" });
      const upd = () => {
        const k = kind.value();
        const isPt = k === "atLeast" || k === "exact";
        if (/^[\d.]+$/.test(k)) { val.value = k; slider.value = k; }
        val.step = isPt ? "0.5" : "0.05"; unit.textContent = isPt ? "điểm (pt) – ví dụ cỡ chữ 14 thì 18–21 pt" : "lần (1 = chuẩn, nhỏ hơn 1 = co dòng, lớn hơn 1 = giãn dòng)";
        slider.style.display = isPt ? "none" : "";
        if (isPt && +val.value < 5) val.value = Math.round(((cs ? parseFloat(cs.fontSize) * 0.75 : 14) * 1.2) * 2) / 2;
        if (!isPt && +val.value > 5) val.value = 1;
      };
      kind.addEventListener("click", upd);
      slider.addEventListener("input", () => { val.value = slider.value; if (!/^(mult)$/.test(kind.value())) { kind.querySelectorAll("button").forEach(x => x.classList.toggle("on", x.textContent === "Bội số…")); } });
      val.addEventListener("input", () => { if (!(kind.value() === "atLeast" || kind.value() === "exact")) { slider.value = val.value; kind.querySelectorAll("button").forEach(x => x.classList.toggle("on", x.textContent === "Bội số…")); } });
      const before = h("input", { type: "number", step: "1", min: "0", value: cs ? ptOf(cs.marginTop) : 0 });
      const after = h("input", { type: "number", step: "1", min: "0", value: cs ? ptOf(cs.marginBottom) : 0 });
      const spq = chips([["0", "0 pt"], ["3", "3 pt"], ["6", "6 pt"], ["12", "12 pt"]], null);
      spq.addEventListener("click", () => { const v = spq.value(); if (v !== null) before.value = after.value = v; });
      const allBox = h("input", { type: "checkbox" });
      body.append(h("label", null, "Khoảng cách giữa các dòng"), kind, h("div", { className: "row", style: "align-items:center" }, val, unit), slider,
        h("label", null, "Cách đoạn (pt)"), h("div", { className: "row" }, h("div", null, "Trước đoạn", before), h("div", null, "Sau đoạn", after)), spq,
        h("label", { style: "display:flex;gap:8px;align-items:center" }, allBox, "Áp dụng cho toàn bộ văn bản"));
      upd();
      return () => {
        const k = kind.value();
        const rule = k === "atLeast" || k === "exact" ? k : "auto";
        return { rule, v: +String(val.value).replace(",", ".") || 1, before: Math.max(0, +before.value || 0), after: Math.max(0, +after.value || 0), all: allBox.checked };
      };
    });
    if (!r) return;
    const bl = lsTargets(r.all);
    if (!bl.length) return toast("Đặt con trỏ vào đoạn cần chỉnh");
    op(() => bl.forEach(b => { setLs(b, r.rule, r.v); b.style.marginTop = r.before + "pt"; b.style.marginBottom = r.after + "pt"; }));
    toast("Khoảng cách dòng " + lsLabel(r.rule, r.v) + " · trước " + r.before + " pt · sau " + r.after + " pt" + (r.all ? " · toàn văn bản" : ""));
  }

  // ------------------------------------------------------------------ kiểu đoạn
  function fillStyles() {
    const sel = $("wStyle"); sel.innerHTML = '<option value="">Kiểu…</option>';
    if (!Word.ctx()) return;
    for (const st of Word.styleList()) sel.appendChild(h("option", { value: st.id, textContent: st.name }));
  }
  $("wStyle").addEventListener("change", e => {
    const id = e.target.value; if (!id) return;
    op(() => selBlocks().forEach(b => { if (b.tagName === "TD") return; const n = /^H\d$/.test(b.tagName) ? changeTag(b, "p") : b; Word.applyStyle(n, id); }));
    e.target.value = "";
  });

  // ------------------------------------------------------------------ trang: khổ giấy, tiêu đề / chân trang
  function showHF() {
    const c = Word.ctx(); if (!c) return;
    for (const [kind, id] of [["hdr", "hdrBox"], ["ftr", "ftrBox"]]) {
      const box = $(id), H = c[kind];
      box.querySelectorAll("[contenteditable]").forEach(x => { if (!H || x !== H.el) x.remove(); });
      if (!H) { box.classList.add("hidden"); continue; }
      H.el.contentEditable = "true"; H.el.spellcheck = false;
      H.el.style.fontFamily = doc.style.fontFamily; H.el.style.fontSize = doc.style.fontSize;
      if (H.el.parentNode !== box) box.appendChild(H.el);
      box.classList.remove("hidden");
      Word.renumber(H.el); Word.renumberNotes(H.el);
    }
  }
  ["hdrBox", "ftrBox"].forEach(id => $(id).addEventListener("input", () => setDirty(true)));
  async function pageSetup() {
    const c = Word.ctx(), S = c.sect;
    const sizes = Word.pageSizes;
    const curSize = Object.keys(sizes).find(k => { const [a, b] = sizes[k]; return (Math.abs(a - Math.min(S.w, S.h)) < 30 && Math.abs(b - Math.max(S.w, S.h)) < 30); }) || "A4";
    const cmv = t => (t / 567).toFixed(2).replace(/\.?0+$/, "");
    const r = await formDlg("Khổ giấy & lề", body => {
      const size = chips(Object.keys(sizes).map(k => [k, k]), curSize);
      const ori = chips([["portrait", "Dọc"], ["landscape", "Ngang"]], S.orient === "landscape" ? "landscape" : "portrait");
      const inp = v => h("input", { type: "number", step: "0.1", value: cmv(v) });
      const T = inp(S.top), B = inp(S.bottom), L = inp(S.left), R = inp(S.right);
      const pre = chips([["nd30", "Chuẩn văn bản HC (NĐ 30): trên 2 · dưới 2 · trái 3 · phải 1,5"], ["narrow", "Hẹp 1,27"], ["normal", "Thường 2,54"]], null);
      pre.addEventListener("click", () => { const v = pre.value(); const m = v === "nd30" ? [2, 2, 3, 1.5] : v === "narrow" ? [1.27, 1.27, 1.27, 1.27] : [2.54, 2.54, 2.54, 2.54]; [T.value, B.value, L.value, R.value] = m; });
      body.append(h("label", null, "Khổ giấy"), size, h("label", null, "Hướng giấy"), ori, h("label", null, "Lề (cm)"),
        h("div", { className: "row" }, h("div", null, "Trên", T), h("div", null, "Dưới", B)), h("div", { className: "row" }, h("div", null, "Trái", L), h("div", null, "Phải", R)), pre);
      return () => ({ size: size.value(), ori: ori.value(), m: [T.value, B.value, L.value, R.value].map(Number) });
    });
    if (!r) return;
    const [a, b] = sizes[r.size];
    S.orient = r.ori; S.w = r.ori === "landscape" ? b : a; S.h = r.ori === "landscape" ? a : b;
    [S.top, S.bottom, S.left, S.right] = r.m.map(v => Math.round(Math.max(0, v) * 567));
    c.contentW = Math.max(2000, S.w - S.left - S.right);
    setDirty(true); setWZoom(wZoom); toast("Đã đặt khổ " + r.size + (r.ori === "landscape" ? " ngang" : " dọc"));
  }
  function editHF(kind) {
    const H = Word.ensureHF(kind); showHF();
    setTimeout(() => { H.el.focus(); const s = getSelection(), r = document.createRange(); r.selectNodeContents(H.el.lastElementChild || H.el); r.collapse(false); s.removeAllRanges(); s.addRange(r); H.el.scrollIntoView({ block: "center" }); }, 50);
  }
  function insertPageNum(withTotal) {
    const H = Word.ensureHF("ftr"); showHF();
    const p = h("p", { style: "text-align:center" });
    if (withTotal) p.append("Trang ", Word.fieldSpan("PAGE", "[trang]"), " / ", Word.fieldSpan("NUMPAGES", "[tổng]"));
    else p.append(Word.fieldSpan("PAGE", "[số trang]"));
    const last = H.el.lastElementChild;
    if (last && !last.textContent.trim() && !last.querySelector("img,.raw")) last.replaceWith(p); else H.el.appendChild(p);
    setDirty(true); toast("Đã chèn số trang vào chân trang");
  }
  $("mPage").addEventListener("click", e => {
    const b = e.target.closest("button"); if (!b) return; closeMenus();
    switch (b.dataset.pg) {
      case "view": pageMode = !pageMode; try { localStorage.setItem("svbPageMode", pageMode ? "1" : "0"); } catch (er) { } setWZoom(1); toast(pageMode ? "Đang xem dạng trang in" : "Đang xem dạng đọc (chữ tự xuống dòng theo màn hình)"); break;
      case "setup": pageSetup(); break;
      case "hdr": editHF("hdr"); break;
      case "ftr": editHF("ftr"); break;
      case "pnum": insertPageNum(false); break;
      case "pnumOf": insertPageNum(true); break;
      case "break": exec("insertHTML", '<span class="pbr" contenteditable="false"></span>'); break;
    }
  });

  // ------------------------------------------------------------------ theo dõi thay đổi
  let track = false;
  const author = () => Word.author;
  try { const a = localStorage.getItem("svbAuthor"); if (a) Word.author = a; } catch (e) { }
  function mkIns(text) { const i = document.createElement("ins"); i.className = "tc"; i.dataset.au = author(); i.dataset.dt = Word.isoNow(); i.textContent = text; return i; }
  function inOwnIns(node) { const e = node && (node.nodeType === 3 ? node.parentElement : node); const i = e && e.closest && e.closest("ins.tc"); return i && doc.contains(i) && i.dataset.au === author() ? i : null; }
  // bọc phần chữ vừa gõ (đã nằm trong văn bản) vào <ins>
  function wrapTyped(len) {
    const s = getSelection(); if (!s.rangeCount || !len) return;
    const r = s.getRangeAt(0); const n = r.startContainer;
    if (n.nodeType !== 3 || inOwnIns(n)) return;
    const end = r.startOffset, start = Math.max(0, end - len);
    if (start === end) return;
    const mid = n.splitText(start); mid.splitText(end - start);
    const ins = mkIns(""); mid.replaceWith(ins); ins.appendChild(mid);
    const rr = document.createRange(); rr.setStart(mid, mid.data.length); rr.collapse(true); s.removeAllRanges(); s.addRange(rr);
  }
  let composing = false;
  doc.addEventListener("compositionstart", () => composing = true);
  doc.addEventListener("compositionend", e => { composing = false; if (track && e.data) { wrapTyped(e.data.length); edited(); } });
  doc.addEventListener("input", e => { if (track && !composing && e.inputType === "insertText" && e.data) wrapTyped(e.data.length); }, true);
  doc.addEventListener("beforeinput", e => {
    if (!track || !e.cancelable) return;
    const t = e.inputType;
    if (!/^delete/.test(t)) return;
    const s = getSelection(); if (!s.rangeCount) return;
    let r = s.getRangeAt(0).cloneRange();
    if (r.collapsed) {
      s.modify("extend", /Backward/.test(t) ? "backward" : "forward", /Word/.test(t) ? "word" : "character");
      r = s.getRangeAt(0).cloneRange();
    }
    if (r.collapsed) return;
    const blkA = r.startContainer.parentElement && r.startContainer.parentElement.closest("p,div,td,li,h1,h2,h3"), blkB = r.endContainer.parentElement && r.endContainer.parentElement.closest("p,div,td,li,h1,h2,h3");
    if (blkA !== blkB) return; // xóa qua nhiều đoạn: để mặc định
    e.preventDefault();
    if (inOwnIns(r.startContainer) && inOwnIns(r.endContainer) === inOwnIns(r.startContainer)) { r.deleteContents(); edited(); return; }
    if (r.startContainer.parentElement.closest("del.tc")) { s.collapse(r.startContainer, r.startOffset); return; }
    const frag = r.extractContents();
    frag.querySelectorAll && frag.querySelectorAll("ins.tc").forEach(i => { if (i.dataset.au === author()) i.remove(); });
    const d = document.createElement("del"); d.className = "tc"; d.dataset.au = author(); d.dataset.dt = Word.isoNow(); d.appendChild(frag);
    if (d.textContent) r.insertNode(d);
    const rr = document.createRange();
    if (/Backward/.test(t) && d.parentNode) rr.setStartBefore(d); else if (d.parentNode) rr.setStartAfter(d); else rr.setStart(r.startContainer, r.startOffset);
    rr.collapse(true); s.removeAllRanges(); s.addRange(rr);
    edited();
  });
  function unwrap(e) { e.replaceWith(...e.childNodes); }
  function changeAt() { const r = curRange(); if (!r) return null; let n = r.startContainer; if (n.nodeType === 3) n = n.parentNode; return n.closest ? n.closest("ins.tc,del.tc") : null; }
  let tcIdx = -1;
  $("mReview").addEventListener("click", async e => {
    const b = e.target.closest("button"); if (!b) return; closeMenus();
    switch (b.dataset.rv) {
      case "track": track = !track; $("rvTrack").textContent = track ? "✎ Tắt theo dõi thay đổi" : "✎ Bật theo dõi thay đổi"; toast(track ? "Đang ghi lại thay đổi (chữ thêm màu xanh, chữ xóa gạch đỏ)" : "Đã tắt theo dõi thay đổi"); break;
      case "next": { const all = doc.querySelectorAll("ins.tc,del.tc"); if (!all.length) return toast("Không có thay đổi nào"); tcIdx = (tcIdx + 1) % all.length; const x = all[tcIdx]; x.scrollIntoView({ block: "center" }); placeCaret(x); toast(`Thay đổi ${tcIdx + 1}/${all.length}: ${x.tagName === "INS" ? "thêm" : "xóa"} bởi ${x.dataset.au || "?"}`); break; }
      case "acceptHere": case "rejectHere": { const x = changeAt(); if (!x) return toast("Đặt con trỏ vào chữ được đánh dấu thay đổi"); op(() => { const acc = b.dataset.rv === "acceptHere"; if ((x.tagName === "INS") === acc) unwrap(x); else x.remove(); }); break; }
      case "acceptAll": case "rejectAll": { const acc = b.dataset.rv === "acceptAll"; const n = doc.querySelectorAll("ins.tc,del.tc").length; if (!n) return toast("Không có thay đổi nào"); op(() => doc.querySelectorAll("ins.tc,del.tc").forEach(x => { if ((x.tagName === "INS") === acc) unwrap(x); else x.remove(); })); toast((acc ? "Đã chấp nhận " : "Đã từ chối ") + n + " thay đổi"); break; }
      case "comment": addComment(); break;
      case "comments": listComments(); break;
      case "note": { const t = await promptDlg("Chú thích cuối trang", "Nội dung chú thích:", "", ""); if (!t) return; restoreSel(); const r = curRange(); op(() => { const sp = Word.newNote(t); const rr = r ? r.cloneRange() : null; if (rr) { rr.collapse(false); rr.insertNode(sp); } else doc.lastElementChild.appendChild(sp); Word.renumberNotes(doc); }); break; }
      case "toc": { restoreSel(); const bl = selBlocks(); op(() => { let at = bl[0]; while (at && at.parentElement !== doc) at = at.parentElement; const t = Word.buildToc(doc); if (at) at.before(t); else doc.prepend(t); }); toast("Đã chèn mục lục – Word sẽ tự điền số trang khi mở"); break; }
      case "tocUpd": { const t = doc.querySelector(".toc"); if (!t) return toast("Chưa có mục lục"); op(() => t.replaceWith(Word.buildToc(doc))); toast("Đã cập nhật mục lục"); break; }
      case "author": { const n = await promptDlg("Tên người sửa", "Tên hiện trong theo dõi thay đổi và ghi chú:", Word.author); if (n) { Word.author = n.trim(); try { localStorage.setItem("svbAuthor", Word.author); } catch (er) { } } break; }
    }
  });
  async function addComment() {
    restoreSel(); const r = curRange();
    if (!r || r.collapsed) return toast("Hãy bôi đen đoạn chữ cần ghi chú");
    const range = r.cloneRange();
    const t = await promptDlg("Thêm ghi chú", "Nội dung ghi chú:", "", "");
    if (!t) return;
    op(() => {
      const id = Word.newComment(t);
      const mk = (cls, txt) => { const e = document.createElement("span"); e.className = cls; e.contentEditable = "false"; e.dataset.cid = id; if (txt) e.textContent = txt; return e; };
      const end = range.cloneRange(); end.collapse(false); end.insertNode(mk("cmt", "💬")); end.insertNode(mk("cme"));
      const st = range.cloneRange(); st.collapse(true); st.insertNode(mk("cms"));
    });
  }
  async function commentDlg(cid) {
    const c = Word.ctx().comments.get(cid); if (!c) return;
    const r = await formDlg("Ghi chú", body => {
      const ta = h("textarea", { value: c.text || "" }); ta.style.height = "120px";
      body.append(h("div", { style: "color:#667;font-size:13px" }, (c.author || "?") + (c.date ? " · " + c.date.slice(0, 10).split("-").reverse().join("/") : "")), ta);
      return () => ({ text: ta.value });
    }, "Lưu", [{ t: "🗑 Xóa ghi chú", v: "del" }]);
    if (!r) return;
    const ctx = Word.ctx();
    if (r._btn === "del") { op(() => doc.querySelectorAll(`[data-cid="${cid}"]`).forEach(x => x.remove())); ctx.comments.delete(cid); ctx.commentsDirty = true; return; }
    if (r.text !== c.text) { c.text = r.text; c.edited = true; ctx.commentsDirty = true; setDirty(true); }
  }
  async function listComments() {
    const ctx = Word.ctx(), ids = Array.from(new Set(Array.from(doc.querySelectorAll(".cmt")).map(x => x.dataset.cid)));
    if (!ids.length) return toast("Văn bản chưa có ghi chú");
    await formDlg("Tất cả ghi chú (" + ids.length + ")", body => {
      const list = h("div", { className: "list" });
      ids.forEach(id => { const c = ctx.comments.get(id) || {}; list.appendChild(h("div", { on: { click: () => { $("dlg").classList.remove("show"); const x = doc.querySelector(`.cmt[data-cid="${id}"]`); if (x) { x.scrollIntoView({ block: "center" }); commentDlg(id); } } } }, h("b", null, (c.author || "?") + ": "), c.text || "")); });
      body.append(list); return null;
    }, false);
  }
  async function noteDlg(sp) {
    const ctx = Word.ctx(), id = sp.dataset.fid, n = ctx.notes.get(id) || { text: "" };
    const r = await formDlg("Chú thích cuối trang " + sp.textContent, body => { const ta = h("textarea", { value: n.text || "" }); ta.style.height = "120px"; body.append(ta); return () => ({ text: ta.value }); }, "Lưu", [{ t: "🗑 Xóa", v: "del" }]);
    if (!r) return;
    if (r._btn === "del") { op(() => { sp.remove(); Word.renumberNotes(doc); }); return; }
    n.text = r.text; n.edited = true; ctx.notes.set(id, n); ctx.notesDirty = true; Word.renumberNotes(doc); setDirty(true);
  }

  // ------------------------------------------------------------------ bảng nâng cao
  let cellPick = false;
  function grid(t) {
    const rows = Array.from(t.rows), occ = [];
    rows.forEach((tr, r) => { occ[r] = occ[r] || []; let c = 0; for (const td of tr.cells) { while (occ[r][c]) c++; const cs = td.colSpan || 1, rs = td.rowSpan || 1; for (let i = 0; i < rs && r + i < rows.length; i++) { occ[r + i] = occ[r + i] || []; for (let j = 0; j < cs; j++) occ[r + i][c + j] = { td, r0: r, c0: c }; } c += cs; } });
    return occ;
  }
  function posOf(occ, td) { for (let r = 0; r < occ.length; r++) for (let c = 0; c < (occ[r] || []).length; c++) if (occ[r][c] && occ[r][c].td === td) return { r, c }; return null; }
  function selectedCells() {
    const picked = Array.from(doc.querySelectorAll("td.csel,th.csel"));
    if (picked.length) return picked;
    const r = curRange(); if (!r || r.collapsed) return [];
    return Array.from(doc.querySelectorAll("td,th")).filter(td => r.intersectsNode(td));
  }
  function mergeCells() {
    const cells = selectedCells();
    if (cells.length < 2) { cellPick = true; toast("Chạm vào các ô cần gộp (ô được tô xanh), rồi mở Bảng → Gộp lần nữa", 4000); return; }
    const t = cells[0].closest("table"); if (cells.some(c => c.closest("table") !== t)) { toast("Các ô phải cùng một bảng"); return; }
    const occ = grid(t); let r1 = 1e9, c1 = 1e9, r2 = -1, c2 = -1;
    for (const td of cells) { const p = posOf(occ, td); if (!p) continue; r1 = Math.min(r1, p.r); c1 = Math.min(c1, p.c); r2 = Math.max(r2, p.r + (td.rowSpan || 1) - 1); c2 = Math.max(c2, p.c + (td.colSpan || 1) - 1); }
    op(() => {
      const master = occ[r1][c1].td, seen = new Set([master]);
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
        const o = occ[r] && occ[r][c]; if (!o || seen.has(o.td)) continue; seen.add(o.td);
        for (const ch of Array.from(o.td.childNodes)) if (ch.textContent.trim() || (ch.querySelector && ch.querySelector("img"))) master.appendChild(ch);
        o.td.remove();
      }
      master.colSpan = c2 - c1 + 1; master.rowSpan = r2 - r1 + 1;
      t.querySelectorAll("tr").forEach(tr => { if (!tr.cells.length) { /* hàng trống do gộp dọc */ } });
    });
    cellPick = false; doc.querySelectorAll(".csel").forEach(x => x.classList.remove("csel"));
    toast("Đã gộp ô");
  }
  function splitCell(td) {
    const cs = td.colSpan || 1, rs = td.rowSpan || 1;
    if (cs === 1 && rs === 1) { toast("Ô này chưa được gộp"); return; }
    const t = td.closest("table"), occ = grid(t), p = posOf(occ, td), rows = Array.from(t.rows);
    td.colSpan = 1; td.rowSpan = 1;
    for (let i = 1; i < cs; i++) td.after(newCell());
    for (let r = p.r + 1; r < p.r + rs; r++) {
      const tr = rows[r]; if (!tr) continue;
      let ref = null; for (const c of tr.cells) { const q = posOf(occ, c); if (q && q.c > p.c) { ref = c; break; } }
      for (let i = 0; i < cs; i++) { const n = newCell(); ref ? ref.before(n) : tr.appendChild(n); }
    }
  }
  async function shadeCells() {
    let cells = selectedCells(); if (!cells.length) { const c = curCellEl(); if (c) cells = [c]; }
    if (!cells.length) return toast("Đặt con trỏ trong ô hoặc chọn ô cần tô");
    const r = await formDlg("Tô màu ô", body => { const c = chips(COLORS, null); const inp = h("input", { type: "color", value: "#ffff00", style: "height:44px" }); body.append(c, h("label", null, "Hoặc chọn màu khác"), inp); let custom = false; inp.addEventListener("input", () => custom = true); return () => ({ v: custom ? inp.value : c.value() }); });
    if (!r || r.v === null) return;
    op(() => cells.forEach(td => td.style.backgroundColor = r.v || ""));
    doc.querySelectorAll(".csel").forEach(x => x.classList.remove("csel")); cellPick = false;
  }
  function ensureCols(t) {
    const occ = grid(t), n = Math.max(...occ.map(r => r.length));
    let cg = t.querySelector(":scope > colgroup");
    if (cg && cg.children.length === n) return Array.from(cg.children);
    const tw = t.getBoundingClientRect().width || 1;
    let ws = new Array(n).fill(100 / n);
    const r0 = occ[0] || [];
    if (r0.length === n && r0.every(o => o && (o.td.colSpan || 1) === 1)) ws = r0.map(o => o.td.getBoundingClientRect().width / tw * 100);
    if (cg) cg.remove();
    cg = document.createElement("colgroup"); ws.forEach(w => { const c = document.createElement("col"); c.style.width = w.toFixed(2) + "%"; cg.appendChild(c); });
    t.prepend(cg); delete t.dataset.w;
    return Array.from(cg.children);
  }
  function evenCols(t) { const cols = ensureCols(t); cols.forEach(c => c.style.width = (100 / cols.length).toFixed(3) + "%"); }
  function tableAdv(a, t, td) {
    switch (a) {
      case "split": splitCell(td); break;
      case "vtop": case "vmid": case "vbot": { let cells = selectedCells(); if (!cells.length) cells = [td]; cells.forEach(c => c.style.verticalAlign = a === "vtop" ? "" : a === "vmid" ? "middle" : "bottom"); break; }
      case "wider": case "narrower": {
        const cols = ensureCols(t), p = posOf(grid(t), td); if (!p) break;
        const ws = cols.map(c => parseFloat(c.style.width) || 100 / cols.length), d = a === "wider" ? 5 : -5;
        if (ws[p.c] + d < 3 || cols.length < 2) break;
        ws[p.c] += d; const others = ws.reduce((s, w, i) => i === p.c ? s : s + w, 0);
        ws.forEach((w, i) => { if (i !== p.c) ws[i] = w - d * w / others; });
        cols.forEach((c, i) => c.style.width = ws[i].toFixed(2) + "%"); delete t.dataset.w;
        break;
      }
      case "even": evenCols(t); break;
      case "cellBorder": { let cells = selectedCells(); if (!cells.length) cells = [td]; const v = td.dataset.cb === "1" ? "0" : td.dataset.cb === "0" ? null : "1"; cells.forEach(c => { if (v === null) delete c.dataset.cb; else c.dataset.cb = v; }); toast(v === "1" ? "Ô có viền" : v === "0" ? "Ô không viền" : "Ô theo viền của bảng"); break; }
      case "center": { const on = t.style.marginLeft !== "auto"; t.style.marginLeft = t.style.marginRight = on ? "auto" : ""; if (on && (parseFloat(t.style.width) || 100) >= 100) t.style.width = "90%"; break; }
    }
    doc.querySelectorAll(".csel").forEach(x => x.classList.remove("csel")); cellPick = false;
  }

  // menu Bảng
  function curCellEl() { const r = curRange(); if (!r) return null; let n = r.startContainer; if (n.nodeType === 3) n = n.parentNode; return n.closest ? n.closest("td,th") : null; }
  function newCell() { const td = document.createElement("td"); td.appendChild(Object.assign(document.createElement("p"), { innerHTML: "<br>" })); return td; }
  function fixCols(t) { evenCols(t); }
  $("mTable").addEventListener("click", async e => {
    const b = e.target.closest("button"); if (!b) return; closeMenus();
    const a = b.dataset.tb;
    if (a === "new") {
      const v = await promptDlg("Chèn bảng", "Số hàng × số cột (ví dụ 3x4):", "3x3");
      if (!v) return;
      const m = v.match(/(\d+)\s*[x×*,]\s*(\d+)/i); if (!m) return toast("Nhập dạng 3x4");
      const R = Math.min(200, +m[1]), C = Math.min(20, +m[2]);
      op(() => {
        const t = document.createElement("table"); t.dataset.b = "1"; const tb = document.createElement("tbody"); t.appendChild(tb);
        for (let i = 0; i < R; i++) { const tr = document.createElement("tr"); for (let j = 0; j < C; j++) tr.appendChild(newCell()); tb.appendChild(tr); }
        const after = document.createElement("p"); after.appendChild(document.createElement("br"));
        const bl = selBlocks(); let at = bl[bl.length - 1];
        while (at && at.parentElement !== doc) at = at.parentElement;
        if (at) { at.after(t); t.after(after); } else { doc.appendChild(t); doc.appendChild(after); }
        placeCaret(t.rows[0].cells[0].firstChild);
      });
      return;
    }
    if (a === "merge") { mergeCells(); return; }
    if (a === "shade") { shadeCells(); return; }
    const td = curCellEl() || doc.querySelector("td.csel"); if (!td) return toast("Hãy đặt con trỏ vào trong bảng");
    const tr = td.parentElement, t = td.closest("table"), idx = td.cellIndex;
    op(() => {
      switch (a) {
        case "rowBelow": case "rowAbove": { const n = document.createElement("tr"); for (const c of tr.cells) { const x = newCell(); if (c.colSpan > 1) x.colSpan = c.colSpan; n.appendChild(x); } a === "rowBelow" ? tr.after(n) : tr.before(n); break; }
        case "colRight": case "colLeft": for (const row of t.rows) { const x = newCell(); const ref = row.cells[Math.min(idx, row.cells.length - 1)]; if (!ref) row.appendChild(x); else a === "colRight" ? ref.after(x) : ref.before(x); } fixCols(t); break;
        case "delRow": if (t.rows.length <= 1) t.remove(); else tr.remove(); break;
        case "delCol": for (const row of Array.from(t.rows)) { const c = row.cells[Math.min(idx, row.cells.length - 1)]; if (c) c.remove(); } fixCols(t); if (!t.querySelector("td,th")) t.remove(); break;
        case "border": t.dataset.b = t.dataset.b === "1" ? "0" : "1"; t.querySelectorAll("td[data-cb],th[data-cb]").forEach(c => delete c.dataset.cb); break;
        case "delTable": t.remove(); break;
        default: tableAdv(a, t, td); break;
      }
    });
  });
  let pageMode = true;
  try { if (localStorage.getItem("svbPageMode") === "0") pageMode = false; } catch (e) { }
  function setWZoom(z) {
    wZoom = Math.max(0.4, Math.min(3, z));
    const s = $("wScale"), wrap = $("wWrap"), c = Word.ctx();
    s.style.transform = ""; wrap.classList.toggle("page", pageMode);
    const boxes = [doc, $("hdrBox"), $("ftrBox")];
    if (pageMode && c) {
      const S = c.sect, pw = S.w / 15, avail = (wrap.clientWidth || innerWidth) - 12;
      const zz = avail / pw * wZoom;
      s.style.zoom = zz; s.style.width = pw + "px";
      s.style.marginLeft = Math.max(0, ((wrap.clientWidth || innerWidth) - pw * zz) / 2 / zz) + "px";
      const L = S.left / 15 + "px", R = S.right / 15 + "px";
      doc.style.padding = `${Math.max(12, (S.top - S.header) / 15)}px ${R} 0 ${L}`;
      doc.style.setProperty("--mb", Math.max(20, (S.bottom - S.footer) / 15) + "px");
      doc.style.minHeight = (S.h / 15 - (S.top + S.bottom) / 15) + "px";
      $("hdrBox").style.padding = `${S.header / 15}px ${R} 6px ${L}`;
      // vạch ranh giới trang (như Word trên máy tính)
      const ch = (S.h - S.top - S.bottom) / 15, padT = Math.max(12, (S.top - S.header) / 15);
      doc.style.backgroundImage = `repeating-linear-gradient(to bottom, transparent 0, transparent ${ch - 2}px, #c3cad6 ${ch - 2}px, #c3cad6 ${ch}px)`;
      doc.style.backgroundPosition = `0 ${padT}px`; doc.style.backgroundOrigin = "border-box"; doc.style.backgroundColor = "#fff";
      doc.dataset.pageH = ch;
      $("ftrBox").style.padding = `6px ${R} ${S.footer / 15}px ${L}`;
    } else {
      s.style.zoom = wZoom === 1 ? "" : wZoom; s.style.width = ""; s.style.marginLeft = "";
      boxes.forEach(b => { b.style.padding = ""; b.style.minHeight = ""; });
      doc.style.backgroundImage = ""; delete doc.dataset.pageH;
    }
    updateStatus();
  }
  // kéo 2 ngón để phóng to / thu nhỏ trang
  (() => {
    let d0 = 0, z0 = 1, raf = 0;
    const dist = t => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
    const wrap = $("wWrap");
    wrap.addEventListener("touchstart", e => { if (e.touches.length === 2) { d0 = dist(e.touches); z0 = wZoom; } }, { passive: true });
    wrap.addEventListener("touchmove", e => {
      if (e.touches.length !== 2 || !d0) return;
      e.preventDefault();
      const z = z0 * dist(e.touches) / d0;
      if (!raf) raf = requestAnimationFrame(() => { raf = 0; const rel = wrap.scrollTop / Math.max(1, wrap.scrollHeight); setWZoom(z); wrap.scrollTop = rel * wrap.scrollHeight; });
    }, { passive: false });
    wrap.addEventListener("touchend", e => { if (e.touches.length < 2) d0 = 0; });
  })();
  $("wZoomIn").addEventListener("click", () => setWZoom(wZoom + 0.15));
  $("wZoomOut").addEventListener("click", () => setWZoom(wZoom - 0.15));

  function updateStatus() {
    if (!cur) return;
    if (cur.kind === "word") {
      clearTimeout(updateStatus.t);
      updateStatus.t = setTimeout(() => {
        const c = TextOps.countWords(doc.textContent);
        const ph = +doc.dataset.pageH, pages = ph ? Math.max(1, Math.ceil((doc.scrollHeight - 40) / ph)) : 0;
        $("status").textContent = (pages ? `≈ ${pages} trang · ` : "") + `${c.words.toLocaleString("vi")} từ · ${c.chars.toLocaleString("vi")} ký tự · ${doc.querySelectorAll("table").length} bảng · ${pageMode ? "dạng trang" : "dạng đọc"} ${Math.round(wZoom * 100)}%`;
      }, 300);
    } else {
      const i = Excel.info();
      let s = `${Excel.ws.name} · ${i.rows} hàng × ${i.cols} cột`;
      if (Excel.rng && i.selCount) s += ` · Tổng vùng chọn: ${Excel.fmtNumber(i.selSum, "#,##0.##")} (${i.selCount} số)`;
      $("status").textContent = s;
    }
  }

  // ================================================================ EXCEL
  // ================================================================ EXCEL nâng cao
  const xIn = $("xInput");
  // gợi ý hàm khi gõ công thức
  function showSuggest() {
    const box = $("xSuggest"), v = xIn.value, pos = xIn.selectionStart || v.length;
    if (v[0] !== "=") { box.classList.add("hidden"); return; }
    const before = v.slice(0, pos), m = before.match(/([A-Za-z][A-Za-z0-9.]*)$/);
    box.innerHTML = "";
    if (m && m[1].length >= 1 && !/[A-Z]+\d+$/i.test(m[1])) {
      const q = m[1].toUpperCase(), list = Formula.names.filter(n => n.startsWith(q)).slice(0, 8);
      list.forEach(n => box.appendChild(h("button", { on: { mousedown: e => e.preventDefault(), click: () => { const a = before.slice(0, before.length - m[1].length) + n + "(", rest = v.slice(pos); xIn.value = a + rest; xIn.focus(); xIn.setSelectionRange(a.length, a.length); showSuggest(); } } }, h("b", null, n), h("span", null, Formula.hint(n)))));
    } else {
      // đang ở trong hàm nào → hiện cú pháp
      let depth = 0, fn = null;
      for (let i = before.length - 1; i >= 0; i--) { const ch = before[i]; if (ch === ")") depth++; else if (ch === "(") { if (depth === 0) { const mm = before.slice(0, i).match(/([A-Za-z][A-Za-z0-9.]*)$/); fn = mm && mm[1].toUpperCase(); break; } depth--; } }
      if (fn) box.appendChild(h("button", { on: { mousedown: e => e.preventDefault() } }, h("b", null, fn), h("span", null, Formula.hint(fn) + " – chạm ô trên bảng để chèn địa chỉ")));
    }
    box.classList.toggle("hidden", !box.childNodes.length);
  }
  xIn.addEventListener("input", showSuggest);
  xIn.addEventListener("click", showSuggest);
  xIn.addEventListener("blur", () => setTimeout(() => $("xSuggest").classList.add("hidden"), 150));
  // đang gõ công thức: chạm ô → chèn địa chỉ ô (giữ bàn phím)
  let refStart = null;
  $("xGrid").addEventListener("pointerdown", e => {
    if (document.activeElement !== xIn || xIn.value[0] !== "=") return;
    const td = e.target.closest("td[data-r]"); if (!td) return;
    e.preventDefault(); e.stopPropagation();
    const addr = Excel.addrOf(+td.dataset.r, +td.dataset.c);
    const v = xIn.value, p = xIn.selectionStart || v.length, before = v.slice(0, p);
    let ins = addr;
    // chạm lần 2 ngay sau địa chỉ vừa chèn → thành vùng A1:B5
    if (refStart && before.endsWith(refStart)) { ins = refStart + ":" + addr; xIn.value = before.slice(0, before.length - refStart.length) + ins + v.slice(p); refStart = null; }
    else { xIn.value = before + ins + v.slice(p); refStart = addr; }
    const np = xIn.value.length - v.slice(p).length; xIn.setSelectionRange(np, np);
    const stop = ev => { ev.stopImmediatePropagation(); ev.preventDefault(); };
    $("xGrid").addEventListener("click", stop, { capture: true, once: true });
    showSuggest();
  }, true);
  xIn.addEventListener("keydown", () => { refStart = null; });
  $("xFx").addEventListener("click", async () => {
    const r = await formDlg("Chèn hàm", body => {
      const q = h("input", { placeholder: "Tìm hàm (vd: SUM, VLOOKUP, ngày…)" });
      const list = h("div", { className: "list" });
      let pick = null;
      const draw = () => { list.innerHTML = ""; const k = q.value.trim().toLowerCase(); Formula.names.filter(n => !k || n.toLowerCase().includes(k) || Formula.hint(n).toLowerCase().includes(k)).forEach(n => list.appendChild(h("div", { on: { click: () => { pick = n; $("dlg").querySelector(".primary").click(); } } }, h("b", null, n), " ", h("span", { style: "color:#778;font-size:12px" }, Formula.hint(n))))); };
      q.addEventListener("input", draw); draw();
      body.append(q, list);
      return () => pick;
    }, "Chọn");
    if (!r) return;
    const v = xIn.value; xIn.value = (v && v[0] === "=" ? v : "=") + r + "("; xIn.focus(); showSuggest();
  });

  Excel.mount($("xGrid"), $("xWrap"), () => {}, () => {}, col => filterDlg(col));
  // định dạng ô đầy đủ
  $("xFmt").addEventListener("click", async () => {
    const f = Excel.getFmt();
    const argb = c => c && c.argb ? "#" + c.argb.slice(-6) : null;
    const r = await formDlg("Định dạng ô", body => {
      const fonts = ["Calibri", "Arial", "Times New Roman", "Tahoma", "Verdana", "Cambria", "Courier New", "Segoe UI"];
      const fn = h("select"); fonts.concat(f.font.name && !fonts.includes(f.font.name) ? [f.font.name] : []).forEach(n => fn.appendChild(h("option", { value: n, textContent: n, selected: n === (f.font.name || "Calibri") })));
      const sz = h("input", { type: "number", value: f.font.size || 11, step: "0.5" });
      const cb = (t, on) => { const i = h("input", { type: "checkbox", checked: !!on }); return [h("label", { style: "display:inline-flex;gap:4px;margin-right:12px" }, i, t), i]; };
      const [lb, B] = cb("Đậm", f.font.bold), [li, I] = cb("Nghiêng", f.font.italic), [lu, U] = cb("Gạch chân", f.font.underline), [ls, S] = cb("Gạch ngang", f.font.strike), [lw, WR] = cb("Xuống dòng trong ô", f.alignment.wrapText);
      const fc = h("input", { type: "color", value: argb(f.font.color) || "#000000", style: "height:40px" });
      const ha = chips([["", "Chung"], ["left", "Trái"], ["center", "Giữa"], ["right", "Phải"], ["justify", "Đều"]], f.alignment.horizontal || "");
      const va = chips([["top", "Trên"], ["middle", "Giữa"], ["bottom", "Dưới"]], f.alignment.vertical === "center" ? "middle" : f.alignment.vertical || "bottom");
      const rot = chips([["0", "Ngang"], ["45", "Nghiêng 45°"], ["90", "Dọc lên"], ["-90", "Dọc xuống"], ["vertical", "Chồng dọc"]], String(f.alignment.textRotation || 0));
      const ind = h("input", { type: "number", min: 0, max: 15, value: f.alignment.indent || 0 });
      const bp = chips([["", "Giữ nguyên"], ["all", "Tất cả"], ["outer", "Viền ngoài"], ["inner", "Bên trong"], ["top", "Trên"], ["bottom", "Dưới"], ["left", "Trái"], ["right", "Phải"], ["none", "Bỏ viền"]], "");
      const bs = chips([["thin", "Mảnh"], ["medium", "Vừa"], ["thick", "Dày"], ["double", "Đôi"], ["dashed", "Nét đứt"], ["dotted", "Chấm"]], "thin");
      const bc = h("input", { type: "color", value: "#000000", style: "height:40px" });
      const curFill = f.fill && f.fill.fgColor ? argb(f.fill.fgColor) : null;
      const fl = chips([["keep", "Giữ nguyên"]].concat(COLORS.map(([v, t]) => [v, t])), "keep");
      const flc = h("input", { type: "color", value: curFill || "#ffff00", style: "height:40px" }); let flCustom = false; flc.addEventListener("input", () => flCustom = true);
      const nf = chips([["General", "Chung"], ["#,##0", "1.234"], ["#,##0.00", "1.234,56"], ["0%", "%"], ["0.00%", "%,00"], ["dd/mm/yyyy", "Ngày"], ["dd/mm/yyyy hh:mm", "Ngày giờ"], ["hh:mm", "Giờ"], ['#,##0 "đ"', "Tiền đ"], ["@", "Văn bản"]], f.numFmt);
      const nfc = h("input", { value: f.numFmt, placeholder: "Mã định dạng tùy chỉnh" });
      nf.addEventListener("click", () => { nfc.value = nf.value(); });
      body.append(
        h("label", null, "Phông chữ"), h("div", { className: "row" }, fn, sz), h("div", { style: "margin-top:6px" }, lb, li, lu, ls), h("label", null, "Màu chữ"), fc,
        h("label", null, "Căn ngang"), ha, h("label", null, "Căn dọc"), va, h("div", { style: "margin-top:6px" }, lw), h("label", null, "Hướng chữ"), rot, h("label", null, "Thụt lề"), ind,
        h("label", null, "Kẻ viền"), bp, bs, bc,
        h("label", null, "Màu nền ô"), fl, flc,
        h("label", null, "Định dạng số"), nf, nfc);
      return () => {
        const out = {
          font: { name: fn.value, size: +sz.value || 11, bold: B.checked, italic: I.checked, underline: U.checked, strike: S.checked, color: { argb: "FF" + fc.value.slice(1).toUpperCase() } },
          alignment: { horizontal: ha.value() || undefined, vertical: va.value(), wrapText: WR.checked, indent: +ind.value || undefined, textRotation: rot.value() === "vertical" ? "vertical" : (+rot.value() || undefined) }
        };
        if (bp.value()) out.border = { preset: bp.value(), style: bp.value() === "none" ? "none" : bs.value(), color: bc.value };
        if (flCustom) out.fill = flc.value; else if (fl.value() !== "keep") out.fill = fl.value();
        if (nfc.value !== f.numFmt) out.numFmt = nfc.value || "General";
        return out;
      };
    });
    if (r) Excel.applyFmt(r);
  });
  // lọc
  $("xFilter").addEventListener("click", () => {
    const m = Excel.startFilter();
    if (m === "off") toast("Đã tắt lọc, hiện lại tất cả dòng");
    else if (m) toast(m, 3000);
    else toast("Đã bật lọc – chạm nút ▾ ở dòng tiêu đề để lọc theo cột");
  });
  async function filterDlg(col) {
    const vals = Excel.filterValues(col), F_ = Excel.filt, cur_ = F_.sel.get(col);
    const r = await formDlg("Lọc cột " + Formula.colName(col), body => {
      const q = h("input", { placeholder: "Tìm giá trị…" });
      const list = h("div", { className: "list" }), boxes = [];
      vals.forEach(([v, n]) => { const c = h("input", { type: "checkbox", checked: !cur_ || cur_.has(v) }); boxes.push([v, c]); list.appendChild(h("div", null, h("label", { style: "display:flex;gap:8px;align-items:center;margin:0" }, c, (v === "" ? "(Trống)" : v), h("span", { style: "margin-left:auto;color:#889" }, n)))); });
      q.addEventListener("input", () => { const k = q.value.toLowerCase(); Array.from(list.children).forEach((d, i) => { d.style.display = !k || boxes[i][0].toLowerCase().includes(k) ? "" : "none"; }); });
      const all = h("button", { textContent: "Chọn tất cả", on: { click: () => boxes.forEach(([, c], i) => { if (list.children[i].style.display !== "none") c.checked = true; }) } });
      const none = h("button", { textContent: "Bỏ chọn hết", on: { click: () => boxes.forEach(([, c], i) => { if (list.children[i].style.display !== "none") c.checked = false; }) } });
      body.append(q, h("div", { className: "chips" }, all, none), list);
      return () => { const sel = new Set(boxes.filter(([, c]) => c.checked).map(([v]) => v)); return { sel: sel.size === boxes.length ? null : sel }; };
    }, "Lọc", [{ t: "A→Z", v: "asc" }, { t: "Z→A", v: "desc" }]);
    if (!r) return;
    if (r._btn) { const m = Excel.sortRange(col, r._btn === "desc"); if (m) toast(m); return; }
    const n = Excel.setFilter(col, r.sel);
    toast("Đang hiện " + n + " dòng");
  }
  // biểu đồ
  $("xChart").addEventListener("click", async () => {
    const data = Excel.chartData();
    if (!data) return toast("Chọn vùng dữ liệu (Dữ liệu → Chọn vùng): dòng đầu là tên cột, cột đầu là nhãn", 4000);
    let type = "column", title = "", svgText = "";
    const W = 640, H = 400;
    const r = await formDlg("Biểu đồ", body => {
      const tp = chips([["column", "Cột"], ["bar", "Thanh ngang"], ["line", "Đường"], ["pie", "Tròn"]], "column");
      const ti = h("input", { placeholder: "Tiêu đề biểu đồ" });
      const box = h("div", { className: "chartbox" });
      const draw = () => { type = tp.value(); title = ti.value; svgText = Chart.svg(type, data, title, W, H); box.innerHTML = svgText; };
      tp.addEventListener("click", draw); ti.addEventListener("input", draw); draw();
      body.append(tp, ti, box);
      return () => "insert";
    }, "Chèn vào trang tính", [{ t: "💾 Lưu ảnh", v: "png" }]);
    if (!r) return;
    const png = await Chart.toPng(svgText, W, H);
    if (r === "insert") { Excel.addImage(png, W * 0.75, H * 0.75); toast("Đã chèn biểu đồ (dạng ảnh) vào trang tính"); }
    else deliverFile((title || "BieuDo") + ".png", png, "image/png");
  });
  async function deliverFile(name, bytes, mime) {
    const b64 = u8ToB64(bytes);
    if (AND) { savingAs = { fmt: "__extra" }; AND.saveAs(name, mime, b64); }
    else if (IOS) window.webkit.messageHandlers.svb.postMessage({ act: "save", name, mime, b64 });
    else webDeliver(name, bytes, mime, false);
  }
  // định dạng có điều kiện
  async function cfDlg() {
    const r = await formDlg("Định dạng có điều kiện – vùng " + Excel.selRef(), body => {
      const kind = h("select");
      [["gt", "Giá trị lớn hơn…"], ["lt", "Giá trị nhỏ hơn…"], ["eq", "Giá trị bằng…"], ["between", "Giá trị nằm giữa…"], ["text", "Ô có chứa chữ…"], ["dup", "Giá trị bị trùng lặp"], ["top", "N giá trị lớn nhất"], ["bottom", "N giá trị nhỏ nhất"], ["above", "Trên trung bình"], ["scale", "Thang màu đỏ → vàng → xanh"]].forEach(([v, t]) => kind.appendChild(h("option", { value: v, textContent: t })));
      const a = h("input", { placeholder: "Giá trị" }), b = h("input", { placeholder: "đến giá trị" });
      const fill = chips(COLORS.slice(1), "#FFFF00"), font = chips([["", "Giữ màu chữ"], ["#C00000", "Chữ đỏ"], ["#006100", "Chữ xanh lá"], ["#0000FF", "Chữ xanh dương"]], "");
      const [lb, bold] = (() => { const i = h("input", { type: "checkbox" }); return [h("label", { style: "display:inline-flex;gap:6px" }, i, "Chữ đậm"), i]; })();
      const upd = () => { const k = kind.value; a.style.display = /dup|above|scale/.test(k) ? "none" : ""; b.style.display = k === "between" ? "" : "none"; a.placeholder = /top|bottom/.test(k) ? "Số lượng N (vd 10)" : k === "text" ? "Chữ cần tìm" : "Giá trị"; };
      kind.addEventListener("change", upd); upd();
      body.append(h("label", null, "Điều kiện"), kind, a, b, h("label", null, "Tô màu nền"), fill, h("label", null, "Màu chữ"), font, lb);
      return () => ({ kind: kind.value, a: a.value, b: b.value, fill: fill.value(), font: font.value(), bold: bold.checked });
    }, "Áp dụng", [{ t: "Xóa hết của trang", v: "clearAll" }]);
    if (!r) return;
    if (r._btn === "clearAll") { Excel.clearCF(true); toast("Đã xóa toàn bộ định dạng có điều kiện"); return; }
    Excel.addCF(r); toast("Đã áp dụng định dạng có điều kiện");
  }
  async function errorsDlg() {
    const list = Excel.formulaErrors();
    if (!list.length) return toast("Không thấy lỗi công thức nào ✔");
    await formDlg("Lỗi công thức (" + list.length + ")", body => {
      const box = h("div", { className: "list" });
      list.slice(0, 300).forEach(x => box.appendChild(h("div", { on: { click: () => { $("dlg").classList.remove("show"); const s = Excel.wb.getWorksheet(x.sheet); if (s !== Excel.ws) { Excel.showSheet(s); drawSheetTabs(); } Excel.select(x.r, x.c); } } },
        h("b", null, x.sheet + "!" + x.addr + " "), h("span", { style: "color:#c00" }, x.err || ("hàm chưa hỗ trợ: " + x.unknown.join(", "))), h("div", { style: "color:#667;font-size:12px" }, "=" + x.f))));
      body.append(h("div", { style: "font-size:13px;color:#556" }, "Chạm vào dòng để đến ô lỗi. Hàm chưa hỗ trợ vẫn giữ kết quả cũ và Excel sẽ tự tính lại khi mở."), box);
      return null;
    }, false);
  }
  $("mView").addEventListener("click", e => {
    const b = e.target.closest("button"); if (!b) return; closeMenus();
    const v = b.dataset.vw;
    if (v === "hideRows") Excel.hide("rows"); else if (v === "hideCols") Excel.hide("cols"); else if (v === "unhide") Excel.hide("all");
    else { Excel.freeze(v); toast(v === "none" ? "Đã bỏ cố định" : "Đã cố định – cuộn thử để xem"); }
  });
  async function excelPageDlg() {
    const P = Excel.getPage();
    const r = await formDlg("Thiết lập trang in", body => {
      const ori = chips([["portrait", "Dọc"], ["landscape", "Ngang"]], P.orientation);
      const pap = chips([["9", "A4"], ["8", "A3"], ["11", "A5"], ["1", "Letter"]], String(P.paperSize));
      const cm = v => (v * 2.54).toFixed(1);
      const inp = v => h("input", { type: "number", step: "0.1", value: cm(v) });
      const T = inp(P.margins.top), B = inp(P.margins.bottom), L = inp(P.margins.left), R = inp(P.margins.right);
      const ck = (t, on) => { const i = h("input", { type: "checkbox", checked: on }); return [h("label", { style: "display:flex;gap:6px" }, i, t), i]; };
      const [lf, fit] = ck("Thu nhỏ vừa 1 trang theo chiều ngang", P.fitToWidth), [lg, grid] = ck("In đường lưới ô", P.grid);
      const area = chips([["", "Toàn bộ trang tính"], [Excel.selRef(), "Vùng đang chọn (" + Excel.selRef() + ")"]], P.printArea ? P.printArea : "");
      const tt = h("input", { value: P.titles, placeholder: "Dòng tiêu đề lặp lại mỗi trang, vd 1:1 hoặc 1:2" });
      body.append(h("label", null, "Hướng giấy"), ori, h("label", null, "Khổ giấy"), pap, h("label", null, "Lề (cm)"), h("div", { className: "row" }, h("div", null, "Trên", T), h("div", null, "Dưới", B)), h("div", { className: "row" }, h("div", null, "Trái", L), h("div", null, "Phải", R)), lf, lg, h("label", null, "Vùng in"), area, h("label", null, "Lặp tiêu đề"), tt);
      return () => ({ orientation: ori.value(), paperSize: +pap.value(), fitToWidth: fit.checked, grid: grid.checked, margins: { top: +T.value / 2.54, bottom: +B.value / 2.54, left: +L.value / 2.54, right: +R.value / 2.54 }, printArea: area.value(), titles: tt.value.trim() ? "$" + tt.value.trim().replace(/\$/g, "").replace(":", ":$") : "" });
    }, "Lưu", [{ t: "🖨 In ngay", v: "print" }]);
    if (!r) return;
    if (r._btn === "print") { doPrint(); return; }
    Excel.setPage(r); setDirty(true); toast("Đã lưu thiết lập trang in");
  }
  Excel.mount($("xGrid"), $("xWrap"), () => { setDirty(true); updateStatus(); }, (mode) => {
    $("xSuggest").classList.add("hidden");
    const c = Excel.cur;
    $("xAddr").textContent = Formula.colName(c.c) + c.r;
    if (mode === "edit") { $("xInput").focus(); return; }
    $("xInput").value = Excel.editText(Excel.curCell());
    updateStatus();
    const cell = Excel.curCell();
    document.querySelectorAll("#xTools [data-x]").forEach(b => {
      const k = b.dataset.x; let on = false;
      if (cell) {
        if (k === "bold" || k === "italic" || k === "underline") on = !!(cell.font && cell.font[k]);
        else if (k === "left" || k === "center" || k === "right") on = !!(cell.alignment && cell.alignment.horizontal === k);
        else if (k === "wrap") on = !!(cell.alignment && cell.alignment.wrapText);
      }
      b.classList.toggle("on", on);
    });
  });
  function xCommit(move) {
    Excel.commit($("xInput").value);
    if (move) Excel.select(Excel.cur.r + 1, Excel.cur.c);
  }
  $("xOk").addEventListener("click", () => xCommit(true));
  $("xInput").addEventListener("keydown", e => {
    if (e.key === "Enter") { e.preventDefault(); xCommit(true); }
    else if (e.key === "Tab") { e.preventDefault(); Excel.commit($("xInput").value); Excel.select(Excel.cur.r, Excel.cur.c + 1); }
  });
  document.querySelectorAll("#xTools [data-x]").forEach(b => b.addEventListener("click", () => {
    const k = b.dataset.x; let msg = null;
    switch (k) {
      case "bold": case "italic": case "underline": Excel.toggleFont(k); break;
      case "left": case "center": case "right": Excel.align(k); break;
      case "wrap": Excel.wrapText(); break;
      case "merge": msg = Excel.mergeToggle(); break;
      case "border": Excel.border(); break;
      case "sum": msg = Excel.autoSum(); break;
      case "clear": Excel.clearSel(); break;
    }
    if (msg) toast(msg, 3000);
  }));
  $("xSize").addEventListener("change", e => Excel.fontSize(+e.target.value));
  $("xColor").addEventListener("input", e => Excel.fontColor(e.target.value));
  $("xFill").addEventListener("input", e => Excel.fill(e.target.value));
  $("xZoomIn").addEventListener("click", () => Excel.setZoom(Excel.zoom + 0.15));
  $("xZoomOut").addEventListener("click", () => Excel.setZoom(Excel.zoom - 0.15));
  $("mNumFmt").addEventListener("click", e => { const b = e.target.closest("button"); if (!b) return; closeMenus(); Excel.numFmt(b.dataset.nf); });
  $("mRowCol").addEventListener("click", e => { const b = e.target.closest("button"); if (!b) return; closeMenus(); Excel.rowCol(b.dataset.rc); });
  $("mData").addEventListener("click", async e => {
    const b = e.target.closest("button"); if (!b) return; closeMenus();
    let msg = null;
    switch (b.dataset.dt) {
      case "sortAsc": msg = Excel.sort(false); break;
      case "sortDesc": msg = Excel.sort(true); break;
      case "select": Excel.startSelect(); toast("Ô đầu: " + $("xAddr").textContent + " – giờ chạm vào ô cuối của vùng", 3000); break;
      case "selectAll": Excel.selectAll(); break;
      case "copy": { const t = Excel.copySel(); copyText(t); toast("Đã sao chép vùng chọn"); break; }
      case "paste": { let t = ""; try { if (AND) t = AND.paste(); else if (navigator.clipboard) t = await navigator.clipboard.readText(); } catch (er) { } msg = Excel.pasteAt(t); break; }
      case "newSheet": Excel.addSheet(); drawSheetTabs(); break;
      case "renameSheet": { const n = await promptDlg("Đổi tên trang tính", "", Excel.ws.name); if (n) { Excel.renameSheet(n); drawSheetTabs(); } break; }
      case "fillDown": msg = Excel.fillSeries("down", false); break;
      case "fillRight": msg = Excel.fillSeries("right", false); break;
      case "series": msg = Excel.fillSeries(Excel.selBox()[2] > Excel.selBox()[0] ? "down" : "right", true); break;
      case "cf": cfDlg(); break;
      case "cfClear": Excel.clearCF(false); toast("Đã xóa định dạng có điều kiện trong vùng chọn"); break;
      case "errors": errorsDlg(); break;
      case "delSheet": if (await confirmDlg("Xóa trang tính", "Xóa trang \"" + Excel.ws.name + "\"? Không hoàn tác được.", "Xóa")) { msg = Excel.delSheet(); drawSheetTabs(); } break;
    }
    if (msg) toast(msg, 3500);
  });
  function drawSheetTabs() {
    const box = $("xSheets"); box.innerHTML = "";
    Excel.wb.worksheets.forEach(s => {
      const b = document.createElement("button"); b.textContent = s.name; if (s === Excel.ws) b.className = "on";
      b.onclick = () => { Excel.showSheet(s); drawSheetTabs(); updateStatus(); };
      box.appendChild(b);
    });
    const add = document.createElement("button"); add.textContent = "＋"; add.onclick = () => { Excel.addSheet(); drawSheetTabs(); }; box.appendChild(add);
  }

  // ================================================================ menu
  function closeMenus() { document.querySelectorAll(".menu.show").forEach(m => m.classList.remove("show")); $("shade").classList.remove("show"); }
  function openMenu(id, anchor) {
    closeMenus();
    const m = $(id); m.classList.add("show"); $("shade").classList.add("show");
    const r = anchor.getBoundingClientRect(), mw = m.offsetWidth, mh = m.offsetHeight;
    let x = Math.min(r.left, innerWidth - mw - 6), y = r.bottom + 4;
    if (y + mh > innerHeight - 6) y = Math.max(6, innerHeight - mh - 6);
    m.style.left = Math.max(6, x) + "px"; m.style.top = y + "px";
  }
  $("shade").addEventListener("click", () => { closeMenus(); closeSheets(); });
  document.querySelectorAll("[data-menu]").forEach(b => b.addEventListener("click", () => openMenu(b.dataset.menu, b)));
  $("btnMenu").addEventListener("click", e => {
    $("actExportOther").style.display = "";
    document.querySelector('#mMain [data-act="print"]').style.display = "";
    document.querySelector('#mMain [data-act="exit"]').style.display = IOS ? "none" : "";
    openMenu("mMain", e.currentTarget);
  });
  $("mMain").addEventListener("click", async e => {
    const b = e.target.closest("button"); if (!b) return; closeMenus();
    switch (b.dataset.act) {
      case "saveAs": save(true); break;
      case "exportOther": {
        document.querySelectorAll("#mExport [data-ex]").forEach(x => { const f = x.dataset.ex; x.style.display = (cur.kind === "word" ? ["docx", "txt", "html"] : ["xlsx", "csv", "txt"]).includes(f) || (f === "txt") ? "" : "none"; });
        openMenu("mExport", $("btnMenu")); break;
      }
      case "share": share(); break;
      case "find": openFind(); break;
      case "quick": openQuick(); break;
      case "copyAll": copyText(cur.kind === "word" ? Word.plainText(doc) : Excel.plainText()); toast("Đã sao chép toàn bộ chữ"); break;
      case "print": doPrint(); break;
      case "pageSetup": if (cur.kind === "excel") excelPageDlg(); else pageSetup(); break;
      case "info": showInfo(); break;
      case "close": closeFile(); break;
      case "exit": exitApp(); break;
    }
  });
  $("mExport").addEventListener("click", e => { const b = e.target.closest("button"); if (!b) return; closeMenus(); save(true, b.dataset.ex); });
  function copyText(t) {
    if (AND) { AND.copy(t); return; }
    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(t).catch(() => fallbackCopy(t)); else fallbackCopy(t);
  }
  function fallbackCopy(t) { const a = document.createElement("textarea"); a.value = t; document.body.appendChild(a); a.select(); document.execCommand("copy"); a.remove(); }
  function showInfo() {
    if (cur.kind === "word") {
      const c = TextOps.countWords(doc.textContent);
      dialog("Thông tin văn bản", `Tên file: ${cur.name}\nSố từ: ${c.words.toLocaleString("vi")}\nSố ký tự (có khoảng trắng): ${c.chars.toLocaleString("vi")}\nSố ký tự (không khoảng trắng): ${c.charsNoSpace.toLocaleString("vi")}\nSố đoạn: ${TextOps.leafBlocks(doc).length.toLocaleString("vi")}\nSố bảng: ${doc.querySelectorAll("table").length}\nSố ảnh: ${doc.querySelectorAll("img").length}`, [{ t: "OK" }]);
    } else {
      const i = Excel.info();
      dialog("Thông tin bảng tính", `Tên file: ${cur.name}\nSố trang tính: ${i.sheets}\nTrang hiện tại: ${Excel.ws.name}\nVùng dữ liệu: ${i.rows} hàng × ${i.cols} cột\nSố ô có dữ liệu: ${i.cells.toLocaleString("vi")}\nSố ô công thức: ${i.formulas}` + (i.selCount ? `\nTổng vùng chọn: ${Excel.fmtNumber(i.selSum, "#,##0.##")}` : ""), [{ t: "OK" }]);
    }
  }
  function doPrint() {
    document.querySelectorAll("#printArea,#printCss").forEach(x => x.remove());
    const st = document.createElement("style"); st.id = "printCss";
    if (cur.kind === "excel") {
      const P = Excel.printHtml();
      const area = document.createElement("div"); area.id = "printArea"; area.innerHTML = P.html;
      if (P.fit) { area.style.width = "100%"; const t = area.firstElementChild; t.style.width = "100%"; }
      st.textContent = P.page + "@media print{body>*:not(#printArea){display:none!important}#printArea{display:block!important}}";
      document.body.appendChild(area);
    } else {
      const S = Word.ctx() ? Word.ctx().sect : { w: 11906, h: 16838, top: 1134, bottom: 1134, left: 1701, right: 1134 };
      const mm = t => (t / 56.7).toFixed(1) + "mm";
      st.textContent = `@page{size:${mm(S.w)} ${mm(S.h)};margin:${mm(S.top)} ${mm(S.right)} ${mm(S.bottom)} ${mm(S.left)}}@media print{#wScale{zoom:1!important;width:auto!important;margin:0!important}.doc{padding:0!important;box-shadow:none!important;min-height:0!important}}`;
    }
    document.head.appendChild(st);
    setTimeout(() => {
      if (AND && AND.print) AND.print(baseName(cur.name));
      else if (IOS) window.webkit.messageHandlers.svb.postMessage({ act: "print", name: baseName(cur.name) });
      else window.print();
    }, 100);
    toast("Trong hộp thoại in, chọn \"Lưu dưới dạng PDF\" để xuất PDF", 3500);
  }
  async function closeFile() {
    if (dirty && !(await confirmDlg("Chưa lưu", "Đóng file mà không lưu thay đổi?", "Đóng, không lưu"))) return;
    goHome();
  }
  async function exitApp() {
    if (dirty && !(await confirmDlg("Chưa lưu", "Thoát mà không lưu thay đổi?", "Thoát"))) return;
    if (AND) AND.exit(); else window.close();
  }

  // ================================================================ tìm & thay thế
  let hits = [], hitIdx = -1;
  function closeSheets() { document.querySelectorAll(".sheet.show").forEach(s => s.classList.remove("show")); $("shade").classList.remove("show"); clearFind(); }
  document.querySelectorAll("[data-close]").forEach(b => b.addEventListener("click", closeSheets));
  function openFind() {
    closeSheets(); $("findSheet").classList.add("show");
    const r = curRange(); if (cur.kind === "word" && r && !r.collapsed && r.toString().length < 80) $("fFind").value = r.toString();
    setTimeout(() => $("fFind").focus(), 80); doFind();
  }
  function rx() { const q = $("fFind").value; if (!q) return null; try { return TextOps.buildRegex(q, $("fCase").checked, $("fWord").checked); } catch (e) { return null; } }
  function clearFind() { hits = []; hitIdx = -1; if (window.CSS && CSS.highlights) { CSS.highlights.delete("fh"); CSS.highlights.delete("fhc"); } }
  function doFind(keepIdx) {
    const re = rx(); hits = []; if (!re) { $("fRes").textContent = ""; clearFind(); return; }
    if (cur.kind === "word") hits = TextOps.findAll(doc, re); else hits = Excel.findAll(re);
    if (!keepIdx || hitIdx >= hits.length) hitIdx = hits.length ? 0 : -1;
    paintHits();
  }
  function paintHits() {
    $("fRes").textContent = hits.length ? `Tìm thấy ${hits.length} kết quả` + (hitIdx >= 0 ? ` – đang ở ${hitIdx + 1}` : "") : "Không tìm thấy";
    if (cur.kind === "word") {
      if (window.CSS && CSS.highlights && window.Highlight) {
        const all = hits.slice(0, 3000).map(TextOps.rangeOf).filter(Boolean);
        CSS.highlights.set("fh", new Highlight(...all));
        const c = hitIdx >= 0 ? TextOps.rangeOf(hits[hitIdx]) : null;
        if (c) CSS.highlights.set("fhc", new Highlight(c)); else CSS.highlights.delete("fhc");
      }
      if (hitIdx >= 0) { const r = TextOps.rangeOf(hits[hitIdx]); if (r) { const rect = r.getBoundingClientRect(), wr = $("wWrap"), box = wr.getBoundingClientRect(); wr.scrollTop += rect.top - box.top - box.height / 3; } }
    } else if (hitIdx >= 0) Excel.select(hits[hitIdx].r, hits[hitIdx].c);
  }
  $("fFind").addEventListener("input", () => doFind());
  $("fCase").addEventListener("change", () => doFind());
  $("fWord").addEventListener("change", () => doFind());
  $("fNext").addEventListener("click", () => { if (!hits.length) return doFind(); hitIdx = (hitIdx + 1) % hits.length; paintHits(); });
  $("fPrev").addEventListener("click", () => { if (!hits.length) return doFind(); hitIdx = (hitIdx - 1 + hits.length) % hits.length; paintHits(); });
  $("fOne").addEventListener("click", () => {
    if (hitIdx < 0) return;
    const re = rx();
    if (cur.kind === "word") op(() => TextOps.replaceHit(hits[hitIdx], $("fRepl").value));
    else { Excel.replaceIn(hits[hitIdx], re, $("fRepl").value); setDirty(true); Excel.render(); }
    doFind(true);
  });
  $("fAll").addEventListener("click", () => {
    const re = rx(); if (!re) return;
    const n = cur.kind === "word" ? op(() => TextOps.replaceAll(doc, re, $("fRepl").value)) : Excel.replaceAll(re, $("fRepl").value);
    toast(`Đã thay ${n} chỗ`); doFind();
  });
  if (window.CSS && CSS.highlights) {
    const st = document.createElement("style"); st.textContent = "::highlight(fh){background:#ffe066}::highlight(fhc){background:#ff9f1c;color:#000}"; document.head.appendChild(st);
  }

  // ================================================================ xử lý nhanh
  let quickRange = null;
  function openQuick() {
    closeSheets();
    const r = cur.kind === "word" ? curRange() : null;
    quickRange = r && !r.collapsed ? r.cloneRange() : null;
    const scope = cur.kind === "word" ? (quickRange ? "<b>phần chữ đang bôi đen</b>" : "<b>toàn bộ văn bản</b> (bôi đen một đoạn để chỉ xử lý phần đó)") : (Excel.rng ? "<b>vùng ô đang chọn</b>" : "<b>toàn bộ trang tính</b> (chọn vùng để chỉ xử lý vùng đó)");
    $("qScope").innerHTML = "Áp dụng cho: " + scope;
    $("qRes").textContent = "";
    $("quickSheet").classList.add("show");
  }
  const QNAME = { spaces: "Xóa khoảng trắng thừa", punct: "Chuẩn hóa dấu câu", blank: "Xóa dòng trống", join: "Gộp dòng", sentence: "Viết hoa đầu câu", upper: "IN HOA", lower: "in thường", title: "Viết Hoa Mỗi Từ", nfc: "Sửa dấu tiếng Việt", tcvn3: "Đổi TCVN3 → Unicode", unaccent: "Bỏ dấu", quotes: "Đổi ngoặc kép", all: "Làm sạch tất cả" };
  function runQuick(q) {
    let n;
    if (cur.kind === "word") {
      const t0 = performance.now();
      n = op(() => TextOps.onDom(q, doc, quickRange).count);
      if (q === "tcvn3") syncToolbar();
      $("qRes").textContent = `✔ ${QNAME[q]}: ${n} chỗ đã sửa (${Math.round(performance.now() - t0)} ms). Bấm ↶ để hoàn tác.`;
    } else {
      n = Excel.textOp(q);
      $("qRes").textContent = `✔ ${QNAME[q]}: ${n} ô đã sửa. Bấm ↶ để hoàn tác.`;
    }
  }
  document.querySelectorAll("[data-q]").forEach(b => b.addEventListener("click", () => runQuick(b.dataset.q)));

  // ================================================================ thanh trên
  $("btnSave").addEventListener("click", () => save(false));
  $("btnUndo").addEventListener("click", () => {
    if (cur.kind === "excel") { if (!Excel.undo()) toast("Không còn gì để hoàn tác"); return; }
    if (hist.timer) hSnap();
    if (hist.idx > 0) hRestore(hist.idx - 1); else toast("Không còn gì để hoàn tác");
  });
  $("btnRedo").addEventListener("click", () => {
    if (cur.kind === "excel") { if (!Excel.redo()) toast("Không còn gì để làm lại"); return; }
    if (hist.idx < hist.stack.length - 1) hRestore(hist.idx + 1);
  });
  $("btnBack").addEventListener("click", closeFile);
  $("btnOpen").addEventListener("click", pickFile);
  $("btnNewWord").addEventListener("click", newWord);
  $("btnNewExcel").addEventListener("click", newExcel);
  $("btnQuickText").addEventListener("click", quickText);
  $("btnExitHome").addEventListener("click", exitApp);
  if (IOS || (!AND && !window.matchMedia("(display-mode: standalone)").matches)) $("btnExitHome").style.display = "none";

  // nút Back của Android
  window.onBack = function () {
    if ($("dlg").classList.contains("show")) { $("dlg").classList.remove("show"); return true; }
    if (document.querySelector(".menu.show")) { closeMenus(); return true; }
    if (document.querySelector(".sheet.show")) { closeSheets(); return true; }
    if ($("editor").classList.contains("show")) { closeFile(); return true; }
    return false;
  };
  window.addEventListener("beforeunload", e => { if (dirty && !AND && !IOS) { e.preventDefault(); e.returnValue = ""; } });
  // phím tắt khi có bàn phím
  document.addEventListener("keydown", e => {
    if (!(e.ctrlKey || e.metaKey) || !cur) return;
    const k = e.key.toLowerCase();
    if (k === "s") { e.preventDefault(); save(false); }
    else if (k === "f" || k === "h") { e.preventDefault(); openFind(); }
    else if (k === "z" && cur.kind === "word") { e.preventDefault(); $("btnUndo").click(); }
    else if (k === "y" && cur.kind === "word") { e.preventDefault(); $("btnRedo").click(); }
  });

  // ================================================================ gần đây (Android)
  function loadRecent() {
    const box = $("recent"); box.innerHTML = "";
    if (!AND) return;
    let list = []; try { list = JSON.parse(AND.recentList()); } catch (e) { }
    $("recentTitle").classList.toggle("hidden", !list.length);
    list.forEach(it => {
      const b = document.createElement("button"); b.className = "rec";
      const ext = extOf(it.name), x = /xls|csv/.test(ext);
      b.innerHTML = `<span class="ext ${x ? "x" : ""}">${(ext || "?").toUpperCase()}</span><span class="nm"></span>`;
      b.querySelector(".nm").textContent = it.name;
      b.onclick = () => AND.openUri(it.uri);
      box.appendChild(b);
    });
  }
  $("btnClearRecent").addEventListener("click", () => { if (AND) { AND.clearRecent(); loadRecent(); } });

  // khởi động
  $("ver").textContent = "Phiên bản " + (AND ? AND.version() : (window.SVB_VERSION || "web")) + " · chạy offline";
  loadRecent();
  if (AND && AND.hasPending && AND.hasPending()) window.onNativeOpened();
  if (IOS) window.webkit.messageHandlers.svb.postMessage({ act: "ready" });
  window.SVB = { openBytes, get cur() { return cur; }, save, buildBytes };
})();
