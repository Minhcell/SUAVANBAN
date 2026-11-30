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
    if (ext === "csv") return "csv";
    if (ext === "xls" || ext === "xlsx") return "xls"; // xls dạng html
    return "txt";
  }
  async function openBytes(name, bytes, uri) {
    if (dirty && cur && !(await confirmDlg("Chưa lưu", "File đang mở có thay đổi chưa lưu. Bỏ thay đổi và mở file mới?", "Bỏ, mở file mới"))) { busy(false); return; }
    const ext = extOf(name), kind = sniff(bytes, ext);
    hist.stack = []; hist.idx = -1;
    if (kind === "docx" || kind === "doc" || kind === "txt") {
      cur = { kind: "word", name, fmt: "docx", uri };
      let note = null;
      if (kind === "docx") {
        const r = await Word.load(bytes, doc);
        if (r.fonts) note = "tcvn3";
      } else if (kind === "doc") {
        const text = Word.docText(bytes);
        await Word.loadPlainText(text, doc);
        cur.name = baseName(name) + ".docx"; cur.needSaveAs = true;
        note = TextOps.looksTcvn3(text) ? "tcvn3doc" : "doc";
      } else {
        let text = new TextDecoder("utf-8").decode(bytes);
        if (text.includes("�")) text = new TextDecoder("windows-1258").decode(bytes);
        await Word.loadPlainText(text.replace(/^﻿/, ""), doc);
        cur.fmt = "txt";
        if (TextOps.looksTcvn3(text)) note = "tcvn3";
      }
      setMode("word"); setWZoom(wZoom);
      wordAfterLoad();
      if (note === "doc" || note === "tcvn3doc") banner("File .doc cũ: đã lấy phần chữ (định dạng không giữ được). Khi lưu sẽ thành file .docx mới.");
      if (note === "tcvn3" || note === "tcvn3doc") setTimeout(() => banner("Văn bản dùng font TCVN3 (.VnTime) – chữ có thể bị lỗi. Chuyển sang Unicode?", [{ t: "Chuyển ngay", f: () => { runQuick("tcvn3"); banner(null); } }]), 50);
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
      if (fmt === "docx") return await Word.save(doc);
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
  function wordAfterLoad() { hSnap(); updateStatus(); clearFind(); }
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
    let w = im.naturalWidth || 400, h = im.naturalHeight || 300;
    const max = 600; if (w > max) { h = Math.round(h * max / w); w = max; }
    exec("insertHTML", `<img src="${url}" width="${w}" height="${h}">`);
  });
  // chạm vào ảnh → đổi cỡ / xóa
  doc.addEventListener("click", async e => {
    const img = e.target.closest("img"); if (!img || img.closest(".raw")) return;
    doc.querySelectorAll("img.sel").forEach(x => x.classList.remove("sel")); img.classList.add("sel");
    const w0 = +img.getAttribute("width") || img.naturalWidth, h0 = +img.getAttribute("height") || img.naturalHeight;
    const v = await dialog("Ảnh", "Chọn cỡ ảnh (theo bề ngang trang)", [{ t: "25%", v: 0.25 }, { t: "50%", v: 0.5 }, { t: "75%", v: 0.75 }, { t: "100%", v: 1 }, { t: "🗑 Xóa", v: "del" }, { t: "Đóng", v: null }]);
    img.classList.remove("sel");
    if (v === null) return;
    op(() => {
      if (v === "del") { img.remove(); return; }
      const W = 600 * v; img.setAttribute("width", Math.round(W)); img.setAttribute("height", Math.round(h0 * W / (w0 || W)));
    });
  });
  // menu Bảng
  function curCellEl() { const r = curRange(); if (!r) return null; let n = r.startContainer; if (n.nodeType === 3) n = n.parentNode; return n.closest ? n.closest("td,th") : null; }
  function newCell() { const td = document.createElement("td"); td.appendChild(Object.assign(document.createElement("p"), { innerHTML: "<br>" })); return td; }
  function fixCols(t) {
    const cg = t.querySelector(":scope > colgroup");
    if (cg) cg.remove();
    delete t.dataset.w;
  }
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
    const td = curCellEl(); if (!td) return toast("Hãy đặt con trỏ vào trong bảng");
    const tr = td.parentElement, t = td.closest("table"), idx = td.cellIndex;
    op(() => {
      switch (a) {
        case "rowBelow": case "rowAbove": { const n = document.createElement("tr"); for (const c of tr.cells) { const x = newCell(); if (c.colSpan > 1) x.colSpan = c.colSpan; n.appendChild(x); } a === "rowBelow" ? tr.after(n) : tr.before(n); break; }
        case "colRight": case "colLeft": for (const row of t.rows) { const x = newCell(); const ref = row.cells[Math.min(idx, row.cells.length - 1)]; if (!ref) row.appendChild(x); else a === "colRight" ? ref.after(x) : ref.before(x); } fixCols(t); break;
        case "delRow": if (t.rows.length <= 1) t.remove(); else tr.remove(); break;
        case "delCol": for (const row of Array.from(t.rows)) { const c = row.cells[Math.min(idx, row.cells.length - 1)]; if (c) c.remove(); } fixCols(t); if (!t.querySelector("td,th")) t.remove(); break;
        case "border": t.dataset.b = t.dataset.b === "1" ? "0" : "1"; t.querySelectorAll("td[data-cb],th[data-cb]").forEach(c => delete c.dataset.cb); break;
        case "delTable": t.remove(); break;
      }
    });
  });
  function setWZoom(z) {
    wZoom = Math.max(0.5, Math.min(2.5, z));
    const s = $("wScale"); s.style.transform = wZoom === 1 ? "" : `scale(${wZoom})`; s.style.width = (100 / wZoom) + "%";
  }
  $("wZoomIn").addEventListener("click", () => setWZoom(wZoom + 0.15));
  $("wZoomOut").addEventListener("click", () => setWZoom(wZoom - 0.15));

  function updateStatus() {
    if (!cur) return;
    if (cur.kind === "word") {
      clearTimeout(updateStatus.t);
      updateStatus.t = setTimeout(() => {
        const c = TextOps.countWords(doc.textContent);
        $("status").textContent = `${c.words.toLocaleString("vi")} từ · ${c.chars.toLocaleString("vi")} ký tự · ${doc.querySelectorAll("table").length} bảng · thu phóng ${Math.round(wZoom * 100)}%`;
      }, 300);
    } else {
      const i = Excel.info();
      let s = `${Excel.ws.name} · ${i.rows} hàng × ${i.cols} cột`;
      if (Excel.rng && i.selCount) s += ` · Tổng vùng chọn: ${Excel.fmtNumber(i.selSum, "#,##0.##")} (${i.selCount} số)`;
      $("status").textContent = s;
    }
  }

  // ================================================================ EXCEL
  Excel.mount($("xGrid"), $("xWrap"), () => { setDirty(true); updateStatus(); }, (mode) => {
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
    let area = null;
    if (cur.kind === "excel") {
      area = document.createElement("div"); area.id = "printArea";
      const ws = Excel.ws, t = document.createElement("table"); t.style.cssText = "border-collapse:collapse;font-family:Arial;font-size:10pt";
      for (let r = 1; r <= ws.rowCount; r++) { const tr = t.insertRow(); for (let c = 1; c <= ws.columnCount; c++) { const td = tr.insertCell(); td.textContent = Excel.textOf(ws.findCell(r, c)); td.style.cssText = "border:1px solid #999;padding:2px 4px"; } }
      area.appendChild(t);
      const st = document.createElement("style"); st.id = "printCss"; st.textContent = "@media print{body>*:not(#printArea){display:none!important}#printArea{display:block!important}}#printArea{display:none}";
      document.head.appendChild(st); document.body.appendChild(area);
    }
    if (AND && AND.print) AND.print(baseName(cur.name));
    else if (IOS) window.webkit.messageHandlers.svb.postMessage({ act: "print", name: baseName(cur.name) });
    else window.print();
    if (area) setTimeout(() => { area.remove(); const s = $("printCss"); if (s) s.remove(); }, 8000);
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
