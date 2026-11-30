/* Xử lý nhanh văn bản – dùng chung cho Word (trên cây DOM, giữ định dạng) và chữ thường (Excel, ô dán chữ). */
(function () {
  "use strict";

  // ---------- Bảng mã TCVN3 (ABC) → Unicode ----------
  const TCVN3 = {
    "¸":"á","µ":"à","¶":"ả","·":"ã","¹":"ạ",
    "¨":"ă","¾":"ắ","»":"ằ","¼":"ẳ","½":"ẵ","Æ":"ặ",
    "©":"â","Ê":"ấ","Ç":"ầ","È":"ẩ","É":"ẫ","Ë":"ậ",
    "®":"đ",
    "Ð":"é","Ì":"è","Î":"ẻ","Ï":"ẽ","Ñ":"ẹ",
    "ª":"ê","Õ":"ế","Ò":"ề","Ó":"ể","Ô":"ễ","Ö":"ệ",
    "Ý":"í","×":"ì","Ø":"ỉ","Ü":"ĩ","Þ":"ị",
    "ã":"ó","ß":"ò","á":"ỏ","â":"õ","ä":"ọ",
    "«":"ô","è":"ố","å":"ồ","æ":"ổ","ç":"ỗ","é":"ộ",
    "¬":"ơ","í":"ớ","ê":"ờ","ë":"ở","ì":"ỡ","î":"ợ",
    "ó":"ú","ï":"ù","ñ":"ủ","ò":"ũ","ô":"ụ",
    "­":"ư","ø":"ứ","õ":"ừ","ö":"ử","÷":"ữ","ù":"ự",
    "ý":"ý","ú":"ỳ","û":"ỷ","ü":"ỹ","þ":"ỵ",
    "¡":"Ă","¢":"Â","£":"Ê","¤":"Ô","¥":"Ơ","¦":"Ư","§":"Đ"
  };
  const TCVN3_RE = new RegExp("[" + Object.keys(TCVN3).join("").replace(/[\]\\^-]/g, "\\$&") + "]", "g");
  // ký tự chỉ có trong TCVN3 (không xuất hiện trong chữ Việt Unicode)
  const ONLY = Object.keys(TCVN3).filter(c => !"àáâãèéêìíòóôõùúýÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚÝ".includes(c)).join("").replace(/[\]\\^-]/g, "\\$&");
  const ONLY_RE = new RegExp("[" + ONLY + "]");
  const UNI_VN = /[\u0102\u0103\u0110\u0111\u0128\u0129\u0168\u0169\u01A0\u01A1\u01AF\u01B0\u1EA0-\u1EF9]/;
  const tcvn3Raw = s => s.replace(TCVN3_RE, c => TCVN3[c]);
  // dòng toàn TCVN3 → đổi cả dòng; dòng lẫn Unicode → chỉ đổi những từ chắc chắn là TCVN3
  const tcvn3 = s => (ONLY_RE.test(s) && !UNI_VN.test(s)) ? tcvn3Raw(s) : s.replace(new RegExp("[^\\s]*[" + ONLY + "][^\\s]*", "g"), tcvn3Raw);
  const looksTcvn3 = s => { const m = s.match(new RegExp("[" + ONLY + "]", "g")); return !!m && m.length >= 2; };
  const isVnFont = f => /^\s*["']?\.?vn/i.test(f || "");
  const isVnUpperFont = f => /^\s*["']?\.?vn[a-z0-9]*h\b/i.test(f || "");

  const unaccent = s => s.normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/đ/g, "d").replace(/Đ/g, "D");
  const cap1 = w => w.charAt(0).toLocaleUpperCase("vi") + w.slice(1).toLocaleLowerCase("vi");

  // Các phép thay thế theo biểu thức – [regex, hàm/chuỗi thay]
  const RULES = {
    spaces: [[/[  ]{2,}/g, " "], [/^[  ]+|[  ]+$/g, ""]],
    punct: [
      [/[  ]+([,.;:!?…)\]}%])/g, "$1"],
      [/([(\[{“])[  ]+/g, "$1"],
      [/[  ]+”/g, "”"],
      [/([,;:!?])(?=[^\s\d,.;:!?…)\]}"'”’\/\\\-])/gu, "$1 "],
      [/([.…])(?=\p{Lu}\p{Ll})/gu, "$1 "],
      [/[  ]{2,}/g, " "]
    ],
    sentence: [[/(^|[.!?…]["”’)]*[  ]+)(\p{Ll})/gu, (m, a, b) => a + b.toLocaleUpperCase("vi")]],
    upper: [[/\p{L}+/gu, w => w.toLocaleUpperCase("vi")]],
    lower: [[/\p{L}+/gu, w => w.toLocaleLowerCase("vi")]],
    title: [[/\p{L}+/gu, cap1]],
    unaccent: [[/[^\x00-\x7F]+/g, unaccent]],
    quotes: [[/"([^"\n]*)"/g, "“$1”"]],
    tcvn3: [[/^[\s\S]*$/g, t => tcvn3(t)]]
  };

  function replFn(r) {
    if (typeof r === "function") return r;
    return function () {
      const a = arguments;
      return r.replace(/\$(\d)/g, (m, d) => a[+d] == null ? "" : a[+d]);
    };
  }

  // ---------- chữ thường (nhiều dòng) ----------
  function plain(op, text) {
    if (op === "nfc") return text.normalize("NFC");
    if (op === "blank") return text.split(/\r?\n/).filter(l => l.trim() !== "").join("\n");
    if (op === "join") return joinLines(text.split(/\r?\n/)).join("\n");
    if (op === "all") { ["nfc", "spaces", "punct", "blank"].forEach(o => text = plain(o, text)); return text; }
    const rules = RULES[op]; if (!rules) return text;
    return text.split(/\r?\n/).map(line => {
      for (const [re, r] of rules) line = line.replace(re, replFn(r));
      return line;
    }).join("\n");
  }
  function endsSentence(s) { return /[.!?:;…"”)\]]\s*$/.test(s) || /^\s*$/.test(s); }
  function joinLines(lines) {
    const out = [];
    for (const l of lines) {
      const prev = out.length ? out[out.length - 1] : null;
      if (prev !== null && !endsSentence(prev) && /^\s*[\p{Ll}\d(“"]/u.test(l)) out[out.length - 1] = prev.replace(/\s+$/, "") + " " + l.replace(/^\s+/, "");
      else out.push(l);
    }
    return out;
  }

  // ---------- trên DOM (Word) ----------
  const BLOCK = /^(P|DIV|H[1-6]|LI|TD|TH|BLOCKQUOTE|PRE|UL|OL|TABLE|TBODY|THEAD|TR|SECTION|ARTICLE)$/;
  // các khối lá chứa chữ (không có khối con)
  function leafBlocks(root) {
    const out = [];
    (function walk(el) {
      let hasBlockChild = false;
      for (const c of el.children) if (BLOCK.test(c.tagName)) { hasBlockChild = true; break; }
      if (!hasBlockChild) { if (el !== root || root.textContent) out.push(el); return; }
      // khối có lẫn chữ trực tiếp và khối con: coi cả khối là một
      for (const c of el.childNodes) {
        if (c.nodeType === 1 && BLOCK.test(c.tagName)) walk(c);
      }
      // chữ nằm trực tiếp trong khối cha
      let direct = false;
      for (const c of el.childNodes) if ((c.nodeType === 3 && c.data.trim()) || (c.nodeType === 1 && !BLOCK.test(c.tagName))) { direct = true; break; }
      if (direct && el !== root) out.push(el);
    })(root);
    return out;
  }

  // gom các nút chữ của khối (bỏ qua đối tượng giữ nguyên & khối con)
  function collect(block) {
    const nodes = []; let text = "";
    (function walk(el) {
      for (const c of el.childNodes) {
        if (c.nodeType === 3) { nodes.push({ node: c, s: text.length, e: text.length + c.data.length }); text += c.data; }
        else if (c.nodeType === 1) {
          if (c.tagName === "BR") { text += "\n"; continue; }
          if (BLOCK.test(c.tagName) || c.isContentEditable === false || c.getAttribute("contenteditable") === "false") { text += "￼"; continue; }
          walk(c);
        }
      }
    })(block);
    return { text, nodes };
  }

  // áp các chỉnh sửa [{s,e,t}] (đã sắp tăng dần, không chồng nhau) vào các nút chữ
  function applyEdits(info, edits) {
    for (let k = edits.length - 1; k >= 0; k--) {
      const { s, e, t } = edits[k];
      let placed = false;
      if (t.length === e - s && s < e) { // cùng độ dài (đổi hoa/thường…): giữ định dạng từng ký tự
        for (const n of info.nodes) {
          if (n.e <= s || n.s >= e) continue;
          const a = Math.max(s, n.s), b = Math.min(e, n.e);
          n.node.data = n.node.data.slice(0, a - n.s) + t.slice(a - s, b - s) + n.node.data.slice(b - n.s);
        }
        continue;
      }
      for (const n of info.nodes) {
        if (n.e < s || n.s > e) continue;
        if (s === e) { // chèn
          if (!placed && n.s <= s && s <= n.e) { const o = s - n.s; n.node.data = n.node.data.slice(0, o) + t + n.node.data.slice(o); placed = true; }
          continue;
        }
        if (n.e === s || n.s === e) continue;
        const a = Math.max(s, n.s) - n.s, b = Math.min(e, n.e) - n.s;
        const ins = placed ? "" : t; placed = true;
        n.node.data = n.node.data.slice(0, a) + ins + n.node.data.slice(b);
      }
    }
  }

  // phạm vi chữ được chọn trong khối (tính theo vị trí ký tự), null = cả khối
  function selRange(block, info, range) {
    if (!range || range.collapsed) return null;
    if (!range.intersectsNode(block)) return [0, 0];
    let a = null, b = null;
    for (const n of info.nodes) {
      if (!range.intersectsNode(n.node)) continue;
      const st = range.startContainer === n.node ? range.startOffset : 0;
      const en = range.endContainer === n.node ? range.endOffset : n.node.data.length;
      if (a === null) a = n.s + st;
      b = n.s + en;
    }
    return a === null ? [0, 0] : [a, b];
  }

  // thay theo regex trong một khối; trả về số lần thay
  function regexBlock(block, re, repl, range, filterNode) {
    const info = collect(block);
    const lim = selRange(block, info, range);
    if (lim && lim[0] === lim[1]) return 0;
    const [from, to] = lim || [0, info.text.length];
    const sub = info.text.slice(from, to);
    const fn = replFn(repl), edits = [];
    re.lastIndex = 0;
    sub.replace(re, function () {
      const a = arguments, m = a[0], off = a[a.length - 2];
      const s = from + off, e = s + m.length;
      if (filterNode && !filterNode(info, s, e)) return m;
      const t = fn.apply(null, a);
      if (t !== m) edits.push({ s, e, t });
      return m;
    });
    if (edits.length) applyEdits(info, edits);
    return edits.length;
  }

  function nodeAt(info, pos) {
    for (const n of info.nodes) if (n.s <= pos && pos < n.e) return n.node;
    return null;
  }
  function fontOf(node) { const el = node && node.parentElement; return el ? getComputedStyle(el).fontFamily : ""; }

  function isEmptyBlock(b) {
    return !b.textContent.replace(/[\s ​]/g, "") && !b.querySelector("img,.raw,.rawb,.pbr,table");
  }

  // Thực hiện thao tác op trên vùng soạn thảo root. Trả về mô tả kết quả.
  function onDom(op, root, range) {
    const blocks = leafBlocks(root).filter(b => !range || range.collapsed || range.intersectsNode(b));
    let n = 0;
    if (op === "all") {
      ["nfc", "spaces", "punct", "blank"].forEach(o => n += onDom(o, root, range).count);
      return { count: n };
    }
    if (op === "nfc") {
      const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
      let t; while ((t = w.nextNode())) {
        if (range && !range.collapsed && !range.intersectsNode(t)) continue;
        const v = t.data.normalize("NFC"); if (v !== t.data) { t.data = v; n++; }
      }
      return { count: n };
    }
    if (op === "blank") {
      for (const b of blocks) {
        if (b.tagName === "TD" || b.tagName === "TH" || b.closest("td,th") && b.parentElement.children.length === 1) continue;
        if (isEmptyBlock(b) && b.parentElement) { b.remove(); n++; }
      }
      return { count: n };
    }
    if (op === "join") {
      for (let i = 1; i < blocks.length; i++) {
        const prev = blocks[i - 1], cur = blocks[i];
        if (prev.parentElement !== cur.parentElement || prev.nextElementSibling !== cur) continue;
        if (!/^(P|DIV)$/.test(prev.tagName) || !/^(P|DIV)$/.test(cur.tagName)) continue;
        const pt = prev.textContent, ct = cur.textContent;
        if (!pt.trim() || endsSentence(pt) || !/^\s*[\p{Ll}\d(“"]/u.test(ct)) continue;
        prev.querySelectorAll("br").forEach(br => { if (br === prev.lastChild) br.remove(); });
        prev.appendChild(document.createTextNode(" "));
        while (cur.firstChild) prev.appendChild(cur.firstChild);
        cur.remove(); blocks[i] = prev; n++;
      }
      // trong một đoạn: <br> giữa câu → khoảng trắng
      return { count: n };
    }
    if (op === "tcvn3") {
      // chỉ đổi chữ dùng font .Vn…; nếu không có font .Vn nào thì đổi tất cả
      const anyVn = !!root.querySelector("[style*='.Vn' i],[style*='.vn' i],font[face^='.Vn' i]") || isVnFont(getComputedStyle(root).fontFamily);
      const filt = anyVn ? (info, s) => isVnFont(fontOf(nodeAt(info, s))) : null;
      for (const b of blocks) {
        // chữ dùng font .VnTimeH… là chữ IN HOA
        if (anyVn) {
          const info = collect(b);
          for (const x of info.nodes) {
            const f = fontOf(x.node);
            if (isVnFont(f) && (!range || range.collapsed || range.intersectsNode(x.node))) {
              let v = tcvn3Raw(x.node.data); if (isVnUpperFont(f)) v = v.toLocaleUpperCase("vi");
              if (v !== x.node.data) { x.node.data = v; n++; }
            }
          }
        } else n += regexBlock(b, /^[\s\S]+$/g, t => tcvn3(t), range);
      }
      // đổi phông .Vn… → Times New Roman
      const fix = el => {
        if (el.style && isVnFont(el.style.fontFamily)) el.style.fontFamily = isVnFont(el.style.fontFamily) && /arial/i.test(el.style.fontFamily) ? "Arial" : "Times New Roman";
        if (el.tagName === "FONT" && isVnFont(el.getAttribute("face"))) el.setAttribute("face", "Times New Roman");
      };
      if (isVnFont(root.style.fontFamily)) root.style.fontFamily = "Times New Roman";
      root.querySelectorAll("[style],font").forEach(fix);
      return { count: n };
    }
    const rules = RULES[op]; if (!rules) return { count: 0 };
    for (const b of blocks) for (const [re, r] of rules) n += regexBlock(b, re, r, range);
    return { count: n };
  }

  // ---------- Tìm kiếm trên DOM ----------
  function buildRegex(q, matchCase, word) {
    let src = q.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    if (word) src = "(?<![\\p{L}\\p{N}_])" + src + "(?![\\p{L}\\p{N}_])";
    return new RegExp(src, "gu" + (matchCase ? "" : "i"));
  }
  // danh sách các vị trí khớp: [{block, s, e}]
  function findAll(root, re) {
    const out = [];
    for (const b of leafBlocks(root)) {
      const info = collect(b); re.lastIndex = 0; let m;
      while ((m = re.exec(info.text))) { if (!m[0].length) { re.lastIndex++; continue; } out.push({ block: b, s: m.index, e: m.index + m[0].length }); }
    }
    return out;
  }
  // tạo Range cho một vị trí khớp
  function rangeOf(hit) {
    const info = collect(hit.block), r = document.createRange();
    let okS = false, okE = false;
    for (const n of info.nodes) {
      if (!okS && hit.s >= n.s && hit.s < n.e) { r.setStart(n.node, hit.s - n.s); okS = true; }
      if (okS && hit.e > n.s && hit.e <= n.e) { r.setEnd(n.node, hit.e - n.s); okE = true; break; }
    }
    return okS && okE ? r : null;
  }
  function replaceHit(hit, text) { applyEdits(collect(hit.block), [{ s: hit.s, e: hit.e, t: text }]); }
  function replaceAll(root, re, text, range) {
    let n = 0;
    for (const b of leafBlocks(root)) n += regexBlock(b, re, () => text, range);
    return n;
  }

  function countWords(text) {
    const w = text.match(/[\p{L}\p{N}]+(?:[-'’][\p{L}\p{N}]+)*/gu);
    return { words: w ? w.length : 0, chars: text.replace(/\n/g, "").length, charsNoSpace: text.replace(/\s/g, "").length };
  }

  window.TextOps = { plain, onDom, tcvn3, looksTcvn3, isVnFont, isVnUpperFont, unaccent, buildRegex, findAll, rangeOf, replaceHit, replaceAll, leafBlocks, collect, countWords, RULES };
})();
