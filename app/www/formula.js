/* Bộ tính công thức Excel cơ bản (đủ dùng cho bảng tính văn phòng). Hàm lạ → giữ kết quả cũ. */
(function () {
  "use strict";
  class XErr { constructor(c) { this.code = c; } toString() { return this.code; } }
  const UNKNOWN = { unknown: true };
  const E = c => new XErr(c);

  // ---------- tách từ ----------
  function tokenize(s) {
    const t = []; let i = 0;
    const isD = c => c >= "0" && c <= "9";
    while (i < s.length) {
      const c = s[i];
      if (c === " " || c === "\n" || c === "\t") { i++; continue; }
      if (c === '"') {
        let j = i + 1, v = "";
        while (j < s.length) { if (s[j] === '"') { if (s[j + 1] === '"') { v += '"'; j += 2; continue; } break; } v += s[j++]; }
        t.push({ k: "str", v }); i = j + 1; continue;
      }
      if (isD(c) || (c === "." && isD(s[i + 1]))) {
        const m = s.slice(i).match(/^\d*\.?\d+(?:[eE][+-]?\d+)?/);
        // tham chiếu dạng 1:3 (cả hàng) hiếm – bỏ qua
        t.push({ k: "num", v: parseFloat(m[0]) }); i += m[0].length; continue;
      }
      if (c === "'" || /[A-Za-z_$À-ỹ]/.test(c)) {
        // có thể là tên sheet / tham chiếu / hàm / TRUE
        let m;
        if (c === "'") {
          let j = i + 1, nm = "";
          while (j < s.length) { if (s[j] === "'") { if (s[j + 1] === "'") { nm += "'"; j += 2; continue; } break; } nm += s[j++]; }
          if (s[j + 1] === "!") { i = j + 2; const r = s.slice(i).match(/^\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?/); if (!r) throw E("#REF!"); t.push({ k: "ref", sheet: nm, v: r[0] }); i += r[0].length; continue; }
          throw E("#NAME?");
        }
        if ((m = s.slice(i).match(/^([A-Za-z_À-ỹ][\w.À-ỹ]*)!(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)/))) { t.push({ k: "ref", sheet: m[1], v: m[2] }); i += m[0].length; continue; }
        if ((m = s.slice(i).match(/^\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?(?![\w(])/))) { t.push({ k: "ref", v: m[0] }); i += m[0].length; continue; }
        if ((m = s.slice(i).match(/^\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}(?![\w(])/))) { t.push({ k: "ref", v: m[0], col: true }); i += m[0].length; continue; }
        if ((m = s.slice(i).match(/^[A-Za-z_][\w.]*(?=\s*\()/))) { t.push({ k: "fn", v: m[0].toUpperCase().replace(/^_XLFN\./, "") }); i += m[0].length; continue; }
        if ((m = s.slice(i).match(/^(TRUE|FALSE)(?![\w(])/i))) { t.push({ k: "bool", v: m[0].toUpperCase() === "TRUE" }); i += m[0].length; continue; }
        throw UNKNOWN; // tên vùng đặt tên… chưa hỗ trợ
      }
      const two = s.substr(i, 2);
      if (two === "<=" || two === ">=" || two === "<>") { t.push({ k: "op", v: two }); i += 2; continue; }
      if ("+-*/^&=<>%".includes(c)) { t.push({ k: "op", v: c }); i++; continue; }
      if (c === "(" || c === ")") { t.push({ k: c }); i++; continue; }
      if (c === "," || c === ";") { t.push({ k: "," }); i++; continue; }
      if (c === "#") { const m = s.slice(i).match(/^#[A-Z\/0!?]+/); t.push({ k: "err", v: m ? m[0] : "#N/A" }); i += m ? m[0].length : 1; continue; }
      if (c === "{" || c === "@") throw UNKNOWN;
      throw E("#NAME?");
    }
    return t;
  }

  // ---------- phân tích cú pháp ----------
  function parse(tokens) {
    let p = 0;
    const peek = () => tokens[p], next = () => tokens[p++];
    const isOp = (...v) => peek() && peek().k === "op" && v.includes(peek().v);
    function cmp() { let a = cat(); while (isOp("=", "<>", "<", ">", "<=", ">=")) { const o = next().v; a = { t: "bin", o, a, b: cat() }; } return a; }
    function cat() { let a = add(); while (isOp("&")) { next(); a = { t: "bin", o: "&", a, b: add() }; } return a; }
    function add() { let a = mul(); while (isOp("+", "-")) { const o = next().v; a = { t: "bin", o, a, b: mul() }; } return a; }
    function mul() { let a = pow(); while (isOp("*", "/")) { const o = next().v; a = { t: "bin", o, a, b: pow() }; } return a; }
    function pow() { let a = una(); while (isOp("^")) { next(); a = { t: "bin", o: "^", a, b: una() }; } return a; }
    function una() { if (isOp("-")) { next(); return { t: "neg", a: una() }; } if (isOp("+")) { next(); return una(); } return pct(); }
    function pct() { let a = prim(); while (isOp("%")) { next(); a = { t: "bin", o: "/", a, b: { t: "lit", v: 100 } }; } return a; }
    function prim() {
      const k = next(); if (!k) throw E("#VALUE!");
      switch (k.k) {
        case "num": case "str": case "bool": return { t: "lit", v: k.v };
        case "err": return { t: "lit", v: E(k.v) };
        case "ref": return { t: "ref", sheet: k.sheet, v: k.v, col: k.col };
        case "(": { const e = cmp(); if (!peek() || peek().k !== ")") throw E("#VALUE!"); next(); return e; }
        case "fn": {
          if (!peek() || peek().k !== "(") throw E("#NAME?"); next();
          const args = [];
          if (peek() && peek().k === ")") { next(); return { t: "fn", n: k.v, args }; }
          for (;;) {
            if (peek() && (peek().k === "," || peek().k === ")")) args.push({ t: "lit", v: null });
            else args.push(cmp());
            const s = next(); if (!s) throw E("#VALUE!");
            if (s.k === ")") break;
            if (s.k !== ",") throw E("#VALUE!");
          }
          return { t: "fn", n: k.v, args };
        }
      }
      throw E("#VALUE!");
    }
    const e = cmp();
    if (p < tokens.length) throw E("#VALUE!");
    return e;
  }

  // ---------- tham chiếu ----------
  function colNum(s) { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
  function colName(n) { let s = ""; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
  function parseRef(r) {
    const m = r.replace(/\$/g, "").match(/^([A-Za-z]+)(\d+)$/);
    return m ? { c: colNum(m[1]), r: +m[2] } : null;
  }

  // ---------- giá trị ----------
  const EPOCH = Date.UTC(1899, 11, 30);
  const isErr = v => v instanceof XErr;
  function toNum(v, strict) {
    if (isErr(v)) throw v;
    if (v == null || v === "") return 0;
    if (typeof v === "number") return v;
    if (typeof v === "boolean") return v ? 1 : 0;
    if (v instanceof Date) return (v.getTime() - EPOCH) / 86400000;
    if (typeof v === "string") {
      const n = Number(v.replace(/,/g, "").trim());
      if (v.trim() !== "" && !isNaN(n)) return n;
      if (strict === false) return 0;
      throw E("#VALUE!");
    }
    return 0;
  }
  function toStr(v) {
    if (isErr(v)) throw v;
    if (v == null) return "";
    if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
    if (typeof v === "number") return String(+v.toPrecision(15));
    if (v instanceof Date) return String(toNum(v));
    return String(v);
  }
  function toBool(v) {
    if (isErr(v)) throw v;
    if (typeof v === "boolean") return v;
    if (typeof v === "string") { if (/^true$/i.test(v)) return true; if (/^false$/i.test(v)) return false; if (v === "") return false; throw E("#VALUE!"); }
    return toNum(v) !== 0;
  }
  const isRange = v => v && v.rng;
  function flat(args) { // giá trị của tất cả đối số (vùng → từng ô)
    const out = [];
    for (const a of args) {
      if (isRange(a)) { for (const row of a.rng) for (const x of row) out.push({ v: x, fromRange: true }); }
      else out.push({ v: a, fromRange: false });
    }
    return out;
  }
  function nums(args) { // số trong đối số (ô chữ/trống trong vùng bị bỏ qua)
    const out = [];
    for (const { v, fromRange } of flat(args)) {
      if (isErr(v)) throw v;
      if (fromRange) { if (typeof v === "number") out.push(v); else if (v instanceof Date) out.push(toNum(v)); }
      else if (v !== null) out.push(toNum(v));
    }
    return out;
  }
  function scalar(v) { if (isRange(v)) { const r = v.rng; return r.length && r[0].length ? r[0][0] : null; } return v; }

  function crit(c) {
    c = scalar(c);
    if (typeof c === "number" || typeof c === "boolean") return x => (typeof x === "number" || typeof x === "boolean") && toNum(x) === toNum(c);
    let s = toStr(c), op = "=";
    const m = s.match(/^(<=|>=|<>|<|>|=)(.*)$/);
    if (m) { op = m[1]; s = m[2]; }
    const n = s.trim() !== "" && !isNaN(Number(s)) ? Number(s) : null;
    if (n !== null) {
      return x => {
        if (typeof x !== "number") { if (op === "<>") return true; return false; }
        switch (op) { case "=": return x === n; case "<>": return x !== n; case "<": return x < n; case ">": return x > n; case "<=": return x <= n; case ">=": return x >= n; }
      };
    }
    const re = new RegExp("^" + s.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, ".*").replace(/\?/g, ".") + "$", "i");
    return x => {
      const xs = x == null ? "" : toStr(x);
      switch (op) { case "=": return re.test(xs); case "<>": return !re.test(xs); case "<": return xs.localeCompare(s) < 0; case ">": return xs.localeCompare(s) > 0; case "<=": return xs.localeCompare(s) <= 0; case ">=": return xs.localeCompare(s) >= 0; }
    };
  }
  const cells = r => isRange(r) ? r.rng.flat() : [scalar(r)];
  const round = (x, d) => { const f = Math.pow(10, d); return Math.round((x + (x >= 0 ? 1e-12 : -1e-12)) * f) / f; };

  const FN = {
    SUM: a => nums(a).reduce((s, x) => s + x, 0),
    AVERAGE: a => { const n = nums(a); if (!n.length) throw E("#DIV/0!"); return n.reduce((s, x) => s + x, 0) / n.length; },
    MIN: a => { const n = nums(a); return n.length ? Math.min(...n) : 0; },
    MAX: a => { const n = nums(a); return n.length ? Math.max(...n) : 0; },
    COUNT: a => flat(a).filter(({ v, fromRange }) => typeof v === "number" || v instanceof Date || (!fromRange && v !== null && !isNaN(Number(v)) && v !== "")).length,
    COUNTA: a => flat(a).filter(({ v }) => v !== null && v !== "").length,
    COUNTBLANK: a => flat(a).filter(({ v }) => v === null || v === "").length,
    PRODUCT: a => nums(a).reduce((s, x) => s * x, 1),
    ROUND: a => round(toNum(scalar(a[0])), toNum(scalar(a[1]))),
    ROUNDUP: a => { const d = toNum(scalar(a[1])), f = Math.pow(10, d), x = toNum(scalar(a[0])); return (x >= 0 ? Math.ceil(x * f - 1e-9) : Math.floor(x * f + 1e-9)) / f; },
    ROUNDDOWN: a => { const d = toNum(scalar(a[1])), f = Math.pow(10, d), x = toNum(scalar(a[0])); return Math.trunc(x * f + (x >= 0 ? 1e-9 : -1e-9)) / f; },
    INT: a => Math.floor(toNum(scalar(a[0]))),
    ABS: a => Math.abs(toNum(scalar(a[0]))),
    SQRT: a => { const x = toNum(scalar(a[0])); if (x < 0) throw E("#NUM!"); return Math.sqrt(x); },
    POWER: a => Math.pow(toNum(scalar(a[0])), toNum(scalar(a[1]))),
    MOD: a => { const d = toNum(scalar(a[1])); if (!d) throw E("#DIV/0!"); const n = toNum(scalar(a[0])); return n - d * Math.floor(n / d); },
    IF: a => toBool(scalar(a[0])) ? (a.length > 1 ? a[1] : true) : (a.length > 2 ? a[2] : false),
    IFERROR: a => a[0],
    AND: a => flat(a).filter(x => x.v !== null && x.v !== "").every(x => toBool(x.v)),
    OR: a => flat(a).filter(x => x.v !== null && x.v !== "").some(x => toBool(x.v)),
    NOT: a => !toBool(scalar(a[0])),
    CONCATENATE: a => flat(a).map(x => toStr(x.v)).join(""),
    CONCAT: a => flat(a).map(x => toStr(x.v)).join(""),
    TEXTJOIN: a => { const d = toStr(scalar(a[0])), skip = toBool(scalar(a[1])); return flat(a.slice(2)).map(x => toStr(x.v)).filter(s => !skip || s !== "").join(d); },
    LEN: a => toStr(scalar(a[0])).length,
    LEFT: a => toStr(scalar(a[0])).slice(0, a.length > 1 ? toNum(scalar(a[1])) : 1),
    RIGHT: a => { const s = toStr(scalar(a[0])), n = a.length > 1 ? toNum(scalar(a[1])) : 1; return n ? s.slice(-n) : ""; },
    MID: a => toStr(scalar(a[0])).substr(toNum(scalar(a[1])) - 1, toNum(scalar(a[2]))),
    UPPER: a => toStr(scalar(a[0])).toLocaleUpperCase("vi"),
    LOWER: a => toStr(scalar(a[0])).toLocaleLowerCase("vi"),
    PROPER: a => toStr(scalar(a[0])).toLocaleLowerCase("vi").replace(/(^|[^\p{L}])(\p{L})/gu, (m, x, y) => x + y.toLocaleUpperCase("vi")),
    TRIM: a => toStr(scalar(a[0])).replace(/ +/g, " ").trim(),
    SUBSTITUTE: a => toStr(scalar(a[0])).split(toStr(scalar(a[1]))).join(toStr(scalar(a[2]))),
    VALUE: a => toNum(scalar(a[0])),
    TODAY: () => { const d = new Date(); return new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate())); },
    NOW: () => { const d = new Date(); return new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes(), d.getSeconds())); },
    DATE: a => new Date(Date.UTC(toNum(scalar(a[0])), toNum(scalar(a[1])) - 1, toNum(scalar(a[2])))),
    YEAR: a => toDate(scalar(a[0])).getUTCFullYear(),
    MONTH: a => toDate(scalar(a[0])).getUTCMonth() + 1,
    DAY: a => toDate(scalar(a[0])).getUTCDate(),
    SUMIF: a => { const f = crit(a[1]), rc = cells(a[0]), sc = a.length > 2 ? cells(a[2]) : rc; let s = 0; rc.forEach((x, i) => { if (f(x) && typeof sc[i] === "number") s += sc[i]; }); return s; },
    COUNTIF: a => { const f = crit(a[1]); return cells(a[0]).filter(x => f(x)).length; },
    AVERAGEIF: a => { const f = crit(a[1]), rc = cells(a[0]), sc = a.length > 2 ? cells(a[2]) : rc; let s = 0, n = 0; rc.forEach((x, i) => { if (f(x) && typeof sc[i] === "number") { s += sc[i]; n++; } }); if (!n) throw E("#DIV/0!"); return s / n; },
    SUMIFS: a => { const sc = cells(a[0]); const fs = []; for (let i = 1; i + 1 < a.length; i += 2) fs.push([cells(a[i]), crit(a[i + 1])]); let s = 0; sc.forEach((v, k) => { if (typeof v === "number" && fs.every(([c, f]) => f(c[k]))) s += v; }); return s; },
    COUNTIFS: a => { const fs = []; for (let i = 0; i + 1 < a.length; i += 2) fs.push([cells(a[i]), crit(a[i + 1])]); if (!fs.length) return 0; return fs[0][0].filter((x, k) => fs.every(([c, f]) => f(c[k]))).length; },
    VLOOKUP: a => {
      const v = scalar(a[0]), tb = a[1].rng, col = toNum(scalar(a[2])), approx = a.length < 4 || a[3] == null ? true : toBool(scalar(a[3]));
      if (!tb || col < 1 || col > (tb[0] || []).length) throw E("#REF!");
      if (!approx) { for (const row of tb) if (eq(row[0], v)) return row[col - 1]; throw E("#N/A"); }
      let best = null; for (const row of tb) { if (row[0] == null) continue; if (cmpv(row[0], v) <= 0) best = row; else break; }
      if (!best) throw E("#N/A"); return best[col - 1];
    },
    HLOOKUP: a => {
      const v = scalar(a[0]), tb = a[1].rng, r = toNum(scalar(a[2])), approx = a.length < 4 || a[3] == null ? true : toBool(scalar(a[3]));
      if (!tb || r < 1 || r > tb.length) throw E("#REF!");
      const first = tb[0];
      if (!approx) { const k = first.findIndex(x => eq(x, v)); if (k < 0) throw E("#N/A"); return tb[r - 1][k]; }
      let bk = -1; first.forEach((x, k) => { if (x != null && cmpv(x, v) <= 0) bk = k; }); if (bk < 0) throw E("#N/A"); return tb[r - 1][bk];
    },
    MATCH: a => {
      const v = scalar(a[0]), list = cells(a[1]), t = a.length > 2 ? toNum(scalar(a[2])) : 1;
      if (t === 0) { const k = list.findIndex(x => eq(x, v)); if (k < 0) throw E("#N/A"); return k + 1; }
      let bk = -1; list.forEach((x, k) => { if (x != null && (t > 0 ? cmpv(x, v) <= 0 : cmpv(x, v) >= 0)) bk = k; }); if (bk < 0) throw E("#N/A"); return bk + 1;
    },
    INDEX: a => { const tb = a[0].rng || [[scalar(a[0])]]; let r = toNum(scalar(a[1])), c = a.length > 2 ? toNum(scalar(a[2])) : 1; if (tb.length === 1 && a.length === 2) { c = r; r = 1; } const row = tb[r - 1]; if (!row || row[c - 1] === undefined) throw E("#REF!"); return row[c - 1]; },
    ISBLANK: a => { const v = scalar(a[0]); return v === null || v === ""; },
    ISNUMBER: a => typeof scalar(a[0]) === "number",
    ISTEXT: a => typeof scalar(a[0]) === "string",
    ISERROR: a => isErr(scalar(a[0])),
    TEXT: a => (window.Formula.fmt ? window.Formula.fmt(scalar(a[0]), toStr(scalar(a[1]))) : toStr(scalar(a[0]))),
    PI: () => Math.PI,
    RANK: a => { const v = toNum(scalar(a[0])), list = nums([a[1]]), asc = a.length > 2 && toNum(scalar(a[2])) !== 0; return 1 + list.filter(x => asc ? x < v : x > v).length; }
  };
  FN["RANK.EQ"] = FN.RANK;
  // ---- bổ sung: ngày tháng
  const DAY = 86400000;
  const ymd = d => [d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()];
  Object.assign(FN, {
    EDATE: a => { const [y, m, d] = ymd(toDate(scalar(a[0]))); const n = toNum(scalar(a[1])); const t = new Date(Date.UTC(y, m + n, 1)); const last = new Date(Date.UTC(y, m + n + 1, 0)).getUTCDate(); return new Date(Date.UTC(t.getUTCFullYear(), t.getUTCMonth(), Math.min(d, last))); },
    EOMONTH: a => { const [y, m] = ymd(toDate(scalar(a[0]))); return new Date(Date.UTC(y, m + toNum(scalar(a[1])) + 1, 0)); },
    WEEKDAY: a => { const d = toDate(scalar(a[0])).getUTCDay(), t = a.length > 1 ? toNum(scalar(a[1])) : 1; return t === 2 ? (d + 6) % 7 + 1 : t === 3 ? (d + 6) % 7 : d + 1; },
    HOUR: a => toDate(scalar(a[0])).getUTCHours(), MINUTE: a => toDate(scalar(a[0])).getUTCMinutes(), SECOND: a => toDate(scalar(a[0])).getUTCSeconds(),
    TIME: a => (toNum(scalar(a[0])) * 3600 + toNum(scalar(a[1])) * 60 + toNum(scalar(a[2]))) / 86400,
    DAYS: a => Math.round((toDate(scalar(a[0])) - toDate(scalar(a[1]))) / DAY),
    DATEDIF: a => {
      const d1 = toDate(scalar(a[0])), d2 = toDate(scalar(a[1])), u = toStr(scalar(a[2])).toUpperCase();
      if (d2 < d1) throw E("#NUM!");
      const [y1, m1, dd1] = ymd(d1), [y2, m2, dd2] = ymd(d2);
      let months = (y2 - y1) * 12 + (m2 - m1) - (dd2 < dd1 ? 1 : 0);
      switch (u) { case "Y": return Math.floor(months / 12); case "M": return months; case "D": return Math.round((d2 - d1) / DAY); case "YM": return months % 12; case "MD": { let x = dd2 - dd1; if (x < 0) x += new Date(Date.UTC(y2, m2, 0)).getUTCDate(); return x; } case "YD": { let t = new Date(Date.UTC(y2, m1, dd1)); if (t > d2) t = new Date(Date.UTC(y2 - 1, m1, dd1)); return Math.round((d2 - t) / DAY); } }
      throw E("#NUM!");
    },
    NETWORKDAYS: a => { let d1 = toDate(scalar(a[0])), d2 = toDate(scalar(a[1])), sign = 1; if (d2 < d1) { [d1, d2] = [d2, d1]; sign = -1; } const hol = new Set(a.length > 2 ? cells(a[2]).filter(x => x != null).map(x => Math.round(toNum(x))) : []); let n = 0; for (let t = d1.getTime(); t <= d2.getTime(); t += DAY) { const d = new Date(t).getUTCDay(); if (d && d !== 6 && !hol.has(Math.round((t - EPOCH) / DAY))) n++; } return n * sign; },
    DATEVALUE: a => { const s = toStr(scalar(a[0])).trim(); const m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})$/); if (!m) throw E("#VALUE!"); let y = +m[3]; if (y < 100) y += 2000; return (Date.UTC(y, +m[2] - 1, +m[1]) - EPOCH) / DAY; },
    // chuỗi
    FIND: a => { const k = toStr(scalar(a[1])).indexOf(toStr(scalar(a[0])), (a.length > 2 ? toNum(scalar(a[2])) : 1) - 1); if (k < 0) throw E("#VALUE!"); return k + 1; },
    SEARCH: a => { const k = toStr(scalar(a[1])).toLowerCase().indexOf(toStr(scalar(a[0])).toLowerCase(), (a.length > 2 ? toNum(scalar(a[2])) : 1) - 1); if (k < 0) throw E("#VALUE!"); return k + 1; },
    REPLACE: a => { const s = toStr(scalar(a[0])), st = toNum(scalar(a[1])) - 1, n = toNum(scalar(a[2])); return s.slice(0, st) + toStr(scalar(a[3])) + s.slice(st + n); },
    REPT: a => toStr(scalar(a[0])).repeat(Math.max(0, toNum(scalar(a[1])))),
    EXACT: a => toStr(scalar(a[0])) === toStr(scalar(a[1])),
    CHAR: a => String.fromCharCode(toNum(scalar(a[0]))), CODE: a => toStr(scalar(a[0])).charCodeAt(0) || 0,
    UNICHAR: a => String.fromCodePoint(toNum(scalar(a[0]))), UNICODE: a => toStr(scalar(a[0])).codePointAt(0) || 0,
    CLEAN: a => toStr(scalar(a[0])).replace(/[\x00-\x1F]/g, ""),
    T: a => { const v = scalar(a[0]); return typeof v === "string" ? v : ""; },
    N: a => { const v = scalar(a[0]); return typeof v === "number" ? v : typeof v === "boolean" ? +v : 0; },
    FIXED: a => { const d = a.length > 1 ? toNum(scalar(a[1])) : 2; const x = round(toNum(scalar(a[0])), d).toFixed(Math.max(0, d)); return a.length > 2 && toBool(scalar(a[2])) ? x : x.replace(/\B(?=(\d{3})+(?!\d))/g, ","); },
    // thống kê
    MEDIAN: a => { const n = nums(a).sort((x, y) => x - y); if (!n.length) throw E("#NUM!"); const m = n.length >> 1; return n.length % 2 ? n[m] : (n[m - 1] + n[m]) / 2; },
    MODE: a => { const n = nums(a), c = new Map(); let best = null, bc = 1; for (const x of n) { const k = (c.get(x) || 0) + 1; c.set(x, k); if (k > bc) { bc = k; best = x; } } if (best === null) throw E("#N/A"); return best; },
    STDEV: a => { const n = nums(a); if (n.length < 2) throw E("#DIV/0!"); const m = n.reduce((s, x) => s + x, 0) / n.length; return Math.sqrt(n.reduce((s, x) => s + (x - m) ** 2, 0) / (n.length - 1)); },
    STDEVP: a => { const n = nums(a); if (!n.length) throw E("#DIV/0!"); const m = n.reduce((s, x) => s + x, 0) / n.length; return Math.sqrt(n.reduce((s, x) => s + (x - m) ** 2, 0) / n.length); },
    VAR: a => { const n = nums(a); if (n.length < 2) throw E("#DIV/0!"); const m = n.reduce((s, x) => s + x, 0) / n.length; return n.reduce((s, x) => s + (x - m) ** 2, 0) / (n.length - 1); },
    LARGE: a => { const n = nums([a[0]]).sort((x, y) => y - x), k = toNum(scalar(a[1])); if (k < 1 || k > n.length) throw E("#NUM!"); return n[k - 1]; },
    SMALL: a => { const n = nums([a[0]]).sort((x, y) => x - y), k = toNum(scalar(a[1])); if (k < 1 || k > n.length) throw E("#NUM!"); return n[k - 1]; },
    SUMPRODUCT: a => { const arrs = a.map(cells); const n = arrs[0].length; let s = 0; for (let i = 0; i < n; i++) { let p = 1; for (const ar of arrs) { const v = ar[i]; p *= typeof v === "number" ? v : 0; } s += p; } return s; },
    AVERAGEIFS: a => { const sc = cells(a[0]); const fs = []; for (let i = 1; i + 1 < a.length; i += 2) fs.push([cells(a[i]), crit(a[i + 1])]); let s = 0, n = 0; sc.forEach((v, k) => { if (typeof v === "number" && fs.every(([c, f]) => f(c[k]))) { s += v; n++; } }); if (!n) throw E("#DIV/0!"); return s / n; },
    MAXIFS: a => { const sc = cells(a[0]); const fs = []; for (let i = 1; i + 1 < a.length; i += 2) fs.push([cells(a[i]), crit(a[i + 1])]); let m = null; sc.forEach((v, k) => { if (typeof v === "number" && fs.every(([c, f]) => f(c[k]))) m = m === null ? v : Math.max(m, v); }); return m === null ? 0 : m; },
    MINIFS: a => { const sc = cells(a[0]); const fs = []; for (let i = 1; i + 1 < a.length; i += 2) fs.push([cells(a[i]), crit(a[i + 1])]); let m = null; sc.forEach((v, k) => { if (typeof v === "number" && fs.every(([c, f]) => f(c[k]))) m = m === null ? v : Math.min(m, v); }); return m === null ? 0 : m; },
    // toán
    CEILING: a => { const x = toNum(scalar(a[0])), s = a.length > 1 ? toNum(scalar(a[1])) : 1; return s ? Math.ceil(x / s - 1e-12) * s : 0; },
    FLOOR: a => { const x = toNum(scalar(a[0])), s = a.length > 1 ? toNum(scalar(a[1])) : 1; return s ? Math.floor(x / s + 1e-12) * s : 0; },
    MROUND: a => { const x = toNum(scalar(a[0])), s = toNum(scalar(a[1])); return s ? Math.round(x / s) * s : 0; },
    TRUNC: a => { const d = a.length > 1 ? toNum(scalar(a[1])) : 0, f = Math.pow(10, d); return Math.trunc(toNum(scalar(a[0])) * f) / f; },
    SIGN: a => Math.sign(toNum(scalar(a[0]))), EXP: a => Math.exp(toNum(scalar(a[0]))),
    LN: a => { const x = toNum(scalar(a[0])); if (x <= 0) throw E("#NUM!"); return Math.log(x); },
    LOG: a => { const x = toNum(scalar(a[0])), b = a.length > 1 ? toNum(scalar(a[1])) : 10; if (x <= 0) throw E("#NUM!"); return Math.log(x) / Math.log(b); },
    LOG10: a => { const x = toNum(scalar(a[0])); if (x <= 0) throw E("#NUM!"); return Math.log10(x); },
    RAND: () => Math.random(), RANDBETWEEN: a => { const lo = Math.ceil(toNum(scalar(a[0]))), hi = Math.floor(toNum(scalar(a[1]))); return lo + Math.floor(Math.random() * (hi - lo + 1)); },
    EVEN: a => { const x = toNum(scalar(a[0])); const c = Math.ceil(Math.abs(x) / 2) * 2; return x < 0 ? -c : c; },
    ODD: a => { const x = toNum(scalar(a[0])); let c = Math.ceil(Math.abs(x)); if (c % 2 === 0) c++; return x < 0 ? -c : c; },
    GCD: a => nums(a).reduce((g, x) => { x = Math.abs(Math.trunc(x)); while (x) [g, x] = [x, g % x]; return g; }, 0),
    QUOTIENT: a => { const d = toNum(scalar(a[1])); if (!d) throw E("#DIV/0!"); return Math.trunc(toNum(scalar(a[0])) / d); },
    // logic, tra cứu
    IFS: a => { for (let i = 0; i + 1 < a.length; i += 2) if (toBool(scalar(a[i]))) return a[i + 1]; throw E("#N/A"); },
    SWITCH: a => { const v = scalar(a[0]); let i = 1; for (; i + 1 < a.length; i += 2) if (eq(scalar(a[i]), v)) return a[i + 1]; if (i < a.length) return a[i]; throw E("#N/A"); },
    XOR: a => flat(a).filter(x => x.v !== null && x.v !== "").reduce((s, x) => s !== toBool(x.v), false),
    CHOOSE: a => { const k = toNum(scalar(a[0])); if (k < 1 || k >= a.length) throw E("#VALUE!"); return a[k]; },
    XLOOKUP: a => { const v = scalar(a[0]), look = cells(a[1]), ret = a[2].rng ? a[2].rng : [[scalar(a[2])]]; const k = look.findIndex(x => eq(x, v)); if (k < 0) { if (a.length > 3 && a[3] !== null) return a[3]; throw E("#N/A"); } const vert = ret.length > 1; return vert ? ret[k][0] : ret[0][k]; },
    ROWS: a => a[0].rng ? a[0].rng.length : 1, COLUMNS: a => a[0].rng ? (a[0].rng[0] || []).length : 1,
    ISEVEN: a => Math.trunc(toNum(scalar(a[0]))) % 2 === 0, ISODD: a => Math.abs(Math.trunc(toNum(scalar(a[0])))) % 2 === 1,
    ISNA: a => { const v = scalar(a[0]); return isErr(v) && v.code === "#N/A"; }, ISLOGICAL: a => typeof scalar(a[0]) === "boolean",
    NA: () => { throw E("#N/A"); }
  });
  FN["STDEV.S"] = FN.STDEV; FN["STDEV.P"] = FN.STDEVP; FN["VAR.S"] = FN.VAR; FN["MODE.SNGL"] = FN.MODE; FN["CEILING.MATH"] = FN.CEILING; FN["FLOOR.MATH"] = FN.FLOOR;
  FN.IFNA = a => a[0];
  const LAZY = new Set(["IF", "IFERROR", "IFNA"]);
  function toDate(v) { if (v instanceof Date) return v; return new Date(EPOCH + toNum(v) * 86400000); }
  function eq(a, b) {
    if (typeof a === "string" && typeof b === "string") return a.toLowerCase() === b.toLowerCase();
    if (a instanceof Date || b instanceof Date) { try { return toNum(a) === toNum(b); } catch (e) { return false; } }
    return a === b || (a == null && b === "") || (typeof a === "number" && typeof b === "string" && b !== "" && Number(b) === a);
  }
  function cmpv(a, b) {
    if (typeof a === "number" && typeof b === "number") return a - b;
    if (a instanceof Date || b instanceof Date) return toNum(a) - toNum(b);
    if (typeof a === "number") return -1; if (typeof b === "number") return 1;
    return toStr(a).localeCompare(toStr(b), "vi", { sensitivity: "base" });
  }

  // ---------- tính ----------
  function ev(node, env) {
    switch (node.t) {
      case "lit": return node.v;
      case "ref": return env.ref(node);
      case "neg": return -toNum(scalar(ev(node.a, env)));
      case "bin": {
        const a = scalar(ev(node.a, env)), b = scalar(ev(node.b, env));
        if (isErr(a)) throw a; if (isErr(b)) throw b;
        switch (node.o) {
          case "+": return toNum(a) + toNum(b);
          case "-": return toNum(a) - toNum(b);
          case "*": return toNum(a) * toNum(b);
          case "/": { const d = toNum(b); if (d === 0) throw E("#DIV/0!"); return toNum(a) / d; }
          case "^": return Math.pow(toNum(a), toNum(b));
          case "&": return toStr(a) + toStr(b);
          default: {
            const c = (a == null && b == null) ? 0 : cmpv(a == null ? (typeof b === "number" ? 0 : "") : a, b == null ? (typeof a === "number" ? 0 : "") : b);
            switch (node.o) { case "=": return c === 0; case "<>": return c !== 0; case "<": return c < 0; case ">": return c > 0; case "<=": return c <= 0; case ">=": return c >= 0; }
          }
        }
        break;
      }
      case "fn": {
        const f = FN[node.n];
        if (!f) throw UNKNOWN;
        if (LAZY.has(node.n)) {
          if (node.n === "IFNA") { try { const v = scalar(ev(node.args[0], env)); if (isErr(v) && v.code === "#N/A") return node.args.length > 1 ? ev(node.args[1], env) : ""; return v; } catch (e) { if (e === UNKNOWN) throw e; if (isErr(e) && e.code === "#N/A") return node.args.length > 1 ? ev(node.args[1], env) : ""; throw e; } }
          if (node.n === "IFERROR") { try { const v = scalar(ev(node.args[0], env)); if (isErr(v)) throw v; return v; } catch (e) { if (e === UNKNOWN) throw e; return node.args.length > 1 ? ev(node.args[1], env) : ""; } }
          const c = toBool(scalar(ev(node.args[0], env)));
          if (c) return node.args.length > 1 ? ev(node.args[1], env) : true;
          return node.args.length > 2 ? ev(node.args[2], env) : false;
        }
        const args = node.args.map(a => ev(a, env));
        return f(args);
      }
    }
    throw E("#VALUE!");
  }
  const cache = new Map();
  function compile(src) {
    let c = cache.get(src);
    if (!c) { c = parse(tokenize(src)); if (cache.size > 5000) cache.clear(); cache.set(src, c); }
    return c;
  }
  // tính một công thức. env.get(sheet|null, r, c) → giá trị
  function evaluate(src, env) {
    try {
      const tree = compile(src.replace(/^=/, ""));
      const e2 = {
        ref(node) {
          const sh = node.sheet || null;
          if (node.col) {
            const [a, b] = node.v.replace(/\$/g, "").split(":");
            return range(sh, { c: colNum(a), r: 1 }, { c: colNum(b), r: env.maxRow(sh) }, env);
          }
          const parts = node.v.split(":");
          if (parts.length === 1) { const p = parseRef(parts[0]); return env.get(sh, p.r, p.c); }
          return range(sh, parseRef(parts[0]), parseRef(parts[1]), env);
        }
      };
      let v = scalar(ev(tree, e2));
      if (typeof v === "number" && !isFinite(v)) v = E("#NUM!");
      return { v };
    } catch (e) {
      if (e === UNKNOWN) return { unknown: true };
      if (isErr(e)) return { v: e };
      return { v: E("#VALUE!") };
    }
  }
  function range(sh, a, b, env) {
    const r1 = Math.min(a.r, b.r), r2 = Math.min(Math.max(a.r, b.r), env.maxRow(sh)), c1 = Math.min(a.c, b.c), c2 = Math.max(a.c, b.c);
    const rows = [];
    for (let r = r1; r <= r2; r++) { const row = []; for (let c = c1; c <= c2; c++) row.push(env.get(sh, r, c)); rows.push(row); }
    return { rng: rows };
  }

  // dời công thức khi chép / chèn hàng (chỉnh tham chiếu tương đối)
  function shift(src, dr, dc) {
    return src.replace(/("[^"]*")|((?:'[^']+'|[A-Za-z_][\w.]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![\w(])/g, (m, str, sh, d1, col, d2, row) => {
      if (str) return str;
      const c = d1 ? colNum(col) : colNum(col) + dc, r = d2 ? +row : +row + dr;
      if (c < 1 || r < 1) return "#REF!";
      return (sh || "") + d1 + colName(c) + d2 + r;
    });
  }

  const HINT = {
    SUM: "SUM(vùng) – tổng", AVERAGE: "AVERAGE(vùng) – trung bình", MIN: "MIN(vùng)", MAX: "MAX(vùng)", COUNT: "COUNT(vùng) – đếm ô số", COUNTA: "COUNTA(vùng) – đếm ô có dữ liệu", COUNTBLANK: "COUNTBLANK(vùng) – đếm ô trống",
    IF: "IF(điều_kiện; đúng; sai)", IFS: "IFS(đk1; kq1; đk2; kq2…)", IFERROR: "IFERROR(giá_trị; nếu_lỗi)", IFNA: "IFNA(giá_trị; nếu_#N/A)", AND: "AND(đk1; đk2…)", OR: "OR(đk1; đk2…)", NOT: "NOT(đk)", SWITCH: "SWITCH(biểu_thức; giá_trị1; kq1…; mặc_định)",
    SUMIF: "SUMIF(vùng_đk; điều_kiện; [vùng_cộng])", SUMIFS: "SUMIFS(vùng_cộng; vùng_đk1; đk1…)", COUNTIF: "COUNTIF(vùng; điều_kiện)", COUNTIFS: "COUNTIFS(vùng1; đk1; vùng2; đk2…)", AVERAGEIF: "AVERAGEIF(vùng; đk; [vùng_tb])", AVERAGEIFS: "AVERAGEIFS(vùng_tb; vùng_đk1; đk1…)", MAXIFS: "MAXIFS(vùng_max; vùng_đk; đk…)", MINIFS: "MINIFS(vùng_min; vùng_đk; đk…)",
    VLOOKUP: "VLOOKUP(giá_trị; bảng; cột_thứ; 0)", HLOOKUP: "HLOOKUP(giá_trị; bảng; hàng_thứ; 0)", XLOOKUP: "XLOOKUP(giá_trị; vùng_tìm; vùng_trả_về; [nếu_không_thấy])", INDEX: "INDEX(vùng; hàng; [cột])", MATCH: "MATCH(giá_trị; vùng; 0)", CHOOSE: "CHOOSE(số; gt1; gt2…)",
    ROUND: "ROUND(số; số_chữ_số)", ROUNDUP: "ROUNDUP(số; chữ_số)", ROUNDDOWN: "ROUNDDOWN(số; chữ_số)", MROUND: "MROUND(số; bội)", CEILING: "CEILING(số; bội)", FLOOR: "FLOOR(số; bội)", INT: "INT(số)", TRUNC: "TRUNC(số; [chữ_số])", ABS: "ABS(số)", MOD: "MOD(số; chia)", QUOTIENT: "QUOTIENT(số; chia)", POWER: "POWER(số; mũ)", SQRT: "SQRT(số)", PRODUCT: "PRODUCT(vùng)", SUMPRODUCT: "SUMPRODUCT(vùng1; vùng2)", RAND: "RAND()", RANDBETWEEN: "RANDBETWEEN(nhỏ; lớn)",
    LEFT: "LEFT(chữ; số_ký_tự)", RIGHT: "RIGHT(chữ; số_ký_tự)", MID: "MID(chữ; vị_trí; số_ký_tự)", LEN: "LEN(chữ)", TRIM: "TRIM(chữ) – bỏ khoảng trắng thừa", UPPER: "UPPER(chữ)", LOWER: "LOWER(chữ)", PROPER: "PROPER(chữ) – Viết Hoa Đầu Từ", CONCAT: "CONCAT(chữ1; chữ2…)", CONCATENATE: "CONCATENATE(chữ1; chữ2…)", TEXTJOIN: "TEXTJOIN(phân_cách; bỏ_trống; vùng)", SUBSTITUTE: "SUBSTITUTE(chữ; cũ; mới)", REPLACE: "REPLACE(chữ; vị_trí; số_ký_tự; mới)", FIND: "FIND(tìm; trong_chữ)", SEARCH: "SEARCH(tìm; trong_chữ)", TEXT: "TEXT(giá_trị; \"dd/mm/yyyy\")", VALUE: "VALUE(chữ)", REPT: "REPT(chữ; số_lần)", EXACT: "EXACT(chữ1; chữ2)",
    TODAY: "TODAY() – hôm nay", NOW: "NOW() – bây giờ", DATE: "DATE(năm; tháng; ngày)", DAY: "DAY(ngày)", MONTH: "MONTH(ngày)", YEAR: "YEAR(ngày)", WEEKDAY: "WEEKDAY(ngày; 2)", EDATE: "EDATE(ngày; số_tháng)", EOMONTH: "EOMONTH(ngày; số_tháng)", DATEDIF: "DATEDIF(từ; đến; \"Y\"|\"M\"|\"D\")", DAYS: "DAYS(đến; từ)", NETWORKDAYS: "NETWORKDAYS(từ; đến; [ngày_nghỉ])", HOUR: "HOUR(giờ)", MINUTE: "MINUTE(giờ)", TIME: "TIME(giờ; phút; giây)", DATEVALUE: "DATEVALUE(\"dd/mm/yyyy\")",
    MEDIAN: "MEDIAN(vùng) – trung vị", MODE: "MODE(vùng) – giá trị hay gặp", STDEV: "STDEV(vùng) – độ lệch chuẩn", VAR: "VAR(vùng) – phương sai", LARGE: "LARGE(vùng; k) – lớn thứ k", SMALL: "SMALL(vùng; k) – nhỏ thứ k", RANK: "RANK(số; vùng; [0=giảm])",
    ISBLANK: "ISBLANK(ô)", ISNUMBER: "ISNUMBER(ô)", ISTEXT: "ISTEXT(ô)", ISERROR: "ISERROR(ô)", ROWS: "ROWS(vùng)", COLUMNS: "COLUMNS(vùng)"
  };
  const NAMES = Object.keys(FN).sort();
  window.Formula = { evaluate, shift, colNum, colName, parseRef, XErr, isErr, fmt: null, names: NAMES, hint: n => HINT[n] || n + "(…)" };
})();
