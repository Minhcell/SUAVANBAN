/* Khóa kích hoạt bằng mã (dùng chung TaoMaKhoa.apk) cho bản web/HTML. Tự chạy khi mở trang. */
(function () {
  'use strict';
  var PUBKEY = '__UNLOCKPUB__';
  var APP = (typeof window.MCU_APP === 'string' && window.MCU_APP) || 'web';
  var KEY = 'mcu_' + APP.replace(/[^0-9A-Za-z]/g, '');
  if (PUBKEY.length < 20 || PUBKEY.indexOf('__') === 0) return;

  /* ---------- SHA-256 ---------- */
  var K = [];
  (function () {
    var n = 2, c = 0;
    function frac(x) { return ((x - Math.floor(x)) * 4294967296) >>> 0; }
    while (c < 64) {
      var p = true;
      for (var d = 2; d * d <= n; d++) if (n % d === 0) { p = false; break; }
      if (p) { K[c++] = frac(Math.pow(n, 1 / 3)); }
      n++;
    }
  })();
  function utf8(s) { return unescape(encodeURIComponent(s)); }
  function sha256(str) {
    var m = utf8(str), l = m.length, i, j;
    var H = [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19];
    var bytes = [];
    for (i = 0; i < l; i++) bytes.push(m.charCodeAt(i) & 255);
    bytes.push(0x80);
    while (bytes.length % 64 !== 56) bytes.push(0);
    var bl = l * 8;
    bytes.push(0, 0, 0, 0, (bl >>> 24) & 255, (bl >>> 16) & 255, (bl >>> 8) & 255, bl & 255);
    var w = new Array(64);
    for (i = 0; i < bytes.length; i += 64) {
      for (j = 0; j < 16; j++) w[j] = (bytes[i + j * 4] << 24) | (bytes[i + j * 4 + 1] << 16) | (bytes[i + j * 4 + 2] << 8) | bytes[i + j * 4 + 3];
      for (j = 16; j < 64; j++) {
        var a = w[j - 15], b = w[j - 2];
        var s0 = ((a >>> 7) | (a << 25)) ^ ((a >>> 18) | (a << 14)) ^ (a >>> 3);
        var s1 = ((b >>> 17) | (b << 15)) ^ ((b >>> 19) | (b << 13)) ^ (b >>> 10);
        w[j] = (w[j - 16] + s0 + w[j - 7] + s1) | 0;
      }
      var A = H[0], B = H[1], C = H[2], D = H[3], E = H[4], F = H[5], G = H[6], Hh = H[7];
      for (j = 0; j < 64; j++) {
        var S1 = ((E >>> 6) | (E << 26)) ^ ((E >>> 11) | (E << 21)) ^ ((E >>> 25) | (E << 7));
        var ch = (E & F) ^ (~E & G);
        var t1 = (Hh + S1 + ch + K[j] + w[j]) | 0;
        var S0 = ((A >>> 2) | (A << 30)) ^ ((A >>> 13) | (A << 19)) ^ ((A >>> 22) | (A << 10));
        var mj = (A & B) ^ (A & C) ^ (B & C);
        var t2 = (S0 + mj) | 0;
        Hh = G; G = F; F = E; E = (D + t1) | 0; D = C; C = B; B = A; A = (t1 + t2) | 0;
      }
      H[0] = (H[0] + A) | 0; H[1] = (H[1] + B) | 0; H[2] = (H[2] + C) | 0; H[3] = (H[3] + D) | 0;
      H[4] = (H[4] + E) | 0; H[5] = (H[5] + F) | 0; H[6] = (H[6] + G) | 0; H[7] = (H[7] + Hh) | 0;
    }
    var out = '';
    for (i = 0; i < 8; i++) out += ('00000000' + (H[i] >>> 0).toString(16)).slice(-8);
    return out;
  }

  /* ---------- ECDSA P-256 (kiểm chữ ký) ---------- */
  var P = BigInt('0xFFFFFFFF00000001000000000000000000000000FFFFFFFFFFFFFFFFFFFFFFFF');
  var N = BigInt('0xFFFFFFFF00000000FFFFFFFFFFFFFFFFBCE6FAADA7179E84F3B9CAC2FC632551');
  var GX = BigInt('0x6B17D1F2E12C4247F8BCE6E563A440F277037D812DEB33A0F4A13945D898C296');
  var GY = BigInt('0x4FE342E2FE1A7F9B8EE7EB4A7C0F9E162BCE33576B315ECECBB6406837BF51F5');
  var Z = BigInt(0), ONE = BigInt(1), TWO = BigInt(2), THREE = BigInt(3);
  function mod(a, m) { var r = a % m; return r < Z ? r + m : r; }
  function inv(a, m) {
    var lm = ONE, hm = Z, lo = mod(a, m), hi = m;
    while (lo > ONE) { var r = hi / lo; var nm = hm - lm * r, nw = hi - lo * r; hm = lm; hi = lo; lm = nm; lo = nw; }
    return mod(lm, m);
  }
  function add(p, q) {
    if (!p) return q;
    if (!q) return p;
    var l;
    if (p[0] === q[0]) {
      if (mod(p[1] + q[1], P) === Z) return null;
      l = mod((THREE * p[0] * p[0] - THREE) * inv(TWO * p[1], P), P);
    } else l = mod((q[1] - p[1]) * inv(q[0] - p[0], P), P);
    var x = mod(l * l - p[0] - q[0], P);
    return [x, mod(l * (p[0] - x) - p[1], P)];
  }
  function mul(k, p) { var r = null; while (k > Z) { if (k & ONE) r = add(r, p); p = add(p, p); k >>= ONE; } return r; }
  function b64u(s) {
    s = s.replace(/-/g, '+').replace(/_/g, '/').replace(/=/g, '');
    while (s.length % 4) s += '=';
    var b = atob(s), h = '';
    for (var i = 0; i < b.length; i++) h += ('0' + b.charCodeAt(i).toString(16)).slice(-2);
    return h;
  }
  function verify(msg, hex) {
    try {
      var pk = b64u(PUBKEY);
      if (pk.length !== 130 || pk.slice(0, 2) !== '04' || hex.length !== 128) return false;
      var Q = [BigInt('0x' + pk.slice(2, 66)), BigInt('0x' + pk.slice(66))];
      var r = BigInt('0x' + hex.slice(0, 64)), s = BigInt('0x' + hex.slice(64));
      if (r < ONE || r >= N || s < ONE || s >= N) return false;
      var e = BigInt('0x' + sha256(msg)), w = inv(s, N);
      var pt = add(mul(mod(e * w, N), [GX, GY]), mul(mod(r * w, N), Q));
      return !!pt && mod(pt[0], N) === r;
    } catch (x) { return false; }
  }

  /* ---------- trạng thái ---------- */
  function load() { try { return JSON.parse(localStorage.getItem(KEY) || '{}'); } catch (e) { return {}; } }
  function save(s) { try { localStorage.setItem(KEY, JSON.stringify(s)); } catch (e) { } }
  function rnd(n) {
    var a = new Uint8Array(n), h = '';
    (window.crypto || window.msCrypto).getRandomValues(a);
    for (var i = 0; i < n; i++) h += ('0' + a[i].toString(16)).slice(-2);
    return h.toUpperCase();
  }
  function devCode() {
    var s = load();
    if (!s.installId || s.installId.length < 16) { s.installId = rnd(12); save(s); }
    if (!s.dev16 || s.dev16.length !== 16) { s.dev16 = rnd(8); save(s); }
    var gen = parseInt(s.gen || 0, 10);
    return sha256('dev2|' + s.installId + (gen > 0 ? '|' + gen : '')).slice(0, 12).toUpperCase() + s.dev16;
  }
  function show(c) { return c.match(/.{1,4}/g).join('-'); }
  function now(s) {
    var seen = Number(s.maxSeen || 0), n = Math.max(Date.now(), seen);
    if (n - seen > 30000) { s.maxSeen = n; save(s); }
    return n;
  }
  var cache = {};
  function minutes(dev, hx) {
    var k = dev + '|' + hx;
    if (k in cache) return cache[k];
    var m = -1;
    if (hx.length === 128) { if (verify('unlock2|' + dev, hx)) m = 0; }
    else if (hx.length === 136) {
      var mm = parseInt(hx.slice(128), 16);
      if (mm > 0 && verify('unlock3|' + dev + '|' + mm, hx.slice(0, 128))) m = mm;
    }
    return (cache[k] = m);
  }
  function remaining() {
    var s = load();
    if (!s.sig) return 0;
    var m = minutes(devCode(), s.sig);
    if (m < 0) return 0;
    if (m === 0) return -1;
    var left = Number(s.start || 0) + m * 60000 - now(s);
    if (left > 0) return left;
    s = load(); delete s.sig; delete s.start; s.gen = parseInt(s.gen || 0, 10) + 1; s.expired = true; save(s);
    return 0;
  }
  function durText(ms) {
    if (ms < 0) return 'Vĩnh viễn';
    var m = Math.floor(ms / 60000), d = Math.floor(m / 1440), h = Math.floor((m % 1440) / 60), t = [];
    if (d) t.push(d + ' ngày');
    if (h) t.push(h + ' giờ');
    if (!d) t.push((m % 60) + ' phút');
    return t.join(' ');
  }

  /* ---------- giao diện khóa ---------- */
  var st = document.createElement('style');
  st.textContent = 'html.mcu-lock body>*:not(#mcu){display:none!important}' +
    '#mcu{position:fixed;inset:0;z-index:2147483647;background:#eef2f7;display:flex;align-items:center;justify-content:center;font-family:"Segoe UI",Roboto,Arial,sans-serif;color:#222}' +
    '#mcu .c{background:#fff;border-radius:14px;box-shadow:0 6px 24px rgba(0,0,0,.12);padding:22px 24px;width:480px;max-width:92vw;box-sizing:border-box}' +
    '#mcu h2{margin:0 0 6px;font-size:22px}#mcu p{color:#555;margin:4px 0 12px;font-size:15px}' +
    '#mcu .code{font:600 18px Consolas,monospace;background:#f3f6fa;border:1px solid #d6dde6;border-radius:8px;padding:10px;word-break:break-all;user-select:all;-webkit-user-select:all}' +
    '#mcu textarea{width:100%;box-sizing:border-box;height:90px;font:14px Consolas,monospace;border:1px solid #c8d0da;border-radius:8px;padding:8px}' +
    '#mcu button{font-size:15px;padding:9px 16px;border-radius:8px;border:0;cursor:pointer;margin-left:8px}#mcu .p{background:#1565c0;color:#fff}#mcu .s{background:#e3e8ef;color:#222}' +
    '#mcu .m{min-height:20px;margin:8px 0;font-size:14px}#mcu .r{display:flex;justify-content:flex-end}';
  (document.head || document.documentElement).appendChild(st);

  function lock() {
    document.documentElement.classList.add('mcu-lock');
    if (!document.body) { document.addEventListener('DOMContentLoaded', lock); return; }
    if (document.getElementById('mcu')) return;
    var exp = !!load().expired, code = devCode();
    var o = document.createElement('div');
    o.id = 'mcu';
    o.innerHTML = '<div class="c"><h2>' + (exp ? '⏰ Hết hạn sử dụng' : '🔒 Cần mã mở khóa') + '</h2>' +
      '<p>' + (exp ? 'Thời hạn đã hết. Gửi mã máy mới bên dưới cho quản lý để gia hạn.' : 'Gửi mã máy cho quản lý để nhận mã mở khóa.') + '</p>' +
      '<div class="code">' + show(code) + '</div><div class="r" style="margin-top:8px"><button class="s" id="mcuCp">Sao chép mã máy</button></div>' +
      '<p>Nhập mã mở khóa:</p><textarea id="mcuIn"></textarea><div class="m" id="mcuMsg"></div>' +
      '<div class="r"><button class="p" id="mcuOk">Mở khóa</button></div></div>';
    document.body.appendChild(o);
    var msg = o.querySelector('#mcuMsg');
    o.querySelector('#mcuCp').onclick = function () {
      function ok() { msg.style.color = '#2e7d32'; msg.textContent = 'Đã sao chép mã máy.'; }
      try { navigator.clipboard.writeText(code).then(ok, fb); } catch (e) { fb(); }
      function fb() {
        var t = document.createElement('textarea'); t.value = code; o.appendChild(t); t.select();
        try { document.execCommand('copy'); ok(); } catch (e) { } o.removeChild(t);
      }
    };
    o.querySelector('#mcuOk').onclick = function () {
      var hx = o.querySelector('#mcuIn').value.toUpperCase().replace(/[^0-9A-F]/g, '');
      var m = minutes(devCode(), hx);
      if (m < 0) { msg.style.color = '#c62828'; msg.textContent = 'Mã không đúng với máy này.'; return; }
      var s = load(); s.sig = hx; s.start = now(s); s.expired = false; save(s);
      alert('Kích hoạt thành công. Thời hạn: ' + durText(m === 0 ? -1 : m * 60000));
      unlock();
    };
  }
  function unlock() {
    var o = document.getElementById('mcu');
    if (o) o.parentNode.removeChild(o);
    document.documentElement.classList.remove('mcu-lock');
  }
  if (remaining() === 0) lock();
  setInterval(function () { if (remaining() === 0) lock(); }, 30000);
})();
