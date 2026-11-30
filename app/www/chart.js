/* Vẽ biểu đồ cột / thanh ngang / đường / tròn bằng SVG, xuất PNG để chèn vào Excel. */
(function () {
  "use strict";
  const PAL = ["#2E6FD8", "#E8743B", "#19A979", "#ED4A7B", "#945ECF", "#13A4B4", "#F2B33D", "#6C8893", "#C23C3C", "#5899DA"];
  const esc = s => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const fmt = v => { const a = Math.abs(v); if (a >= 1e9) return +(v / 1e9).toFixed(1) + " tỷ"; if (a >= 1e6) return +(v / 1e6).toFixed(1) + " tr"; if (a >= 1e4) return +(v / 1e3).toFixed(0) + "k"; return String(+v.toFixed(2)).replace(".", ","); };
  function nice(max) { if (max <= 0) return 1; const p = Math.pow(10, Math.floor(Math.log10(max))); const f = max / p; return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 5 ? 5 : 10) * p; }
  const cut = (s, n) => { s = String(s); return s.length > n ? s.slice(0, n - 1) + "…" : s; };

  function svg(type, data, title, W, H) {
    W = W || 640; H = H || 400;
    const font = 'font-family="Arial,sans-serif"';
    let out = `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}"><rect width="${W}" height="${H}" fill="#fff"/>`;
    const top = title ? 44 : 16;
    if (title) out += `<text x="${W / 2}" y="28" text-anchor="middle" font-size="18" font-weight="bold" fill="#222" ${font}>${esc(title)}</text>`;
    const S = data.series, C = data.cats;
    // chú thích
    const legendH = S.length > 1 || type === "pie" ? 26 : 0;
    if (legendH) {
      const items = type === "pie" ? C : S.map(s => s.name);
      let x = 16, y = H - 10;
      items.slice(0, 12).forEach((n, i) => { const t = cut(n, 18); out += `<rect x="${x}" y="${y - 10}" width="12" height="12" fill="${PAL[i % PAL.length]}"/><text x="${x + 16}" y="${y}" font-size="12" fill="#333" ${font}>${esc(t)}</text>`; x += 26 + t.length * 7; });
    }
    if (type === "pie") {
      const vals = (S[0] || { values: [] }).values.map(v => Math.max(0, v)), sum = vals.reduce((a, b) => a + b, 0) || 1;
      const cx = W / 2, cy = top + (H - top - legendH) / 2, r = Math.min(W, H - top - legendH) / 2 - 20;
      let a0 = -Math.PI / 2;
      vals.forEach((v, i) => {
        const a1 = a0 + v / sum * Math.PI * 2, large = a1 - a0 > Math.PI ? 1 : 0;
        const p = (a, rr) => [cx + rr * Math.cos(a), cy + rr * Math.sin(a)];
        const [x0, y0] = p(a0, r), [x1, y1] = p(a1, r);
        if (v > 0) out += vals.filter(x => x > 0).length === 1 ? `<circle cx="${cx}" cy="${cy}" r="${r}" fill="${PAL[i % PAL.length]}"/>` : `<path d="M${cx},${cy} L${x0},${y0} A${r},${r} 0 ${large} 1 ${x1},${y1} Z" fill="${PAL[i % PAL.length]}" stroke="#fff" stroke-width="2"/>`;
        if (v / sum > 0.04) { const [lx, ly] = p((a0 + a1) / 2, r * 0.65); out += `<text x="${lx}" y="${ly}" text-anchor="middle" dominant-baseline="middle" font-size="13" font-weight="bold" fill="#fff" ${font}>${Math.round(v / sum * 100)}%</text>`; }
        a0 = a1;
      });
      return out + "</svg>";
    }
    const horiz = type === "bar";
    const all = S.flatMap(s => s.values), mx = Math.max(0, ...all), mn = Math.min(0, ...all);
    const step = nice((mx - mn) / 5), hi = Math.ceil(mx / step) * step, lo = Math.floor(mn / step) * step || 0;
    const L = horiz ? 110 : 64, R = 20, T = top, B = (horiz ? 30 : 56) + legendH;
    const pw = W - L - R, ph = H - T - B;
    const val2 = v => (v - lo) / ((hi - lo) || 1);
    // lưới & trục
    for (let v = lo; v <= hi + 1e-9; v += step) {
      const f = val2(v);
      if (horiz) { const x = L + f * pw; out += `<line x1="${x}" y1="${T}" x2="${x}" y2="${T + ph}" stroke="#e5e7eb"/><text x="${x}" y="${T + ph + 16}" text-anchor="middle" font-size="11" fill="#666" ${font}>${fmt(v)}</text>`; }
      else { const y = T + ph - f * ph; out += `<line x1="${L}" y1="${y}" x2="${L + pw}" y2="${y}" stroke="#e5e7eb"/><text x="${L - 6}" y="${y + 4}" text-anchor="end" font-size="11" fill="#666" ${font}>${fmt(v)}</text>`; }
    }
    const n = C.length, band = (horiz ? ph : pw) / Math.max(1, n);
    C.forEach((c, i) => {
      if (horiz) out += `<text x="${L - 6}" y="${T + band * (i + 0.5) + 4}" text-anchor="end" font-size="11" fill="#444" ${font}>${esc(cut(c, 16))}</text>`;
      else if (n <= 24 || i % Math.ceil(n / 24) === 0) { const x = L + band * (i + 0.5); out += `<text x="${x}" y="${T + ph + 14}" text-anchor="end" font-size="11" fill="#444" transform="rotate(-35 ${x} ${T + ph + 14})" ${font}>${esc(cut(c, 14))}</text>`; }
    });
    const zero = val2(0);
    if (type === "line") {
      S.forEach((s, k) => {
        const pts = s.values.map((v, i) => [L + band * (i + 0.5), T + ph - val2(v) * ph]);
        out += `<polyline points="${pts.map(p => p.join(",")).join(" ")}" fill="none" stroke="${PAL[k % PAL.length]}" stroke-width="2.5"/>`;
        if (n <= 40) pts.forEach(p => out += `<circle cx="${p[0]}" cy="${p[1]}" r="3.5" fill="${PAL[k % PAL.length]}"/>`);
      });
    } else {
      const m = S.length, bw = band * 0.75 / m;
      S.forEach((s, k) => s.values.forEach((v, i) => {
        const f = val2(v), off = band * 0.125 + bw * k;
        if (horiz) { const x0 = L + Math.min(zero, f) * pw, w = Math.abs(f - zero) * pw, y = T + band * i + off; out += `<rect x="${x0}" y="${y}" width="${Math.max(1, w)}" height="${bw}" fill="${PAL[k % PAL.length]}"/>`; if (n * m <= 20) out += `<text x="${x0 + w + 4}" y="${y + bw / 2 + 4}" font-size="11" fill="#333" ${font}>${fmt(v)}</text>`; }
        else { const y0 = T + ph - Math.max(zero, f) * ph, hh = Math.abs(f - zero) * ph, x = L + band * i + off; out += `<rect x="${x}" y="${y0}" width="${bw}" height="${Math.max(1, hh)}" fill="${PAL[k % PAL.length]}"/>`; if (n * m <= 16) out += `<text x="${x + bw / 2}" y="${y0 - 4}" text-anchor="middle" font-size="11" fill="#333" ${font}>${fmt(v)}</text>`; }
      }));
    }
    out += horiz ? `<line x1="${L + zero * pw}" y1="${T}" x2="${L + zero * pw}" y2="${T + ph}" stroke="#999"/>` : `<line x1="${L}" y1="${T + ph - zero * ph}" x2="${L + pw}" y2="${T + ph - zero * ph}" stroke="#999"/>`;
    return out + "</svg>";
  }
  function toPng(svgText, W, H) {
    return new Promise((res, rej) => {
      const img = new Image();
      img.onload = () => {
        const c = document.createElement("canvas"); c.width = W * 2; c.height = H * 2;
        const g = c.getContext("2d"); g.scale(2, 2); g.drawImage(img, 0, 0, W, H);
        c.toBlob(b => b ? b.arrayBuffer().then(a => res(new Uint8Array(a))) : rej(new Error("png")), "image/png");
      };
      img.onerror = rej;
      img.src = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(svgText);
    });
  }
  window.Chart = { svg, toPng };
})();
