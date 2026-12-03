/* Gala Dinner 2026 — shared floor plan renderer (6 tables × 8 seats, LED wall + podium on the right) */
(function () {
  const NS = 'http://www.w3.org/2000/svg';
  const MAIN = {
    A: { c: '#b2351f', en: 'A · Rack of Lamb', zh: '法式烤羊架' },
    B: { c: '#6b3a24', en: 'B · Angus Ribeye', zh: '安格斯肉眼' },
    C: { c: '#2f6fa3', en: 'C · Cod Fillet', zh: '香煎銀鱈魚柳' },
    D: { c: '#3e7a3b', en: 'D · Truffle Risotto (V)', zh: '黑松露意大利飯 (素)' }
  };
  const W = 1000, TW = 236, TH = 86, R = 23;
  const COLS = [40, 330, 620];
  let H = 600, ROWS = [118, 388];

  function seatXY(t, s) {
    const col = (t - 1) % 3, row = Math.floor((t - 1) / 3);
    const tx = COLS[col], ty = ROWS[row];
    const i = (s - 1) % 4, top = s <= 4;
    return { x: tx + TW * (i + 0.5) / 4, y: top ? ty - 34 : ty + TH + 34, tx, ty };
  }
  function el(name, attrs, parent) {
    const e = document.createElementNS(NS, name);
    for (const k in attrs) e.setAttribute(k, attrs[k]);
    if (parent) parent.appendChild(e);
    return e;
  }

  function render(host, opts) {
    opts = opts || {};
    if (opts.names) { H = 700; ROWS = [150, 452]; } else { H = 600; ROWS = [118, 388]; }
    host.textContent = '';
    const svg = el('svg', { viewBox: `0 0 ${W} ${H}`, class: 'plan', role: 'img', 'aria-label': 'Floor plan: 6 tables of 8 seats, LED wall and podium on the right' }, host);
    // room
    el('rect', { x: 4, y: 4, width: W - 8, height: H - 8, rx: 18, class: 'room' }, svg);
    // LED wall + podium
    el('rect', { x: 944, y: 40, width: 16, height: H - 80, rx: 4, class: 'led' }, svg);
    const lt = el('text', { x: 975, y: H / 2, class: 'ledt', transform: `rotate(90 975 ${H/2})`, 'text-anchor': 'middle' }, svg); lt.textContent = 'LED WALL';
    el('circle', { cx: 906, cy: H / 2, r: 22, class: 'pod' }, svg);
    const pt = el('text', { x: 906, y: H / 2 + 42, class: 'podt', 'text-anchor': 'middle' }, svg); pt.textContent = 'Podium';
    for (let t = 1; t <= 6; t++) {
      const { tx, ty } = seatXY(t, 1);
      const g = el('g', { class: 'tbl' + (opts.tableClass ? ' ' + (opts.tableClass(t) || '') : '') }, svg);
      el('rect', { x: tx, y: ty, width: TW, height: TH, rx: 10, class: 'table' }, g);
      const tl = el('text', { x: tx + TW / 2, y: ty + TH / 2 + 2, class: 'tlabel', 'text-anchor': 'middle', 'dominant-baseline': 'middle' }, g);
      tl.textContent = 'Table ' + t;
      if (opts.tableSub) {
        const sub = opts.tableSub(t);
        if (sub) { const st = el('text', { x: tx + TW / 2, y: ty + TH / 2 + 24, class: 'tsub', 'text-anchor': 'middle' }, g); st.textContent = sub; }
      }
      for (let s = 1; s <= 8; s++) {
        const p = seatXY(t, s);
        const info = (opts.seat && opts.seat(t, s)) || {};
        const sg = el('g', { class: 'seat ' + (info.cls || ''), tabindex: opts.onSeat ? 0 : -1, role: opts.onSeat ? 'button' : 'img', 'data-t': t, 'data-s': s,
          'aria-label': info.title || `Table ${t}, seat ${s}` }, svg);
        if (info.me) el('circle', { cx: p.x, cy: p.y, r: R + 9, class: 'mering' }, sg);
        el('circle', { cx: p.x, cy: p.y, r: R, class: 'dot', style: info.color ? `fill:${info.color};stroke:${info.color}` : '' }, sg);
        if (info.me && opts.meImg) {
          const cid = 'mc' + t + '_' + s;
          const cp = el('clipPath', { id: cid }, sg); el('circle', { cx: p.x, cy: p.y, r: R - 3 }, cp);
          el('circle', { cx: p.x, cy: p.y, r: R - 3, fill: '#fff6e6' }, sg);
          const cg = el('g', { 'clip-path': `url(#${cid})` }, sg);
          const iw = R * 3.4, ih = iw * 457 / 706;
          const im = el('image', { href: opts.meImg, x: p.x - iw * 0.5, y: p.y - ih * 0.56, width: iw, height: ih, class: 'mecat' }, cg);
          el('circle', { cx: p.x, cy: p.y, r: R, fill: 'none', stroke: info.color || '#c9973a', 'stroke-width': 4 }, sg);
          sg.classList.add('hasme');
        }
        const lab = el('text', { x: p.x, y: p.y + 1, class: 'slabel' + (info.color ? ' on' : ''), 'text-anchor': 'middle', 'dominant-baseline': 'middle' }, sg);
        lab.textContent = info.label != null ? info.label : String(s);
        if (info.title) { const tt = el('title', {}, sg); tt.textContent = info.title; }
        if (info.name && opts.names) {
          const lines = info.name.slice(0, 2), top = s <= 4;
          lines.forEach((ln, k) => {
            const yy = top ? p.y - R - 8 - (lines.length - 1 - k) * 13 : p.y + R + 15 + k * 13;
            const a = { x: p.x, y: yy, class: 'sname' + (k ? ' s2' : ''), 'text-anchor': 'middle' };
            if (ln.length > 10) { a.textLength = 58; a.lengthAdjust = 'spacingAndGlyphs'; }
            const tx = el('text', a, sg); tx.textContent = ln;
          });
        }
        if (info.me && opts.meImg) lab.style.display = 'none';
        if (info.me) { const y = el('text', { x: p.x, y: s <= 4 ? p.y - R - 16 : p.y + R + 22, class: 'youtag', 'text-anchor': 'middle' }, sg); y.textContent = 'YOU'; }
      }
    }
    if (opts.onSeat) {
      svg.addEventListener('click', e => { const g = e.target.closest('.seat'); if (g) opts.onSeat(+g.dataset.t, +g.dataset.s, g); });
      svg.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { const g = e.target.closest('.seat'); if (g) { e.preventDefault(); opts.onSeat(+g.dataset.t, +g.dataset.s, g); } } });
    }
    return svg;
  }

  const CSS = `
.plan{display:block;width:100%;height:auto;font-family:"Noto Sans HK",system-ui,sans-serif}
.plan .room{fill:#fffaf0;stroke:#e6d6b8;stroke-width:2}
.plan .led{fill:#2a1d17}
.plan .ledt{font:800 15px Archivo,sans-serif;letter-spacing:.3em;fill:#2a1d17}
.plan .pod{fill:#5b8fd0;stroke:#2a4f80;stroke-width:2}
.plan .podt{font:700 14px "Noto Sans HK",sans-serif;fill:#2a4f80}
.plan .table{fill:#f3e7d2;stroke:#8a7563;stroke-width:2}
.plan .tbl.hl .table{fill:#ffe9b8;stroke:#c9973a;stroke-width:3}
.plan .tlabel{font:800 20px Archivo,sans-serif;fill:#2a1d17}
.plan .tsub{font:500 13px "Noto Sans HK",sans-serif;fill:#6b5a4e}
.plan .seat .dot{fill:#fff;stroke:#bfae95;stroke-width:2;stroke-dasharray:4 3;transition:transform .2s;transform-box:fill-box;transform-origin:center}
.plan .seat .slabel{font:700 13px Archivo,"Noto Sans HK",sans-serif;fill:#9a8a7a;pointer-events:none}
.plan .seat .slabel.on{fill:#fff}
.plan .seat.taken .dot{stroke-dasharray:none}
.plan .seat.nochoice .dot{fill:#9aa0a6;stroke:#9aa0a6;stroke-dasharray:none}
.plan .seat.dim{opacity:.35}
.plan .seat[role=button]{cursor:pointer}
.plan .seat[role=button]:hover .dot,.plan .seat:focus-visible .dot{transform:scale(1.15)}
.plan .seat:focus{outline:none}
.plan .seat.sel .dot{stroke:#c9973a!important;stroke-width:5;stroke-dasharray:none}
.plan .seat.target .dot{stroke:#c9973a;stroke-width:3;stroke-dasharray:none}
.plan .mering{fill:none;stroke:#c9973a;stroke-width:5;animation:meping 1.6s ease-out infinite;transform-box:fill-box;transform-origin:center}
@keyframes meping{0%{opacity:1;transform:scale(.85)}100%{opacity:0;transform:scale(1.5)}}
.plan .sname{font:700 11.5px "Noto Sans HK",sans-serif;fill:#2a1d17;pointer-events:none}
.plan .sname.s2{font-weight:500;fill:#5a4a3e}
.plan .mecat{transform-box:fill-box;transform-origin:50% 90%;animation:mesway 1.6s ease-in-out infinite alternate}
@keyframes mesway{from{transform:rotate(-6deg)}to{transform:rotate(6deg)}}
.plan .youtag{font:800 14px Archivo,sans-serif;fill:#c9973a;letter-spacing:.1em}
@media(prefers-reduced-motion:reduce){.plan .mering{animation:none}}`;
  const st = document.createElement('style'); st.textContent = CSS; document.head.appendChild(st);

  window.SeatPlan = { render, MAIN, TABLES: 6, SEATS: 8 };
})();
