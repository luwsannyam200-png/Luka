/* Shared drawing of the planners' tree: used by the invitation page and the printed AR card.
   The tree is a tall cone wrapped by a lit, candy-striped spiral haul road. */
const TREE = { AX: 150, AY: 24, BY: 372, BR: 100, K: .24, TOP: 96, TURNS: 3.25, TH0: 2.3, W: 16, H: 7 };
function treeRad(y){ return TREE.BR * (y - TREE.AY) / (TREE.BY - TREE.AY); }
// Point on the spiral road: u 0 (ground) .. 1 (top); lane 0 inner edge .. 1 outer edge.
function treeRoad(u, lane = .5){
  const y = TREE.BY - 4 - u * (TREE.BY - 4 - TREE.TOP), th = TREE.TH0 + u * TREE.TURNS * Math.PI * 2;
  const rho = treeRad(y) + TREE.W * lane;
  return { x: TREE.AX + rho * Math.cos(th), y: y + TREE.K * rho * Math.sin(th), front: Math.sin(th) > 0, th, base: y };
}
// Side view of a 2025 Sinotruk HOWO T7H style 8x4 tipper, facing right.
const T7H_SVG = `<svg viewBox="0 0 160 84" aria-hidden="true">
<ellipse cx="80" cy="79" rx="76" ry="4" fill="#000" opacity=".22"/>
<path d="M4 16H104V50H14Z" fill="#b5332e"/><rect x="3" y="11" width="102" height="6" rx="1" fill="#d9473f"/>
<g fill="#8f2420"><rect x="24" y="18" width="3" height="30"/><rect x="44" y="18" width="3" height="30"/><rect x="64" y="18" width="3" height="30"/><rect x="84" y="18" width="3" height="30"/><rect x="8" y="40" width="94" height="3"/></g>
<rect x="18" y="3" width="16" height="9" rx="1" fill="#d7263d"/><rect x="24" y="3" width="4" height="9" fill="#ffd66b"/><rect x="18" y="6" width="16" height="3" fill="#ffd66b"/>
<path d="M112 9L118 1H144L148 9Z" fill="#e4e4e0"/>
<path d="M108 52V14Q108 8 114 8H146Q152 8 153 14L155 52Z" fill="#f4f4f2"/>
<path d="M140 13H150Q152 13 152.5 16L153.5 30H140Z" fill="#1d3b55"/><rect x="116" y="13" width="19" height="15" rx="2" fill="#2b5573"/><path d="M118 14h6l-5 12h-3z" fill="#8fb8d4" opacity=".6"/>
<rect x="108" y="34" width="47" height="3" fill="#d7263d"/><rect x="108" y="38.5" width="47" height="1.6" fill="#1d4e8f"/>
<text x="113" y="48" font-family="Arial,sans-serif" font-weight="700" font-size="7" fill="#596066">T7H</text>
<rect x="152" y="32" width="4" height="14" fill="#3a3a3a"/><rect x="152" y="44" width="5" height="4" fill="#fff3b0"/><rect x="155" y="15" width="3" height="10" rx="1" fill="#333"/>
<rect x="4" y="50" width="146" height="7" fill="#2a2a2a"/><rect x="144" y="50" width="14" height="6" rx="1" fill="#3a3a3a"/><rect x="98" y="54" width="12" height="8" rx="2" fill="#a9b2b0"/>
<g class="wheel"><circle cx="66" cy="66" r="11" fill="#1b1b1b"/><circle cx="66" cy="66" r="5" fill="#9a9a9a"/><rect x="64.5" y="56" width="3" height="20" fill="#333"/></g>
<g class="wheel"><circle cx="89" cy="66" r="11" fill="#1b1b1b"/><circle cx="89" cy="66" r="5" fill="#9a9a9a"/><rect x="87.5" y="56" width="3" height="20" fill="#333"/></g>
<g class="wheel"><circle cx="124" cy="66" r="11" fill="#1b1b1b"/><circle cx="124" cy="66" r="5" fill="#9a9a9a"/><rect x="122.5" y="56" width="3" height="20" fill="#333"/></g>
<g class="wheel"><circle cx="145" cy="66" r="11" fill="#1b1b1b"/><circle cx="145" cy="66" r="5" fill="#9a9a9a"/><rect x="143.5" y="56" width="3" height="20" fill="#333"/></g>
</svg>`;
function drawTreeArt(svg){
  svg.innerHTML = '<defs>          <linearGradient id="gT" x1="0" x2="1"><stop offset="0" stop-color="#1f6b4c"/><stop offset=".5" stop-color="#134d37"/><stop offset="1" stop-color="#0a2e21"/></linearGradient>          <radialGradient id="gH"><stop offset="0" stop-color="#fff3b0" stop-opacity=".9"/><stop offset="1" stop-color="#ffd66b" stop-opacity="0"/></radialGradient>          <g id="cane"><path d="M0 16V4a5 5 0 0 1 10 0" fill="none" stroke="#fff" stroke-width="3.4" stroke-linecap="round"/><path d="M0 16V4a5 5 0 0 1 10 0" fill="none" stroke="#d7263d" stroke-width="3.4" stroke-dasharray="3 3"/></g>          <g id="ginger"><circle cx="0" cy="-7" r="5" fill="#c97b3a"/><path d="M-3-3h6l7 3-1 3-6-2 2 10-3 1-2-6-2 6-3-1 2-10-6 2-1-3z" fill="#c97b3a"/><path d="M-4 1h8M-2-8h0M2-8h0" stroke="#fff" stroke-width="1.6" stroke-linecap="round"/></g>          <g id="santa"><circle r="8" fill="#f7d6bd"/><path d="M-8 1a8 8 0 0 0 16 0q-8 12-16 0z" fill="#fff"/><path d="M-8-3q8-14 16 0z" fill="#d7263d"/><rect x="-9" y="-4" width="18" height="3" rx="1.5" fill="#fff"/><circle cx="-3" cy="0" r="1" fill="#333"/><circle cx="3" cy="0" r="1" fill="#333"/><circle cx="0" cy="2" r="1.4" fill="#e88"/></g>          <g id="cookie"><circle r="8" fill="#e0a75e"/><circle r="8" fill="none" stroke="#b9792f" stroke-width="1.5"/><circle cx="-3" cy="-2" r="1.6" fill="#5a3214"/><circle cx="3" cy="1" r="1.6" fill="#5a3214"/><circle cx="-1" cy="4" r="1.4" fill="#5a3214"/></g>          <g id="donut"><circle r="8.5" fill="#d8954a"/><circle r="6.5" fill="#f58bb8"/><circle r="2.6" fill="#0a2e21"/><path d="M-4-3l1 1M3-4l1 1M4 2l1 1M-4 3l1-1" stroke="#fff" stroke-width="1.2"/></g>          <g id="lolly"><rect x="-1" y="5" width="2" height="9" fill="#fff"/><circle r="7" fill="#fff"/><path d="M0 0a2 2 0 0 1 3 1a4 4 0 0 1-6 2a6 6 0 0 1 8-8" fill="none" stroke="#d7263d" stroke-width="2"/></g>          <g id="gift"><rect x="-7" y="-6" width="14" height="12" rx="1" fill="#d7263d"/><rect x="-1.5" y="-6" width="3" height="12" fill="#ffd66b"/><rect x="-7" y="-1.5" width="14" height="3" fill="#ffd66b"/><path d="M0-6q-5-5-5 0zM0-6q5-5 5 0z" fill="#ffd66b"/></g>          <g id="mstar"><polygon points="0,-9 2.6,-3 9,-3 4,1.4 6,8 0,4 -6,8 -4,1.4 -9,-3 -2.6,-3" fill="#ffd23f" stroke="#e6a800" stroke-width="1"/></g>          <g id="ball"><circle r="6" fill="#f1f1f1"/><path d="M-6 0h12" stroke="#d7263d" stroke-width="3"/><circle cx="-2" cy="-2" r="1.6" fill="#fff"/></g>        </defs>        <g id="treeArt"></g>        <circle class="halo" cx="150" cy="22" r="40" fill="url(#gH)"/>        <polygon class="star" fill="#ffd66b" stroke="#fff3b0" stroke-width="2" points="150,0 157,15 173,16 161,27 165,43 150,35 135,43 139,27 127,16 143,15"/>';
  const { AX, AY, BY, BR, K, W, H } = TREE;
  let seed = 7; const rnd = () => (seed = seed * 16807 % 2147483647) / 2147483647;
  const syms = ['cane','ginger','santa','cookie','donut','lolly','gift','mstar','ball','mstar','cane','santa'];
  let n = 0;
  const f1 = (v) => v.toFixed(1);
  // spiral road, split into runs in front of and behind the cone
  const N = 520, runs = [];
  let cur = null;
  for (let i = 0; i <= N; i++) {
    const u = i / N, o = treeRoad(u, 1), inn = treeRoad(u, 0);
    if (!cur || cur.front !== o.front) { cur = { front: o.front, o: [], i: [] }; runs.push(cur); if (runs.length > 1) { const p = runs[runs.length - 2]; cur.o.push(p.o[p.o.length - 1]); cur.i.push(p.i[p.i.length - 1]); } }
    cur.o.push([o.x, o.y]); cur.i.push([inn.x, inn.y]);
  }
  const poly = (a) => a.map(([x, y]) => `${f1(x)} ${f1(y)}`).join(' L');
  const road = (r) => {
    let g = `<path d="M${poly(r.o)} L${poly(r.i.slice().reverse())}Z" fill="#f7e9b8" stroke="#e2c46e" stroke-width="1"/>`;
    if (!r.front) return g;
    const lo = r.o.map(([x, y]) => [x, y + H]);
    g += `<path d="M${poly(r.o)} L${poly(lo.slice().reverse())}Z" fill="#fff"/>`;
    g += `<path d="M${poly(r.o.map(([x, y]) => [x, y + H / 2]))}" fill="none" stroke="#d7263d" stroke-width="${H}" stroke-dasharray="7 7"/>`;
    for (let j = 3; j < r.o.length - 2; j += 6) {
      const [x, y] = r.o[j];
      g += `<circle class="bulb" cx="${f1(x)}" cy="${f1(y + H / 2)}" r="3" fill="#fff6c8" stroke="#ffc83d" stroke-width="1" style="transition-delay:${(n++)*22}ms;animation-delay:${(n*137)%1600}ms"/>`;
    }
    return g;
  };
  let out = runs.filter(r => !r.front).map(road).join('');
  // cone, needles, fairy lights and candy decorations
  out += `<path d="M${AX} ${AY} L${AX - BR} ${BY} Q${AX} ${BY + 2 * K * BR} ${AX + BR} ${BY}Z" fill="url(#gT)"/>`;
  for (let i = 0; i < (BY - AY) * 1.6; i++) {
    const y = AY + rnd() * (BY - AY), x = AX + (rnd() * 2 - 1) * treeRad(y) * .92;
    out += i % 3 ? `<path d="M${f1(x)} ${f1(y)}l-3 5M${f1(x)} ${f1(y)}l3 5" stroke="${i % 2 ? '#0b3b29' : '#2b8a60'}" stroke-width="1.4" stroke-linecap="round"/>`
                 : `<circle class="bulb" cx="${f1(x)}" cy="${f1(y)}" r="1.3" fill="#fff3b0" style="transition-delay:${(n++)*12}ms;animation-delay:${(n*211)%1600}ms"/>`;
  }
  const pts = [];
  for (let t = 0; t < 900 && pts.length < 30; t++) {
    const y = AY + 40 + rnd() * (BY - AY - 50), r = treeRad(y) - 11;
    if (r < 6) continue;
    const x = AX + (rnd() * 2 - 1) * r;
    if (pts.every(p => (p[0] - x) ** 2 + (p[1] - y) ** 2 > 420)) pts.push([x, y]);
  }
  pts.forEach(([x, y]) => { out += `<use href="#${syms[(rnd() * syms.length) | 0]}" transform="translate(${f1(x)} ${f1(y)}) rotate(${((rnd() - .5) * 30).toFixed(0)})"/>`; });
  out += runs.filter(r => r.front).map(road).join('');
  // little wooden fence around the base
  const FR = 128, FY = 380, fry = 28;
  let fence = `<path d="M${AX - FR} ${FY} A${FR} ${fry} 0 0 0 ${AX + FR} ${FY}" fill="none" stroke="#a5713c" stroke-width="3"/>`;
  for (let i = 0; i <= 44; i++) {
    const th = Math.PI * i / 44, x = AX - FR * Math.cos(th), y = FY + fry * Math.sin(th);
    fence += `<path d="M${f1(x - 2.2)} ${f1(y + 4)}v-13l2.2-3 2.2 3v13z" fill="#d4a062" stroke="#a5713c" stroke-width=".8"/>`;
  }
  svg.querySelector('#treeArt').innerHTML = out + fence;
}
