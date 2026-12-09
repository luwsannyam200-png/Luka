/* Shared drawing of the planners' tree: used by the invitation page and the printed AR card. */
function drawTreeArt(svg){
  svg.innerHTML = '<defs>          <linearGradient id="gT" x1="0" x2="1"><stop offset="0" stop-color="#1f6b4c"/><stop offset=".5" stop-color="#134d37"/><stop offset="1" stop-color="#0a2e21"/></linearGradient>          <radialGradient id="gH"><stop offset="0" stop-color="#fff3b0" stop-opacity=".9"/><stop offset="1" stop-color="#ffd66b" stop-opacity="0"/></radialGradient>          <g id="cane"><path d="M0 16V4a5 5 0 0 1 10 0" fill="none" stroke="#fff" stroke-width="3.4" stroke-linecap="round"/><path d="M0 16V4a5 5 0 0 1 10 0" fill="none" stroke="#d7263d" stroke-width="3.4" stroke-dasharray="3 3"/></g>          <g id="ginger"><circle cx="0" cy="-7" r="5" fill="#c97b3a"/><path d="M-3-3h6l7 3-1 3-6-2 2 10-3 1-2-6-2 6-3-1 2-10-6 2-1-3z" fill="#c97b3a"/><path d="M-4 1h8M-2-8h0M2-8h0" stroke="#fff" stroke-width="1.6" stroke-linecap="round"/></g>          <g id="santa"><circle r="8" fill="#f7d6bd"/><path d="M-8 1a8 8 0 0 0 16 0q-8 12-16 0z" fill="#fff"/><path d="M-8-3q8-14 16 0z" fill="#d7263d"/><rect x="-9" y="-4" width="18" height="3" rx="1.5" fill="#fff"/><circle cx="-3" cy="0" r="1" fill="#333"/><circle cx="3" cy="0" r="1" fill="#333"/><circle cx="0" cy="2" r="1.4" fill="#e88"/></g>          <g id="cookie"><circle r="8" fill="#e0a75e"/><circle r="8" fill="none" stroke="#b9792f" stroke-width="1.5"/><circle cx="-3" cy="-2" r="1.6" fill="#5a3214"/><circle cx="3" cy="1" r="1.6" fill="#5a3214"/><circle cx="-1" cy="4" r="1.4" fill="#5a3214"/></g>          <g id="donut"><circle r="8.5" fill="#d8954a"/><circle r="6.5" fill="#f58bb8"/><circle r="2.6" fill="#0a2e21"/><path d="M-4-3l1 1M3-4l1 1M4 2l1 1M-4 3l1-1" stroke="#fff" stroke-width="1.2"/></g>          <g id="lolly"><rect x="-1" y="5" width="2" height="9" fill="#fff"/><circle r="7" fill="#fff"/><path d="M0 0a2 2 0 0 1 3 1a4 4 0 0 1-6 2a6 6 0 0 1 8-8" fill="none" stroke="#d7263d" stroke-width="2"/></g>          <g id="gift"><rect x="-7" y="-6" width="14" height="12" rx="1" fill="#d7263d"/><rect x="-1.5" y="-6" width="3" height="12" fill="#ffd66b"/><rect x="-7" y="-1.5" width="14" height="3" fill="#ffd66b"/><path d="M0-6q-5-5-5 0zM0-6q5-5 5 0z" fill="#ffd66b"/></g>          <g id="mstar"><polygon points="0,-9 2.6,-3 9,-3 4,1.4 6,8 0,4 -6,8 -4,1.4 -9,-3 -2.6,-3" fill="#ffd23f" stroke="#e6a800" stroke-width="1"/></g>          <g id="ball"><circle r="6" fill="#f1f1f1"/><path d="M-6 0h12" stroke="#d7263d" stroke-width="3"/><circle cx="-2" cy="-2" r="1.6" fill="#fff"/></g>        </defs>        <g id="treeArt"></g>        <circle class="halo" cx="150" cy="22" r="40" fill="url(#gH)"/>        <polygon class="star" fill="#ffd66b" stroke="#fff3b0" stroke-width="2" points="150,0 157,15 173,16 161,27 165,43 150,35 135,43 139,27 127,16 143,15"/>';

  const AX = 150, AY = 24, BY = 372, BR = 100;
  const rad = y => BR * (y - AY) / (BY - AY);
  const rings = [92, 160, 228, 298];
  let seed = 7; const rnd = () => (seed = seed * 16807 % 2147483647) / 2147483647;
  const syms = ['cane','ginger','santa','cookie','donut','lolly','gift','mstar','ball','mstar','cane','santa'];
  let out = '', n = 0;
  const seg = (yt, yb) => {
    const rt = rad(yt), rb = rad(yb), k = .24;
    let g = `<path d="M${AX-rt} ${yt} L${AX-rb} ${yb} Q${AX} ${yb + 2*k*rb} ${AX+rb} ${yb} L${AX+rt} ${yt}Z" fill="url(#gT)"/>`;
    // needles texture + tiny fairy lights
    for (let i = 0; i < (yb - yt) * 1.6; i++) {
      const y = yt + rnd() * (yb - yt), r = rad(y), x = AX + (rnd()*2 - 1) * r * .92;
      g += i % 3 ? `<path d="M${x.toFixed(1)} ${y.toFixed(1)}l-3 5M${x.toFixed(1)} ${y.toFixed(1)}l3 5" stroke="${i%2?'#0b3b29':'#2b8a60'}" stroke-width="1.4" stroke-linecap="round"/>`
                 : `<circle class="bulb" cx="${x.toFixed(1)}" cy="${y.toFixed(1)}" r="1.3" fill="#fff3b0" style="transition-delay:${(n++)*12}ms;animation-delay:${(n*211)%1600}ms"/>`;
    }
    // candy decorations, spaced apart
    const pts = [], want = Math.round((rt + rb) * (yb - yt) / 520) + 1;
    for (let t = 0; t < 300 && pts.length < want; t++) {
      const y = yt + 12 + rnd() * (yb - yt - 18), r = rad(y) - 11;
      if (r < 6) continue;
      const x = AX + (rnd()*2 - 1) * r;
      if (pts.every(p => (p[0]-x)**2 + (p[1]-y)**2 > 400)) pts.push([x, y]);
    }
    pts.forEach(([x, y]) => { g += `<use href="#${syms[(rnd()*syms.length)|0]}" transform="translate(${x.toFixed(1)} ${y.toFixed(1)}) rotate(${((rnd()-.5)*30).toFixed(0)})"/>`; });
    return g;
  };
  const ring = y => {
    const R = rad(y) + 17, ry = R * .24, h = 9;
    const arc = (yy, sw) => `M${AX-R} ${yy} A${R} ${ry} 0 0 0 ${AX+R} ${yy}`;
    let g = `<ellipse cx="${AX}" cy="${y}" rx="${R}" ry="${ry}" fill="#f7e9b8" stroke="#e2c46e" stroke-width="1.5"/>`;
    g += `<path d="M${AX-R} ${y} A${R} ${ry} 0 0 0 ${AX+R} ${y} L${AX+R} ${y+h} A${R} ${ry} 0 0 1 ${AX-R} ${y+h}Z" fill="#fff"/>`;
    g += `<path d="${arc(y + h/2)}" fill="none" stroke="#d7263d" stroke-width="${h}" stroke-dasharray="9 9"/>`;
    const cnt = Math.round(R / 7);
    for (let i = 1; i < cnt; i++) {
      const th = Math.PI * i / cnt, x = AX - R * Math.cos(th), yy = y + h/2 + ry * Math.sin(th);
      g += `<circle class="bulb" cx="${x.toFixed(1)}" cy="${yy.toFixed(1)}" r="3.6" fill="#fff6c8" stroke="#ffc83d" stroke-width="1.2" style="transition-delay:${(n++)*25}ms;animation-delay:${(n*137)%1600}ms"/>`;
    }
    return g;
  };
  // draw from bottom to top so each cone section hides the back of the ring below it
  out += seg(rings[3], BY);
  for (let i = 3; i >= 0; i--) { out += ring(rings[i]); out += seg(i ? rings[i-1] : AY + .01, rings[i]); }
  // arched door at the base
  out += `<path d="M128 392V364a22 22 0 0 1 44 0V392Z" fill="#0a2e21"/><use href="#cookie" transform="translate(141 377)"/><use href="#donut" transform="translate(160 372)"/>`;
  out += `<path d="M128 392V364a22 22 0 0 1 44 0V392" fill="none" stroke="#d9a441" stroke-width="7"/><path d="M128 392V364a22 22 0 0 1 44 0V392" fill="none" stroke="#f7d27a" stroke-width="2"/>`;
  // little wooden fence around the base
  const FR = 122, FY = 380, fry = 26;
  let fence = `<path d="M${AX-FR} ${FY} A${FR} ${fry} 0 0 0 ${AX-30} ${FY+fry*.97}M${AX+30} ${FY+fry*.97} A${FR} ${fry} 0 0 0 ${AX+FR} ${FY}" fill="none" stroke="#a5713c" stroke-width="3"/>`;
  for (let i = 0; i <= 40; i++) {
    const th = Math.PI * i / 40, x = AX - FR * Math.cos(th), y = FY + fry * Math.sin(th);
    if (Math.abs(x - AX) < 30) continue;
    fence += `<path d="M${(x-2.2).toFixed(1)} ${(y+4).toFixed(1)}v-13l2.2-3 2.2 3v13z" fill="#d4a062" stroke="#a5713c" stroke-width=".8"/>`;
  }
  svg.querySelector('#treeArt').innerHTML = out + fence;
}
