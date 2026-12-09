/* Warm golden background: soft out-of-focus light discs (bokeh) drifting upward and small twinkling sparkles.
   Draws on its own fixed canvas behind the page. Under reduced motion it draws one still frame. */
(() => {
  const reduce = matchMedia('(prefers-reduced-motion: reduce)').matches;
  const cv = document.createElement('canvas');
  cv.id = 'bokeh'; cv.setAttribute('aria-hidden', 'true');
  cv.style.cssText = 'position:fixed;inset:0;width:100%;height:100%;pointer-events:none;z-index:0';
  document.body.prepend(cv);
  const g = cv.getContext('2d');
  const sprite = (soft) => {
    const s = document.createElement('canvas'); s.width = s.height = 128;
    const c = s.getContext('2d'), gr = c.createRadialGradient(64, 64, 0, 64, 64, 64);
    if (soft) { gr.addColorStop(0, 'rgba(255,226,160,1)'); gr.addColorStop(.5, 'rgba(255,200,110,.45)'); gr.addColorStop(1, 'rgba(255,190,90,0)'); }
    else { gr.addColorStop(0, 'rgba(255,236,190,.9)'); gr.addColorStop(.78, 'rgba(255,210,130,.75)'); gr.addColorStop(.9, 'rgba(255,220,150,.95)'); gr.addColorStop(1, 'rgba(255,200,110,0)'); }
    c.fillStyle = gr; c.fillRect(0, 0, 128, 128); return s;
  };
  const SOFT = sprite(true), DISC = sprite(false);
  let W = 0, H = 0;
  const size = () => { const d = Math.min(2, devicePixelRatio || 1); W = innerWidth; H = innerHeight; cv.width = W * d; cv.height = H * d; g.setTransform(d, 0, 0, d, 0, 0); };
  addEventListener('resize', size); size();
  const R = Math.random;
  const disc = Array.from({ length: 30 }, () => ({ x: R(), y: R(), r: 8 + R() ** 2 * 58, a: .06 + R() * .26, v: .004 + R() * .012, p: R() * 6, soft: R() < .45 }));
  const spark = Array.from({ length: 55 }, () => ({ x: R(), y: R(), s: .8 + R() * 2.2, p: R() * 6, w: .6 + R() * 1.6 }));
  function star(x, y, s, a) {
    g.globalAlpha = a; g.beginPath();
    g.moveTo(x, y - s * 3); g.quadraticCurveTo(x, y, x + s * 3, y); g.quadraticCurveTo(x, y, x, y + s * 3); g.quadraticCurveTo(x, y, x - s * 3, y); g.quadraticCurveTo(x, y, x, y - s * 3); g.fill();
  }
  let last = performance.now();
  function frame(now) {
    const dt = Math.min(.05, (now - last) / 1000); last = now;
    g.clearRect(0, 0, W, H); g.globalCompositeOperation = 'lighter';
    for (const b of disc) {
      if (!reduce) { b.y -= b.v * dt * 6; b.p += dt * .4; if (b.y < -.15) { b.y = 1.15; b.x = R(); } }
      g.globalAlpha = b.a * (.75 + .25 * Math.sin(b.p * 1.7));
      const x = b.x * W + Math.sin(b.p) * 14, y = b.y * H, r = b.r;
      g.drawImage(b.soft ? SOFT : DISC, x - r, y - r, r * 2, r * 2);
    }
    g.fillStyle = '#fff3cf';
    for (const s of spark) {
      if (!reduce) s.p += dt * s.w * 2;
      star(s.x * W, s.y * H, s.s, .15 + .85 * Math.max(0, Math.sin(s.p)) ** 3);
    }
    g.globalAlpha = 1; g.globalCompositeOperation = 'source-over';
    if (!reduce) requestAnimationFrame(frame);
  }
  requestAnimationFrame(frame);
})();
