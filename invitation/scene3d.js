// 3D scene that stands on the printed card: candy-ring tree, a toy haul truck circling it,
// and a magic chest that opens with confetti. Units: card width = 1. Local y is "up out of the card";
// card point (x, yCard) sits at local (x, 0, -yCard).
import * as THREE from 'three';

const RED = 0xd7263d, GOLD = 0xffd66b, YEL = 0xf2b705;
let seed = 11;
const rnd = () => (seed = seed * 16807 % 2147483647) / 2147483647;

function canvasTex(w, h, draw) {
  const c = document.createElement('canvas'); c.width = w; c.height = h;
  draw(c.getContext('2d'), w, h);
  const t = new THREE.CanvasTexture(c); t.colorSpace = THREE.SRGBColorSpace; t.anisotropy = 4;
  return t;
}

// Draw the 2D decoration symbols (same as on the card) into one texture atlas.
async function makeAtlas() {
  const tmp = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
  window.drawTreeArt(tmp);
  const defs = tmp.querySelector('defs').outerHTML;
  const syms = [['santa', 0, 0], ['ginger', 0, 2], ['cookie', 0, 0], ['donut', 0, 0], ['lolly', 0, -3], ['gift', 0, 0], ['mstar', 0, 0], ['cane', -5, -8]];
  const cell = 128, sc = 5;
  const uses = syms.map(([id, dx, dy], i) => `<use href="#${id}" transform="translate(${i * cell + cell / 2 + dx * sc} ${cell / 2 + dy * sc}) scale(${sc})"/>`).join('');
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="${cell * syms.length}" height="${cell}">${defs}${uses}</svg>`;
  const img = new Image();
  img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);
  await img.decode();
  const tex = canvasTex(cell * syms.length, cell, (g) => g.drawImage(img, 0, 0));
  return { tex, n: syms.length };
}

function buildTree(atlas) {
  const tree = new THREE.Group();
  const H = 0.74, BR = 0.17, base = 0.03;
  const rad = (y) => BR * (1 - (y - base) / H);

  // needle texture for the cone
  const needles = canvasTex(512, 512, (g, w, h) => {
    g.fillStyle = '#145c45'; g.fillRect(0, 0, w, h);
    for (let i = 0; i < 2600; i++) {
      const x = rnd() * w, y = rnd() * h;
      g.strokeStyle = ['#0b3b29', '#1f7a55', '#2b8a60', '#0f4a34'][i % 4]; g.lineWidth = 2;
      g.beginPath(); g.moveTo(x, y); g.lineTo(x - 5, y + 9); g.moveTo(x, y); g.lineTo(x + 5, y + 9); g.stroke();
    }
  });
  needles.wrapS = needles.wrapT = THREE.RepeatWrapping; needles.repeat.set(3, 3);
  const cone = new THREE.Mesh(new THREE.ConeGeometry(BR, H, 48, 1, false), new THREE.MeshStandardMaterial({ map: needles, roughness: .9 }));
  cone.position.y = base + H / 2; tree.add(cone);

  // trunk/base disc and soft shadow
  const shadow = new THREE.Mesh(new THREE.CircleGeometry(0.3, 48), new THREE.MeshBasicMaterial({
    map: canvasTex(128, 128, (g) => { const r = g.createRadialGradient(64, 64, 4, 64, 64, 64); r.addColorStop(0, 'rgba(255,255,255,.95)'); r.addColorStop(.7, 'rgba(220,240,235,.7)'); r.addColorStop(1, 'rgba(220,240,235,0)'); g.fillStyle = r; g.fillRect(0, 0, 128, 128); }),
    transparent: true, depthWrite: false }));
  shadow.rotation.x = -Math.PI / 2; shadow.position.y = 0.002; tree.add(shadow);
  const trunk = new THREE.Mesh(new THREE.CylinderGeometry(.03, .035, base, 16), new THREE.MeshStandardMaterial({ color: 0x6b3a1e }));
  trunk.position.y = base / 2; tree.add(trunk);

  // candy-stripe rings with bulbs
  const stripe = canvasTex(512, 32, (g, w, h) => { for (let i = 0; i < 32; i++) { g.fillStyle = i % 2 ? '#ffffff' : '#d7263d'; g.fillRect(i * w / 32, 0, w / 32 + 1, h); } });
  const cream = new THREE.MeshStandardMaterial({ color: 0xf7e9b8, roughness: .6 });
  const bulbs = [];
  for (const f of [0.17, 0.38, 0.58, 0.77]) {
    const y = base + H * f, R = rad(y) + 0.036;
    const ring = new THREE.Mesh(new THREE.CylinderGeometry(R, R, 0.02, 64, 1, false),
      [new THREE.MeshStandardMaterial({ map: stripe, roughness: .5 }), cream, cream]);
    ring.position.y = y; tree.add(ring);
    const cnt = Math.round(R * 190);
    for (let i = 0; i < cnt; i++) { const a = i / cnt * Math.PI * 2; bulbs.push([Math.cos(a) * (R + 0.002), y, Math.sin(a) * (R + 0.002), 0.0065, 1]); }
  }
  // fairy lights on the cone
  for (let i = 0; i < 150; i++) {
    const y = base + 0.02 + rnd() * H * .9, r = rad(y) + 0.002, a = rnd() * Math.PI * 2;
    bulbs.push([Math.cos(a) * r, y, Math.sin(a) * r, 0.003, 0]);
  }
  const bulbMesh = new THREE.InstancedMesh(new THREE.SphereGeometry(1, 10, 8), new THREE.MeshBasicMaterial({ color: 0xffffff }), bulbs.length);
  const m = new THREE.Matrix4();
  bulbs.forEach(([x, y, z, s], i) => { m.makeScale(s, s, s); m.setPosition(x, y, z); bulbMesh.setMatrixAt(i, m); });
  tree.add(bulbMesh);

  // candy decals and shiny balls
  const balls = [0xd7263d, 0xffd66b, 0x6fd3ff, 0xf1f1f1, 0xff9de0];
  for (let i = 0; i < 60; i++) {
    const y = base + 0.04 + rnd() * H * .78, r = rad(y), a = rnd() * Math.PI * 2;
    if (i % 3 === 0) {
      const b = new THREE.Mesh(new THREE.SphereGeometry(0.011, 14, 10), new THREE.MeshStandardMaterial({ color: balls[i % balls.length], roughness: .2, metalness: .3 }));
      b.position.set(Math.cos(a) * (r + .006), y, Math.sin(a) * (r + .006)); tree.add(b);
    } else {
      const k = (rnd() * atlas.n) | 0, s = 0.042;
      const g = new THREE.PlaneGeometry(s, s);
      const uv = g.attributes.uv; for (let j = 0; j < uv.count; j++) uv.setX(j, (k + uv.getX(j)) / atlas.n);
      const d = new THREE.Mesh(g, new THREE.MeshBasicMaterial({ map: atlas.tex, transparent: true, alphaTest: .3, side: THREE.DoubleSide }));
      d.position.set(Math.cos(a) * (r + .004), y, Math.sin(a) * (r + .004));
      d.lookAt(Math.cos(a) * 2, y + 2 * BR / H * 0.4, Math.sin(a) * 2); tree.add(d);
    }
  }

  // star on top
  const sh = new THREE.Shape();
  for (let i = 0; i < 10; i++) { const rr = i % 2 ? .018 : .042, a = i / 10 * Math.PI * 2 + Math.PI / 2; (i ? sh.lineTo : sh.moveTo).call(sh, Math.cos(a) * rr, Math.sin(a) * rr); }
  const star = new THREE.Mesh(new THREE.ExtrudeGeometry(sh, { depth: .012, bevelEnabled: true, bevelSize: .003, bevelThickness: .003 }),
    new THREE.MeshStandardMaterial({ color: GOLD, emissive: 0xffb000, emissiveIntensity: .8, metalness: .4, roughness: .3 }));
  star.geometry.center(); star.position.y = base + H + 0.03; tree.add(star);
  const glow = new THREE.Sprite(new THREE.SpriteMaterial({
    map: canvasTex(128, 128, (g) => { const r = g.createRadialGradient(64, 64, 0, 64, 64, 64); r.addColorStop(0, 'rgba(255,240,170,.9)'); r.addColorStop(1, 'rgba(255,214,107,0)'); g.fillStyle = r; g.fillRect(0, 0, 128, 128); }),
    transparent: true, depthWrite: false, blending: THREE.AdditiveBlending }));
  glow.scale.set(.16, .16, 1); glow.position.copy(star.position); tree.add(glow);

  // little wooden fence with a gap at the front
  const pick = new THREE.MeshStandardMaterial({ color: 0xd4a062, roughness: .8 });
  const fence = new THREE.Group();
  for (let i = 0; i < 44; i++) {
    const a = i / 44 * Math.PI * 2; if (Math.abs(Math.sin(a) - 1) < .02 || (Math.sin(a) > .93)) continue;
    const p = new THREE.Mesh(new THREE.BoxGeometry(.008, .03, .004), pick);
    p.position.set(Math.cos(a) * .215, .015, Math.sin(a) * .215); p.rotation.y = -a; fence.add(p);
  }
  tree.add(fence);
  // golden arch door facing the viewer (local +z)
  const arch = new THREE.Mesh(new THREE.TorusGeometry(.035, .006, 8, 24, Math.PI), new THREE.MeshStandardMaterial({ color: 0xd9a441, metalness: .5, roughness: .3 }));
  arch.position.set(0, .05, rad(.05) + .004); tree.add(arch);

  return { tree, bulbMesh, bulbs, star };
}

function buildTruck() {
  const t = new THREE.Group();
  const yel = new THREE.MeshStandardMaterial({ color: YEL, roughness: .45 }), dark = new THREE.MeshStandardMaterial({ color: 0x262626, roughness: .7 });
  const box = (w, h, d, mat, x, y, z) => { const b = new THREE.Mesh(new THREE.BoxGeometry(w, h, d), mat); b.position.set(x, y, z); t.add(b); return b; };
  box(.135, .012, .05, dark, 0, .024, 0);
  const bed = box(.085, .036, .058, yel, -.017, .05, 0); bed.rotation.z = .07;
  box(.04, .006, .06, new THREE.MeshStandardMaterial({ color: 0xe0a800 }), .033, .072, 0);
  box(.03, .032, .046, yel, .048, .046, 0);
  box(.002, .014, .034, new THREE.MeshStandardMaterial({ color: 0xbfe6f2, emissive: 0x335566 }), .064, .052, 0);
  box(.004, .006, .008, new THREE.MeshBasicMaterial({ color: 0xfff3b0 }), .068, .028, .016);
  box(.004, .006, .008, new THREE.MeshBasicMaterial({ color: 0xfff3b0 }), .068, .028, -.016);
  const gift = box(.024, .022, .024, new THREE.MeshStandardMaterial({ color: RED }), -.02, .08, 0);
  box(.026, .023, .006, new THREE.MeshStandardMaterial({ color: GOLD }), -.02, .08, 0);
  box(.006, .023, .026, new THREE.MeshStandardMaterial({ color: GOLD }), -.02, .08, 0);
  void gift;
  const wheels = [];
  const wg = new THREE.CylinderGeometry(.019, .019, .016, 18), hub = new THREE.MeshStandardMaterial({ color: 0x8a8a8a, metalness: .6 });
  for (const x of [-.042, .042]) for (const z of [-.031, .031]) {
    const w = new THREE.Group(); w.position.set(x, .019, z);
    const tire = new THREE.Mesh(wg, dark); tire.rotation.x = Math.PI / 2; w.add(tire);
    const h = new THREE.Mesh(new THREE.BoxGeometry(.022, .006, .017), hub); w.add(h);
    t.add(w); wheels.push(w);
  }
  return { truck: t, wheels };
}

function buildChest() {
  const c = new THREE.Group();
  const wood = new THREE.MeshStandardMaterial({ color: 0x8a4a22, roughness: .8 }), gold = new THREE.MeshStandardMaterial({ color: 0xe7b43a, metalness: .5, roughness: .35 });
  const W = .15, D = .095, Hh = .07;
  const base = new THREE.Mesh(new THREE.BoxGeometry(W, Hh, D), wood); base.position.y = Hh / 2; c.add(base);
  for (const x of [-.045, .045]) { const b = new THREE.Mesh(new THREE.BoxGeometry(.014, Hh + .002, D + .004), gold); b.position.set(x, Hh / 2, 0); c.add(b); }
  const inside = new THREE.Mesh(new THREE.BoxGeometry(W - .01, .004, D - .01), new THREE.MeshBasicMaterial({ color: 0xffe89a })); inside.position.y = Hh - .004; c.add(inside);
  const lock = new THREE.Mesh(new THREE.BoxGeometry(.024, .03, .008), gold); lock.position.set(0, Hh - .012, D / 2 + .003); c.add(lock);
  // lid hinged along the back top edge
  const hinge = new THREE.Group(); hinge.position.set(0, Hh, -D / 2); c.add(hinge);
  const lidGeo = new THREE.CylinderGeometry(D / 2, D / 2, W, 24, 1, false, 0, Math.PI);
  const lid = new THREE.Mesh(lidGeo, [wood, wood, wood]); lid.rotation.z = Math.PI / 2; lid.rotation.y = 0; lid.position.set(0, 0, D / 2); hinge.add(lid);
  // the half cylinder is open downwards: close its flat side
  const cap = new THREE.Mesh(new THREE.PlaneGeometry(W, D), wood); cap.rotation.x = Math.PI / 2; cap.position.set(0, -.0005, D / 2); hinge.add(cap);
  for (const x of [-.045, .045]) { const b = new THREE.Mesh(new THREE.CylinderGeometry(D / 2 + .002, D / 2 + .002, .014, 24, 1, false, 0, Math.PI), gold); b.rotation.z = Math.PI / 2; b.position.set(x, 0, D / 2); hinge.add(b); }
  const light = new THREE.PointLight(0xffd66b, 0, .6); light.position.set(0, Hh + .04, 0); c.add(light);
  const beam = new THREE.Mesh(new THREE.CylinderGeometry(.09, .05, .35, 24, 1, true), new THREE.MeshBasicMaterial({ color: 0xffe89a, transparent: true, opacity: 0, blending: THREE.AdditiveBlending, depthWrite: false, side: THREE.DoubleSide }));
  beam.position.y = Hh + .175; c.add(beam);
  return { chest: c, hinge, light, beam };
}

export async function createInviteScene() {
  const root = new THREE.Group();
  const atlas = await makeAtlas();
  const T = buildTree(atlas);
  T.tree.position.set(0, 0, 0.19); root.add(T.tree);
  const R = buildTruck(); root.add(R.truck);
  const C = buildChest(); C.chest.position.set(0.37, 0, 0.27); C.chest.rotation.y = -0.5; root.add(C.chest);

  // falling snow over the card
  const N = 220, pos = new Float32Array(N * 3);
  for (let i = 0; i < N; i++) { pos[i * 3] = rnd() - .5; pos[i * 3 + 1] = rnd() * 1.1; pos[i * 3 + 2] = (rnd() - .5) * 1.4; }
  const sg = new THREE.BufferGeometry(); sg.setAttribute('position', new THREE.BufferAttribute(pos, 3));
  const snow = new THREE.Points(sg, new THREE.PointsMaterial({ color: 0xffffff, size: .008, transparent: true, opacity: .9, depthWrite: false }));
  root.add(snow);

  // confetti pieces (reused)
  const COLS = [0xd7263d, 0xf2b705, 0xffd66b, 0x6fd3ff, 0xff9de0, 0x9dff8a, 0xffffff];
  const conf = [];
  const cg = new THREE.PlaneGeometry(.012, .007);
  for (let i = 0; i < 160; i++) {
    const p = new THREE.Mesh(cg, new THREE.MeshBasicMaterial({ color: COLS[i % COLS.length], side: THREE.DoubleSide }));
    p.visible = false; root.add(p); conf.push({ p, v: new THREE.Vector3(), s: new THREE.Vector3() });
  }

  let opened = false, openT = 0, angle = 0;
  const col = new THREE.Color();
  function burst() {
    const o = new THREE.Vector3(); C.chest.getWorldPosition(o); root.worldToLocal(o); o.y += .09;
    for (const c of conf) {
      c.p.visible = true; c.p.position.copy(o);
      const a = Math.random() * Math.PI * 2, sp = .25 + Math.random() * .35;
      c.v.set(Math.cos(a) * sp * .5, .7 + Math.random() * .6, Math.sin(a) * sp * .5);
      c.s.set(Math.random() * 10, Math.random() * 10, Math.random() * 10);
    }
  }
  function open() {
    if (opened) { burst(); return; }
    opened = true; openT = 0; burst();
  }

  function update(dt, time) {
    // truck orbit
    angle += dt * .55;
    const r = .27;
    R.truck.position.set(Math.cos(angle) * r, 0, 0.19 + Math.sin(angle) * r);
    R.truck.rotation.y = Math.atan2(-Math.cos(angle), -Math.sin(angle));
    for (const w of R.wheels) w.rotation.z -= dt * 9;
    // twinkle
    T.bulbs.forEach((b, i) => {
      const k = .55 + .45 * Math.sin(time * 3 + i * 1.7);
      col.setHex(b[4] ? (i % 3 ? 0xfff2b0 : 0xffc83d) : 0xfff6c8).multiplyScalar(k + .2);
      T.bulbMesh.setColorAt(i, col);
    });
    T.bulbMesh.instanceColor.needsUpdate = true;
    T.star.rotation.y += dt * 1.2;
    // snow
    const a = sg.attributes.position;
    for (let i = 0; i < N; i++) { let y = a.getY(i) - dt * .08; if (y < 0) y = 1.1; a.setY(i, y); a.setX(i, a.getX(i) + Math.sin(time + i) * .0003); }
    a.needsUpdate = true;
    // chest
    if (opened) {
      openT = Math.min(1, openT + dt * 1.4);
      const e = 1 - (1 - openT) ** 3;
      C.hinge.rotation.x = -1.9 * e;
      C.light.intensity = 1.5 * e; C.beam.material.opacity = .35 * e * (.8 + .2 * Math.sin(time * 4));
    }
    for (const c of conf) {
      if (!c.p.visible) continue;
      c.v.y -= dt * 1.4; c.v.multiplyScalar(1 - dt * 1.2);
      c.p.position.addScaledVector(c.v, dt);
      c.p.rotation.set(c.s.x += dt * 6, c.s.y += dt * 4, c.s.z);
      if (c.p.position.y < .002) { c.p.position.y = .002; c.v.set(0, 0, 0); c.p.rotation.set(-Math.PI / 2, 0, c.s.z); }
    }
  }
  return { root, update, open, chest: C.chest, get opened() { return opened; } };
}
