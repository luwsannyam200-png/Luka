// 3D scene that stands on the printed card: tree wrapped by a candy-striped spiral road, a T7H truck climbing it,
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

  // candy-stripe spiral haul road wrapping the cone, with bulbs on its outer edge
  const stripe = canvasTex(512, 32, (g, w, h) => { for (let i = 0; i < 32; i++) { g.fillStyle = i % 2 ? '#ffffff' : '#d7263d'; g.fillRect(i * w / 32, 0, w / 32 + 1, h); } });
  stripe.wrapS = THREE.RepeatWrapping;
  const bulbs = [];
  const RW = .05, RT = .014, TURNS = 3.25, TH0 = 0.6, Y0 = .012, Y1 = base + H * .8;
  const road = (u, lane = .5) => {
    const y = Y0 + u * (Y1 - Y0), th = TH0 + u * TURNS * Math.PI * 2, r = Math.max(0, rad(Math.max(y, base))) + RW * lane - .004;
    return new THREE.Vector3(Math.cos(th) * r, y, Math.sin(th) * r);
  };
  const NS = 700, top = [], side = [], tuv = [], suv = [], idxT = [], idxS = [];
  for (let i = 0; i <= NS; i++) {
    const u = i / NS, a = road(u, 0), o = road(u, 1), ob = o.clone(); ob.y -= RT;
    top.push(a.x, a.y, a.z, o.x, o.y, o.z); tuv.push(u * 60, 0, u * 60, 1);
    side.push(o.x, o.y, o.z, ob.x, ob.y, ob.z); suv.push(u * 70, 1, u * 70, 0);
    if (i < NS) { const k = i * 2; idxT.push(k, k + 2, k + 1, k + 1, k + 2, k + 3); idxS.push(k, k + 2, k + 1, k + 1, k + 2, k + 3); }
    if (i % 9 === 4) { const m = road(u, 1.02); bulbs.push([m.x, m.y - RT / 2, m.z, 0.0055, 1]); }
  }
  const strip = (pos, uv, idx, mat) => { const g = new THREE.BufferGeometry(); g.setAttribute('position', new THREE.Float32BufferAttribute(pos, 3)); g.setAttribute('uv', new THREE.Float32BufferAttribute(uv, 2)); g.setIndex(idx); g.computeVertexNormals(); const m = new THREE.Mesh(g, mat); tree.add(m); };
  strip(top, tuv, idxT, new THREE.MeshStandardMaterial({ color: 0xf7e9b8, roughness: .6, side: THREE.DoubleSide }));
  strip(side, suv, idxS, new THREE.MeshStandardMaterial({ map: stripe, roughness: .5, side: THREE.DoubleSide }));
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
    const a = i / 44 * Math.PI * 2; 
    const p = new THREE.Mesh(new THREE.BoxGeometry(.008, .03, .004), pick);
    p.position.set(Math.cos(a) * .25, .015, Math.sin(a) * .25); p.rotation.y = -a; fence.add(p);
  }
  tree.add(fence);
  return { tree, bulbMesh, bulbs, star, road };
}

// 2025 Sinotruk HOWO T7H style 8x4 tipper, built facing +x, then turned so it drives along +z.
function buildTruck() {
  const t = new THREE.Group();
  const M = (c, o = {}) => new THREE.MeshStandardMaterial({ color: c, roughness: .5, ...o });
  const white = M(0xf4f4f2, { roughness: .35 }), red = M(0xb5332e), redD = M(0x8f2420), dark = M(0x262626, { roughness: .7 }), glass = M(0x1d3b55, { roughness: .1, metalness: .3 });
  const box = (w, h, d, mat, x, y, z) => { const b = new THREE.Mesh(new THREE.BoxGeometry(w, h, d), mat); b.position.set(x, y, z); t.add(b); return b; };
  // chassis and tipper body
  box(.15, .012, .044, dark, 0, .026, 0);
  box(.1, .04, .054, red, -.024, .054, 0);
  box(.102, .006, .056, M(0xd9473f), -.024, .077, 0);
  for (const x of [-.06, -.037, -.014, .009]) box(.004, .036, .057, redD, x, .054, 0);
  // gift in the body
  box(.02, .018, .02, M(0xd7263d), -.03, .089, 0); box(.022, .019, .005, M(0xffd66b), -.03, .089, 0); box(.005, .019, .022, M(0xffd66b), -.03, .089, 0);
  // cab-over cab with roof deflector, windscreen, stripes, grille, lights, mirrors
  box(.042, .05, .056, white, .051, .057, 0);
  const defl = box(.03, .012, .05, M(0xe4e4e0), .049, .088, 0); defl.rotation.z = -.25;
  box(.002, .02, .046, glass, .073, .066, 0);
  for (const z of [-.0285, .0285]) { box(.022, .016, .002, glass, .05, .066, z); box(.042, .004, .002, M(0xd7263d), .051, .049, z); box(.042, .002, .002, M(0x1d4e8f), .051, .045, z); }
  box(.003, .016, .036, M(0x3a3a3a), .0735, .042, 0);
  box(.012, .008, .06, dark, .07, .028, 0);
  for (const z of [-.02, .02]) box(.003, .006, .01, new THREE.MeshBasicMaterial({ color: 0xfff3b0 }), .075, .036, z);
  for (const z of [-.033, .033]) box(.004, .014, .003, dark, .07, .07, z);
  box(.012, .012, .01, M(0xa9b2b0, { metalness: .5 }), .028, .03, .025);
  // four axles (8x4), two steering at the front
  const wheels = [];
  const wg = new THREE.CylinderGeometry(.0135, .0135, .012, 16), hub = M(0x9a9a9a, { metalness: .6 });
  for (const x of [-.052, -.024, .036, .062]) for (const z of [-.027, .027]) {
    const w = new THREE.Group(); w.position.set(x, .0135, z);
    const tire = new THREE.Mesh(wg, dark); tire.rotation.x = Math.PI / 2; w.add(tire);
    w.add(new THREE.Mesh(new THREE.BoxGeometry(.016, .005, .0125), hub));
    t.add(w); wheels.push(w);
  }
  t.rotation.y = -Math.PI / 2; // local +x -> holder +z (lookAt direction)
  const holder = new THREE.Group(); holder.add(t);
  return { truck: holder, wheels };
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
  const R = buildTruck(); R.truck.scale.setScalar(.62); T.tree.add(R.truck);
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

  let opened = false, openT = 0, tt = 0;
  const look = new THREE.Matrix4(), UP = new THREE.Vector3(0, 1, 0);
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
    // truck climbs the spiral road, then drives back down
    tt += dt;
    const ph = (tt / 18) % 2, up = ph < 1, lin = up ? ph : 2 - ph, u = .5 - Math.cos(lin * Math.PI) / 2;
    const p = T.road(u), q = T.road(Math.min(1, Math.max(0, u + (up ? .003 : -.003))));
    if (p.distanceToSquared(q) > 1e-10) { R.truck.position.copy(p); look.lookAt(q, p, UP); R.truck.quaternion.setFromRotationMatrix(look); }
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
