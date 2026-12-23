// Stage furniture: arrow boards on tight corners, straw bales, timber stacks, start and service gantries.
import * as THREE from 'three';
import { mergeGeometries } from '../core/merge.js';
import { hash2, rng } from '../core/util.js';
import { forest } from './gen.js';
import { U, LAMPS, patch, rep, snowy } from '../render/shared.js';
import { KIND } from '../fx/particles.js';

export const SERVICE_EVERY = 2500, START_S = 96;
const canvas = (w, h, f) => { const c = document.createElement('canvas'); c.width = w; c.height = h; f(c.getContext('2d'), w, h); const t = new THREE.CanvasTexture(c); t.colorSpace = THREE.SRGBColorSpace; t.anisotropy = 8; return t; };
const V = (x, y, z) => new THREE.Vector3(x, y, z), rr = (a, b) => a + (b - a) * Math.random();

export class Props {
  constructor(root, land, debris, fx) {
    this.root = root; this.land = land; this.debris = debris; this.fx = fx; this.items = []; this.done = new Set();
    const std = (o) => snowy(new THREE.MeshStandardMaterial(o)), F = '700 italic 120px "Barlow Condensed", "Arial Narrow", sans-serif';
    const chev = (dir) => canvas(256, 170, (g, w, h) => { g.fillStyle = '#f3f1ea'; g.fillRect(0, 0, w, h); g.fillStyle = '#c4231c'; for (let i = -1; i < 4; i++) { const x = i * 86 + 12; g.beginPath(); const p = [[0, 0], [44, 0], [86, h / 2], [44, h], [0, h], [42, h / 2]]; p.forEach(([a, b], k) => { const X = dir > 0 ? w - (x + a) : x + a; if (k) g.lineTo(X, b); else g.moveTo(X, b); }); g.fill(); } g.strokeStyle = '#222'; g.lineWidth = 6; g.strokeRect(0, 0, w, h); for (let i = 0; i < 90; i++) { g.fillStyle = `rgba(92,70,45,${Math.random() * 0.25})`; g.beginPath(); g.arc(Math.random() * w, h - Math.random() ** 2 * h, 1 + Math.random() * 6, 0, 7); g.fill(); } });
    this.mBoard = { 1: std({ map: chev(1), roughness: 0.6 }), '-1': std({ map: chev(-1), roughness: 0.6 }) };
    this.mWood = std({ color: 0x8a6b48, roughness: 0.9 }); this.mSteel = std({ color: 0xb4b8bb, roughness: 0.35, metalness: 0.8 });
    const straw = canvas(256, 128, (g, w, h) => { g.fillStyle = '#a5803c'; g.fillRect(0, 0, w, h); for (let i = 0; i < 5200; i++) { const x = Math.random() * w, y = Math.random() * h, l = 4 + Math.random() * 16, a = (Math.random() - 0.5) * 1.0, v = 95 + Math.random() * 130; g.strokeStyle = `rgba(${v * 1.14 | 0},${v * 0.92 | 0},${v * 0.5 | 0},.75)`; g.lineWidth = 0.6 + Math.random(); g.beginPath(); g.moveTo(x, y); g.lineTo(x + Math.cos(a) * l, y + Math.sin(a) * l); g.stroke(); } g.fillStyle = 'rgba(40,60,120,.75)'; g.fillRect(70, 0, 3, h); g.fillRect(184, 0, 3, h); });
    this.mStraw = std({ map: straw, roughness: 1, bumpMap: straw, bumpScale: 2 }); this.gBale = this._bale();
    const ring = canvas(128, 128, (g) => { g.fillStyle = '#c79f68'; g.fillRect(0, 0, 128, 128); for (let r = 60; r > 3; r -= 3 + Math.random() * 2) { g.strokeStyle = `rgba(120,78,40,${0.25 + Math.random() * 0.4})`; g.lineWidth = 1 + Math.random() * 1.6; g.beginPath(); g.ellipse(64, 64, r, r * 0.96, 0.4, 0, 7); g.stroke(); } g.strokeStyle = '#4a3524'; g.lineWidth = 7; g.beginPath(); g.arc(64, 64, 61, 0, 7); g.stroke(); });
    const bark = canvas(256, 128, (g, w, h) => { g.fillStyle = '#5b4634'; g.fillRect(0, 0, w, h); for (let i = 0; i < 1500; i++) { const v = 50 + Math.random() * 90; g.fillStyle = `rgba(${v * 1.1 | 0},${v * 0.86 | 0},${v * 0.66 | 0},.55)`; g.fillRect(Math.random() * w, Math.random() * h, 5 + Math.random() * 26, 1 + Math.random() * 3); } }); bark.wrapS = bark.wrapT = THREE.RepeatWrapping; bark.repeat.set(2, 2);
    this.mBark = std({ map: bark, roughness: 1, bumpMap: bark, bumpScale: 3 }); this.mEnd = std({ map: ring, roughness: 0.9 });
    this.banner = (txt, bg, fg) => std({ map: canvas(1024, 128, (g, w, h) => { g.fillStyle = bg; g.fillRect(0, 0, w, h); g.fillStyle = fg; g.font = F; g.textAlign = 'center'; g.textBaseline = 'middle'; g.fillText(txt, w / 2, h / 2 + 8); g.fillRect(0, 0, 90, 8); g.fillRect(w - 90, h - 8, 90, 8); }), roughness: 0.75, side: THREE.FrontSide });
    this.checks = []; this.bans = { CHECK: this.banner('CHECKPOINT', '#ffd23c', '#14181b'), START: this.banner('START', '#c4231c', '#fff'), SERVICE: this.banner('SERVICE  ·  CAR REPAIRED', '#12305c', '#fff') };
    this._posts();
  }
  /** Slim marker posts for snow and darkness. They bend out of the way of the car. */
  _posts() {
    const N = this.postN = 80, m = new THREE.MeshStandardMaterial({ roughness: 0.6 }), g = new THREE.CylinderGeometry(0.034, 0.040, 1.6, 7, 6); g.translate(0, 0.68, 0);
    patch(m, 'post', (sh) => {
      for (const k of ['uCarPos', 'uHeadP', 'uHeadD', 'uHeadC', 'uTailP', 'uTailC']) sh.uniforms[k] = U[k];
      sh.vertexShader = 'uniform vec3 uCarPos; varying float vPY; varying vec3 vPW;\n' + rep(sh.vertexShader, '#include <project_vertex>', `vPY = position.y; vec4 pw = modelMatrix*instanceMatrix*vec4(transformed,1.); vec2 pd = pw.xz-uCarPos.xz; float pl = length(pd), pk = smoothstep(2.3,.9,pl)*max(position.y,0.); pw.xz += pd/max(pl,.1)*pk*1.1; pw.y -= pk*.75; vPW = pw.xyz; vec4 mvPosition = viewMatrix*pw; gl_Position = projectionMatrix*mvPosition;`);
      sh.fragmentShader = 'varying float vPY; varying vec3 vPW;\n' + LAMPS + '\n' + sh.fragmentShader; sh.fragmentShader = rep(sh.fragmentShader, '#include <map_fragment>', 'float band = step(1.02,vPY)*step(vPY,1.26); diffuseColor.rgb = mix(vec3(.95,.17,.02), vec3(.95), band);');
      sh.fragmentShader = rep(sh.fragmentShader, '#include <emissivemap_fragment>', '#include <emissivemap_fragment>\n totalEmissiveRadiance += band*min(lampsAt(vPW)*1.5,vec3(7.))+(1.-band)*vec3(.9,.2,.03)*lampsAt(vPW)*.10;');
    });
    this.posts = new THREE.InstancedMesh(g, m, N); this.posts.frustumCulled = false; this.posts.castShadow = false; this.posts.receiveShadow = true; this.posts.count = 0; this.root.add(this.posts); this.postOn = false; this.postI = -1;
  }
  _setPosts(s) {
    const D = 20, i0 = Math.floor((s - 40) / D); if (!this.postOn) { this.posts.count = 0; this.postI = -1; return; } if (i0 === this.postI) return; this.postI = i0; const M = new THREE.Matrix4(), c = this._at(s, 0), ox = Math.round(c.x), oz = Math.round(c.z); this.posts.position.set(ox, 0, oz); this.posts.updateMatrixWorld(); let n = 0;
    for (let i = Math.max(i0, 5); i < i0 + this.postN / 2 && n < this.postN; i++) for (const sd of [1, -1]) { const q = i * D + (sd > 0 ? 0 : 0.5 * D * 0), hw = this.land.road.sample(q, {}).hw, p = this._at(q, sd * (hw + (this.land.snowS(q) > 0.5 ? 1.75 : 1.0))); M.makeRotationFromEuler(new THREE.Euler((hash2(i, sd, 61) - 0.5) * 0.12, 0, (hash2(i, sd, 62) - 0.5) * 0.12)); M.setPosition(p.x - ox, p.y, p.z - oz); this.posts.setMatrixAt(n++, M); }
    this.posts.count = n; this.posts.instanceMatrix.needsUpdate = true;
  }
  _bale() { const g = new THREE.BoxGeometry(1.05, 0.46, 0.52, 10, 5, 5), p = g.attributes.position, r = rng(4); for (let i = 0; i < p.count; i++) { const x = p.getX(i), y = p.getY(i), z = p.getZ(i), k = 1 - 0.09 * ((Math.abs(y) / 0.23) ** 3 * (Math.abs(z) / 0.26) ** 3 + (Math.abs(x) / 0.525) ** 6 * 0.6 * ((Math.abs(y) / 0.23) ** 2)); const n = Math.sin(x * 31 + y * 17) * 0.006 + Math.sin(z * 43 + x * 13) * 0.006; p.setXYZ(i, x * (k + n), y * (k + n), z * (k + n)); } void r; g.computeVertexNormals(); return g; }
  _at(s, lat, out = {}) { const r = this.land.road.sample(s, {}); out.x = r.x + Math.cos(r.th) * lat; out.z = r.z - Math.sin(r.th) * lat; out.y = this.land.heightNear(out.x, out.z, s, {}); out.th = r.th; out.hw = r.hw; return out; }
  _add(o, s, sol) { o.traverse((m) => { if (m.isMesh) m.castShadow = m.receiveShadow = true; }); this.root.add(o); o.updateMatrixWorld(true); this.items.push({ o, s, sol }); }

  _board(s, lat, face, dir) {
    const p = this._at(s, lat), g = new THREE.Group(), b = new THREE.Mesh(new THREE.BoxGeometry(1.0, 0.66, 0.025), [this.mWood, this.mWood, this.mWood, this.mWood, this.mBoard[dir], this.mWood]); b.position.y = 0.92; g.add(b); const w = []; for (const x of [-0.36, 0.36]) w.push(new THREE.BoxGeometry(0.05, 1.35, 0.045).translate(x, 0.55, -0.036)); g.add(new THREE.Mesh(mergeGeometries(w), this.mWood)); g.position.set(p.x, p.y, p.z); g.rotation.y = face;
    const sol = { x: p.x, y: p.y, z: p.z, r: 0.42, h: 1.2, kind: 'soft', weight: 0.008 }; sol.onHit = (c, v) => { this.root.remove(g); this._throw(g, c, v, V(0.5, 0.65, 0.05), V(0, 0.75, 0)); this.onHit && this.onHit('board'); }; this._add(g, s, [sol]);
  }
  _throw(g, c, v, half, centre) { const o = new THREE.Group(); for (const ch of [...g.children]) { ch.position.sub(centre); o.add(ch); } this.debris.add(o, g.position.clone().add(centre), g.quaternion.clone(), V(c.vel.x * rr(0.6, 1.05), 1.5 + v * 0.16, c.vel.z * rr(0.6, 1.05)), V(rr(-6, 6), rr(-6, 6), rr(-6, 6)), half); }
  _baleAt(s, lat, yaw, up = 0) {
    const p = this._at(s, lat), g = new THREE.Group(); g.add(new THREE.Mesh(this.gBale, this.mStraw)); g.position.set(p.x, p.y + 0.21 + up, p.z); g.rotation.y = p.th + yaw; const sol = { x: p.x, y: p.y + up, z: p.z, r: 0.42, h: 0.46, kind: 'soft', weight: 0.045 };
    sol.onHit = (c, v) => { this.root.remove(g); this._throw(g, c, v, V(0.52, 0.22, 0.25), V(0, 0, 0)); const O = this.fx, ox = O.ox || 0, oz = O.oz || 0; for (let i = 0; i < 70; i++) O.p.emit(p.x - ox + rr(-0.4, 0.4), p.y + 0.3, p.z - oz + rr(-0.4, 0.4), c.vel.x * rr(0.3, 1) + rr(-2, 2), rr(0.5, 4), c.vel.z * rr(0.3, 1) + rr(-2, 2), rr(0.9, 2.4), rr(0.012, 0.035), 0.03, 1.8, 5, [0.52, 0.40, 0.17], 1, KIND.LEAF, p.y + 0.02, 0.01); this.onHit && this.onHit('bale'); }; this._add(g, s, [sol]);
  }
  _gantry(s, kind) {
    const c = this._at(s, 0), L = c.hw + 2.3, H = 4.7, g = new THREE.Group(), bars = [], T = (a, b, r) => { const d = b.clone().sub(a), l = d.length(), q = new THREE.Quaternion().setFromUnitVectors(V(0, 1, 0), d.normalize()); bars.push(new THREE.CylinderGeometry(r, r, l, 6).applyQuaternion(q).translate((a.x + b.x) / 2, (a.y + b.y) / 2, (a.z + b.z) / 2)); }, sol = []; const w = 0.17;
    for (const sd of [1, -1]) { const p = this._at(s, sd * L), y0 = p.y - c.y - 0.1, x = sd * L; for (const [a, b] of [[w, w], [-w, w], [w, -w], [-w, -w]]) T(V(x + a, y0, b), V(x + a, H, b), 0.024); for (let y = y0; y < H - 0.4; y += 0.42) { T(V(x - w, y, w), V(x + w, y + 0.42, w), 0.011); T(V(x + w, y, -w), V(x - w, y + 0.42, -w), 0.011); T(V(x + w, y, w), V(x + w, y + 0.42, -w), 0.011); T(V(x - w, y, -w), V(x - w, y + 0.42, w), 0.011); } bars.push(new THREE.BoxGeometry(0.75, 0.10, 0.75).translate(x, y0 + 0.05, 0)); sol.push({ x: p.x, y: p.y, z: p.z, r: 0.3, h: 4, kind: 'rock' }); }
    for (const [y, z] of [[H, w], [H, -w], [H - 0.34, w], [H - 0.34, -w]]) T(V(-L - w, y, z), V(L + w, y, z), 0.024); for (let x = -L; x < L - 0.3; x += 0.42) { T(V(x, H - 0.34, w), V(x + 0.42, H, w), 0.011); T(V(x, H, -w), V(x + 0.42, H - 0.34, -w), 0.011); }
    g.add(new THREE.Mesh(mergeGeometries(bars), this.mSteel)); const bg = new THREE.PlaneGeometry(L * 2 - 0.8, 0.84); for (const f of [1, -1]) { const m = new THREE.Mesh(bg, this.bans[kind]); m.position.set(0, H - 0.6, f * (w + 0.03)); if (f < 0) m.rotation.y = Math.PI; g.add(m); } g.position.set(c.x, c.y, c.z); g.rotation.y = c.th; this._add(g, s, sol);
  }
  _timber(s, sd, seed) {
    const p0 = this._at(s, 0), lat = sd * (p0.hw + 4.6), p = this._at(s, lat), r = rng(seed), len = 3.8, side = [], ends = [], R = 0.19; let y = 0; const rows = 4; for (let k = 0; k < rows; k++) { for (let i = 0; i < 7 - k; i++) { const q = R * (0.82 + r() * 0.26), x = (i - (6 - k) / 2) * R * 2.02 + (r() - 0.5) * 0.02, dz = (r() - 0.5) * 0.35, yy = R + k * R * 1.76; side.push(new THREE.CylinderGeometry(q, q * 1.05, len, 12, 1, true).rotateX(Math.PI / 2).translate(x, yy, dz)); for (const f of [1, -1]) { const c = new THREE.CircleGeometry(q, 12); if (f < 0) c.rotateY(Math.PI); ends.push(c.rotateZ(r() * 6).translate(x, yy, dz + f * len / 2)); } } } void y;
    const g = new THREE.Group(); g.add(new THREE.Mesh(mergeGeometries(side), this.mBark), new THREE.Mesh(mergeGeometries(ends), this.mEnd)); g.position.set(p.x, p.y - 0.06, p.z); g.rotation.y = p.th; const sol = [-1.3, 0, 1.3].map((d) => ({ x: p.x + Math.sin(p.th) * d, z: p.z + Math.cos(p.th) * d, y: p.y, r: 1.15, h: 1.3, kind: 'wood' })); this._add(g, s, sol);
  }

  update(s) {
    this._setPosts(s); const road = this.land.road, ahead = s + 420, once = (k, f) => { if (!this.done.has(k)) { this.done.add(k); f(); } };
    if (START_S < ahead && START_S > s - 100) once('start', () => this._gantry(START_S, 'START'));
    const n = Math.floor(ahead / SERVICE_EVERY); if (n > 0 && n * SERVICE_EVERY > s - 60) once('sv' + n, () => this._gantry(n * SERVICE_EVERY, 'SERVICE'));
    for (const q of this.checks) if (q < ahead && q > s - 60) once('ck' + q, () => this._gantry(q, 'CHECK'));
    for (const c of road.corners) { if (c.s > ahead || c.s < s - 30) continue; once('c' + Math.round(c.s), () => { const L = c.end - c.s, th = road.sample(c.s - 14, {}).th; if (c.grade <= 3) { const N = c.grade <= 2 ? 3 : 2; for (let i = 0; i < N; i++) { const q = c.s + L * (0.32 + 0.16 * i), hw = road.sample(q, {}).hw; this._board(q, -c.dir * (hw + 2.5), Math.PI + th + (road.sample(q, {}).th - th) * 0.5, c.dir); } }
      if (c.grade <= 2 || (c.grade === 3 && hash2(Math.round(c.s), 3, 5) < 0.4)) { const m = c.s + L * 0.5, hw = road.sample(m, {}).hw; for (let i = 0; i < 3; i++) this._baleAt(m + (i - 1) * 1.25, c.dir * (hw + 0.75), Math.PI / 2 + (hash2(i, Math.round(c.s), 9) - 0.5) * 0.3); } }); }
    const g0 = Math.floor(s / 170), g1 = Math.floor(ahead / 170); for (let i = Math.max(1, g0); i <= g1; i++) { const q = i * 170 + hash2(i, 7, 3) * 90; if (hash2(i, 5, 1) < 0.34 && q > s + 60) once('t' + i, () => { const p = this._at(q, 0); const w = this.land.tour.at(p.x, p.z); if (w[0] + w[1] > 0.7 && forest(p.x, p.z) > 0.3 && Math.abs(road.sample(q, {}).k) < 0.012) this._timber(q, hash2(i, 9, 2) < 0.5 ? 1 : -1, i * 77 + 5); }); }
    for (let i = this.items.length - 1; i >= 0; i--) if (this.items[i].s < s - 140) { const it = this.items[i]; this.root.remove(it.o); it.o.traverse((m) => { if (m.isMesh && m.geometry !== this.gBale) m.geometry.dispose(); }); this.items.splice(i, 1); }
  }
  clear() { for (const it of this.items) this.root.remove(it.o); this.items.length = 0; this.done.clear(); this.postI = -1; }
  solids(x, z, R, out) { for (const it of this.items) for (const s of it.sol) if (!s.dead && Math.abs(s.x - x) < R && Math.abs(s.z - z) < R) out.push(s); }
}
