// Collisions with trees and rocks, and everything that follows: crumpled panels, broken glass, parts torn off.
import * as THREE from 'three';
import { clamp, damp, lerp, noise2, sat, smoothstep, rng } from '../core/util.js';
import { SPECIES } from '../world/gen.js';

const V = (x = 0, y = 0, z = 0) => new THREE.Vector3(x, y, z), R = Math.random, rr = (a, b) => a + (b - a) * Math.random();

/** Loose parts tumbling down the road. */
export class Debris {
  constructor(root, land) { this.root = root; this.land = land; this.items = []; }
  add(obj, pos, q, vel, w, half, life = 40) { obj.position.copy(pos); obj.quaternion.copy(q); this.root.add(obj); this.items.push({ obj, p: pos.clone(), q: q.clone(), v: vel.clone(), w: w.clone(), h: half, t: life, rest: 0 }); if (this.items.length > 40) this._drop(0); }
  _drop(i) { const d = this.items[i]; this.root.remove(d.obj); this.items.splice(i, 1); }
  clear() { while (this.items.length) this._drop(0); }
  update(dt, s, car) {
    const n = V(), dq = new THREE.Quaternion(), ax = V(), c = V(); dt = Math.min(dt, 0.05);
    for (let i = this.items.length - 1; i >= 0; i--) {
      const d = this.items[i]; d.t -= dt; if (d.t < 0) { this._drop(i); continue; } if (d.rest > 0.6) continue;
      d.v.y -= 9.81 * dt; d.v.multiplyScalar(1 - 0.12 * dt * Math.min(20, d.v.length()) * 0.2); d.p.addScaledVector(d.v, dt);
      if (car) { const dx = d.p.x - car.pos.x, dz = d.p.z - car.pos.z, lx = dx * car.X.x + dz * car.X.z, lz = dx * car.Z.x + dz * car.Z.z, m = Math.min(0.5, Math.max(d.h.x, d.h.z) * 0.5), ox = 0.85 + m - Math.abs(lx); if (ox > 0 && Math.abs(lz) < 1.9 && d.p.y < car.pos.y + 0.75) { const q = Math.sign(lx) || 1, k = Math.min(ox, 5 * dt) * q; d.p.x += car.X.x * k; d.p.z += car.X.z * k; const vl = d.v.x * car.X.x + d.v.z * car.X.z; if (vl * q < 0.6) { const a = q * 0.6 - vl; d.v.x += car.X.x * a; d.v.z += car.X.z * a; } } }
      const wl = d.w.length(); if (wl > 1e-3) { dq.setFromAxisAngle(ax.copy(d.w).multiplyScalar(1 / wl), wl * dt); d.q.premultiply(dq); }
      // The lowest corner decides how high it lies.
      let low = 0; for (let k = 0; k < 8; k++) { c.set(k & 1 ? d.h.x : -d.h.x, k & 2 ? d.h.y : -d.h.y, k & 4 ? d.h.z : -d.h.z).applyQuaternion(d.q); if (c.y < low) { low = c.y; n.copy(c); } }
      const g = this.land.heightNear(d.p.x, d.p.z, s, {}) + 0.012; if (d.p.y + low < g) {
        d.p.y = g - low; const vn = d.v.y; if (vn < 0) { d.v.y = -vn * 0.28; d.w.x += (-n.z * vn) * 1.4; d.w.z += n.x * vn * 1.4; } const f = Math.exp(-dt * 3.2); d.v.x *= f; d.v.z *= f; d.w.multiplyScalar(Math.exp(-dt * 3.6));
        // Settle flat.
        ax.set(0, 0, 0)[d.h.x < d.h.y ? (d.h.x < d.h.z ? 'x' : 'z') : d.h.y < d.h.z ? 'y' : 'z'] = 1; ax.applyQuaternion(d.q); c.set(0, ax.y < 0 ? -1 : 1, 0); dq.setFromUnitVectors(ax, c).multiply(d.q); d.q.slerp(dq, damp(4, dt)); if (d.v.lengthSq() < 0.02 && d.w.lengthSq() < 0.05) d.rest += dt; else d.rest = 0; }
      d.obj.position.copy(d.p); d.obj.quaternion.copy(d.q);
    }
  }
}

/** Broken glass and splinters of plastic: they bounce, glitter and stay where they fall. One draw call, and nothing to do once they lie still. */
export class Shards {
  constructor(root, land, n = 320) {
    const g = new THREE.BufferGeometry(); g.setAttribute('position', new THREE.Float32BufferAttribute([-1, 0, -0.7, 0.9, 0.05, -0.9, 0.55, 0, 1, -1, 0, -0.7, 0.55, 0, 1, -0.75, -0.05, 0.6, -1, -0.16, -0.7, 0.55, -0.16, 1, 0.9, -0.12, -0.9, -1, -0.16, -0.7, -0.75, -0.2, 0.6, 0.55, -0.16, 1], 3)); g.computeVertexNormals();
    const m = this.mesh = new THREE.InstancedMesh(g, new THREE.MeshStandardMaterial({ roughness: 0.08, metalness: 0.35, side: THREE.DoubleSide }), n); m.instanceColor = new THREE.InstancedBufferAttribute(new Float32Array(n * 3), 3); m.frustumCulled = false; m.castShadow = false; m.receiveShadow = true; m.visible = false; root.add(m); this.land = land; this.n = n; this.i = 0; this.L = Array.from({ length: n }, () => null); this.moving = 0; this.o = new THREE.Object3D(); m.count = 0;
  }
  clear() { this.L.fill(null); this.i = 0; this.moving = 0; this.mesh.count = 0; this.mesh.visible = false; }
  /** n pieces from around p (world), spread over box e, thrown with the car. col: [r, g, b]; size in metres. */
  burst(p, e, vel, n, col, size, out, R) {
    for (let k = 0; k < n; k++) { const i = this.i++ % this.n, r = (a, b) => a + (b - a) * R(), d = { p: [p.x + r(-1, 1) * e[0], p.y + r(-1, 1) * e[1], p.z + r(-1, 1) * e[2]], v: [vel.x * r(0.45, 0.95) + out.x * r(0, 3.5) + r(-1.6, 1.6), Math.max(0, vel.y) + r(0.2, 3), vel.z * r(0.45, 0.95) + out.z * r(0, 3.5) + r(-1.6, 1.6)], r: [r(0, 6), r(0, 6), r(0, 6)], w: [r(-22, 22), r(-22, 22), r(-22, 22)], s: size * r(0.45, 1.5), t: 0 }; if (!this.L[i] || this.L[i].still) this.moving++; this.L[i] = d; const c = r(0.75, 1.15); this.mesh.instanceColor.setXYZ(i, col[0] * c, col[1] * c, col[2] * c); }
    this.mesh.instanceColor.needsUpdate = true; this.mesh.count = Math.min(this.n, this.i); this.mesh.visible = true;
  }
  update(dt, s) {
    if (!this.moving) return; dt = Math.min(dt, 0.04); const o = this.o; let live = 0;
    for (let i = 0; i < this.mesh.count; i++) { const d = this.L[i]; if (!d || d.still) continue; live++; d.t += dt; d.v[1] -= 9.81 * dt; for (let a = 0; a < 3; a++) { d.p[a] += d.v[a] * dt; d.r[a] += d.w[a] * dt; }
      const g = this.land.heightNear(d.p[0], d.p[2], s, {}) + 0.006; if (d.p[1] < g) { d.p[1] = g; const hard = -d.v[1]; d.v[1] = hard > 0.7 ? hard * 0.36 : 0; d.v[0] *= 0.62; d.v[2] *= 0.62; for (let a = 0; a < 3; a++) d.w[a] *= 0.55; if (hard < 0.7 && Math.hypot(d.v[0], d.v[2]) < 0.35 || d.t > 9) { d.still = true; d.r[0] = Math.round(d.r[0] / Math.PI) * Math.PI + 0.12 * Math.sin(i); d.r[2] = 0.12 * Math.cos(i * 3); } }
      o.position.set(d.p[0], d.p[1], d.p[2]); o.rotation.set(d.r[0], d.r[1], d.r[2]); o.scale.setScalar(d.s); o.updateMatrix(); this.mesh.setMatrixAt(i, o.matrix); }
    this.moving = live; this.mesh.instanceMatrix.needsUpdate = true;
  }
}

const GLASS = [0.62, 0.72, 0.70], CLEAR = [0.85, 0.86, 0.82], AMBER = [0.85, 0.35, 0.05], RED = [0.6, 0.03, 0.02], tri = (x) => 1 - 4 * Math.abs(x - Math.floor(x) - 0.5);

export class Crash {
  constructor(car, model, veg, fx, root, land) {
    this.car = car; this.model = model; this.veg = veg; this.fx = fx; this.land = land; this.root = root; this.debris = new Debris(root, land); this.shards = new Shards(root, land); this.rnd = Math.random; this.near = []; this.nx = 1e9; this.nz = 1e9; this.falling = []; this.props = null; this.hits = []; this.cool = new Map(); this.reset();
  }

  /** Straight from the workshop. */
  /** A new world: fallen trees and loose parts belong to the old one. */
  clearWorld() { this.debris.clear(); this.shards.clear(); for (const f of this.falling) { this.root.remove(f.h); f.m.geometry.dispose(); } this.falling.length = 0; this.near = []; this.nx = this.nz = 1e9; }
  reset() {
    const M = this.model; this.car.damage = { engine: 0, toe: 0, total: 0 }; this.car.bent.fill(0); this.car.flat.fill(0); this.gone = {}; this.loose = {}; this.wear = {}; this.hang = {}; this.steam = 0; this.thud = null; this.swing = {}; this.count = { hits: 0, worst: 0, glass: 0, lamps: 0, parts: 0 };
    if (!M.panels) return;
    for (const g of this._geos()) { if (!g.userData.dirty) continue; const a = g.attributes; a.position.array.set(a.aRest.array); for (let i = 0; i < a.aPart.count; i++) { a.aPart.array[i * 4 + 2] = 0; a.aPart.array[i * 4 + 3] = 0; } a.position.needsUpdate = a.aPart.needsUpdate = true; g.userData.dirty = false; }
    for (const k in M.panels) { const m = M.panels[k]; m.visible = true; m.position.set(0, 0, 0); m.rotation.set(0, 0, 0); }
    for (const k in M.panes) { const q = M.panes[k]; q.m.visible = true; q.u.uHitA.value.set(0, 0, 0, 0); q.u.uHitB.value.set(0, 0, 0, 0); q.u.uGone.value = 0; q.u.uCraze.value = 0; }
    for (const w of M.wheels) { w.off = 0; w.toe = 0; } this.flapOpen = 0; this.flapV = 0; M.S.uLeft.value = M.S.uRight.value = 1; M.wipersOff = false;
    // Lamps, mirrors, grilles, handles: things that do not bend, but go along with the metal they are bolted to.
    this.bits = []; const lamps = new Set([...(M.lamps || []), ...(M.spots || [])]); M.group.updateWorldMatrix(true, true); const inv = M.body.matrixWorld.clone().invert();
    const add = (o, r, kind) => { if (!o) return; const u = o.userData; o.visible = u.shown ?? (u.shown = o.visible); if (u.home) { o.position.copy(u.home); o.rotation.copy(u.rot); } else { u.home = o.position.clone(); u.rot = o.rotation.clone(); } if (u.u) { u.u.uDead.value = 0; u.u.uBroke.value = 0; }
      if (!u.at) { u.at = kind === 'trim' ? new THREE.Box3().setFromObject(o).getCenter(V()).applyMatrix4(inv) : o.getWorldPosition(V()).applyMatrix4(inv); } this.bits.push({ o, r, kind, at: u.at, hp: kind === 'lamp' ? 0.10 : 0.16, sh: V() }); };
    for (const l of lamps) add(l, 0.3, 'lamp'); add(M.mirL, 0.4, 'mirror'); add(M.mirR, 0.4, 'mirror'); for (const o of M.trim || []) add(o, 0.4, 'trim'); if (M.pod) { M.pod.visible = true; M.pod.position.set(0, 0, 0); M.pod.rotation.set(0, 0, 0); } this._lit();
  }
  *_geos() { const M = this.model; for (const k in M.panels) yield M.panels[k].geometry; for (const k in M.panes) yield M.panes[k].m.geometry; }
  /** How much light is left on each side, for the beam on the road. */
  _lit() { let l = 0, r = 0, L = 0, R2 = 0; for (const b of this.bits) if (b.kind === 'lamp') { const w = b.o.userData.r, on = b.o.visible && !b.o.userData.u.uDead.value ? w : 0; if (b.at.x > 0) { l += w; L += on; } else { r += w; R2 += on; } } this.model.litL = l ? L / l : 1; this.model.litR = r ? R2 / r : 1; }

  /** The bodywork exactly as it is, dents and all, and back again. */
  save() {
    const M = this.model, o = { p: {}, g: [], q: {}, b: [], w: M.wheels.map((w) => [w.off, w.toe]), v: {}, pod: M.pod ? [M.pod.visible, M.pod.position.clone(), M.pod.rotation.clone()] : null, tail: [M.S.uLeft.value, M.S.uRight.value, M.wipersOff] }; for (const k of ['gone', 'loose', 'wear', 'hang', 'swing', 'count']) o.v[k] = JSON.parse(JSON.stringify(this[k])); for (const k of ['steam', 'flapOpen', 'flapV', 'clock']) o.v[k] = this[k];
    for (const g of this._geos()) o.g.push(g.userData.dirty ? [g.attributes.position.array.slice(), g.attributes.aPart.array.slice()] : null);
    for (const k in M.panels) { const m = M.panels[k]; o.p[k] = { v: m.visible, p: m.position.clone(), r: m.rotation.clone() }; } for (const k in M.panes) { const q = M.panes[k]; o.q[k] = [q.m.visible, q.u.uHitA.value.clone(), q.u.uHitB.value.clone(), q.u.uGone.value, q.u.uCraze.value]; }
    for (const b of this.bits) { const u = b.o.userData.u; o.b.push([b.o.visible, b.o.position.clone(), b.o.rotation.clone(), b.sh.clone(), b.hp, u ? [u.uDead.value, u.uBroke.value] : null]); } return o;
  }
  load(o) {
    this.reset(); const M = this.model; for (const k in o.v) this[k] = typeof o.v[k] === 'object' ? JSON.parse(JSON.stringify(o.v[k])) : o.v[k]; o.w.forEach((w, i) => { M.wheels[i].off = w[0]; M.wheels[i].toe = w[1]; }); if (o.pod) { M.pod.visible = o.pod[0]; M.pod.position.copy(o.pod[1]); M.pod.rotation.copy(o.pod[2]); } [M.S.uLeft.value, M.S.uRight.value, M.wipersOff] = o.tail;
    let i = 0; for (const g of this._geos()) { const d = o.g[i++]; if (d) { g.attributes.position.array.set(d[0]); g.attributes.aPart.array.set(d[1]); g.attributes.position.needsUpdate = g.attributes.aPart.needsUpdate = true; g.userData.dirty = true; } }
    for (const k in o.p) { const s = o.p[k], m = M.panels[k]; m.visible = s.v; m.position.copy(s.p); m.rotation.copy(s.r); } for (const k in o.q) { const q = M.panes[k], s = o.q[k]; q.m.visible = s[0]; q.u.uHitA.value.copy(s[1]); q.u.uHitB.value.copy(s[2]); q.u.uGone.value = s[3]; q.u.uCraze.value = s[4]; }
    this.bits.forEach((b, j) => { const s = o.b[j]; b.o.visible = s[0]; b.o.position.copy(s[1]); b.o.rotation.copy(s[2]); b.sh.copy(s[3]); b.hp = s[4]; if (s[5]) { b.o.userData.u.uDead.value = s[5][0]; b.o.userData.u.uBroke.value = s[5][1]; } }); this._lit();
  }

  /** Runs with the physics, 240 times a second. */
  step(dt) {
    const c = this.car, X = c.X, Z = c.Z, b = c.spec.box; if (Math.hypot(c.pos.x - this.nx, c.pos.z - this.nz) > 1.6 || this.stale) { this.nx = c.pos.x; this.nz = c.pos.z; this.stale = false; this.veg.solids(c.pos.x, c.pos.z, 7.5, this.near); if (this.props) this.props.solids(c.pos.x, c.pos.z, 8, this.near); if (this.sights) this.sights.solids(c.pos.x, c.pos.z, 8, this.near); }
    this.clock = (this.clock || 0) + dt;
    for (const s of this.near) {
      if (s.dead) continue; const dx = s.x - c.pos.x, dz = s.z - c.pos.z; if (dx * dx + dz * dz > 14) continue;
      if (c.pos.y - 0.24 > s.y + s.h || c.pos.y + 1.0 < s.y) continue;
      const lx = dx * X.x + dz * X.z, lz = dx * Z.x + dz * Z.z, l2 = X.x * X.x + X.z * X.z; void l2;
      const hx = b.hx + 0.02, qx = clamp(lx, -hx, hx), qz = clamp(lz, b.zr, b.zf), ex = lx - qx, ez = lz - qz, d = Math.hypot(ex, ez); let nx, nz, pen;
      if (d > 1e-4) { if (d > s.r) continue; nx = -ex / d; nz = -ez / d; pen = s.r - d; } else { const px = hx - Math.abs(lx), pf = b.zf - lz, pr = lz - b.zr, m = Math.min(px, pf, pr); if (m === px) { nx = -Math.sign(lx) || 1; nz = 0; } else { nx = 0; nz = m === pf ? -1 : 1; } pen = m + s.r; }
      // Rounded corners shed the car off a tree instead of hooking it.
      const cx = Math.abs(qx) > hx - 0.05 && Math.abs(qz > 0 ? qz - b.zf : qz - b.zr) < 0.25; if (cx) { nx = lerp(nx, -Math.sign(lx) * 0.9, 0.35); nz = lerp(nz, nz, 1); const l = Math.hypot(nx, nz); nx /= l; nz /= l; }
      const wx = X.x * nx + Z.x * nz, wz = X.z * nx + Z.z * nz, hy = clamp(s.y + Math.min(s.h * 0.6, 0.55) - c.pos.y, -0.2, 0.12), rx = X.x * qx + Z.x * qz + c.Y.x * hy, ry = X.y * qx + Z.y * qz + hy, rz = X.z * qx + Z.z * qz + c.Y.z * hy, v = c.velAt(rx, ry, rz, this._v || (this._v = {})), vn = v.x * wx + v.z * wz;
      if (s.kind === 'soft') { if (vn < 0) this._soft(s, -vn, wx, wz, rx, ry, rz); continue; }
      if (s.kind === 'sapling') { if (vn < -2.2 || c.speed > 4) { this._snap(s, -vn, wx, wz, qx, qz, rx, ry, rz); continue; } }
      if (vn < 0) {
        const im = c.invMass(wx, 0, wz, rx, ry * 0.12, rz), rest = 0.10 + 0.12 * sat(1 - -vn / 9), j = -(1 + rest) * vn / im, tx = v.x - vn * wx, tz = v.z - vn * wz, tl = Math.hypot(tx, tz) || 1, mu = (s.kind === 'rock' ? 0.32 : 0.2) * lerp(1, 0.3, c.mode.guide), jt = Math.min(mu * j, tl / im * 0.6);
        c.impulse(wx * j - tx / tl * jt, s.kind === 'rock' && s.h < 0.7 ? j * 0.10 : 0, wz * j - tz / tl * jt, rx, ry * 0.12, rz);
        // A rally car that spins like a top is no fun: soak up most of the twist.
        const wy = c.w.y; c.w.y = clamp(wy, -2.6, 2.6);
        const last = this.cool.get(s) || -9; if (-vn > 1.1 && this.clock - last > 0.12) { this.cool.set(s, this.clock); this.hit({ x: qx, y: hy, z: qz }, { x: nx, y: 0, z: nz }, -vn, s.kind, { x: c.pos.x + rx, y: c.pos.y + ry, z: c.pos.z + rz }, { x: wx, y: 0, z: wz }, s, { r: s.r, top: s.y + s.h - c.pos.y }); }
        else if (tl > 3) this.car.scrape = Math.max(this.car.scrape, sat(tl / 16));
      }
      const push = Math.min(pen, 0.05) * 0.5; c.pos.x += wx * push; c.pos.z += wz * push;
    }
    const g = this.land.road.pt(c.s).sg; if (g && c.s > g.a - 3 && c.s < g.b + 3) this._walls(g);
  }

  /** Parapets, tunnel walls and canyon sides: smooth, so the car slides along them and loses paint rather than its nose. */
  _walls(g) {
    const c = this.car, b = c.spec.box, R = this.land.road, ct = Math.cos(c.roadTh || 0), st = Math.sin(c.roadTh || 0), X = c.X, Z = c.Z; let out = 0; if (g.type === 'bridge' && Math.abs(c.pos.y - R.pt(c.s).y) > 1.6) return;
    for (let i = 0; i < 4; i++) {
      const qx = i & 1 ? b.hx : -b.hx, qz = i & 2 ? b.zf : b.zr, rx = X.x * qx + Z.x * qz, ry = X.y * qx + Z.y * qz, rz = X.z * qx + Z.z * qz, lat = (c.lat || 0) + rx * ct - rz * st, s = c.s + rx * st + rz * ct, sd = Math.sign(lat), W = R.wall(s, sd); if (!W) continue;
      const pen = Math.abs(lat) - W; if (pen <= 0 || pen > 1.3) continue; const wx = -sd * ct, wz = sd * st, v = c.velAt(rx, ry, rz, this._v || (this._v = {})), vn = v.x * wx + v.z * wz; out = Math.max(out, pen);
      if (vn < 0) {
        const im = c.invMass(wx, 0, wz, rx, 0, rz), j = -1.12 * vn / im, tx = v.x - vn * wx, tz = v.z - vn * wz, tl = Math.hypot(tx, tz) || 1, jt = Math.min(lerp(0.16, 0.05, c.mode.guide) * j, tl / im * 0.5); c.impulse(wx * j - tx / tl * jt, 0, wz * j - tz / tl * jt, rx, 0, rz); c.w.y = clamp(c.w.y, -2.4, 2.4);
        const k = `${g.a}/${i}`, last = this.cool.get(k) || -9; if (-vn > 2.2 && this.clock - last > 0.35) { this.cool.set(k, this.clock); this.hit({ x: qx, y: 0, z: qz }, { x: -Math.sign(qx), y: 0, z: 0 }, -vn * 0.8, g.kind === 'timber' || g.kind === 'covered' ? 'tree' : 'rock', { x: c.pos.x + rx, y: c.pos.y + ry, z: c.pos.z + rz }, { x: wx, y: 0, z: wz }, null, { r: 0.6, top: 0.5 }); }
      }
      if (c.speed > 3) c.scrape = Math.max(c.scrape, sat(c.speed / 22) * 0.8);
    }
    if (out > 0) { const sd = Math.sign(c.lat || 0), p = Math.min(out, 0.06) * 0.5; c.pos.x -= sd * ct * p; c.pos.z += sd * st * p; }
  }

  _snap(s, v, wx, wz, qx, qz, rx, ry, rz) {
    const c = this.car; s.dead = true; const k = Math.min(1, v / 14), j = Math.min(c.spec.mass * 0.055 * Math.max(v, 2), 900); c.impulse(wx * j, 0, wz * j, rx, 0, rz); this._removeTree(s); this.hit({ x: qx, y: -0.05, z: qz }, { x: Math.sign(qx) * -0.4, y: 0, z: qz > 0 ? -1 : 1 }, 2.2 + 4.5 * k, 'sapling', { x: c.pos.x + rx, y: c.pos.y + ry, z: c.pos.z + rz }, { x: wx, y: 0, z: wz }, s);
    // The stem goes over, away from the car.
    const N = this.veg.near[s.sp]; if (!N) return; const src = N.mesh.geometry, g = new THREE.InstancedBufferGeometry(); for (const n of ['position', 'normal', 'uv', 'aMisc', 'aAO']) g.setAttribute(n, src.attributes[n]); g.setIndex(src.index); g.setAttribute('aInst', new THREE.InstancedBufferAttribute(new Float32Array([0, 0, 0, s.sc]), 4)); g.setAttribute('aInst2', new THREE.InstancedBufferAttribute(new Float32Array([s.rot, s.tint]), 2)); g.instanceCount = 1;
    const m = new THREE.Mesh(g, this.veg.fallMat || N.mesh.material); m.customDepthMaterial = this.veg.fallDepth || N.mesh.customDepthMaterial; m.castShadow = m.receiveShadow = true; m.frustumCulled = false; const h = new THREE.Group(); h.position.set(s.x, s.y, s.z); h.add(m); this.root.add(h); const dir = Math.atan2(c.vel.x, c.vel.z); this.falling.push({ h, m, a: 0.12, w: 1.2 + v * 0.14, ax: V(Math.cos(dir), 0, -Math.sin(dir)), t: 30, v: V(c.vel.x * 0.22, 1 + v * 0.05, c.vel.z * 0.22), sp: s });
  }
  /** Everything knocked down stands up again, for a replay. */
  restore() { this.clearWorld(); for (const f of this.felled || []) { if (f.tile.dead) continue; f.q[f.i] = f.v; if (f.tile.mesh && f.card !== undefined) { const a = f.tile.mesh.geometry.attributes.aInst; a.array[f.card * 4 + 3] = f.cv; a.needsUpdate = true; } this.veg.dirty = true; } this.felled = []; this.stale = true; this.cool.clear(); }
  _removeTree(s) { if (!s.tile) return; const q = s.tile.data[s.sp]; (this.felled || (this.felled = [])).push({ tile: s.tile, q, i: s.i + 3, v: q[s.i + 3], card: s.card, cv: s.tile.mesh && s.card !== undefined ? s.tile.mesh.geometry.attributes.aInst.array[s.card * 4 + 3] : 0 }); if (this.felled.length > 400) this.felled.shift(); q[s.i + 3] = 0; if (s.tile.mesh && s.card !== undefined) { const a = s.tile.mesh.geometry.attributes.aInst; a.array[s.card * 4 + 3] = 0; a.needsUpdate = true; } this.veg.dirty = true; this.stale = true; }
  _soft(s, v, wx, wz, rx, ry, rz) { const c = this.car; s.dead = true; const j = c.spec.mass * (s.weight ?? 0.03) * Math.max(v, 1); c.impulse(wx * j, 0, wz * j, rx, 0, rz); s.onHit && s.onHit(c, v); if (v > 5 && (s.weight ?? 0) > 0.02) this.hit({ x: 0, y: 0, z: c.vF > 0 ? c.spec.box.zf : c.spec.box.zr }, { x: 0, y: 0, z: -1 }, v * 0.28, 'soft', { x: c.pos.x + rx, y: c.pos.y, z: c.pos.z + rz }, { x: wx, y: 0, z: wz }, s); }

  /** One blow: local point and direction into the body, closing speed, what was hit. o: its radius and how far up the car it reaches. */
  hit(p, n, v, kind, wp, wn, s, o) {
    const c = this.car, M = this.model, soft = kind === 'ground' ? 0.45 : kind === 'sapling' || kind === 'soft' ? 0.4 : 1, power = clamp((v - 1) / 17, 0, 1.4) * soft * c.mode.dent * c.level.dent; if (!this.quiet) this.hits.push({ v, kind, power, soft });
    // The same blow always does the same damage, so that a replay shows what really happened.
    this.rnd = rng((Math.abs(p.x * 7919 + p.z * 104729 + v * 1299709) * 1000) >>> 0); const Rn = this.rnd, rr = (a, b) => a + (b - a) * Rn();
    const org = this.origin || V(), vel = { x: c.vel.x, y: c.vel.y, z: c.vel.z }; if (!this.quiet) { const q = { x: wp.x - org.x, y: wp.y, z: wp.z - org.z, g: this.land.heightNear(wp.x, wp.z, c.s, {}) }; this.fx.impact(q, wn, vel, 0.25 + power * 1.3, kind); } if (v < 2) return; this.count.hits++; this.count.worst = Math.max(this.count.worst, v);
    const k0 = M.off, lp = { x: p.x - k0.x, y: p.y - k0.y, z: p.z - k0.z }, R0 = o && o.r ? clamp(o.r, 0.05, 0.9) : kind === 'rock' ? 0.45 : 0.18, D = 0.03 + 0.46 * power ** 0.85, front = p.z > 0.9, back = p.z < -0.9, side = !front && !back;
    const F = { p: lp, n, D, r: R0, top: o && o.top !== undefined ? o.top - k0.y : kind === 'rock' ? 0.75 : kind === 'ground' ? 0.5 : 9, L: Math.max(0.36, D * 2.4), power, front, flat: kind === 'ground' };
    if (kind !== 'soft') this._crush(F); c.damage.total = sat(c.damage.total + power * (0.36 + 0.14 * power)); if (front) c.damage.engine = sat(c.damage.engine + power * 0.35); c.damage.toe = clamp(c.damage.toe + (Rn() - 0.5) * power * 0.05, -0.03, 0.03);
    if (c.damage.engine > 0.45) this.steam = Math.max(this.steam, c.damage.engine);
    // Suspension knocked out of line at the nearest corner.
    if (power > 0.3) { const i = (p.z > 0 ? 0 : 2) + (p.x > 0 ? 0 : 1), w = M.wheels[i]; w.off = clamp((w.off || 0) + (p.x > 0 ? 1 : -1) * power * 0.10, -0.13, 0.13); w.toe = clamp((w.toe || 0) + (Rn() - 0.5) * power * 0.16, -0.12, 0.12);
      c.bent[i] = clamp(c.bent[i] + (Rn() - 0.5) * power * 0.10, -0.06, 0.06); if (c.mode.hurt > 0.9 && power > 0.42 && Rn() < power && !c.flat[i]) { c.flat[i] = 1; if (!this.quiet) this.hits.push({ v: 5, kind: 'flat', power: 0.3 }); } }
    this._panes(p, power, front, back); this._bits(F, wn);
    // What works loose, hangs on for a while, and lets go.
    const W = this.wear, P = M.panels, S = p.x > 0 ? 'L' : 'R', add = (k, a) => (W[k] = (W[k] || 0) + a), step = (k, a, hang, off, up) => { if (!P[k] || this.gone[k]) return; const w = add(k, a); if (w > off) this.tear(k, wn, up); else if (w > hang && !this.hang[k]) { this.hang[k] = { t: 0, s: rr(-1, 1) < 0 ? -1 : 1, a: rr(0.10, 0.22) }; if (!this.quiet) this.hits.push({ v: 5, kind: 'part', power: 0.25 }); } };
    if (front) { const q = kind === 'ground' ? 0.3 : 1; for (const t of ['L', 'R']) { const near = t === S ? 1 : Math.abs(p.x) < 0.35 ? 0.9 : 0.35; step('bumperF' + t, power * near, 0.30, 0.55, 2); if (P['fend' + t] && !this.gone['fend' + t] && add('fend' + t, power * near * q * (Math.abs(p.x) > 0.3 ? 1 : 0.6)) > 1.15) this.tear('fend' + t, wn, 3); }
      if (add('bonnet', power * q) > 0.36) this.loose.bonnet = 1; if (W.bonnet > 1.35) this.tear('bonnet', wn, 5); if (add('nose', power * q) > 1.25) this.tear('nose', wn); }
    if (back) { step('bumperR', power, 0.28, 0.6, 2); if (add('boot', power) > 0.5) this.loose.boot = 1; if (W.boot > 1.1) this.tear('boot', wn, 3); if (power > 0.45) M.S[p.x > 0 ? 'uLeft' : 'uRight'].value = 0; if (power > 0.3) this._burst(V(p.x * 0.8, 0.12, p.z), [0.12, 0.08, 0.05], 14, RED, 0.014, wn); }
    if (side || Math.abs(p.x) > 0.62) { const d = (p.z > -0.55 || !P['rdoor' + S] ? 'door' : 'rdoor') + S; if (p.z < 1.2 && p.z > -1.4 && P[d] && !this.gone[d]) { const w = add(d, power); if (w > 1.05) this.tear(d, wn, 2); else if (w > 0.38 && !this.loose[d]) { this.loose[d] = 1; this.swing[d] = { a: 0.05, v: 1.5 }; } } }
  }

  /** Where a point of the undamaged car (x, y, z) is pushed to by blow F. o gets the move; returns how crumpled it is, 0 to 1. */
  _push(F, x, y, z, nx, nz, o) {
    const { p, n, D, r, L } = F, dx = x - p.x, dz = z - p.z, u = dx * n.x + dz * n.z, t = -dx * n.z + dz * n.x, at = Math.abs(t), wide = r + 0.30 + D * 0.7; if (at > wide * 1.7 || u > L * 1.6 + 0.1 || u < -0.5) return 0;
    const low = smoothstep(F.top + 0.28, F.top - 0.02, y); if (low <= 0) return 0;
    // The thing itself leaves its own shape; the metal beside it is dragged along.
    const shape = at < r ? D - r + Math.sqrt(r * r - t * t) : -9, drag = D * 0.62 * Math.exp(-((Math.max(0, at - r * 0.6) / (0.20 + D * 0.55)) ** 2)), E = Math.max(shape, drag) * low; if (E < 0.004) return 0;
    const q = 1 - clamp(u, 0, L) / L, m = u < 0 ? E - u * 0.6 * sat(E * 4) : E * q ** 1.5, squeeze = sat((E / L) * 2.2 * (u < 0 ? 1 : q)), c1 = noise2(x * 4.6 + z * 3.4, y * 5.2 - z * 2.6), c2 = noise2(z * 9.5 + y * 4, x * 8.5 - y * 7);
    // Folds: sheet metal that gets shorter goes in and out like an accordion.
    const fold = tri(u * 5.6 + c1 * 0.9 + t * 0.7) * 0.085 * squeeze * sat(E * 5) + c2 * 0.05 * squeeze; o.x = n.x * m + nx * fold + c1 * 0.05 * squeeze; o.z = n.z * m + nz * fold + c2 * 0.04 * squeeze; o.y = (c1 * 0.05 - 0.02) * squeeze + (F.flat ? E * 0.35 : 0); return sat(squeeze * 1.1 + 0.25 * E / Math.max(D, 0.05) * F.power);
  }

  _crush(F) {
    const M = this.model, o = { x: 0, y: 0, z: 0 }, G = this._names || (this._names = new WeakMap());
    for (const k in M.panels) if (!this.gone[k]) G.set(M.panels[k].geometry, k);
    // A bonnet pushed from the front folds up into a tent, highest in the middle.
    const tent = F.front && Math.abs(F.p.x) < 0.75 ? Math.min(0.30, 0.62 * Math.sqrt(F.D * 0.42)) * sat(F.power * 2.2 - 0.25) : 0;
    for (const g of this._geos()) {
      const k = G.get(g), P = g.attributes.position, A = P.array, Q = g.attributes.aRest.array, N = g.attributes.aRestN.array, T = g.attributes.aPart.array; let ch = false;
      for (let i = 0, j = 0; i < A.length; i += 3, j += 4) {
        const x = Q[i], y = Q[i + 1], z = Q[i + 2]; let d = this._push(F, x, y, z, N[i], N[i + 2], o); if (d <= 0) { if (!(tent && k === 'bonnet')) continue; o.x = o.y = o.z = 0; }
        if (tent && k === 'bonnet') { const f = (z - 0.80) / 1.0, h = Math.max(0, 1 - Math.abs(f - 0.52) / 0.5), side = 1 - 0.55 * Math.abs(x - F.p.x * 0.5); o.y += tent * h * side; d = Math.max(d, tent * 1.6 * smoothstep(0.75, 1, h)); }
        else if (F.front && Math.abs(x) > 0.55 && z > 0.6 && d > 0) o.x += Math.sign(x) * d * 0.045;     // wings bulge outwards
        // The cage holds: the cabin gives far less than the ends do.
        const cabin = smoothstep(-1.45, -0.9, z) * smoothstep(1.05, 0.55, z), mx = lerp(0.62, y > 0.93 ? 0.10 : 0.21, cabin); let ax = A[i] - x + o.x, ay = A[i + 1] - y + o.y, az = A[i + 2] - z + o.z; const l = Math.hypot(ax, ay, az); if (l > mx) { const q = mx / l; ax *= q; ay *= q; az *= q; }
        A[i] = x + ax; A[i + 1] = y + ay; A[i + 2] = z + az; if (d > T[j + 2]) T[j + 2] = Math.min(1, d); ch = true;
      }
      if (ch) { P.needsUpdate = true; g.attributes.aPart.needsUpdate = true; g.userData.dirty = true; }
    }
  }

  _world(l) { const c = this.car, o = l; return V(c.pos.x + c.X.x * o.x + c.Y.x * o.y + c.Z.x * o.z, c.pos.y + c.X.y * o.x + c.Y.y * o.y + c.Z.y * o.z, c.pos.z + c.X.z * o.x + c.Y.z * o.y + c.Z.z * o.z); }
  /** l: place on the car, from its centre of gravity. */
  _burst(l, e, n, col, size, out) { if (this.quiet) return; const c = this.car; this.shards.burst(this._world(l), e, { x: c.vel.x, y: c.vel.y, z: c.vel.z }, n, col, size, out || V(), this.rnd); }

  /** Windows. The windscreen is two sheets with plastic between: it stars, crazes and at last falls out whole. The others burst into crumbs. */
  _panes(p, power, front, back) {
    const M = this.model, Rn = this.rnd, y0 = M.off.y; if (power < 0.12) return;
    for (const k in M.panes) { const q = M.panes[k]; if (q.u.uGone.value || !q.m.visible || (q.on && this.gone[q.on])) continue; const g = q.m.geometry; if (!g.boundingBox) g.computeBoundingBox(); const b = g.boundingBox, cx = (b.min.x + b.max.x) / 2, cy = (b.min.y + b.max.y) / 2, cz = (b.min.z + b.max.z) / 2, U = q.u, near = Math.max(0, 1 - Math.hypot(cx - p.x, (cz - p.z) * 0.8) / 1.9);
      const crack = (s) => { const h = U.uHitA.value.w ? U.uHitB.value : U.uHitA.value, sx = cx + (b.max.x - b.min.x) * (Rn() - 0.5) * 0.5, sy = cy + (b.max.y - b.min.y) * (Rn() - 0.5) * 0.4, sz = cz + (b.max.z - b.min.z) * (Rn() - 0.5) * 0.5; h.set(q.kind === 0 ? clamp(p.x * 0.7 + (Rn() - 0.5) * 0.3, b.min.x + 0.12, b.max.x - 0.12) : sx, sy, sz, Math.max(h.w, s)); this.count.glass++; };
      if (q.kind === 0) { const f = power * (front ? 1 : 0.55) * (0.5 + near); if (f > 0.26) crack(sat(f)); if (f > 0.75) U.uCraze.value = sat(U.uCraze.value + (f - 0.6)); if (U.uCraze.value > 0.85) this._pop(q, k); continue; }
      const f = power * near * (q.kind === 2 ? 1.5 : 1.25); if (f < 0.14) continue; if (f < 0.30) { if (q.kind === 2) crack(f * 2); continue; }
      U.uGone.value = 1; U.uHitA.value.set(cx, cy, cz, 0); this.count.glass++; const e = [(b.max.x - b.min.x) / 2, (b.max.y - b.min.y) / 2, (b.max.z - b.min.z) / 2]; this._burst(V(cx, cy + y0, cz + M.off.z), [Math.max(e[0], e[2]) * 0.7, e[1] * 0.8, Math.max(e[0], e[2]) * 0.7], q.kind === 2 ? 16 : 46, q.kind === 2 ? CLEAR : GLASS, q.kind === 2 ? 0.026 : 0.011, V(p.x > 0 ? 1 : -1, 0, 0)); if (!this.quiet) { const w = this._world(V(cx, cy + y0, cz)), o = this.origin || V(); this.fx.glass({ x: w.x - o.x, y: w.y, z: w.z - o.z, g: this.car.pos.y - 0.5 }, this.car.vel, 34); this.hits.push({ v: 10, kind: 'glass', power: 0.7 }); } }
  }
  /** The whole windscreen drops out, still in one crazed piece. */
  _pop(q, k) { const M = this.model; this.count.glass++; M.wipersOff = true; if (!this.quiet) { const g = q.m.geometry; g.computeBoundingBox(); const c = g.boundingBox.getCenter(V()), h = g.boundingBox.getSize(V()).multiplyScalar(0.5), o = new THREE.Group(), m = new THREE.Mesh(g.clone(), q.m.material.clone()); const U = m.material.userData.u = {}; void U; m.material.onBeforeCompile = q.m.material.onBeforeCompile; m.material.customProgramCacheKey = q.m.material.customProgramCacheKey; m.position.copy(c).negate(); o.add(m); this._launch(o, q.m.localToWorld(c.clone()), q.m.getWorldQuaternion(new THREE.Quaternion()), { x: this.car.Z.x * 1.5, z: this.car.Z.z * 1.5 }, h, 4); this._burst(V(0, 0.5, 0.45), [0.5, 0.15, 0.3], 30, GLASS, 0.010); this.hits.push({ v: 10, kind: 'glass', power: 0.9 }); } q.m.visible = false; void k; }

  /** Lamps, mirrors and trim go with the metal behind them, break when they are struck, and come off when it is hard enough. */
  _bits(F, wn) {
    const M = this.model, o = { x: 0, y: 0, z: 0 }, Rn = this.rnd, pod = M.pod && !this.gone.pod ? M.pod : null;
    for (const b of this.bits) { if (!b.o.visible) continue; const a = b.at, d = Math.hypot(a.x - F.p.x, a.z - F.p.z), k = this._push(F, a.x, a.y, a.z, 0, 0, o); if (k > 0) { b.sh.x += o.x; b.sh.y += o.y; b.sh.z += o.z; const l = b.sh.length(); if (l > 0.55) b.sh.multiplyScalar(0.55 / l); const tr = b.kind === 'trim', w = tr ? 0.35 : 1; b.o.rotation.x += (Rn() - 0.5) * 1.1 * k * w; b.o.rotation.y += (Rn() - 0.5) * 1.3 * k * w; b.o.position.copy(b.o.userData.home).add(b.sh); if (tr) b.o.position.add(a).sub(V().copy(a).applyEuler(b.o.rotation)); }
      const near = Math.max(0, 1 - d / (0.30 + F.r * 0.6 + F.power * 0.42)) * F.power; if (b.kind === 'trim' || a.y > F.top + 0.12) continue; b.hp -= near; if (b.hp > 0) continue;
      if (b.kind === 'lamp') { const u = b.o.userData.u; if (!u.uBroke.value) { u.uBroke.value = u.uDead.value = 1; this.count.lamps++; b.hp = 0.22 + 0.2 * Rn(); this._burst(V(a.x + M.off.x, a.y + M.off.y, a.z + M.off.z + 0.03), [0.06, 0.06, 0.03], 12, CLEAR, 0.017, wn); if (!this.quiet) this.hits.push({ v: 8, kind: 'glass', power: 0.4 }); if (near < 0.5) continue; } }
      if (b.kind === 'lamp' || b.kind === 'mirror') { this.count.parts++; this._fling(b.o, wn, V(0.08, 0.07, 0.08)); } }
    if (F.front && F.power > 0.12) this._burst(V(F.p.x * 0.9, F.p.y + M.off.y, F.p.z + M.off.z), [0.15, 0.06, 0.06], (6 + 14 * F.power) | 0, Rn() < 0.5 ? [0.02, 0.02, 0.022] : AMBER, 0.022, wn); void pod; this._lit();
    // One lamp always survives, unless you asked for it to be real.
    if (M.litL + M.litR < 0.05 && this.car.mode.hurt <= 0.9) { const b = this.bits.find((q) => q.kind === 'lamp' && q.o.visible); if (b) { b.o.userData.u.uDead.value = 0; this._lit(); } }
  }

  tear(name, wn, up = 2) {
    const M = this.model, m = M.panels[name]; if (!m || this.gone[name]) return; this.gone[name] = 1; delete this.hang[name]; this.count.parts++;
    if (!this.quiet) { const g = m.geometry; g.computeBoundingBox(); const c = g.boundingBox.getCenter(V()), h = g.boundingBox.getSize(V()).multiplyScalar(0.5); m.updateWorldMatrix(true, false); const o = new THREE.Group(), k = new THREE.Mesh(g.clone(), m.material); k.castShadow = k.receiveShadow = true; k.position.copy(c).negate(); o.add(k); for (const ch of m.children) { if (!ch.visible) continue; const e = ch.clone(); e.position.sub(c); o.add(e); }
      this._launch(o, m.localToWorld(c.clone()), m.getWorldQuaternion(new THREE.Quaternion()), wn, h, up); this.hits.push({ v: 6, kind: 'part', power: 0.4 }); } m.visible = false;
    if (name === 'nose') for (const b of this.bits) if (b.kind === 'lamp' && b.o.visible && !(M.spots || []).includes(b.o)) { this._fling(b.o, wn, V(0.07, 0.05, 0.07)); } this._lit();
  }
  _fling(o, wn, h) { if (!this.quiet) { const k = o.clone(); k.position.set(0, 0, 0); k.visible = true; this._launch(k, o.getWorldPosition(V()), o.getWorldQuaternion(new THREE.Quaternion()), wn, h, 3); } o.visible = false; }
  _launch(o, wp, q, wn, h, up) { const c = this.car, Rn = this.rnd, rr = (a, b) => a + (b - a) * Rn(); wp.add(this.origin || V()); this.debris.add(o, wp, q, V(c.vel.x * rr(0.5, 0.95) + wn.x * rr(0, 2) + rr(-1.5, 1.5), Math.max(0, c.vel.y) + rr(0.4, 1) * up, c.vel.z * rr(0.5, 0.95) + wn.z * rr(0, 2) + rr(-1.5, 1.5)), V(rr(-7, 7), rr(-5, 5), rr(-7, 7)), h); }

  /** Turn a panel round a hinge. h: a point on it, ax: 'x' | 'y' | 'z'. */
  _hinge(m, h, ax, a) { m.rotation.set(0, 0, 0); m.rotation[ax] = a; m.position.copy(h).sub(V().copy(h).applyEuler(m.rotation)); }

  /** Per frame: hinged panels, falling trees, steam. */
  update(dt, origin) {
    this.origin = origin; const c = this.car, M = this.model;
    // Coming down hard is one blow, however many times the belly touches. Down on its wheels, a car made for jumps takes a lot of it.
    const soft = c.mode.soft, most = lerp(3.4, c.Y.y > 0.75 ? 8.5 : 5, soft); let e = null; for (const q of c.events) if (q.type === 'ground' && q.v > most && (!e || q.v > e.v)) e = q;
    const T0 = this.clock || 0, D = this.thud || (this.thud = { t: -9, v: 0 }); if (e && T0 >= D.t && T0 - D.t < 0.5 && e.v < D.v * 1.4) e = null;
    if (e) { D.t = T0; D.v = e.v; const p = e.p; this.hit({ x: p[0], y: p[1], z: p[2] }, { x: 0, y: 0, z: p[2] > 1 ? -0.8 : p[2] < -1 ? 0.8 : 0.1 }, Math.min(e.v * 1.1, 11), 'ground', { x: c.pos.x + c.X.x * p[0] + c.Z.x * p[2], y: c.pos.y - 0.3, z: c.pos.z + c.X.z * p[0] + c.Z.z * p[2] }, e.n); }
    const P = M.panels || {}, T = this.clock || 0, q = Math.min(dt, 0.03);
    // A loose bonnet lifts in the wind, then goes over the roof.
    if (P.bonnet && this.loose.bonnet && !this.gone.bonnet) { const lift = sat(c.speed / 34) * 0.5 + 0.08, tgt = lift + Math.sin(T * 23) * 0.05 * sat(c.speed / 15); this.flapV += ((tgt - this.flapOpen) * 60 - this.flapV * 6) * q; this.flapOpen = clamp(this.flapOpen + this.flapV * q, 0, 1.3); this._hinge(P.bonnet, V(0, 0.92, 0.80), 'x', -this.flapOpen); if (this.flapOpen > 0.50 && c.speed > 25 && !this.replaying) { this.wear.wind = (this.wear.wind || 0) + dt; if (this.wear.wind > 1.6) this.tear('bonnet', { x: 0, z: 0 }, 6); } }
    if (P.boot && this.loose.boot && !this.gone.boot) this._hinge(P.boot, V(0, 0.92, -1.45), 'x', (0.12 + 0.10 * Math.abs(Math.sin(T * 9))) * sat(0.4 + c.speed / 20));
    // Doors swing on their front edge: the wind shuts them, corners throw them open.
    for (const k in this.loose) { if (!/door/.test(k) || this.gone[k] || !P[k]) continue; const w = this.swing[k] || (this.swing[k] = { a: 0.05, v: 0 }), s = k.endsWith('L') ? 1 : -1, lat = -c.w.y * c.vF * s; w.v += (lat * 0.9 - w.a * (1.2 + c.speed * 0.42) - w.v * 1.6 + 1.1 * Math.sin(T * 7 + s)) * q; w.a += w.v * q; if (w.a < 0.02) { w.a = 0.02; w.v = Math.abs(w.v) * 0.35; } if (w.a > 1.15) { w.a = 1.15; w.v = -Math.abs(w.v) * 0.3; } this._hinge(P[k], V(s * 0.80, 0.6, k[0] === 'r' ? -0.506 : M.spec.id === 'wrc' ? 0.82 : 0.655), 'y', -s * w.a); }
    // Bumpers hang by one end and drag along the road.
    for (const k in this.hang) { const h = this.hang[k], m = P[k]; if (!m || this.gone[k]) continue; h.t += dt; const fr = k.startsWith('bumperF'), s = fr ? (k.endsWith('L') ? 1 : -1) : h.s, a = h.a * sat(h.t * 5) * (1 + 0.25 * Math.sin(T * 17) * sat(c.speed / 10)); this._hinge(m, V(s * 0.80, fr ? 0.46 : 0.5, fr ? 1.7 : -1.85), 'z', s * a); if (c.speed > 8 && this.rnd() < dt * 9) this.fx.sparks({ x: c.pos.x - origin.x + c.Z.x * (fr ? 1.9 : -1.9) - c.X.x * s * 0.6, y: c.pos.y - 0.42, z: c.pos.z - origin.z + c.Z.z * (fr ? 1.9 : -1.9) - c.X.z * s * 0.6, g: c.pos.y - 0.48 }, c.vel, 2); }
    this.shards.update(dt, c.s);
    for (let i = this.falling.length - 1; i >= 0; i--) { const f = this.falling[i]; f.t -= dt; if (f.a < 1.5) { f.w += Math.sin(f.a) * 3.2 * dt; f.a = Math.min(1.5, f.a + f.w * dt); f.v.y -= 9 * dt; f.h.position.addScaledVector(f.v, dt); const g = this.land.heightNear(f.h.position.x, f.h.position.z, c.s, {}) + 0.06; if (f.h.position.y < g) { f.h.position.y = g; f.v.set(f.v.x * 0.8, 0, f.v.z * 0.8); } f.h.quaternion.setFromAxisAngle(f.ax, f.a); } if (f.t < 0) { this.root.remove(f.h); f.m.geometry.dispose(); this.falling.splice(i, 1); } }
    if (this.steam > 0.4 && R() < dt * 26 * this.steam) this.fx.smoke({ x: c.pos.x - origin.x + c.Z.x * 1.5, y: c.pos.y + 0.45, z: c.pos.z - origin.z + c.Z.z * 1.5 }, c.vel, 0.5 + this.steam * 0.5, this.steam < 0.85 || R() < 0.6);
    if (c.scrape > 0.25 && R() < dt * 30) this.fx.sparks({ x: c.pos.x - origin.x, y: c.pos.y - 0.3, z: c.pos.z - origin.z, g: c.pos.y - 0.45 }, c.vel, 3);
    this.debris.update(dt, c.s, c); if (this.cool.size > 60) this.cool.clear();
  }
}
