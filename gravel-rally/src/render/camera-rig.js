// Chase camera: a low, close helicopter that swings with the slide instead of being bolted to the car.
import * as THREE from 'three';
import { clamp, damp, lerp, smoothstep, wrapPi, noise1, sat } from '../core/util.js';

export const VIEWS = [
  { name: 'Chase', dist: 6.7, high: 2.75, look: 1.05, ahead: 3.4, fov: 50 },
  { name: 'Helicopter', dist: 10.5, high: 5.6, look: 0.7, ahead: 4.5, fov: 48 },
  { name: 'Close', dist: 4.9, high: 1.65, look: 1.0, ahead: 3.0, fov: 56 },
  { name: 'Cockpit', cockpit: true, fov: 50 },
  { name: 'Bonnet', hood: true, fov: 66 },
  { name: 'Trackside', side: true, fov: 30 },
];

export class CameraRig {
  constructor(cam, land) { this.cam = cam; this.land = land; this.view = 0; this.yaw = 0; this.pos = new THREE.Vector3(); this.look = new THREE.Vector3(); this.t = 0; this.kick = 0; this.fov = 50; this.snap = true; this.v = new THREE.Vector3(); this.y = 0; this.side = null; this.orbit = null; }
  next() { this.view = (this.view + 1) % VIEWS.length; this.snap = true; this.side = null; this.wreck = null; return VIEWS[this.view].name; }
  /** After a big hit: swing round to the nose, on whichever side is open, and hold there. */
  showWreck(side) { this.wreck = { side, t: 0, out: false, w: 0 }; }
  /** A camera that stands back from the car, with clean glass and a real lens. */
  get apart() { return this.tv ? !this.tv.on : !!(this.orbit || VIEWS[this.view].side); }
  /** In the driver's seat, with the cockpit built and nothing else asking for the camera. */
  get inside() { const c = this.cockpit; return !!(c && c.ready && !this.orbit && (this.tv ? this.tv.cockpit : VIEWS[this.view].cockpit && !this.wreck)); }
  get wet() { return this.tv ? this.tv.wet : !this.apart; }
  bump(v) { this.kick = Math.min(1.6, this.kick + v); }

  /** The driver's head: thrown about by the car, held steady by a neck, turned to where the car is going. */
  _driver(dt, car, p, P, L, sp) {
    const h = this.head || (this.head = { r: new THREE.Vector3(), v: new THREE.Vector3(), l: new THREE.Vector3(), yaw: 0, pit: 0, roll: 0 }), c = this.cockpit, X = p.X, Y = p.Y, Z = p.Z, V = car.vel, lx = V.x * X.x + V.y * X.y + V.z * X.z, ly = V.x * Y.x + V.y * Y.y + V.z * Y.z, lz = car.vF, D = Math.max(dt, 1e-3), cl = (v, k) => clamp(v, -k, k); if (this.snap) { h.r.set(0, 0, 0); h.v.set(0, 0, 0); h.l.set(lx, ly, lz); h.yaw = 0; }
    const ax = cl((lx - h.l.x) / D + car.w.y * lz, 28), ay = cl((ly - h.l.y) / D, 45), az = cl((lz - h.l.z) / D, 28); h.l.set(lx, ly, lz); const n = Math.min(5, Math.ceil(dt / 0.006)), q = Math.min(dt, 0.05) / (n || 1);
    for (let i = 0; i < n; i++) { h.v.x += (-ax * 0.55 - h.r.x * 260 - h.v.x * 21) * q; h.v.y += (-ay * 0.60 - h.r.y * 420 - h.v.y * 25) * q; h.v.z += (-az * 0.55 - h.r.z * 260 - h.v.z * 21) * q; h.r.addScaledVector(h.v, q); } h.r.x = cl(h.r.x, 0.055); h.r.y = cl(h.r.y, 0.040); h.r.z = clamp(h.r.z, -0.05, 0.06);
    const slip = sp > 3 ? Math.atan2(lx, Math.max(lz, 4)) : 0, road = this.land.road.sample(car.s + 8 + sp * 0.8, {}), hd = Math.atan2(Z.x, Z.z), ahead = cl(wrapPi(road.th - hd), 0.7) * 0.22, want = cl(slip * 0.60 + ahead + car.steerNow * 0.10, 0.66); h.yaw += (want - h.yaw) * damp(5.5, dt); h.pit += (-0.072 - h.pit) * damp(6, dt); h.roll += (cl(-ax * 0.0045, 0.07) - h.roll) * damp(7, dt);
    const o = this.off || (this.off = new THREE.Vector3()), M = c.model.off, e = c.eye, k = this.kick; o.set(e.x + M.x + h.r.x + noise1(this.t * 17) * k * 0.02, e.y + M.y + h.r.y + noise1(this.t * 19 + 40) * k * 0.025, e.z + M.z + h.r.z);
    P.copy(p.pos).addScaledVector(X, o.x).addScaledVector(Y, o.y).addScaledVector(Z, o.z); const cy = Math.cos(h.yaw), sy = Math.sin(h.yaw), pi = h.pit - h.r.z * 0.5 + h.r.y * 0.4; L.copy(P).addScaledVector(X, sy * 10).addScaledVector(Z, cy * 10).addScaledVector(Y, Math.tan(pi) * 10);
    // The horizon stays a little steadier than the car does.
    const u = this.cam.up; u.copy(Y).multiplyScalar(0.72); u.y += 0.28; const s = Math.sin(h.roll); u.x += (cy * X.x - sy * Z.x) * s; u.y += (cy * X.y - sy * Z.y) * s; u.z += (cy * X.z - sy * Z.z) * s; u.normalize(); this.fov = VIEWS[3].fov + 3 * smoothstep(10, 45, sp);
  }

  /** In a tunnel, or on a bridge with a roof, the camera has to stay inside with the car. */
  _roof(P, L, car) {
    const g = this.land.road.pt(car.s).sg, R = this.land.road, q = this._rq || (this._rq = {}); if (!g || !(g.type === 'tunnel' || g.kind === 'covered')) return;
    R.projectNear(P.x, P.z, car.s, q); const h = smoothstep(g.a - 14, g.a - 5, q.s) * smoothstep(g.b + 14, g.b + 5, q.s); if (h <= 0) return; const w = q.hw - 0.25, lat = clamp(q.lat, -w, w), top = q.y + (g.type === 'tunnel' ? 3.7 : 3.2), k = (lat - q.lat) * h;
    P.x += Math.cos(q.th) * k; P.z -= Math.sin(q.th) * k; if (P.y > top) { const d = (P.y - top) * h; P.y -= d; L.y -= d * 0.25; }
  }

  update(dt, car, p, origin) {
    // p: interpolated car pose {pos, X, Y, Z}
    this.t += dt;
    const V = this.tv ? VIEWS[0] : VIEWS[this.view], sp = car.speed, c = this.cam, P = this._P || (this._P = new THREE.Vector3()), L = this._L || (this._L = new THREE.Vector3());
    const heading = Math.atan2(p.Z.x, p.Z.z);
    let rollK = 0; const tv = this.tv; this.cut = false; if (tv) { this.cut = tv.frame(tv.t, tv.dt, tv.real, p); if (this.cut) this.snap = true; dt = tv.dt; }
    if (tv && !tv.chase && !tv.cockpit) { P.copy(tv.P); L.copy(tv.L); c.up.copy(tv.up); this.fov = tv.fov; }
    else if (this.orbit) {
      const o = this.orbit, a = o.a + this.t * o.spin;
      P.set(p.pos.x + Math.sin(a) * o.r, p.pos.y + o.h, p.pos.z + Math.cos(a) * o.r); L.set(p.pos.x, p.pos.y + (o.ly ?? 0.1), p.pos.z); if (o.lz) { P.addScaledVector(p.Z, o.lz); L.addScaledVector(p.Z, o.lz); }
      if (o.shift) { const rx = Math.cos(a), rz = -Math.sin(a); P.x += rx * o.shift; P.z += rz * o.shift; L.x += rx * o.shift; L.z += rz * o.shift; }
      const g = this.land.heightNear(P.x, P.z, car.s, {}) + 0.35; if (P.y < g) P.y = g;
      this.fov = o.fov || 40; c.up.set(0, 1, 0);
    } else if (this.inside) this._driver(dt, car, p, P, L, sp);
    else if ((V.hood || V.cockpit) && !tv) {
      P.set(p.pos.x + p.Y.x * 0.82 + p.Z.x * 0.32, p.pos.y + p.Y.y * 0.82 + p.Z.y * 0.32, p.pos.z + p.Y.z * 0.82 + p.Z.z * 0.32);
      const yaw = heading + wrapPi((sp > 3 ? Math.atan2(car.vel.x, car.vel.z) : heading) - heading) * 0.35;
      this.yaw = this.snap ? yaw : this.yaw + wrapPi(yaw - this.yaw) * damp(9, dt);
      L.set(P.x + Math.sin(this.yaw) * 10, P.y + p.Z.y * 7 - 0.7, P.z + Math.cos(this.yaw) * 10);
      c.up.set(p.Y.x * 0.7, 1, p.Y.z * 0.7);
      this.fov = V.fov;
    } else if (V.side && !tv) {
      if (!this.side || this.snap || Math.hypot(this.side.x - p.pos.x, this.side.z - p.pos.z) > this.side.max) {
        const s = car.s + 26 + sp * 1.1, r = this.land.road.sample(s, {}), sd = r.k > 0.002 ? -1 : r.k < -0.002 ? 1 : Math.sin(s) > 0 ? 1 : -1;
        const lat = sd * (r.hw + 1.9), x = r.x + Math.cos(r.th) * lat, z = r.z - Math.sin(r.th) * lat;
        this.side = { x, z, y: this.land.height(x, z, {}) + 1.25, max: Math.hypot(x - p.pos.x, z - p.pos.z) + 14 };
        this.fovS = 40;
      }
      P.set(this.side.x, this.side.y, this.side.z); L.set(p.pos.x + car.vel.x * 0.05, p.pos.y + 0.15, p.pos.z + car.vel.z * 0.05);
      const d = P.distanceTo(L); this.fov = clamp((Math.atan(4.2 / d) * 2 * 180) / Math.PI, 13, 62); c.up.set(0, 1, 0);
    } else {
      // Look where the car is going more than where it is pointing: slides read clearly.
      const vd = sp > 2.5 && car.vF > -1 ? wrapPi(Math.atan2(car.vel.x, car.vel.z) - heading) : 0;
      const road = this.land.road.sample(car.s + 10 + sp * 0.7, {});
      const peek = clamp(wrapPi(road.th - (heading + vd)), -0.5, 0.5) * 0.24 * smoothstep(4, 14, sp);
      const want = heading + clamp(vd, -1.2, 1.2) * 0.68 + peek;
      this.yaw = this.snap ? want : this.yaw + wrapPi(want - this.yaw) * damp(4.6, dt);
      const s1 = smoothstep(4, 42, sp), dist = V.dist * lerp(0.95, 1.13, s1), high = V.high * lerp(1, 0.94, s1);
      const surge = this.surge = lerp(this.surge || 0, clamp((sp - (this.lastSp ?? sp)) / Math.max(dt, 1e-3), -12, 12), damp(3, dt)); this.lastSp = sp;
      const D = dist + surge * 0.035;
      const ty = p.pos.y; this.y = this.snap ? ty : this.y + (ty - this.y) * damp(car.grounded ? 9 : 4, dt);
      P.set(p.pos.x - Math.sin(this.yaw) * D, this.y + high - 0.3, p.pos.z - Math.cos(this.yaw) * D);
      // Hover gently, like someone is flying it.
      P.x += noise1(this.t * 0.31) * 0.16; P.y += noise1(this.t * 0.37 + 50) * 0.12; P.z += noise1(this.t * 0.29 + 90) * 0.16;
      const g = this.land.heightNear(P.x, P.z, car.s, {}) + 0.95; this.gy = this.snap ? g : Math.max(g - 0.25, lerp(this.gy ?? g, g, damp(8, dt)));
      if (P.y < this.gy) P.y = this.gy;
      L.set(p.pos.x + Math.sin(this.yaw) * V.ahead, this.y + V.look - 0.3, p.pos.z + Math.cos(this.yaw) * V.ahead);
      // Leans in on a fast slide.
      const lean = this.lean = lerp(this.lean || 0, (car.power || 0) * smoothstep(0.3, 0.8, Math.abs(car.beta)) * smoothstep(14, 32, sp) * Math.sign(car.beta), damp(3.2, dt));
      this.fov = this.snap ? V.fov : lerp(this.fov, V.fov + 13 * smoothstep(8, 50, sp) + 7 * Math.abs(lean), damp(2.5, dt));
      rollK = clamp(-car.w.y * 0.012, -0.03, 0.03) + 0.045 * lean; this.rl = lerp(this.rl || 0, rollK, damp(3, dt));
      c.up.set(Math.cos(this.yaw) * this.rl, 1, -Math.sin(this.yaw) * this.rl);
    }
    if (this.wreck && !this.orbit) {
      const k = this.wreck; k.t += dt; k.w = clamp(k.w + (k.out ? -dt * 2.2 : dt * 0.85), 0, 1); const e = k.w * k.w * (3 - 2 * k.w);
      const a0 = wrapPi(Math.atan2(P.x - p.pos.x, P.z - p.pos.z) - heading), from = k.side > 0 ? (a0 < 0 ? a0 + Math.PI * 2 : a0) : (a0 > 0 ? a0 - Math.PI * 2 : a0), a = heading + lerp(from, k.side * (0.86 - 0.05 * k.t), e);
      const r = lerp(Math.hypot(P.x - p.pos.x, P.z - p.pos.z), 4.9, e), y = lerp(P.y, p.pos.y + 1.05, e);
      P.set(p.pos.x + Math.sin(a) * r, y, p.pos.z + Math.cos(a) * r); const g = this.land.heightNear(P.x, P.z, car.s, {}) + 0.55; if (P.y < g) P.y = g;
      L.lerp(this.v.set(p.pos.x + p.Z.x * 0.75, p.pos.y + 0.12, p.pos.z + p.Z.z * 0.75), e); this.fov = lerp(this.fov, 46, e); if (k.w === 0 && k.out) this.wreck = null;
    }
    if (!this.orbit && !this.inside && (!tv || tv.chase)) this._roof(P, L, car);
    // Shake from rough ground and hits.
    this.kick *= Math.exp(-dt * 5.5);
    const rough = this.inside ? 0 : this.orbit || V.side || (tv && !tv.on) ? 0 : (car.grounded ? 1 : 0.15) * sat(sp / 45) * 0.018;
    const a = rough + this.kick * 0.11 * (tv ? tv.kick : 1), f = 21;
    P.x += noise1(this.t * f) * a; P.y += noise1(this.t * f + 40) * a * 1.2; P.z += noise1(this.t * f + 80) * a;
    L.x += noise1(this.t * f * 0.8 + 120) * a * 1.4; L.y += noise1(this.t * f * 0.8 + 160) * a * 1.4;
    this.snap = false;
    c.position.set(P.x - origin.x, P.y - origin.y, P.z - origin.z);
    c.lookAt(L.x - origin.x, L.y - origin.y, L.z - origin.z);
    const asp = c.aspect, vf = asp > 1.9 ? this.fov * lerp(1, 0.86, sat((asp - 1.9) / 0.7)) : asp < 1.2 ? this.fov * 1.25 : this.fov;
    const nr = this.inside ? 0.09 : 0.3; if (c.near !== nr) { c.near = nr; c.fov = -1; }
    if (Math.abs(c.fov - vf) > 0.01) { c.fov = vf; c.updateProjectionMatrix(); }
  }
}
