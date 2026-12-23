// Shape of the land: a valley with rolling floor and mountains to either side, a high pass, or a desert of dunes
// and table mountains, and the road cut into it.
import { fbm, noise1, noise2, ridged, smoothstep, clamp, lerp } from '../core/util.js';
import { Road, MAX_INFLUENCE } from './road.js';
import { Tour } from './places.js';

export class Land {
  constructor(seed = 7, opts = {}) {
    this.natural = this.natural.bind(this);
    this._p = {}; this._w = new Float32Array(4); this._v = new Float32Array(4);
    this.live = { snow: 0, wet: 0, flood: 0, fresh: 0 };        // the weather right now, for the physics
    this.reset(seed, opts);
  }

  /** Start again with another seed or other road options. Everything that holds this Land keeps working. */
  reset(seed, opts = {}) {
    this.seed = seed; this.opts = opts;
    this.ox = seed * 137.31; this.oz = seed * 91.7;
    this.tour = new Tour(seed, opts);
    this.axisX = (z) => 240 * noise1(z / 2600 + seed * 3.1) + 80 * noise1(z / 900 + seed * 1.7);
    this.road = new Road(seed, this.natural, this.axisX, opts, this.tour);
  }

  natural(x, z) {
    const X = x + this.ox, Z = z + this.oz;
    const W = this.tour.at(x, z, this._w), pass = W[2], des = W[3];
    let h = 46 * noise2(X / 5200, Z / 3600) + 20 * noise2(X / 1500 + 5, Z / 1500) + this.tour.lift(z);
    h += (17 + 8 * pass - 11 * des) * fbm(X / 430, Z / 430, 3);
    h += (2.2 + 1.8 * pass - 1.6 * des) * noise2(X / 70, Z / 70) + (0.55 + 0.7 * pass - 0.35 * des) * noise2(X / 21, Z / 21) + (0.16 + 0.12 * pass - 0.1 * des) * noise2(X / 7, Z / 7);
    const d = Math.abs(x - this.axisX(z)), d0 = 150 - 80 * pass;
    if (d > d0) {
      const V = this.tour.at(x, z, this._v, 3), P = V[2], D = V[3], m = smoothstep(d0, 1500 - 500 * P, d);
      h += m * (1 - 0.8 * D) * (90 + 60 * P + (420 + 250 * P) * ridged(X / 2100, Z / 2100, 5) + (40 + 30 * P) * noise2(X / 380, Z / 380));
    }
    if (des > 0) h += des * this._desert(X, Z, d);
    return h;
  }

  /** Dunes, and table mountains with cliffs that stand well clear of the road. */
  _desert(X, Z, d) {
    const u = X * 0.94 + Z * 0.34 + 26 * noise2(X / 120, Z / 120), v = -X * 0.34 + Z * 0.94, q = noise2(u / 58 + 7, v / 210), field = smoothstep(-0.25, 0.35, noise2(X / 520 + 20, Z / 520));
    let h = field * 4.6 * Math.max(0, 1 - Math.abs(q)) ** 2.2;                              // sharp crests, long hollows
    if (d > 60) {
      const n = 0.72 * noise2(X / 640 + 3, Z / 640) + 0.42 * noise2(X / 230 + 11, Z / 230) + 0.05 * noise2(X / 34, Z / 34), k = smoothstep(60, 190, d);
      h += k * (18 * smoothstep(-0.12, 0.13, n) + 44 * smoothstep(0.13, 0.165, n) + 10 * smoothstep(0.165, 0.33, n) + 52 * smoothstep(0.33, 0.365, n) + 38 * smoothstep(0.50, 0.535, n));
    }
    return h;
  }

  /** Where in a lake a point lies: 0 in the middle, 1 on the shore. */
  static shore(L, dx, dz) { const a = Math.atan2(dz, dx), q = L.g.q * 6.283; return Math.hypot(dx, dz) / (L.r * (1 + 0.15 * Math.sin(a * 2 + q) + 0.09 * Math.sin(a * 3 + q * 2.3) + 0.035 * Math.sin(a * 7 + q))); }

  /** Lakes sunk into the land beside the road, and level ground for buildings. keep: 0 on the road, 1 well away from it. */
  _shapes(x, z, y, keep) {
    for (const o of this.road.shapes) {
      if (o.level === undefined) continue; const dx = x - o.x, dz = z - o.z, far = o.r * (o.kind === 'lake' ? 2.2 : 1.9); if (dx * dx + dz * dz > far * far) continue;
      if (o.kind === 'lake') { const d = Land.shore(o, dx, dz); if (d > 1.7) continue; const t = o.level + (d < 1 ? -o.deep * (1 - d * d) : (d - 1) * o.r * 0.11); y = lerp(y, lerp(t, y, smoothstep(1.02, 1.7, d)), keep); }
      else { const d = Math.hypot(dx, dz) / o.r; y = lerp(y, lerp(o.level, y, smoothstep(0.85, 1.85, d)), keep); }
    }
    return y;
  }
  /** Water or a building here: nothing grows. */
  taken(x, z) { for (const o of this.road.shapes) { const dx = x - o.x, dz = z - o.z; if (dx * dx + dz * dz > o.r * o.r * 1.7) continue; if (o.kind === 'lake' ? Land.shore(o, dx, dz) < 1.03 : dx * dx + dz * dz < o.r * o.r * 0.9) return true; } return false; }

  /** Gullies under bridges, the hill over a tunnel, canyon walls and drops. */
  _sight(g, r, a, edge, y, bare) {
    const s = r.s;
    if (g.type === 'bridge') {
      const L = g.b - g.a, t = smoothstep(g.a - 1, g.a + L * 0.38, s) * smoothstep(g.b + 1, g.b - L * 0.38, s); if (t > 0 && (edge > 0.5 || bare)) y = lerp(y, Math.min(y, r.y - g.deep + 0.35 * noise2(s / 5, r.lat / 5)), t * (1 - smoothstep(26, 48, a)));
    } else if (g.type === 'tunnel') {
      if (edge > 2.9) y = Math.max(y, r.y + g.high * smoothstep(g.a - 9, g.a + 1, s) * smoothstep(g.b + 9, g.b - 1, s) * smoothstep(2.9, 4.5, edge) * (1 - smoothstep(24, 48, edge)) * (1 + 0.12 * noise2(s / 14, r.lat / 14)));
    } else if (g.type === 'canyon') {
      if (edge > 2.4) { const v = 0.78 + 0.34 * noise2(s / 26, Math.sign(r.lat) * 9) + 0.14 * noise2(s / 7, Math.sign(r.lat) * 4 + 30); y += g.high * v * smoothstep(g.a - 24, g.a + 12, s) * smoothstep(g.b + 24, g.b - 12, s) * (0.62 * smoothstep(2.6 + 0.9 * noise1(s / 5), 5.6, edge) + 0.38 * smoothstep(8.4, 10.6, edge + 1.4 * noise1(s / 8 + 30))) * (1 - smoothstep(26, 50, edge)); }
    } else if (g.type === 'cliff' && r.lat * g.side > 0 && edge > 1.7) y -= g.deep * smoothstep(g.a - 22, g.a + 10, s) * smoothstep(g.b + 22, g.b - 10, s) * (0.75 * smoothstep(1.7, 5.4, edge) + 0.25 * smoothstep(7, 12, edge)) * (1 - smoothstep(34, 50, edge)) * (1 + 0.12 * noise2(s / 11, edge / 9));
    return y;
  }

  /** Snow on the ground at a place on the road: the pass keeps its own, the rest depends on the weather. */
  snowS(s) { const p = this.road.pt(s); return Math.max(this.live.snow * (1 - smoothstep(0.18, 0.5, p.ds)), p.sn); }

  /** Ground height. `info`, when given, receives road space data. */
  height(x, z, info) {
    const r = this.road.project(x, z, this._p);
    if (!r) { if (info) { info.lat = 1e3; info.edge = 1e3; info.depth = -1; info.sg = null; } const n = this.natural(x, z); return this.road.shapes.length ? this._shapes(x, z, n, 1) : n; }
    return this._shape(x, z, r, info, false);
  }

  /** Ground height for the physics: fast, and with stones and washboard included. */
  heightNear(x, z, hint, info) {
    const r = this.road.projectNear(x, z, hint, this._p);
    if (r.dist > r.hw + 9) {
      const h = this.height(x, z, info);
      if (info) info.s = r.s;
      return h;
    }
    r.avgY = r.y;
    return this._shape(x, z, r, info, true);
  }

  _shape(x, z, r, info, detail) {
    const a = Math.abs(r.lat), edge = a - r.hw;
    let y;
    let depth = -1;
    if (edge < 2.2) {
      y = this.road.profile(r, r.lat, detail);
      if (edge < 1.5) {
        const p = this.road.puddleAt(r.s, r.lat, y, edge);
        y = p.ground; depth = p.depth;
      }
    } else y = 0;
    if (edge > 0.9) {
      // Verge, bank or drop, then back to the natural lie of the land.
      const n = this.natural(x, z);
      const bank = r.lat > 0 ? r.bl : r.br;
      const near = this.road.profile(r, Math.sign(r.lat) * (r.hw + 2.2), false);
      const base = lerp(near, r.avgY, smoothstep(7, 18, edge));
      const b = bank * smoothstep(1.4, 6.5, edge) * (1 - smoothstep(12 + 8 * r.ps, 38 + 8 * r.ps, edge));
      const w = smoothstep(3.0, MAX_INFLUENCE - 6 - r.hw, edge);
      const bumps = (noise2(x * 0.42, z * 0.42) * 0.16 + noise2(x * 1.3, z * 1.3) * 0.05) * smoothstep(1, 4, edge);
      const v = lerp(base + b, n, w) + bumps;
      y = edge < 2.2 ? lerp(y, v, smoothstep(0.9, 2.2, edge)) : v;
    }
    if (r.sg) y = this._sight(r.sg, r, a, edge, y, this.bare); if (edge > 3 && this.road.shapes.length) y = this._shapes(x, z, y, smoothstep(3, 9, edge));
    if (info) { info.sg = r.sg; info.roof = r.roof; info.s = r.s; info.lat = r.lat; info.edge = edge; info.depth = depth; info.mud = r.mud; info.sn = r.sn; info.ds = r.ds; info.hw = r.hw; info.th = r.th; info.k = r.k; info.sf = r.sf; info.sw = r.sw; }
    return y;
  }

  normal(x, z, hint, out, e = 0.35) {
    const h = (a, b) => (hint === undefined ? this.height(a, b) : this.heightNear(a, b, hint));
    const dx = h(x + e, z) - h(x - e, z), dz = h(x, z + e) - h(x, z - e);
    const l = Math.hypot(dx, 2 * e, dz);
    out.x = -dx / l; out.y = (2 * e) / l; out.z = -dz / l;
    return out;
  }
}
