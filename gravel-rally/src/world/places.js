// The places a run goes through, one after another: which one lies where, and how one turns into the next.
// Everything asks here (the land, the road, the plants, the physics and, through a small texture, the shaders),
// so a border always falls in the same spot.
import { clamp, lerp, rng, smoothstep } from '../core/util.js';

export const PLACES = { forest: 'Pine forest', autumn: 'Autumn woods', pass: 'Mountain pass', desert: 'Desert' };
export const ORDER = Object.keys(PLACES);
const HIGH = [0, 14, 78, -8];                             // how high each lies, m

/** Borders wander from side to side. The same sum is done in GLSL, see PLACE in shared.js. */
export const warp = (x) => 46 * Math.sin(x / 173) + 24 * Math.sin(x / 61 + 2);

export class Tour {
  /** opts.place: where to start. opts.tour: 0 stay there, 1 somewhere new every kilometre or so. */
  constructor(seed, opts = {}) {
    this.start = Math.max(0, ORDER.indexOf(opts.place || 'forest')); this.change = clamp(opts.tour || 0, 0, 1);
    this.rand = rng(seed * 13 + 5); this.E = []; this.L = []; this.n = 0; this.w = new Float32Array(4);
    this.base = lerp(4600, 720, this.change ** 0.55); this.high = HIGH.map((h) => (this.change ? h * Math.min(1, this.base / 1500) : h));
    if (this.change > 0) this._grow(20000);
  }
  _grow(z) {
    while (!this.E.length || this.E[this.E.length - 1] < z) {
      const len = this.base * this.rand.range(0.8, 1.25) * (this.E.length ? 1 : 0.72);
      this.L.push(len); this.E.push((this.E[this.E.length - 1] || 0) + len);
    }
  }
  kind(n) { return (this.start + n) % 4; }
  _leg(z) {
    if (!this.change) return 0;
    if (z > this.E[this.E.length - 1] - 6000) this._grow(z + 20000);
    let n = this.n; const E = this.E; while (n > 0 && z < E[n - 1]) n--; while (z >= E[n]) n++; return (this.n = n);
  }
  _half(n, k) { return Math.min(150 * k, Math.min(this.L[n], this.L[n + 1] ?? 1e9) * Math.min(0.48, 0.2 * k)); }
  /** Weights of forest, autumn, pass and desert at a point. They add up to one. k > 1: a wider border, for mountains. */
  at(x, z, out = this.w, k = 1) {
    out[0] = out[1] = out[2] = out[3] = 0; const q = z + warp(x), n = this._leg(q); let left = 1;
    if (this.change) {
      const h1 = this._half(n, k), a = this.E[n] - q; if (a < h1) { const t = 0.5 * smoothstep(h1, 0, a) ; out[this.kind(n + 1)] += t; left -= t; }
      if (n > 0) { const h0 = this._half(n - 1, k), b = q - this.E[n - 1]; if (b < h0) { const t = 0.5 * smoothstep(h0, 0, b); out[this.kind(n - 1)] += t; left -= t; } }
    }
    out[this.kind(n)] += left; return out;
  }
  /** Height of the whole country: climbs to the pass and comes down again, slowly enough for a road. */
  lift(z) {
    const H = this.high; if (!this.change) return H[this.start]; const n = this._leg(z), c = this.E[n] - this.L[n] / 2, m = z < c ? n - 1 : n; if (m < 0) return H[this.start];
    const c0 = this.E[m] - this.L[m] / 2, c1 = this.E[m + 1] - this.L[m + 1] / 2;
    return lerp(H[this.kind(m)], H[this.kind(m + 1)], smoothstep(c0, c1, z));
  }
  /** Where the next border is, as a z, and what lies behind it. */
  next(z) { if (!this.change) return null; const n = this._leg(z); return { z: this.E[n], place: ORDER[this.kind(n + 1)] }; }
}
