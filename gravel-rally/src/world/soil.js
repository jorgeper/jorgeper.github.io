// Soft ground. How far a tyre sinks, what that costs, and a memory of the ruts already cut.
//
// Sinkage follows Bekker: pressure = (kc / b + kphi) * z^n. The constants are measured ones, collected in
// Abdolmohammadi et al., IEEE Access 13 (2025), table A2: compact sand, clay, sandy loam and soft snow.
// Spinning wheels dig (Lyasko 2009: sinkage grows by about 60 % of slip). Displaced soil and the slopes it
// settles at follow Sumner, O'Brien and Hodgins, "Animating Sand, Mud, and Snow" (1999), table 1.
import { clamp, sat, smoothstep } from '../core/util.js';

export const TYRE = 0.2;                                  // width, m
const rad = Math.PI / 180;
// kc, kphi, n: load against depth. c (kPa), phi, gamma (kN/m3): strength when pushed sideways.
// cap: depth of the soft layer, m. out: share of what is displaced that ends up beside the rut.
export const SOIL = {
  gravel: { kc: 95.7, kphi: 3270, n: 1.15, c: 0.8, phi: 33, gamma: 17, cap: 0.028, out: 0.3 },
  mud: { kc: 13.1, kphi: 692, n: 0.5, c: 3.2, phi: 13, gamma: 17.5, cap: 0.13, out: 0.55 },
  grass: { kc: 11.9, kphi: 674, n: 0.81, c: 1.7, phi: 29, gamma: 15, cap: 0.045, out: 0.3 },
  sand: { kc: 0.99, kphi: 1528, n: 1.1, c: 1.04, phi: 28, gamma: 15.5, cap: 0.11, out: 0.5 },  // dry sand, after Wong
  snow: { kc: 6.16, kphi: 149, n: 1.53, c: 0.8, phi: 18, gamma: 3, cap: 0.036, out: 0.06 },   // a loose skin on a packed road
  deep: { kc: 6.16, kphi: 149, n: 1.53, c: 0.8, phi: 18, gamma: 2.2, cap: 0.24, out: 0.12 },  // 34 cm at 130 kg/m3, squeezed to 500
  clay: { kc: 13.1, kphi: 2100, n: 0.85, c: 2.4, phi: 20, gamma: 17.5, cap: 0.024, out: 0.4 },     // baked hard, until it rains
  pale: { kc: 40, kphi: 2300, n: 1.1, c: 0.6, phi: 34, gamma: 16.5, cap: 0.045, out: 0.45 },       // deep loose chippings
};
for (const k of ['tar', 'cob', 'wood']) SOIL[k] = { kc: 0, kphi: 1e7, n: 1, c: 0, phi: 0, gamma: 0, cap: 0, out: 0 };   // these do not give
for (const s of Object.values(SOIL)) { s.kp = Math.tan((45 + s.phi / 2) * rad) ** 2; s.k = s.kc / TYRE + s.kphi; }

/** Clay loses its strength quickly as it takes on water. */
const strength = (surf, mud, wet) => (surf === 'mud' ? 0.62 * Math.exp(-1.25 * clamp((mud - 0.5) * 2, 0, 1.3)) : surf === 'gravel' ? 1 - 0.55 * wet : surf === 'grass' || surf === 'pale' ? 1 - 0.5 * wet : surf === 'clay' ? 1 - 0.75 * wet : 1);

/** Depth at which the ground carries the wheel. fz in newtons, k is the slip ratio, z the depth it is at now. */
export function sinkage(surf, fz, k, z, r, mud, wet, loose) {
  const S = SOIL[surf], len = 0.12 + Math.sqrt(2 * r * Math.max(z, 0.002)), p = fz / 1000 / (TYRE * len);
  const z0 = Math.pow(p / (S.k * strength(surf, mud, wet)), 1 / S.n);
  return Math.min(z0 * (1 + 0.6 * Math.min(Math.abs(k), 1.4)), S.cap * loose * (surf === 'gravel' ? 1 + 0.8 * wet : surf === 'clay' ? 1 + 2.4 * wet : surf === 'mud' ? 0.55 + 0.45 * sat((mud - 0.5) * 2.2) : 1));
}

/** Force (N) spent squeezing ground from an existing rut of depth z0 down to z. Stone and tar give nothing, even while a wheel is still climbing out of sand. */
export const compaction = (surf, z, z0, mud, wet) => { const S = SOIL[surf], n = S.n + 1; return z <= z0 || !S.cap ? 0 : (1000 * TYRE * S.k * strength(surf, mud, wet) * (z ** n - Math.max(0, z0) ** n)) / n; };

/** Force (N) with which a wall of soil z deep and len long resists being pushed along. */
export const bulldoze = (surf, z, len) => { const S = SOIL[surf]; return 1000 * len * (0.5 * S.gamma * z * z * S.kp + 2 * S.c * z * Math.sqrt(S.kp)) * (surf === 'mud' ? 0.55 : 1); };

/** Remembers the shape of the ground round the car: minus in a rut, plus where soil is heaped up. */
export class Ruts {
  constructor(n = 512, cell = 0.125) { this.n = n; this.cell = cell; this.h = new Float32Array(n * n); this.tag = new Int32Array(n * n).fill(0x7fffffff); }
  clear() { this.tag.fill(0x7fffffff); }
  _i(cx, cz) { const n = this.n, m = n - 1; this.t = (Math.imul(cx >> 9, 73856093) ^ Math.imul(cz >> 9, 19349663)) | 0; return (cz & m) * n + (cx & m); }
  get(cx, cz) { const i = this._i(cx, cz); return this.tag[i] === this.t ? this.h[i] : 0; }
  at(x, z) {
    const u = x / this.cell - 0.5, v = z / this.cell - 0.5, a = Math.floor(u), b = Math.floor(v), f = u - a, g = v - b;
    return (this.get(a, b) * (1 - f) + this.get(a + 1, b) * f) * (1 - g) + (this.get(a, b + 1) * (1 - f) + this.get(a + 1, b + 1) * f) * g;
  }
  /** Press a tyre in at x, z to a depth, and heap soil (height) to the left and right of it. (lx, lz) points left. */
  press(x, z, lx, lz, half, depth, left, right) {
    const c = this.cell, R = half + 0.17, i0 = Math.floor((x - R) / c), i1 = Math.floor((x + R) / c), j0 = Math.floor((z - R) / c), j1 = Math.floor((z + R) / c);
    for (let j = j0; j <= j1; j++) for (let i = i0; i <= i1; i++) {
      const dx = (i + 0.5) * c - x, dz = (j + 0.5) * c - z; if (dx * dx + dz * dz > R * R) continue;
      const q = dx * lx + dz * lz, al = Math.abs(dx * lz - dz * lx), k = this._i(i, j), a = Math.abs(q); if (al > 0.1) continue;
      let h = this.tag[k] === this.t ? this.h[k] : 0; this.tag[k] = this.t;
      if (a < half + 0.03) h = Math.min(h, -depth); else h = Math.min(h + (q > 0 ? left : right) * (1 - (a - half) / 0.17), 0.12);
      this.h[k] = h;
    }
  }
}
/** Loose material lies thickest between the wheel tracks and along the edges. */
export const looseness = (lat, hw) => { const a = Math.abs(lat), d = (a - 0.95) / 0.42; return 0.55 + 0.75 * (1 - Math.exp(-d * d)) * (0.5 + 0.5 * smoothstep(1.4, hw, a)); };
