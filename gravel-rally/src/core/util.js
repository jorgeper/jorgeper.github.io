// Small maths helpers, seeded randomness and noise shared by every system.
export const clamp = (x, a, b) => (x < a ? a : x > b ? b : x);
export const lerp = (a, b, t) => a + (b - a) * t;
export const sat = (x) => (x < 0 ? 0 : x > 1 ? 1 : x);
export const smoothstep = (a, b, x) => {
  const t = sat((x - a) / (b - a));
  return t * t * (3 - 2 * t);
};
/** Model data is kept as base64 text, because some hosts refuse to serve raw binary files. */
export async function fetchBytes(url) {
  const r = await fetch(url); if (!r.ok) throw new Error(`${url} did not load (${r.status})`);
  const s = atob((await r.text()).trim()), n = s.length, a = new Uint8Array(n);
  for (let i = 0; i < n; i++) a[i] = s.charCodeAt(i);
  if (a[0] === 0x1f && a[1] === 0x8b) return new Response(new Blob([a]).stream().pipeThrough(new DecompressionStream('gzip'))).arrayBuffer();
  return a.buffer;
}
export const remap = (x, a, b, c, d) => c + (d - c) * sat((x - a) / (b - a));
/** Frame-rate independent smoothing: returns the blend factor for a given rate. */
export const damp = (rate, dt) => 1 - Math.exp(-rate * dt);
export const wrapPi = (a) => {
  while (a > Math.PI) a -= Math.PI * 2;
  while (a < -Math.PI) a += Math.PI * 2;
  return a;
};

export function rng(seed) {
  let a = seed >>> 0;
  const f = () => {
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
  f.range = (lo, hi) => lo + (hi - lo) * f();
  f.pick = (arr) => arr[(f() * arr.length) | 0];
  return f;
}

/** Deterministic hash of two integers to [0, 1). */
export function hash2(x, y, k = 0) {
  let h = (Math.imul(x | 0, 374761393) + Math.imul(y | 0, 668265263) + Math.imul(k | 0, 1274126177)) | 0;
  h = Math.imul(h ^ (h >>> 13), 1274126177);
  h ^= h >>> 16;
  h = Math.imul(h, 2246822519);
  return ((h ^ (h >>> 13)) >>> 0) / 4294967296;
}

const G2 = [];
for (let i = 0; i < 16; i++) G2.push(Math.cos((i / 16) * Math.PI * 2), Math.sin((i / 16) * Math.PI * 2));
function ihash(x, y) {
  let h = (Math.imul(x, 374761393) + Math.imul(y, 668265263)) | 0;
  h = Math.imul(h ^ (h >>> 13), 1274126177);
  return (h ^ (h >>> 16)) & 15;
}
/** Gradient noise, roughly [-1, 1]. */
export function noise2(x, y) {
  const xi = Math.floor(x), yi = Math.floor(y);
  const fx = x - xi, fy = y - yi;
  const u = fx * fx * fx * (fx * (fx * 6 - 15) + 10);
  const v = fy * fy * fy * (fy * (fy * 6 - 15) + 10);
  const a = ihash(xi, yi) * 2, b = ihash(xi + 1, yi) * 2, c = ihash(xi, yi + 1) * 2, d = ihash(xi + 1, yi + 1) * 2;
  const n00 = G2[a] * fx + G2[a + 1] * fy;
  const n10 = G2[b] * (fx - 1) + G2[b + 1] * fy;
  const n01 = G2[c] * fx + G2[c + 1] * (fy - 1);
  const n11 = G2[d] * (fx - 1) + G2[d + 1] * (fy - 1);
  const nx0 = n00 + (n10 - n00) * u;
  return (nx0 + (n01 + (n11 - n01) * u - nx0) * v) * 1.5;
}
export const noise1 = (x) => noise2(x, 17.37);
export function fbm(x, y, oct = 4, gain = 0.5, lac = 2.03) {
  let s = 0, a = 1, n = 0;
  for (let i = 0; i < oct; i++) {
    s += a * noise2(x + i * 31.7, y - i * 17.3);
    n += a; a *= gain; x *= lac; y *= lac;
  }
  return s / n;
}
export function ridged(x, y, oct = 4) {
  let s = 0, a = 1, n = 0, prev = 1;
  for (let i = 0; i < oct; i++) {
    let r = 1 - Math.abs(noise2(x + i * 11.1, y + i * 7.7));
    r *= r;
    s += a * r * prev; n += a; prev = r;
    a *= 0.5; x *= 2.07; y *= 2.07;
  }
  return s / n;
}
