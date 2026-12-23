// The whole soundscape. Nothing here is a recording except the co-driver: the engine is simulated live
// (engine-dsp.js) and every surface, stone, splash and crash is synthesised when the game loads.
import { clamp, damp, lerp, sat, smoothstep } from '../core/util.js';
import { EngineDSP } from './engine-dsp.js';

const R = Math.random, rr = (a, b) => a + (b - a) * R(), TAU = Math.PI * 2;

/** Offline sound makers: each returns a Float32Array at rate sr. */
const make = {
  norm(a, p = 0.9) { let m = 0; for (const v of a) m = Math.max(m, Math.abs(v)); if (m > 0) for (let i = 0; i < a.length; i++) a[i] *= p / m; return a; },
  loopFade(a, n) { const L = a.length - n, o = a.slice(0, L); for (let i = 0; i < n; i++) { const k = i / n; o[i] = a[i] * Math.sqrt(k) + a[L + i] * Math.sqrt(1 - k); } return o; },
  grains(sr, sec, count, f0, f1, dec, pw, bend = 0) { const N = Math.floor(sr * sec), a = new Float32Array(N); for (let g = 0; g < count; g++) { let p = (R() * N) | 0; const f = f0 * (f1 / f0) ** R(), A = R() ** pw, d = dec * rr(0.5, 1.6), n = Math.min(N, (d * 7 * sr) | 0), ph = R() * TAU; for (let i = 0; i < n; i++) { const t = i / sr; a[(p + i) % N] += A * Math.exp(-t / d) * Math.sin(ph + TAU * f * t * (1 + bend * t / d)); } } return a; },
  noise(sr, sec, lp, hp) { const N = Math.floor(sr * sec), a = new Float32Array(N); let l = 0, h = 0; const kl = 1 - Math.exp(-TAU * lp / sr), kh = 1 - Math.exp(-TAU * hp / sr); for (let i = 0; i < N; i++) { l += ((R() * 2 - 1) - l) * kl; h += (l - h) * kh; a[i] = l - h; } return a; },
  mix(...xs) { const n = Math.max(...xs.map((x) => x[0].length)), o = new Float32Array(n); for (const [a, g] of xs) { let r = 0; for (const v of a) r += v * v; r = Math.sqrt(r / a.length) || 1; for (let i = 0; i < a.length; i++) o[i] += a[i] / r * g; } return o; },
  gravel(sr) { return make.norm(make.mix([make.grains(sr, 3.2, 9000, 700, 6200, 0.0016, 3), 0.7], [make.grains(sr, 3.2, 900, 260, 1500, 0.005, 3), 0.55], [make.noise(sr, 3.2, 420, 60), 0.65], [make.noise(sr, 3.2, 5200, 900), 0.22])); },
  skid(sr) { const a = make.mix([make.grains(sr, 3, 7000, 300, 2600, 0.0028, 2.4), 0.9], [make.noise(sr, 3, 900, 170), 0.8], [make.noise(sr, 3, 3600, 1000), 0.35]); for (let i = 0; i < a.length; i++) { const t = i / sr; a[i] *= 0.75 + 0.25 * Math.sin(TAU * Math.round(17 * 3) / 3 * t + 2 * Math.sin(TAU * 2 / 3 * t)); a[i] = Math.tanh(a[i] * 0.9); } return make.norm(a); },
  mud(sr) { return make.norm(make.mix([make.grains(sr, 3, 1500, 110, 620, 0.012, 2.2, -0.12), 1], [make.grains(sr, 3, 2600, 700, 2600, 0.003, 3), 0.35], [make.noise(sr, 3, 700, 90), 0.6])); },
  snow(sr) { return make.norm(make.mix([make.grains(sr, 3, 5200, 380, 1900, 0.0045, 2.6), 0.9], [make.grains(sr, 3, 700, 1800, 3400, 0.007, 3, 0.1), 0.25], [make.noise(sr, 3, 1300, 160), 0.7])); },
  thunder(sr) { const n = make.noise(sr, 5.5, 210, 26), c = make.noise(sr, 5.5, 2600, 200), a = new Float32Array(n.length), H = Array.from({ length: 9 }, () => [R() ** 1.6 * 2.6, rr(0.3, 1), rr(0.25, 0.8)]); for (let i = 0; i < a.length; i++) { const t = i / sr; let e = 0; for (const [at, g, d] of H) if (t > at) e += g * Math.exp(-(t - at) / d) * Math.min(1, (t - at) * 30); a[i] = Math.tanh((n[i] * 5 * e + c[i] * 0.5 * Math.exp(-t * 9)) * 1.4) * Math.min(1, (5.5 - t) * 2); } return make.norm(a); },
  // A wiper's stroke: the rubber dragging over wet glass, a little judder, and the arm knocking at the end.
  wiper(sr) { const N = (sr * 0.5) | 0, a = new Float32Array(N), n = make.noise(sr, 0.5, 3800, 500), m = make.noise(sr, 0.5, 260, 60), f = rr(38, 46); let p = 0; for (let i = 0; i < N; i++) { const t = i / sr, u = t / 0.40, e = u < 1 ? Math.sin(Math.PI * u) ** 0.8 : 0; p += TAU * (250 + 190 * Math.sin(Math.PI * Math.min(1, u))) / sr; const j = 0.55 + 0.45 * Math.max(0, Math.sin(TAU * f * t)); a[i] = n[i] * e * j * 1.5 + m[i] * e * 1.6 + Math.sin(p + 1.5 * Math.sin(p * 2.01)) * e * e * j * 0.05; if (t > 0.385) { const q = t - 0.385; a[i] += (Math.sin(TAU * 135 * q) * 0.55 + n[i] * 1.2) * Math.exp(-q * 70) * 0.9; } } return make.norm(a); },
  owl(sr) { const N = (sr * 2.2) | 0, a = new Float32Array(N), f = rr(330, 420); for (const [t0, d, k] of [[0, 0.34, 1], [0.62, 0.12, 0.7], [0.82, 0.12, 0.7], [1.02, 0.62, 1]]) { let p = 0; for (let i = 0, s = (t0 * sr) | 0, L = (d * sr) | 0; i < L; i++) { const u = i / L; p += TAU * f * (1 - 0.05 * u + 0.012 * Math.sin(u * d * 38)) / sr; a[s + i] = (Math.sin(p) + 0.12 * Math.sin(2 * p)) * Math.sin(u * Math.PI) ** 0.7 * k; } } return make.norm(a, 0.8); },
  tar(sr) { return make.norm(make.mix([make.noise(sr, 3, 950, 110), 1], [make.noise(sr, 3, 4200, 1300), 0.28], [make.grains(sr, 3, 500, 900, 4200, 0.0012, 4), 0.12])); },
  // Rubber on tarmac: a few close notes that wander and beat against each other.
  squeal(sr) { const N = sr * 3, a = new Float32Array(N), V = [[742, 1, 0.31], [778, 0.7, 0.47], [1190, 0.35, 0.39], [1545, 0.22, 0.23]].map(([f, g, w]) => ({ f, g, w, p: R() * TAU, q: R() * TAU })), n = make.noise(sr, 3, 3000, 700); for (let i = 0; i < N; i++) { const t = i / sr; let s = 0; for (const o of V) { o.p += TAU * o.f * (1 + 0.035 * Math.sin(TAU * o.w * t + o.q) + 0.012 * Math.sin(TAU * 7.3 * t + o.q * 3)) / sr; s += o.g * Math.tanh(1.9 * Math.sin(o.p)); } a[i] = s * (0.8 + 0.2 * Math.sin(TAU * 11 * t)) + n[i] * 1.1; } return make.norm(a); },
  cob(sr) { return make.norm(make.mix([make.grains(sr, 3, 620, 62, 210, 0.016, 1.6), 1], [make.grains(sr, 3, 900, 300, 900, 0.004, 2.4), 0.35], [make.noise(sr, 3, 600, 70), 0.45])); },
  wood(sr) { return make.norm(make.mix([make.grains(sr, 3, 260, 95, 330, 0.034, 1.3), 1], [make.grains(sr, 3, 420, 420, 1300, 0.008, 2.2), 0.4], [make.noise(sr, 3, 380, 60), 0.35])); },
  water(sr) { return make.norm(make.mix([make.noise(sr, 3, 5200, 480), 0.8], [make.grains(sr, 3, 1500, 480, 2400, 0.007, 2.2, 0.16), 0.7], [make.noise(sr, 3, 420, 70), 0.45])); },
  rain(sr) { return make.norm(make.mix([make.grains(sr, 3, 5000, 1900, 8200, 0.0009, 3), 0.7], [make.noise(sr, 3, 8000, 1500), 0.35])); },
  wind(sr) { return make.norm(make.mix([make.noise(sr, 4, 900, 90), 1], [make.noise(sr, 4, 3200, 700), 0.25])); },
  leaves(sr) { const a = make.noise(sr, 7, 4200, 900); for (let i = 0; i < a.length; i++) { const t = i / a.length * TAU; a[i] *= 0.45 + 0.3 * Math.sin(t) + 0.2 * Math.sin(3 * t + 1) + 0.12 * Math.sin(7 * t + 2); } return make.norm(a); },
  modal(sr, sec, n, f0, f1, d0, d1, hits, spread, drive) { const N = (sr * sec) | 0, a = new Float32Array(N), M = Array.from({ length: n }, () => { const f = f0 * (f1 / f0) ** R(); return { f, d: lerp(d1, d0, (f - f0) / (f1 - f0)) * rr(0.6, 1.4), g: rr(0.3, 1) * (f0 / f) ** 0.25 }; }); for (let h = 0; h < hits; h++) { const p = (h === 0 ? 0 : R() ** 1.6 * spread * sr) | 0, A = h === 0 ? 1 : rr(0.15, 0.75); for (const m of M) { if (h && R() < 0.45) continue; const g = m.g * A * rr(0.5, 1), ph = R() * TAU, w = TAU * m.f * rr(0.985, 1.015) / sr, L = Math.min(N - p, (m.d * 7 * sr) | 0); for (let i = 0; i < L; i++) a[p + i] += g * Math.exp(-i / (m.d * sr)) * Math.sin(ph + w * i); } } let r = 0; for (const v of a) r = Math.max(r, Math.abs(v)); for (let i = 0; i < N; i++) a[i] = Math.tanh(a[i] / r * drive); return a; },
  burst(sr, sec, lp, hp, dec, att = 0.001) { const a = make.noise(sr, sec, lp, hp); for (let i = 0; i < a.length; i++) { const t = i / sr; a[i] *= Math.min(1, t / att) * Math.exp(-t / dec); } return make.norm(a, 1); },
  thump(sr, f0, f1, dec) { const N = (sr * dec * 6) | 0, a = new Float32Array(N); let p = 0; for (let i = 0; i < N; i++) { const t = i / sr; p += TAU * (f1 + (f0 - f1) * Math.exp(-t * 26)) / sr; a[i] = Math.sin(p) * Math.exp(-t / dec) * Math.min(1, t * 900); } return a; },
  sum(sr, sec, ...parts) { const o = new Float32Array((sr * sec) | 0); for (const [a, g, at = 0] of parts) { const s = (at * sr) | 0; for (let i = 0; i < a.length && s + i < o.length; i++) o[s + i] += a[i] * g; } return make.norm(o); },
  ping(sr) { return make.norm(make.modal(sr, 0.22, 5, 1100, 7200, 0.010, 0.045, 1, 0, 1.2), rr(0.6, 0.9)); },
  // A struck bell: every chime in the scoring is this one, played higher or lower.
  bell(sr) { const N = (sr * 0.9) | 0, a = new Float32Array(N); for (const [m, g, d] of [[1, 1, 0.26], [2, 0.55, 0.17], [3.01, 0.22, 0.10], [4.2, 0.13, 0.05], [6.8, 0.07, 0.025]]) for (let i = 0; i < N; i++) { const t = i / sr; a[i] += g * Math.sin(TAU * 880 * m * t) * Math.exp(-t / d) * Math.min(1, t * 700); } return make.norm(a, 0.8); },
  crunch(sr) { return make.sum(sr, 1.5, [make.burst(sr, 0.5, 5200, 180, 0.07), 0.9], [make.modal(sr, 1.2, 34, 110, 3800, 0.035, 0.22, 11, 0.24, 2.6), 0.8], [make.thump(sr, 120, 42, 0.12), 1.2], [make.modal(sr, 1.0, 14, 700, 5200, 0.03, 0.09, 9, 0.7, 1.4), 0.25, 0.12]); },
  thud(sr) { return make.sum(sr, 0.7, [make.thump(sr, 105, 40, 0.10), 1], [make.burst(sr, 0.3, 700, 60, 0.05), 0.5], [make.modal(sr, 0.4, 10, 160, 1100, 0.03, 0.08, 3, 0.05, 1.5), 0.28]); },
  glass(sr) { return make.sum(sr, 1.7, [make.burst(sr, 0.35, 11000, 2200, 0.05), 0.8], [make.modal(sr, 1.6, 40, 2600, 9500, 0.02, 0.09, 46, 1.0, 1.3), 0.9]); },
  splash(sr) { return make.sum(sr, 1.6, [make.thump(sr, 92, 46, 0.075), 0.55], [make.burst(sr, 1.2, 6500, 500, 0.20, 0.012), 1], [make.burst(sr, 0.8, 900, 70, 0.13, 0.006), 0.95], [make.grains(sr, 1.3, 240, 420, 2200, 0.008, 2, 0.2), 0.12, 0.12]); },
  // The same water coming back down: a patter that swells and dies away, big plops among it.
  patter(sr) { const T = 1.7, a = make.mix([make.grains(sr, T, 2600, 1500, 7000, 0.0012, 3), 0.75], [make.grains(sr, T, 420, 420, 1900, 0.007, 2.6, 0.22), 0.6], [make.noise(sr, T, 6200, 900), 0.28]); for (let i = 0; i < a.length; i++) { const u = i / a.length; a[i] *= Math.sin(Math.PI * Math.min(1, u * 1.02) ** 0.55) ** 1.5; } return make.norm(a); },
  snap(sr) { return make.sum(sr, 1.3, [make.burst(sr, 0.12, 4200, 250, 0.012), 1], [make.burst(sr, 0.12, 3500, 200, 0.018), 0.8, 0.035], [make.burst(sr, 0.1, 3000, 260, 0.012), 0.55, 0.09], [make.modal(sr, 0.3, 9, 240, 1500, 0.015, 0.05, 4, 0.1, 2), 0.5], [make.burst(sr, 1.1, 6000, 1200, 0.28, 0.06), 0.32, 0.05]); },
  shift(sr) { return make.sum(sr, 0.22, [make.modal(sr, 0.2, 9, 260, 2600, 0.008, 0.030, 3, 0.022, 2), 1], [make.thump(sr, 150, 80, 0.018), 0.6]); },
  bird(sr) { const N = (sr * 1.5) | 0, a = new Float32Array(N), n = 2 + (R() * 6 | 0), f = rr(2600, 5200), up = R() < 0.5 ? 1 : -1; let t0 = 0; for (let k = 0; k < n; k++) { const d = rr(0.05, 0.16), g = rr(0.4, 1); let p = 0; const s = (t0 * sr) | 0, L = (d * sr) | 0; for (let i = 0; i < L && s + i < N; i++) { const u = i / L; p += TAU * f * (1 + up * 0.22 * Math.sin(u * Math.PI) + 0.05 * Math.sin(u * 40)) / sr; a[s + i] += Math.sin(p) * Math.sin(u * Math.PI) ** 1.5 * g; } t0 += d + rr(0.03, 0.12); } return make.norm(a, 0.8); },
  // Wings: a quick run of soft claps.
  flap(sr) { const N = (sr * 0.75) | 0, a = new Float32Array(N), n = make.noise(sr, 0.75, 2600, 260), f = rr(10, 15); for (let i = 0; i < N; i++) { const t = i / sr, u = (t * f * (1 - 0.18 * t)) % 1; a[i] = n[i] * Math.exp(-u * 5.5) * Math.min(1, u * 22) * Math.exp(-t * 3.1) * (0.8 + 0.2 * Math.sin(t * 40)); } return make.norm(a); },
  // Voices: a buzzy source (many harmonics) through a throat (two resonances).
  call(sr, notes, h0, tilt, rough) { const T = Math.max(...notes.map((n) => n[0] + n[1])) + 0.05, N = (sr * T) | 0, a = new Float32Array(N); for (const [t0, d, f0, f1, g] of notes) { let p = 0; const s = (t0 * sr) | 0, L = (d * sr) | 0; for (let i = 0; i < L && s + i < N; i++) { const u = i / L, f = (f0 + (f1 - f0) * u) * (1 + 0.012 * Math.sin(u * 60) + rough * 0.05 * (R() - 0.5)); p += TAU * f / sr; let v = 0; for (let h = 1; h <= 14 && f * h < sr * 0.42; h++) v += Math.sin(p * h) * (Math.exp(-(((f * h - h0) / (h0 * 0.42)) ** 2)) + 0.25 / h ** tilt); a[s + i] += v * (1 - rough * 0.6 * R()) * Math.sin(Math.PI * Math.min(1, u * 1.02)) ** 0.6 * g; } } return make.norm(a, 0.8); },
  caw(sr) { const f = rr(430, 520), n = 2 + (R() * 2 | 0); return make.call(sr, Array.from({ length: n }, (_, i) => [i * 0.34, 0.24, f * 1.08, f * 0.86, 1 - i * 0.12]), 1500, 0.7, 0.9); },
  hawk(sr) { const f = rr(2500, 2900); return make.call(sr, [[0, 1.1, f, f * 0.62, 1]], 2600, 1.3, 0.55); },
  honk(sr) { const f = rr(330, 410); return make.call(sr, [[0, 0.13, f, f * 1.1, 0.6], [0.14, 0.24, f * 1.5, f * 1.36, 1]], 1000, 0.8, 0.45); },
  forestIR(sr, ch) { const N = (sr * 1.9) | 0, a = new Float32Array(N); let l = 0; for (let i = 0; i < N; i++) { const t = i / sr, k = 0.55 * Math.exp(-t * 1.6) + 0.04; l += ((R() * 2 - 1) - l) * k; a[i] = l * Math.exp(-t * 3.6) * smoothstep(0.012, 0.09, t) * 0.55; } for (let e = 0; e < 70; e++) { const t = 0.012 + R() ** 1.5 * 0.42, i = (t * sr) | 0, g = (R() < 0.5 ? -1 : 1) * Math.exp(-t * 6) * rr(0.2, 0.9); for (let j = 0; j < 14; j++) a[i + j] += g * Math.exp(-j * 0.35) * 0.9; } void ch; return a; },
};
export { make };
/** The effects are made at one fixed rate, whatever the sound card runs at. */
export const RATE = 48000, LOOPS = ['gravel', 'skid', 'mud', 'snow', 'water', 'wind', 'leaves', 'rain', 'tar', 'squeal', 'cob', 'wood'];
export const ONCE = [['ping', 9], ['crunch', 4], ['thud', 3], ['glass', 2], ['splash', 3], ['patter', 3], ['snap', 2], ['shift', 3], ['bird', 7], ['owl', 2], ['thunder', 2], ['wiper', 3], ['flap', 4], ['caw', 2], ['hawk', 2], ['honk', 3], ['bell', 1]];

export class GameAudio {
  constructor() { this.ready = false; this.vol = 0.9; this.muted = false; this.queue = []; this.sayUntil = 0; this.last = {}; this.voiceOn = true; }

  /** Starts making the sounds in a worker. Anything it did not finish is made in start() instead. */
  prepare() {
    return this.baking ??= new Promise((ok) => {
      this.raw = new Map(); this.files = Promise.all([fetch('assets/audio/codriver.mp3').then((r) => r.arrayBuffer()), fetch('assets/audio/codriver.json').then((r) => r.json())]).then(async ([m, j]) => [await new OfflineAudioContext(1, 1, RATE).decodeAudioData(m), j]).catch(() => null);
      const W = [], N = 3; let t, left = N; const end = () => { clearTimeout(t); for (const w of W) w.terminate(); ok(); }, alive = () => { clearTimeout(t); t = setTimeout(end, 6000); };
      try { for (let i = 0; i < N; i++) { const w = new Worker(new URL('./bake.js', import.meta.url), { type: 'module' }); W.push(w); w.onerror = end; w.onmessage = ({ data }) => { if (data) this.raw.set(data.k, data.a); if (data || --left) alive(); else end(); }; w.postMessage([i, N]); } alive(); } catch { end(); }
    });
  }

  /** Must be called from a click or key press. */
  async start(kind, onStep) {
    if (this.ctx) { this.ctx.resume(); return; }
    const C = this.ctx = new (window.AudioContext || window.webkitAudioContext)({ latencyHint: 'interactive' }), sr = RATE; C.resume(); const made = (k, f) => { const a = this.raw.get(k) || f(); this.raw.delete(k); return a; };
    const G = (g, to) => { const n = C.createGain(); n.gain.value = g; if (to) n.connect(to); return n; }, F = (type, f, q, to) => { const n = C.createBiquadFilter(); n.type = type; n.frequency.value = f; n.Q.value = q; if (to) n.connect(to); return n; };
    this.master = G(0, C.destination); const lim = C.createDynamicsCompressor(); lim.threshold.value = -9; lim.knee.value = 8; lim.ratio.value = 9; lim.attack.value = 0.003; lim.release.value = 0.16; lim.connect(this.master);
    this.bus = G(1, lim); this.duck = G(1, this.bus); this.ambient = G(1, this.duck);
    await this.prepare(); const same = C.sampleRate === sr, ir = C.createBuffer(2, (C.sampleRate * 1.9) | 0, C.sampleRate); for (let c = 0; c < 2; c++) ir.copyToChannel(same ? made('ir' + c, () => make.forestIR(sr, c)) : make.forestIR(C.sampleRate, c), c); const conv = C.createConvolver(); conv.normalize = true; conv.buffer = ir; conv.connect(G(1.0, this.duck)); this.rev = G(1, F('highpass', 140, 0.5, conv)); this.caveG = G(0, this.rev);        // in a tunnel everything comes back at you
    // --- engine
    this.exG = G(0.8); this.exF = F('lowpass', 9000, 0.4); this.exP = C.createStereoPanner(); this.exF.connect(this.exG); this.exG.connect(this.exP); this.exP.connect(this.duck); this.exG.connect(this.exR = G(0.22, this.rev));
    this.inG = G(0.35); this.inF = F('lowpass', 7000, 0.4); this.inF.connect(this.inG); this.inG.connect(this.duck); this.inG.connect(G(0.12, this.rev)); this.inG.connect(this.caveG); this.trG = G(0.6, this.duck);
    const wire = (n) => { n.connect(this.exF, 0); n.connect(this.inF, 1); n.connect(this.trG, 2); };
    try { await C.audioWorklet.addModule(new URL('./engine-dsp.js', import.meta.url)); const n = this.node = new AudioWorkletNode(C, 'engine', { numberOfInputs: 0, numberOfOutputs: 3, outputChannelCount: [1, 1, 1], processorOptions: { kind } }); wire(n); this.engSet = (p) => n.port.postMessage(p); }
    catch (e) { // no worklets here: run the same engine on the main thread
      const d = { e: new EngineDSP(C.sampleRate, kind) }, sp = C.createScriptProcessor(1024, 1, 3); const sr2 = C.createChannelSplitter(3); sp.onaudioprocess = (ev) => { const o = ev.outputBuffer; d.e.render(o.getChannelData(0), o.getChannelData(1), o.getChannelData(2)); }; sp.connect(sr2); sr2.connect(this.exF, 0); sr2.connect(this.inF, 1); sr2.connect(this.trG, 2); this.engSet = (p) => (p.kind ? (d.e = new EngineDSP(C.sampleRate, p.kind)) : d.e.set(p)); this.node = sp; }
    // --- loops, built one at a time so the page stays alive
    this.L = {}; const wait = () => new Promise((r) => setTimeout(r, 0));
    for (const k of LOOPS) {
      const l = this.L[k] = { g: G(0), f: F('lowpass', 12000, 0.5) }; l.f.connect(l.g); l.p = C.createStereoPanner(); l.g.connect(l.p); l.p.connect(k === 'leaves' || k === 'rain' ? this.ambient : this.duck); if (k === 'skid' || k === 'water') l.g.connect(G(0.12, this.rev)); if (k !== 'leaves' && k !== 'rain') l.g.connect(this.caveG);
      const b = C.createBuffer(2, (sr * 2.6) | 0, sr); for (let c = 0; c < 2; c++) { const a = made(k + c, () => make.loopFade(make[k](sr), (sr * 0.25) | 0)); if (c === 0) l.n = a.length; b.copyToChannel(a.subarray(0, Math.min(a.length, b.length)), c); } const s = C.createBufferSource(); s.buffer = b; s.loop = true; s.loopEnd = Math.min(l.n, b.length) / sr; s.connect(l.f); s.start(); l.s = s; onStep && onStep(); await wait();
    }
    this.B = {}; for (const [k, n] of ONCE) { this.B[k] = []; for (let i = 0; i < n; i++) { const a = made(k + i, () => make[k](sr)), b = C.createBuffer(1, a.length, sr); b.copyToChannel(a, 0); this.B[k].push(b); if (k === 'crunch' || k === 'glass') await wait(); } onStep && onStep(); await wait(); }
    try { const [v, j] = await this.files; this.voice = v; this.clips = j; } catch { this.voice = null; }
    this.vG = G(0.95, this.bus); this.ready = true; this.fade(1, 0.8);
  }
  fade(v, t = 0.4) { if (!this.ctx) return; this.lvl = v; const g = this.master.gain, n = this.ctx.currentTime; g.cancelScheduledValues(n); g.setTargetAtTime(this.muted ? 0 : v * this.vol, n, t / 3); }
  mute(m) { this.muted = m; this.fade(this.lvl ?? 1, 0.15); }
  setCar(kind) { this.engSet && this.engSet({ kind }); this.kind = kind; }

  play(k, g = 1, { pan = 0, rate = 1, rev = 0.15, lp = 0, at = 0 } = {}) {
    if (!this.ready || g < 0.004) return; const C = this.ctx, s = C.createBufferSource(), b = this.B[k]; s.buffer = b[(R() * b.length) | 0]; s.playbackRate.value = rate * (this.slow || 1); const G = C.createGain(); G.gain.value = g; let h = s; if (lp) { const f = C.createBiquadFilter(); f.type = 'lowpass'; f.frequency.value = lp; s.connect(f); h = f; } h.connect(G); const p = C.createStereoPanner(); p.pan.value = clamp(pan, -1, 1); G.connect(p); p.connect(this.duck); if (rev) { const r = C.createGain(); r.gain.value = rev; G.connect(r); r.connect(this.rev); } s.start(C.currentTime + at);
  }
  wiper(back, wet) { this.play('wiper', 0.16 + 0.10 * sat(1 - wet), { rate: rr(0.96, 1.04) * (back ? 1.05 : 1), pan: back ? 0.15 : -0.15, rev: 0.02, lp: wet > 0.3 ? 5200 : 9000 }); }
  /** Thunder d seconds after the flash; near strikes crack, far ones only roll. */
  thunder(d, k) { this.play('thunder', 0.35 + 0.6 * k, { at: d, rate: lerp(0.72, 1.05, k), lp: lerp(700, 6000, k * k), pan: rr(-0.6, 0.6), rev: 0.5 }); }
  /** Queue pace-note clips; they are read one after another. */
  say(keys, urgent = false) { if (!this.ready || !this.voice || !this.voiceOn) return false; const C = this.ctx, now = C.currentTime; if (urgent && this.sayUntil > now) { for (const s of this.queue) try { s.stop(); } catch { /* already over */ } this.queue = []; this.sayUntil = now; } let t = Math.max(now + 0.02, this.sayUntil); if (t - now > 2.6 && !urgent) return false; const t0 = t; for (const k of keys) { const c = this.clips[k]; if (!c) continue; const s = C.createBufferSource(); s.buffer = this.voice; s.connect(this.vG); s.start(t, c[0], c[1]); this.queue.push(s); t += c[1] + 0.03; } this.queue = this.queue.slice(-12); this.sayUntil = t; const g = this.duck.gain; g.cancelScheduledValues(t0); g.setTargetAtTime(0.66, t0, 0.05); g.setTargetAtTime(1, t, 0.14); return true; }

  hit(h) {
    const p = h.power, k = h.kind;
    if (k === 'glass') { this.play('glass', 0.75, { rev: 0.3 }); return; } if (k === 'part') { this.play('crunch', 0.35, { rate: 1.5, rev: 0.25 }); return; }
    if (k === 'sapling') { this.play('snap', 0.75, { rate: rr(0.85, 1.1), rev: 0.35 }); this.play('thud', 0.3 + p); return; }
    if (k === 'soft') { this.play('thud', 0.5, { rate: 0.8 }); return; }
    if (k === 'ground') { this.play('thud', 0.35 + p * 1.2, { rate: rr(0.8, 1) }); if (p > 0.15) this.play('crunch', p * 0.8, { rate: 0.8 }); return; }
    this.play('crunch', 0.25 + 1.15 * p, { rate: rr(0.82, 1.08) * lerp(1.25, 0.86, p), rev: 0.35 }); this.play('thud', 0.3 + 1.1 * p, { rate: lerp(1.1, 0.72, p) }); if (k === 'tree') this.play('snap', 0.25 + 0.35 * p, { rate: 0.7, rev: 0.4 }); if (p > 0.45) for (let i = 0; i < 4; i++) this.play('ping', 0.3, { at: 0.25 + R() * 0.9, rate: rr(0.4, 0.8), pan: rr(-0.7, 0.7) });
  }

  update(dt, car, fx, cam) {
    if (!this.ready) return; const C = this.ctx, t = C.currentTime, set = (p, v, k = 0.04) => p.setTargetAtTime(v, t, k), sp = car.speed, W = car.wheels;
    // Approaching and leaving a fixed camera bends the pitch.
    const slow = this.slow || 1, dop = clamp(1 + (cam.close || 0) / 343, 0.8, 1.25) * slow, dist = cam.dist || 7, att = clamp(9 / Math.max(6, dist), 0.12, 1.25);
    this.engSet({ rpm: car.rpm * dop, load: car.load, thr: car.input.throttle * (car.limiter > 0 ? 0.2 : 1), boost: car.boost, beef: car.eng ? car.eng.torque - 1 : 0, cut: car.limiter > 0 || car.shiftT > 0 && car.shiftTo > car.gear ? 1 : 0, wheel: Math.abs(car.vF) / (TAU * car.spec.wheelR) * dop, dmg: car.damage.engine > 0.4 ? (car.damage.engine - 0.4) * 1.2 : 0 });
    const v = cam.view, cab = v === 'Cockpit' ? 1 : 0, inside = v === 'Bonnet' || cab, front = cam.front || 0; set(this.exG.gain, (inside ? 0.62 : 0.88) * att * (1 - front * 0.25)); set(this.exF.frequency, cab ? 1500 : inside ? 2600 : lerp(9500, 4200, front) * clamp(att + 0.3, 0.4, 1)); set(this.inG.gain, (cab ? 0.95 : inside ? 0.72 : 0.30 + front * 0.3) * att); set(this.trG.gain, (cab ? 2.3 : inside ? 1.6 : 0.75) * att); set(this.exR.gain, 0.16 + 0.12 * sat(dist / 30) + 0.75 * (cam.cave || 0)); set(this.caveG.gain, 0.55 * (cam.cave || 0), 0.12); set(this.exP.pan, clamp((cam.pan || 0) * 0.6, -0.8, 0.8));
    let load = 0, slip = 0, gr = 0, mud = 0, snow = 0, sand = 0, tar = 0, cob = 0, wood = 0, shriek = 0; for (const w of W) if (w.contact) { load += 0.25; const k = sat((w.slip - 0.7) / 9) * 0.25; slip += k; if (w.surf === 'mud') mud += 0.25; else if (w.surf === 'snow' || w.surf === 'deep') snow += w.surf === 'deep' ? 0.4 : 0.25; else if (w.surf === 'sand') sand += 0.25; else if (w.surf === 'tar') { tar += 0.25; shriek += k * (1 - 0.8 * (w.damp || 0)); } else if (w.surf === 'cob') { cob += 0.25; shriek += k * 0.35; } else if (w.surf === 'wood') wood += 0.25; else if (w.surf === 'pale') gr += 0.32; else gr += w.surf === 'gravel' ? 0.25 : 0.14; }
    const L = this.L, v1 = sat(sp / 38); const lg = (k, g, f, r) => { set(L[k].g.gain, g * att); if (f) set(L[k].f.frequency, f); if (r) set(L[k].s.playbackRate, r * dop, 0.08); };
    lg('gravel', gr * (0.04 + 0.60 * v1 ** 1.15) * load, 1200 + 9000 * v1, 0.72 + 0.55 * v1); lg('skid', Math.min(1, slip * 1.5) * (0.35 + 0.65 * Math.min(1, gr)) * (1 - 0.6 * sand) * (1 - 0.8 * tar - 0.45 * (cob + wood)) * 0.75, 1500 + 6500 * slip, 0.75 + 0.5 * sat(slip * 1.3)); lg('mud', mud * (0.05 + 0.5 * v1 + 0.6 * slip), 900 + 5000 * v1, 0.75 + 0.5 * v1); lg('snow', (snow + sand * 0.9) * (0.05 + 0.62 * v1 + 0.75 * slip), 1100 + 3800 * v1 + 1500 * slip + 1400 * sand, 0.7 + 0.5 * v1); lg('water', sat(fx.level.water) * 0.85, 1800 + 7000 * v1, 0.85 + 0.35 * v1);
    lg('tar', tar * (0.05 + 0.55 * v1 ** 1.2) * load, 900 + 5200 * v1, 0.7 + 0.6 * v1); lg('squeal', sat(shriek * 1.9 - 0.10) * 0.34 * sat(sp / 6), 2600 + 3000 * shriek, 0.86 + 0.20 * sat(shriek * 1.5) + 0.05 * v1); lg('cob', cob * (0.06 + 0.95 * v1 ** 0.8) * load, 700 + 3200 * v1, 0.6 + 0.8 * v1); lg('wood', wood * (0.10 + 1.0 * v1 ** 0.7) * load, 900 + 2600 * v1, 0.65 + 0.7 * v1);
    const gu = (cam.gust || 0) * (0.75 + 0.25 * Math.sin(t * 0.7) * Math.sin(t * 0.23 + 1)); set(L.wind.g.gain, 0.30 * v1 * v1 * (inside ? 1.5 : 1) + 0.10 * sat(gu * 0.4)); set(L.wind.f.frequency, 420 + 3000 * v1 + 240 * gu); set(L.leaves.g.gain, 0.10 * (1 - 0.5 * v1) * (1 - 0.6 * cam.snow) * (1 - (cam.P ? cam.P[3] * 0.85 + cam.P[2] * 0.5 : 0))); set(L.rain.g.gain, 0.30 * (cam.wet || 0)); set(L.skid.p.pan, clamp((cam.pan || 0) + car.beta * 0.3, -0.7, 0.7));
    // Stones rattling off the floor and arches.
    const rate = (gr * v1 * 10 + fx.level.stones * 16) * load; let n = 0; while (R() < rate * dt - n++) this.play('ping', rr(0.03, 0.17) * (0.5 + 0.6 * v1) * att, { rate: rr(0.5, 1.35), pan: rr(-0.6, 0.6), rev: 0.05, lp: inside ? 2600 : 6500 });
    if (fx.level.burst > 0.12 && t - (this.last.splash || 0) > 0.22) { this.last.splash = t; const b = fx.level.burst, big = Math.min(1.4, Math.sqrt(fx.E || 1)); this.play('splash', (0.35 + 0.75 * b) * big, { rate: rr(0.85, 1.1) * (b > 0.6 ? 0.82 : 1), rev: 0.2 }); if (b > 0.5) { this.play('thud', 0.45 * b * big, { rate: 0.72 }); this.play('splash', 0.45 * b * big, { rate: rr(0.55, 0.68), at: 0.05, rev: 0.3 }); } if (b > 0.3) this.play('patter', 0.5 * b * big, { rate: rr(0.85, 1.1), at: 0.38, rev: 0.25 }); }
    if (cam.night) { if (R() < dt * 0.05 * (1 - v1)) this.play('owl', rr(0.03, 0.08), { pan: rr(-1, 1), rate: rr(0.9, 1.1), rev: 0.95 }); } else if (R() < dt * (cam.wet > 0.2 || cam.snow > 0.5 ? 0.05 : 0.22) * (1 - v1) * (cam.P ? 1 - 0.85 * (cam.P[2] + cam.P[3]) : 1)) this.play('bird', rr(0.02, 0.07), { pan: rr(-1, 1), rate: rr(0.8, 1.2), rev: 0.9 });
    for (const e of car.events) {
      if (e.type === 'shift') this.play('shift', 0.32 * att, { rate: rr(0.9, 1.1), rev: 0.04 }); else if (e.type === 'bottom' && t - (this.last.b || 0) > 0.12) { this.last.b = t; this.play('thud', clamp(e.v * 0.12, 0.1, 0.55), { rate: rr(0.9, 1.15) }); }
      else if (e.type === 'land' && e.air > 0.18 && t - (this.last.l || 0) > 0.1) { this.last.l = t; this.play('thud', clamp(e.v * 0.14 + e.air * 0.3, 0.12, 0.9), { rate: rr(0.75, 0.95) }); this.play('ping', 0.25, { rate: 0.5 }); }
    }
  }
}
